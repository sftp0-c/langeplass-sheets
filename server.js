const express = require('express');
const cors = require('cors');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');
const initSqlJs = require('sql.js');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

// ---------- Конфигурация ----------
const IS_PROD = process.env.NODE_ENV === 'production';
const PORT = Number(process.env.PORT) || 3000;

// секрет JWT: в продакшене обязателен, иначе любой сможет подделать админский токен
const JWT_SECRET = process.env.JWT_SECRET || (IS_PROD ? '' : 'dev-only-insecure-secret');
if (!JWT_SECRET) {
  console.error('ОШИБКА: не задан JWT_SECRET. Укажите длинную случайную строку в переменных окружения.');
  process.exit(1);
}
if (IS_PROD && JWT_SECRET === 'change-me-secret') {
  console.error('ОШИБКА: замените дефолтный JWT_SECRET на случайный.');
  process.exit(1);
}

const MAX_COLUMNS = 20;

// где лежит база: по умолчанию рядом с server.js, можно переопределить
const DB_PATH = process.env.DB_PATH
  ? path.resolve(process.env.DB_PATH)
  : path.join(__dirname, 'data.sqlite');

const app = express();

// за обратным прокси (nginx) нужен корректный IP клиента
app.set('trust proxy', 1);

// CORS: по умолчанию только свой origin. "*" — осознанно через переменную.
const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || '')
  .split(',')
  .map((s) => s.trim())
  .filter(Boolean);

app.use(cors(ALLOWED_ORIGINS.length
  ? { origin: ALLOWED_ORIGINS, credentials: false }
  : { origin: false }));

app.use(express.json({ limit: '2mb' }));

// статика — абсолютным путём, чтобы работало из любого рабочего каталога.
// app.js и style.css отдаём с обязательной перепроверкой: иначе после
// обновления сервера браузер держит старую версию и «живое обновление» не работает.
app.use(express.static(path.join(__dirname, 'public'), {
  setHeaders(res, filePath) {
    if (/\.(html|js|css)$/i.test(filePath)) {
      res.setHeader('Cache-Control', 'no-cache, must-revalidate');
    }
  },
}));

// ---------- События реального времени (SSE) ----------
// Каждый открытый браузер держит поток /api/events. После любого изменения
// сервер шлёт событие всем, кроме вкладки, которая это изменение сделала.
const sseClients = new Set();

function sseSend(res, payload) {
  try {
    res.write('data: ' + JSON.stringify(payload) + '\n\n');
  } catch { /* соединение закрылось */ }
}

function broadcast(type, data, originClientId) {
  const payload = { type, ...(data || {}), at: Date.now() };
  for (const client of sseClients) {
    if (originClientId && client.clientId === originClientId) continue;
    sseSend(client.res, payload);
  }
}

function clientIdOf(req) {
  // EventSource не умеет заголовки — ему id приходит в query
  const q = req.query && req.query.client;
  const v = req.headers['x-client-id'] || (typeof q === 'string' ? q : '');
  return typeof v === 'string' ? v.slice(0, 64) : '';
}

app.get('/api/events', (req, res) => {
  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
  });
  res.write('retry: 3000\n\n');

  const client = {
    res,
    clientId: clientIdOf(req) || ('anon-' + Math.random().toString(36).slice(2)),
  };
  sseClients.add(client);

  sseSend(res, { type: 'hello', at: Date.now() });

  const ping = setInterval(() => {
    try { res.write(': ping\n\n'); } catch { /* ignore */ }
  }, 25000);

  req.on('close', () => {
    clearInterval(ping);
    sseClients.delete(client);
  });
});

let db;

// Один middleware на все маршруты: после успешной мутации рассылаем событие.
// Так не нужно добавлять broadcast в каждый из 20 эндпоинтов.
app.use((req, res, next) => {
  if (!['POST', 'PUT', 'PATCH', 'DELETE'].includes(req.method)) return next();
  if (!req.path.startsWith('/api/')) return next();
  // не рассылаем на: вход, поток событий, управление пользователями
  if (req.path === '/api/login' || req.path === '/api/events') return next();
  if (req.path.startsWith('/api/users') || req.path === '/api/me') return next();

  res.on('finish', () => {
    if (res.statusCode >= 400) return;

    // тип события и номер листа — из пути
    let type = 'data';
    let sheetId = null;

    const m = req.path.match(/^\/api\/sheets\/(\d+)/);
    if (m) {
      sheetId = Number(m[1]);
      type = 'sheet';
    } else if (req.path === '/api/sheets') {
      type = 'sheets';
    } else if (req.path.startsWith('/api/cells') || req.path.startsWith('/api/cell-styles')) {
      type = 'cells';
      if (req.body && req.body.rowId != null) {
        // номер листа не знаем без запроса — клиент перезагрузит текущий
      }
    } else if (req.path.startsWith('/api/history')) {
      type = 'history';
    }

    broadcast(type, { sheetId }, clientIdOf(req));
  });
  next();
});

function saveDb() {
  const data = db.export();
  const tmp = DB_PATH + '.tmp';

  // атомарная запись: сначала во временный файл, потом подмена.
  // Если процесс упадёт посреди записи, база останется целой.
  fs.writeFileSync(tmp, Buffer.from(data));
  fs.renameSync(tmp, DB_PATH);
}

function query(sql, params = []) {
  const stmt = db.prepare(sql);
  stmt.bind(params);
  const rows = [];
  while (stmt.step()) {
    rows.push(stmt.getAsObject());
  }
  stmt.free();
  return rows;
}

function run(sql, params = []) {
  db.run(sql, params);
  const idRow = query('SELECT last_insert_rowid() as id')[0];
  saveDb();
  return { lastInsertRowid: idRow ? idRow.id : null };
}

function initSchema() {
  db.run(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT UNIQUE NOT NULL,
      password_hash TEXT NOT NULL,
      role TEXT DEFAULT 'editor',
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE IF NOT EXISTS sheets (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      owner_id INTEGER NOT NULL,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE IF NOT EXISTS columns (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sheet_id INTEGER NOT NULL,
      name TEXT NOT NULL,
      type TEXT DEFAULT 'text',
      order_index INTEGER NOT NULL,
      is_deleted INTEGER DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS rows (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sheet_id INTEGER NOT NULL,
      order_index INTEGER NOT NULL,
      is_deleted INTEGER DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS cells (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      row_id INTEGER NOT NULL,
      column_id INTEGER NOT NULL,
      value TEXT,
      UNIQUE(row_id, column_id)
    );
    CREATE TABLE IF NOT EXISTS history (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sheet_id INTEGER NOT NULL,
      user_id INTEGER,
      username TEXT,
      action TEXT NOT NULL,
      before_json TEXT,
      after_json TEXT,
      reverted INTEGER DEFAULT 0,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    );
    CREATE INDEX IF NOT EXISTS idx_history_sheet ON history(sheet_id, id DESC);

    -- оформление ячеек
    CREATE TABLE IF NOT EXISTS cell_styles (
      row_id INTEGER NOT NULL,
      column_id INTEGER NOT NULL,
      style_json TEXT NOT NULL,
      PRIMARY KEY (row_id, column_id)
    );

    -- объединённые ячейки (горизонтальное объединение в пределах строки)
    CREATE TABLE IF NOT EXISTS cell_merges (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      sheet_id INTEGER NOT NULL,
      row_id INTEGER NOT NULL,
      column_from INTEGER NOT NULL,
      column_to INTEGER NOT NULL
    );
    CREATE INDEX IF NOT EXISTS idx_merges_sheet ON cell_merges(sheet_id);
  `);
  saveDb();
}

function migrateRoles() {
  // старые учётки с ролью "user" получают право редактирования
  const legacy = query("SELECT COUNT(*) c FROM users WHERE role = 'user'")[0].c;
  if (legacy > 0) {
    run("UPDATE users SET role = 'editor' WHERE role = 'user'");
    console.log(`Обновлено ролей: ${legacy} (user -> editor)`);
  }
}

// ---------- История изменений ----------
// action: 'cell' | 'row_add' | 'row_delete' | 'col_add' | 'col_delete' | 'col_rename' | 'import'
// before_json / after_json — данные, достаточные для отката
function logChange(sheetId, user, action, before, after) {
  try {
    run(
      'INSERT INTO history (sheet_id, user_id, username, action, before_json, after_json) VALUES (?, ?, ?, ?, ?, ?)',
      [
        sheetId,
        user ? user.id : null,
        user ? user.username : null,
        action,
        before == null ? null : JSON.stringify(before),
        after == null ? null : JSON.stringify(after),
      ]
    );
  } catch (e) {
    console.error('history log failed:', e.message);
  }
}

function parseJsonSafe(s) {
  if (!s) return null;
  try { return JSON.parse(s); } catch { return null; }
}

function seedAdmin() {
  const users = query('SELECT COUNT(*) as c FROM users');
  if (!users.length || users[0].c === 0) {
    // пароль можно задать заранее через ADMIN_PASSWORD; иначе — случайный,
    // который печатается один раз в лог
    const initialPassword = process.env.ADMIN_PASSWORD || require('crypto').randomBytes(9).toString('base64url');
    const hash = bcrypt.hashSync(initialPassword, 10);
    run('INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)', ['admin', hash, 'admin']);
    console.log('=====================================================');
    console.log('  Создан администратор');
    console.log('  Логин:  admin');
    console.log('  Пароль: ' + initialPassword);
    console.log('  Смените пароль после первого входа!');
    console.log('=====================================================');
  }
}

function seedDefaultSheet() {
  const sheets = query('SELECT COUNT(*) as c FROM sheets');
  if (sheets[0].c > 0) return;
  const admin = query('SELECT id FROM users WHERE role = ? ORDER BY id LIMIT 1', ['admin'])[0];
  const ownerId = admin ? admin.id : 1;
  const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', ['Мероприятия', ownerId]);
  const sheetId = info.lastInsertRowid;
  const columns = [
    'Дата',
    'День недели',
    'Время',
    'Мероприятие',
    'Место проведения',
    'Ответственный',
    'Участники мероприятия',
    'Ссылка на материалы к совещаниям',
    'Необходимость освещения мероприятия в СМИ'
  ];
  columns.forEach((name, idx) => {
    run('INSERT INTO columns (sheet_id, name, order_index) VALUES (?, ?, ?)', [sheetId, name, idx]);
  });
  // одна пустая строка
  run('INSERT INTO rows (sheet_id, order_index) VALUES (?, 0)', [sheetId]);
  console.log('Создана таблица по умолчанию');
}

// ---------- Auth middleware ----------
function authenticate(req, res, next) {
  const header = req.headers['authorization'];
  if (!header || !header.startsWith('Bearer ')) {
    return res.status(401).json({ error: 'Нужен токен' });
  }
  const token = header.slice(7);
  try {
    const payload = jwt.verify(token, JWT_SECRET);
    // роль всегда берём из БД, а не из токена:
    // понизили права — они действуют сразу, без перелогина
    const fresh = query('SELECT id, username, role FROM users WHERE id = ?', [payload.id])[0];
    if (!fresh) {
      return res.status(401).json({ error: 'Пользователь не найден' });
    }
    req.user = fresh;
    next();
  } catch {
    res.status(401).json({ error: 'Невалидный токен' });
  }
}

// главная таблица одна — права даёт роль, а не владение
function isAdmin(req) {
  return req.user && req.user.role === 'admin';
}

function canEdit(req) {
  // admin и editor правят данные, viewer только читает
  return req.user && (req.user.role === 'admin' || req.user.role === 'editor');
}

function requireEdit(req, res, next) {
  if (!canEdit(req)) {
    return res.status(403).json({ error: 'Недостаточно прав для изменения' });
  }
  next();
}

function requireAdmin(req, res, next) {
  if (!isAdmin(req)) {
    return res.status(403).json({ error: 'Только администратор' });
  }
  next();
}

// ---------- Auth ----------
// простой лимит попыток входа: не больше N неудач за окно времени
const LOGIN_WINDOW_MS = 15 * 60 * 1000;
const LOGIN_MAX_FAILS = 10;
const loginFails = new Map(); // ip -> { count, resetAt }

function loginKey(req) {
  return req.ip || 'unknown';
}

function isLoginBlocked(req) {
  const k = loginKey(req);
  const rec = loginFails.get(k);
  if (!rec) return false;
  if (Date.now() > rec.resetAt) {
    loginFails.delete(k);
    return false;
  }
  return rec.count >= LOGIN_MAX_FAILS;
}

function noteLoginFail(req) {
  const k = loginKey(req);
  const now = Date.now();
  const rec = loginFails.get(k);
  if (!rec || now > rec.resetAt) {
    loginFails.set(k, { count: 1, resetAt: now + LOGIN_WINDOW_MS });
    return;
  }
  rec.count += 1;
}

function clearLoginFails(req) {
  loginFails.delete(loginKey(req));
}

// периодически чистим старые записи
setInterval(() => {
  const now = Date.now();
  for (const [k, v] of loginFails) {
    if (now > v.resetAt) loginFails.delete(k);
  }
}, 5 * 60 * 1000).unref();

app.post('/api/login', (req, res) => {
  if (isLoginBlocked(req)) {
    return res.status(429).json({ error: 'Слишком много попыток входа. Подождите 15 минут.' });
  }

  const { username, password } = req.body || {};
  const user = query('SELECT * FROM users WHERE username = ?', [username])[0];
  if (!user) {
    noteLoginFail(req);
    return res.status(401).json({ error: 'Неверные данные' });
  }
  const ok = bcrypt.compareSync(password || '', user.password_hash);
  if (!ok) {
    noteLoginFail(req);
    return res.status(401).json({ error: 'Неверные данные' });
  }

  clearLoginFails(req);
  const token = jwt.sign(
    { id: user.id, username: user.username, role: user.role },
    JWT_SECRET,
    { expiresIn: '7d' }
  );
  res.json({ token, user: { id: user.id, username: user.username, role: user.role } });
});

// кто я — чтобы интерфейс знал свою роль
app.get('/api/me', authenticate, (req, res) => {
  res.json({ id: req.user.id, username: req.user.username, role: req.user.role });
});

// ---------- Управление пользователями (только админ) ----------
const ROLES = ['admin', 'editor', 'viewer'];

// список
app.get('/api/users', authenticate, requireAdmin, (_req, res) => {
  const users = query(
    'SELECT id, username, role, created_at FROM users ORDER BY id'
  );
  res.json(users);
});

// создание
app.post('/api/users', authenticate, requireAdmin, (req, res) => {
  const { username, password, role } = req.body || {};
  const name = String(username || '').trim();
  const pass = String(password || '');
  const r = ROLES.includes(role) ? role : 'editor';

  if (!name || !pass) return res.status(400).json({ error: 'Заполните логин и пароль' });
  if (name.length < 3) return res.status(400).json({ error: 'Логин — минимум 3 символа' });
  if (pass.length < 4) return res.status(400).json({ error: 'Пароль — минимум 4 символа' });
  if (!/^[a-zA-Zа-яА-ЯёЁ0-9._-]+$/.test(name)) {
    return res.status(400).json({ error: 'В логине допустимы буквы, цифры, точка, дефис, подчёркивание' });
  }
  if (query('SELECT id FROM users WHERE username = ?', [name])[0]) {
    return res.status(400).json({ error: 'Такой логин уже занят' });
  }

  try {
    const hash = bcrypt.hashSync(pass, 10);
    const info = run('INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)', [name, hash, r]);
    res.json({ id: info.lastInsertRowid, username: name, role: r });
  } catch {
    res.status(400).json({ error: 'Не удалось создать пользователя' });
  }
});

// смена пароля и/или роли
app.patch('/api/users/:id', authenticate, requireAdmin, (req, res) => {
  const id = parseInt(req.params.id, 10);
  const user = query('SELECT id, username, role FROM users WHERE id = ?', [id])[0];
  if (!user) return res.status(404).json({ error: 'Пользователь не найден' });

  const { password, role } = req.body || {};

  // нельзя разжаловать последнего админа
  if (role && role !== 'admin' && user.role === 'admin') {
    const admins = query("SELECT COUNT(*) c FROM users WHERE role = 'admin'")[0].c;
    if (admins <= 1) {
      return res.status(400).json({ error: 'Нельзя разжаловать последнего администратора' });
    }
  }
  // нельзя разжаловать самого себя
  if (id === req.user.id && role && role !== 'admin') {
    return res.status(400).json({ error: 'Нельзя изменить свою собственную роль' });
  }

  if (password) {
    const pass = String(password);
    if (pass.length < 4) return res.status(400).json({ error: 'Пароль — минимум 4 символа' });
    run('UPDATE users SET password_hash = ? WHERE id = ?', [bcrypt.hashSync(pass, 10), id]);
  }
  if (role && ROLES.includes(role)) {
    run('UPDATE users SET role = ? WHERE id = ?', [role, id]);
  }
  const updated = query('SELECT id, username, role FROM users WHERE id = ?', [id])[0];
  res.json(updated);
});

// удаление
app.delete('/api/users/:id', authenticate, requireAdmin, (req, res) => {
  const id = parseInt(req.params.id, 10);
  const user = query('SELECT id, username, role FROM users WHERE id = ?', [id])[0];
  if (!user) return res.status(404).json({ error: 'Пользователь не найден' });

  if (id === req.user.id) {
    return res.status(400).json({ error: 'Нельзя удалить самого себя' });
  }
  if (user.role === 'admin') {
    const admins = query("SELECT COUNT(*) c FROM users WHERE role = 'admin'")[0].c;
    if (admins <= 1) {
      return res.status(400).json({ error: 'Нельзя удалить последнего администратора' });
    }
  }
  run('DELETE FROM users WHERE id = ?', [id]);
  res.json({ ok: true });
});

// ---------- Sheets (публичное чтение) ----------
// собирает полное состояние листа: столбцы, строки, ячейки, стили, объединения
function buildSheetPayload(sheet) {
  const columns = query(
    'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
    [sheet.id]
  );
  const rows = query(
    'SELECT * FROM rows WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
    [sheet.id]
  );

  const rowsWithCells = rows.map((row) => {
    const cells = query(
      `SELECT c.id, c.column_id, c.value, cs.style_json
       FROM cells c
       LEFT JOIN cell_styles cs ON cs.row_id = c.row_id AND cs.column_id = c.column_id
       WHERE c.row_id = ?`,
      [row.id]
    );
    return {
      ...row,
      cells: cells.map((c) => ({
        id: c.id,
        column_id: c.column_id,
        value: c.value,
        style: c.style_json ? parseJsonSafe(c.style_json) : null,
      })),
    };
  });

  const merges = query(
    'SELECT id, row_id, column_from, column_to FROM cell_merges WHERE sheet_id = ?',
    [sheet.id]
  );

  return { ...sheet, columns, rows: rowsWithCells, merges };
}

app.get('/api/sheet', (_req, res) => {
  // одна таблица — возвращаем первую
  let sheet = query('SELECT * FROM sheets ORDER BY id LIMIT 1')[0];
  if (!sheet) {
    // на случай если seed не сработал
    const admin = query('SELECT id FROM users ORDER BY id LIMIT 1')[0];
    const ownerId = admin ? admin.id : 1;
    const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', ['Мероприятия', ownerId]);
    sheet = query('SELECT * FROM sheets WHERE id = ?', [info.lastInsertRowid])[0];
  }
  res.json(buildSheetPayload(sheet));
});

// публичный список листов (вкладки)
app.get('/api/sheets', (_req, res) => {
  const sheets = query('SELECT id, name, created_at FROM sheets ORDER BY id');
  res.json(sheets);
});

app.get('/api/sheets/:id', (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const sheet = query('SELECT * FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Не найдено' });
  res.json(buildSheetPayload(sheet));
});

// ---------- Sheets (только авторизация) ----------
app.post('/api/sheets', authenticate, requireEdit, (req, res) => {
  const { name } = req.body || {};
  if (!name) return res.status(400).json({ error: 'Имя обязательно' });
  const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', [name, req.user.id]);
  const sheetId = info.lastInsertRowid;
  run('INSERT INTO rows (sheet_id, order_index) VALUES (?, 0)', [sheetId]);
  res.json({ id: sheetId, name });
});

app.post('/api/sheets/:id/columns', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const { name } = req.body || {};
  if (!name) return res.status(400).json({ error: 'Имя столбца обязательно' });

  const count = query(
    'SELECT COUNT(*) as c FROM columns WHERE sheet_id = ? AND is_deleted = 0',
    [sheetId]
  )[0].c;
  if (count >= MAX_COLUMNS) {
    return res.status(400).json({ error: `Достигнут лимит столбцов (${MAX_COLUMNS})` });
  }

  const maxRow = query(
    'SELECT MAX(order_index) as m FROM columns WHERE sheet_id = ? AND is_deleted = 0',
    [sheetId]
  )[0];
  const order = maxRow.m == null ? 0 : maxRow.m + 1;

  const info = run(
    'INSERT INTO columns (sheet_id, name, order_index) VALUES (?, ?, ?)',
    [sheetId, name, order]
  );
  logChange(sheetId, req.user, 'col_add', null, { columnId: info.lastInsertRowid, name });
  res.json({ id: info.lastInsertRowid, name, order_index: order });
});

app.post('/api/sheets/:id/rows', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const maxRow = query(
    'SELECT MAX(order_index) as m FROM rows WHERE sheet_id = ? AND is_deleted = 0',
    [sheetId]
  )[0];
  const order = maxRow.m == null ? 0 : maxRow.m + 1;
  const info = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, order]);
  logChange(sheetId, req.user, 'row_add', null, { rowId: info.lastInsertRowid, order_index: order });
  res.json({ id: info.lastInsertRowid, order_index: order });
});

// Дублировать строку (с содержимым) сразу после исходной
app.post('/api/sheets/:id/rows/:rowId/duplicate', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const rowId = parseInt(req.params.rowId, 10);
  const row = query(
    'SELECT r.id, r.order_index, s.owner_id FROM rows r JOIN sheets s ON r.sheet_id = s.id WHERE r.id = ? AND r.sheet_id = ?',
    [rowId, sheetId]
  )[0];

  const newOrder = row.order_index + 1;
  run(
    'UPDATE rows SET order_index = order_index + 1 WHERE sheet_id = ? AND is_deleted = 0 AND order_index >= ?',
    [sheetId, newOrder]
  );
  const info = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, newOrder]);
  const newRowId = info.lastInsertRowid;
  const cells = query('SELECT column_id, value FROM cells WHERE row_id = ?', [rowId]);
  for (const c of cells) {
    run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [newRowId, c.column_id, c.value]);
  }
  logChange(sheetId, req.user, 'row_add', null, { rowId: newRowId, order_index: newOrder, source: 'duplicate' });
  res.json({ id: newRowId, order_index: newOrder });
});

// Вставить пустую строку сразу после указанной
app.post('/api/sheets/:id/rows/:rowId/insert-below', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const rowId = parseInt(req.params.rowId, 10);
  const row = query(
    'SELECT r.id, r.order_index, s.owner_id FROM rows r JOIN sheets s ON r.sheet_id = s.id WHERE r.id = ? AND r.sheet_id = ?',
    [rowId, sheetId]
  )[0];

  const newOrder = row.order_index + 1;
  run(
    'UPDATE rows SET order_index = order_index + 1 WHERE sheet_id = ? AND is_deleted = 0 AND order_index >= ?',
    [sheetId, newOrder]
  );
  const info = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, newOrder]);
  logChange(sheetId, req.user, 'row_add', null, { rowId: info.lastInsertRowid, order_index: newOrder, source: 'insert-below' });
  res.json({ id: info.lastInsertRowid, order_index: newOrder });
});

app.delete('/api/sheets/:id/rows/:rowId', authenticate, requireEdit, (req, res) => {
  const rowId = parseInt(req.params.rowId, 10);
  const row = query(
    'SELECT r.id, r.sheet_id, s.owner_id FROM rows r JOIN sheets s ON r.sheet_id = s.id WHERE r.id = ?',
    [rowId]
  )[0];

  // сохраняем содержимое, чтобы удаление можно было отменить
  const cells = query('SELECT column_id, value FROM cells WHERE row_id = ?', [rowId]);
  const snapshot = { cells, order_index: query('SELECT order_index FROM rows WHERE id = ?', [rowId])[0].order_index };

  run('DELETE FROM cells WHERE row_id = ?', [rowId]);
  run('UPDATE rows SET is_deleted = 1 WHERE id = ?', [rowId]);
  // в историю: что было в строке, чтобы вернуть её целиком
  const owner = query('SELECT sheet_id FROM rows WHERE id = ?', [rowId])[0];
  logChange(owner ? owner.sheet_id : null, req.user, 'row_delete', {
    rowId,
    cells,
    order_index: snapshot.order_index,
  }, null);
  res.json({ ok: true, restore: snapshot });
});

// Отменить удаление строки
app.post('/api/sheets/:id/rows/:rowId/restore', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const rowId = parseInt(req.params.rowId, 10);
  const row = query(
    'SELECT r.id, r.is_deleted, r.order_index, s.owner_id FROM rows r JOIN sheets s ON r.sheet_id = s.id WHERE r.id = ? AND r.sheet_id = ?',
    [rowId, sheetId]
  )[0];

  run('UPDATE rows SET is_deleted = 0 WHERE id = ?', [rowId]);

  const snapshot = (req.body && req.body.cells) || [];
  if (Array.isArray(snapshot)) {
    for (const c of snapshot) {
      if (c == null || c.column_id == null) continue;
      const exists = query('SELECT id FROM cells WHERE row_id = ? AND column_id = ?', [rowId, c.column_id])[0];
      if (exists) run('UPDATE cells SET value = ? WHERE id = ?', [c.value ?? '', exists.id]);
      else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [rowId, c.column_id, c.value ?? '']);
    }
  }
  res.json({ ok: true, id: rowId });
});

// Переименовать столбец
app.patch('/api/sheets/:id/columns/:colId', authenticate, requireEdit, (req, res) => {
  const colId = parseInt(req.params.colId, 10);
  const name = String((req.body && req.body.name) || '').trim();
  if (!name) return res.status(400).json({ error: 'Название не может быть пустым' });
  const col = query(
    'SELECT c.id, s.owner_id FROM columns c JOIN sheets s ON c.sheet_id = s.id WHERE c.id = ?',
    [colId]
  )[0];
  const before = query('SELECT name FROM columns WHERE id = ?', [colId])[0];
  run('UPDATE columns SET name = ? WHERE id = ?', [name, colId]);
  const sheetRow = query('SELECT sheet_id FROM columns WHERE id = ?', [colId])[0];
  logChange(sheetRow ? sheetRow.sheet_id : null, req.user, 'col_rename',
    { columnId: colId, name: before ? before.name : null },
    { columnId: colId, name });
  res.json({ ok: true, name });
});

app.delete('/api/sheets/:id/columns/:colId', authenticate, requireEdit, (req, res) => {
  const colId = parseInt(req.params.colId, 10);
  const col = query(
    'SELECT c.id, s.owner_id FROM columns c JOIN sheets s ON c.sheet_id = s.id WHERE c.id = ?',
    [colId]
  )[0];
  // снимок содержимого и имени, чтобы удаление можно было откатить
  const colInfo = query('SELECT name, order_index, sheet_id FROM columns WHERE id = ?', [colId])[0];
  const colCells = query('SELECT row_id, value FROM cells WHERE column_id = ?', [colId]);

  run('DELETE FROM cells WHERE column_id = ?', [colId]);
  run('UPDATE columns SET is_deleted = 1 WHERE id = ?', [colId]);
  logChange(colInfo ? colInfo.sheet_id : null, req.user, 'col_delete', {
    columnId: colId,
    name: colInfo ? colInfo.name : null,
    order_index: colInfo ? colInfo.order_index : null,
    cells: colCells,
  }, null);
  res.json({ ok: true });
});

// ---------- Import (только авторизация) ----------
app.post('/api/sheets/:id/import', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const sheet = query('SELECT * FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Не найдено' });

  const { headers, rows } = req.body || {};
  if (!Array.isArray(headers) || !Array.isArray(rows)) {
    return res.status(400).json({ error: 'Нужны headers и rows' });
  }

  // map/create columns
  const existingCols = query(
    'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
    [sheetId]
  );
  const colMap = {}; // header -> columnId
  existingCols.forEach((c) => { colMap[c.name.trim().toLowerCase()] = c.id; });

  let colCount = existingCols.length;
  let maxColOrder = existingCols.length ? Math.max(...existingCols.map(c => c.order_index)) : -1;

  for (const h of headers) {
    const key = String(h || '').trim().toLowerCase();
    if (!key) continue;
    if (colMap[key]) continue;
    if (colCount >= MAX_COLUMNS) continue; // skip extra
    maxColOrder += 1;
    const info = run('INSERT INTO columns (sheet_id, name, order_index) VALUES (?, ?, ?)', [sheetId, String(h).trim(), maxColOrder]);
    colMap[key] = info.lastInsertRowid;
    colCount++;
  }

  // current max row order
  const maxRowRow = query('SELECT MAX(order_index) as m FROM rows WHERE sheet_id = ? AND is_deleted = 0', [sheetId])[0];
  let rowOrder = maxRowRow.m == null ? -1 : maxRowRow.m;

  let imported = 0;
  for (const rowArr of rows) {
    if (!Array.isArray(rowArr)) continue;
    // skip completely empty rows
    const hasData = rowArr.some(v => String(v ?? '').trim() !== '');
    if (!hasData) continue;
    rowOrder += 1;
    const rinfo = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, rowOrder]);
    const rowId = rinfo.lastInsertRowid;
    headers.forEach((h, i) => {
      const key = String(h || '').trim().toLowerCase();
      const colId = colMap[key];
      if (!colId) return;
      const val = rowArr[i] == null ? '' : String(rowArr[i]);
      if (val === '') return;
      run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [rowId, colId, val]);
    });
    imported++;
  }

  res.json({ ok: true, imported });
});

// ---------- История изменений: чтение и откат ----------
app.get('/api/sheets/:id/history', authenticate, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const limit = Math.min(500, Math.max(1, parseInt(req.query.limit, 10) || 200));
  const onlyMine = req.query.mine === '1';

  const params = [sheetId];
  let where = 'sheet_id = ?';
  if (onlyMine) {
    where += ' AND user_id = ?';
    params.push(req.user.id);
  }
  params.push(limit);

  const rowsH = query(
    `SELECT id, user_id, username, action, before_json, after_json, reverted, created_at
     FROM history WHERE ${where} ORDER BY id DESC LIMIT ?`,
    params
  );

  res.json(rowsH.map((h) => ({
    id: h.id,
    userId: h.user_id,
    username: h.username || 'система',
    action: h.action,
    before: parseJsonSafe(h.before_json),
    after: parseJsonSafe(h.after_json),
    reverted: Boolean(h.reverted),
    createdAt: h.created_at,
  })));
});

// ---------- Откат изменений ----------
// применяет одно изменение в обратную сторону; бросает Error при проблеме
function applyRevert(h) {
  const before = parseJsonSafe(h.before_json);
  const after = parseJsonSafe(h.after_json);

  switch (h.action) {
    case 'cell': {
      if (!before) throw new Error('Нет данных для отката');
      const cell = query('SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
        [before.rowId, before.columnId])[0];
      if (cell) run('UPDATE cells SET value = ? WHERE id = ?', [before.value ?? '', cell.id]);
      else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)',
        [before.rowId, before.columnId, before.value ?? '']);
      break;
    }
    case 'row_add': {
      if (!after || after.rowId == null) throw new Error('Нет данных для отката');
      run('DELETE FROM cells WHERE row_id = ?', [after.rowId]);
      run('UPDATE rows SET is_deleted = 1 WHERE id = ?', [after.rowId]);
      break;
    }
    case 'row_delete': {
      if (!before || before.rowId == null) throw new Error('Нет данных для отката');
      run('UPDATE rows SET is_deleted = 0 WHERE id = ?', [before.rowId]);
      for (const c of (before.cells || [])) {
        if (c == null || c.column_id == null) continue;
        const ex = query('SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
          [before.rowId, c.column_id])[0];
        if (ex) run('UPDATE cells SET value = ? WHERE id = ?', [c.value ?? '', ex.id]);
        else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)',
          [before.rowId, c.column_id, c.value ?? '']);
      }
      break;
    }
    case 'col_add': {
      if (!after || after.columnId == null) throw new Error('Нет данных для отката');
      run('DELETE FROM cells WHERE column_id = ?', [after.columnId]);
      run('UPDATE columns SET is_deleted = 1 WHERE id = ?', [after.columnId]);
      break;
    }
    case 'col_delete': {
      if (!before || before.columnId == null) throw new Error('Нет данных для отката');
      run('UPDATE columns SET is_deleted = 0 WHERE id = ?', [before.columnId]);
      for (const c of (before.cells || [])) {
        if (c == null || c.row_id == null) continue;
        const ex = query('SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
          [c.row_id, before.columnId])[0];
        if (ex) run('UPDATE cells SET value = ? WHERE id = ?', [c.value ?? '', ex.id]);
        else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)',
          [c.row_id, before.columnId, c.value ?? '']);
      }
      break;
    }
    case 'col_rename': {
      if (!before || before.columnId == null) throw new Error('Нет данных для отката');
      run('UPDATE columns SET name = ? WHERE id = ?', [before.name ?? '', before.columnId]);
      break;
    }
    default:
      throw new Error('Этот тип изменения нельзя откатить');
  }
}

// откат одной записи
app.post('/api/history/:id/revert', authenticate, requireEdit, (req, res) => {
  const id = parseInt(req.params.id, 10);
  const h = query('SELECT * FROM history WHERE id = ?', [id])[0];
  if (!h) return res.status(404).json({ error: 'Запись не найдена' });
  if (h.reverted) return res.status(400).json({ error: 'Это изменение уже отменено' });

  try {
    applyRevert(h);
    run('UPDATE history SET reverted = 1 WHERE id = ?', [id]);
    logChange(h.sheet_id, req.user, 'revert', { revertedId: id, action: h.action, count: 1 }, null);
    res.json({ ok: true, reverted: 1 });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

// откат группы изменений (сессия правок)
app.post('/api/history/revert-group', authenticate, requireEdit, (req, res) => {
  const ids = Array.isArray(req.body && req.body.ids) ? req.body.ids.map((x) => parseInt(x, 10)) : [];
  if (!ids.length) return res.status(400).json({ error: 'Не переданы записи' });

  const placeholders = ids.map(() => '?').join(',');
  const rowsH = query(`SELECT * FROM history WHERE id IN (${placeholders}) ORDER BY id DESC`, ids);
  if (!rowsH.length) return res.status(404).json({ error: 'Записи не найдены' });

  let done = 0;
  const failed = [];
  for (const h of rowsH) {
    if (h.reverted) continue;
    if (h.action === 'revert') continue;
    try {
      applyRevert(h);
      run('UPDATE history SET reverted = 1 WHERE id = ?', [h.id]);
      done++;
    } catch (e) {
      failed.push({ id: h.id, error: e.message });
    }
  }

  const sheetId = rowsH[0].sheet_id;
  logChange(sheetId, req.user, 'revert', {
    revertedIds: rowsH.map((h) => h.id),
    count: done,
  }, null);

  res.json({ ok: true, reverted: done, failed });
});

// ---------- Excel export ----------
const WEEKDAYS_RU = ['Воскресенье', 'Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота'];

function parseRuDate(raw) {
  if (raw == null) return null;
  const s = String(raw).trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2})$/);
  if (m) return new Date(Number(m[3]) + 2000, Number(m[2]) - 1, Number(m[1]));
  m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return null;
}

function columnKindByName(name) {
  const n = String(name || '').toLowerCase().trim();
  if (n.includes('день недели')) return 'weekday';
  if (n.includes('дата')) return 'date';
  if (n.includes('время')) return 'time';
  return 'text';
}

app.get('/api/sheets/:id/export.xlsx', authenticate, async (req, res) => {
  try {
    const sheetId = parseInt(req.params.id, 10);
    const sheet = query('SELECT * FROM sheets WHERE id = ?', [sheetId])[0];
    if (!sheet) return res.status(404).json({ error: 'Не найдено' });

    const columns = query(
      'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [sheetId]
    );
    const rowList = query(
      'SELECT * FROM rows WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [sheetId]
    );

    const wb = new ExcelJS.Workbook();
    wb.creator = 'Администрация города Лангепас';
    wb.created = new Date();

    const ws = wb.addWorksheet(sheet.name || 'Мероприятия', {
      pageSetup: {
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        paperSize: 9, // A4
        margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
      },
      views: [{ state: 'frozen', xSplit: 1, ySplit: 2 }],
    });

    // ---- Заголовок документа ----
    const totalCols = columns.length + 1; // + колонка «№»
    ws.mergeCells(1, 1, 1, totalCols);
    const titleCell = ws.getCell(1, 1);
    titleCell.value = `Единый план мероприятий — ${sheet.name}`;
    titleCell.font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF0F3F6E' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(1).height = 30;

    // ---- Шапка таблицы ----
    const headerRow = ws.getRow(2);
    const headerLabels = ['№', ...columns.map((c) => c.name)];
    headerLabels.forEach((label, i) => {
      const cell = headerRow.getCell(i + 1);
      cell.value = label;
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F3F6E' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FF0A2F54' } },
        left: { style: 'thin', color: { argb: 'FF0A2F54' } },
        bottom: { style: 'thin', color: { argb: 'FF0A2F54' } },
        right: { style: 'thin', color: { argb: 'FF0A2F54' } },
      };
    });
    headerRow.height = 46;
    headerRow.commit();

    // ---- Данные ----
    const dateCol = columns.find((c) => columnKindByName(c.name) === 'date');
    const wdCol = columns.find((c) => columnKindByName(c.name) === 'weekday');

    rowList.forEach((row, rowIdx) => {
      const excelRow = ws.getRow(rowIdx + 3);
      const cells = query('SELECT column_id, value FROM cells WHERE row_id = ?', [row.id]);
      const byCol = {};
      cells.forEach((c) => { byCol[c.column_id] = c.value; });

      // №
      const numCell = excelRow.getCell(1);
      numCell.value = rowIdx + 1;
      numCell.alignment = { horizontal: 'center', vertical: 'center' };
      numCell.font = { name: 'Calibri', size: 10, color: { argb: 'FF6A7C90' } };

      columns.forEach((col, colIdx) => {
        const cell = excelRow.getCell(colIdx + 2);
        const kind = columnKindByName(col.name);
        let raw = byCol[col.id];

        if (kind === 'weekday') {
          const d = dateCol ? parseRuDate(byCol[dateCol.id]) : null;
          cell.value = d ? WEEKDAYS_RU[d.getDay()] : '';
          cell.alignment = { vertical: 'center', horizontal: 'center' };
          cell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF5F6F82' } };
        } else if (kind === 'date') {
          const d = parseRuDate(raw);
          if (d) {
            cell.value = d;
            cell.numFmt = 'DD.MM.YYYY';
            cell.alignment = { vertical: 'center', horizontal: 'center' };
            cell.font = { name: 'Calibri', size: 10 };
          } else {
            cell.value = raw == null ? '' : String(raw);
            cell.alignment = { vertical: 'center', wrapText: true };
            cell.font = { name: 'Calibri', size: 10 };
          }
        } else if (kind === 'time') {
          cell.value = raw == null ? '' : String(raw);
          cell.alignment = { vertical: 'center', horizontal: 'center' };
          cell.font = { name: 'Calibri', size: 10 };
        } else {
          const text = raw == null ? '' : String(raw);
          cell.value = text;
          cell.alignment = { vertical: 'top', wrapText: true };
          cell.font = { name: 'Calibri', size: 10 };
          // гиперссылка
          const urlMatch = text.match(/^\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)$/);
          if (urlMatch) {
            cell.value = { text: urlMatch[1], hyperlink: urlMatch[2] };
            cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0563C1' }, underline: true };
          } else if (/^https?:\/\/\S+$/i.test(text.trim())) {
            cell.value = { text: text.trim(), hyperlink: text.trim() };
            cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF0563C1' }, underline: true };
          }
        }

        cell.border = {
          top: { style: 'hair', color: { argb: 'FFD9E2EC' } },
          left: { style: 'hair', color: { argb: 'FFD9E2EC' } },
          bottom: { style: 'hair', color: { argb: 'FFD9E2EC' } },
          right: { style: 'hair', color: { argb: 'FFD9E2EC' } },
        };
      });
      excelRow.commit();
    });

    // ---- Ширина столбцов ----
    ws.getColumn(1).width = 5;
    columns.forEach((col, idx) => {
      const kind = columnKindByName(col.name);
      let w;
      if (kind === 'date') w = 13;
      else if (kind === 'weekday') w = 14;
      else if (kind === 'time') w = 10;
      else {
        // по самому длинному содержимому, но в разумных пределах
        let maxLen = String(col.name).length;
        rowList.forEach((row) => {
          const c = query('SELECT value FROM cells WHERE row_id = ? AND column_id = ?', [row.id, col.id])[0];
          if (c && c.value) {
            String(c.value).split('\n').forEach((line) => {
              maxLen = Math.max(maxLen, line.length);
            });
          }
        });
        w = Math.min(52, Math.max(14, maxLen + 2));
      }
      ws.getColumn(idx + 2).width = w;
    });

    // ---- Автофильтр и печать ----
    const lastRow = rowList.length + 2;
    if (lastRow >= 3) {
      ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: lastRow, column: totalCols } };
    }
    ws.printTitles = '2:2';
    ws.headerFooter.oddFooter = '&CСтр. &P из &N';
    ws.headerFooter.oddHeader = `&L${sheet.name}&R${new Date().toLocaleDateString('ru-RU')}`;

    const buffer = await wb.xlsx.writeBuffer();
    const stamp = new Date().toISOString().slice(0, 10);
    const safeName = String(sheet.name || 'plan').replace(/[^\wа-яА-ЯёЁ\-]+/g, '_');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="${encodeURIComponent('plan-' + stamp)}.xlsx"; filename*=UTF-8''${encodeURIComponent(safeName + '-' + stamp + '.xlsx')}`
    );
    res.send(Buffer.from(buffer));
  } catch (err) {
    console.error('Excel export error:', err);
    res.status(500).json({ error: 'Ошибка формирования Excel' });
  }
});

// ---------- Cells (только авторизация) ----------
app.put('/api/cells', authenticate, requireEdit, (req, res) => {
  const { rowId, columnId, value } = req.body || {};
  if (rowId == null || columnId == null) {
    return res.status(400).json({ error: 'Не указаны строка/столбец' });
  }

  const row = query(
    'SELECT r.id, r.sheet_id, s.owner_id FROM rows r JOIN sheets s ON r.sheet_id = s.id WHERE r.id = ?',
    [rowId]
  )[0];

  const existing = query('SELECT id, value FROM cells WHERE row_id = ? AND column_id = ?', [rowId, columnId])[0];
  const beforeValue = existing ? (existing.value ?? '') : '';
  const afterValue = value == null ? '' : String(value);
  const sheetId = row ? row.sheet_id : null;

  // пустые -> пустые не пишем в историю, чтобы не засорять
  const changed = beforeValue !== afterValue;

  if (existing) {
    run('UPDATE cells SET value = ? WHERE id = ?', [value, existing.id]);
    if (changed) {
      logChange(sheetId, req.user, 'cell',
        { rowId, columnId, value: beforeValue },
        { rowId, columnId, value: afterValue });
    }
    res.json({ id: existing.id });
  } else {
    const info = run(
      'INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)',
      [rowId, columnId, value]
    );
    if (changed) {
      logChange(sheetId, req.user, 'cell',
        { rowId, columnId, value: '' },
        { rowId, columnId, value: afterValue });
    }
    res.json({ id: info.lastInsertRowid });
  }
});

// пакетная запись значений (автозаполнение протяжкой, вставка диапазона)
app.put('/api/cells/batch', authenticate, requireEdit, (req, res) => {
  const items = Array.isArray(req.body && req.body.cells) ? req.body.cells : null;
  if (!items || !items.length) {
    return res.status(400).json({ error: 'Не переданы ячейки' });
  }
  if (items.length > 2000) {
    return res.status(400).json({ error: 'Слишком много ячеек за раз' });
  }

  let saved = 0;
  for (const it of items) {
    if (!it || it.rowId == null || it.columnId == null) continue;
    const value = it.value == null ? '' : String(it.value);
    const existing = query(
      'SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
      [it.rowId, it.columnId]
    )[0];
    if (existing) {
      run('UPDATE cells SET value = ? WHERE id = ?', [value, existing.id]);
    } else {
      run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)',
        [it.rowId, it.columnId, value]);
    }
    saved++;
  }
  res.json({ ok: true, saved });
});

// ---------- Оформление ячеек ----------
const ALLOWED_ALIGN = ['left', 'center', 'right'];

// сохранить стиль для набора ячеек
app.put('/api/cell-styles', authenticate, requireEdit, (req, res) => {
  const { cells, style } = req.body || {};
  if (!Array.isArray(cells) || !cells.length) {
    return res.status(400).json({ error: 'Не переданы ячейки' });
  }
  if (!style || typeof style !== 'object') {
    return res.status(400).json({ error: 'Не передан стиль' });
  }

  // нормализуем: известные поля; null означает «сбросить свойство»
  const clean = {};
  const RESET = '__reset__';
  if (style.bold === null) clean.bold = RESET;
  else if (typeof style.bold === 'boolean') clean.bold = style.bold;

  if (style.italic === null) clean.italic = RESET;
  else if (typeof style.italic === 'boolean') clean.italic = style.italic;

  if (style.underline === null) clean.underline = RESET;
  else if (typeof style.underline === 'boolean') clean.underline = style.underline;

  if (style.size === null) clean.size = RESET;
  else if (Number.isFinite(style.size)) clean.size = Math.min(40, Math.max(8, Math.round(style.size)));

  if (style.color === null) clean.color = RESET;
  else if (typeof style.color === 'string' && /^#[0-9a-f]{6}$/i.test(style.color)) clean.color = style.color;

  if (style.bg === null) clean.bg = RESET;
  else if (typeof style.bg === 'string' && /^#[0-9a-f]{6}$/i.test(style.bg)) clean.bg = style.bg;

  if (style.align === null) clean.align = RESET;
  else if (ALLOWED_ALIGN.includes(style.align)) clean.align = style.align;

  if (style.textMode === null) clean.textMode = RESET;
  else if (['wrap', 'clip'].includes(style.textMode)) clean.textMode = style.textMode;

  let saved = 0;
  for (const c of cells) {
    if (!c || c.rowId == null || c.columnId == null) continue;

    // СЛИВАЕМ с уже сохранённым стилем, а не заменяем:
    // иначе жирный сбрасывается при следующей смене выравнивания.
    const existing = query(
      'SELECT style_json FROM cell_styles WHERE row_id = ? AND column_id = ?',
      [c.rowId, c.columnId]
    )[0];
    const prev = existing ? (parseJsonSafe(existing.style_json) || {}) : {};
    const merged = {};
    for (const k of Object.keys(prev)) {
      if (prev[k] !== undefined && prev[k] !== null) merged[k] = prev[k];
    }
    for (const k of Object.keys(clean)) {
      if (clean[k] === RESET) delete merged[k];
      else merged[k] = clean[k];
    }
    const json = JSON.stringify(merged);

    if (existing) {
      run('UPDATE cell_styles SET style_json = ? WHERE row_id = ? AND column_id = ?',
        [json, c.rowId, c.columnId]);
    } else {
      run('INSERT INTO cell_styles (row_id, column_id, style_json) VALUES (?, ?, ?)',
        [c.rowId, c.columnId, json]);
    }
    saved++;
  }
  const responseStyle = {};
  for (const k of Object.keys(clean)) {
    if (clean[k] !== RESET) responseStyle[k] = clean[k];
  }
  res.json({ ok: true, saved, style: responseStyle });
});

// ---------- Объединение ячеек ----------
app.post('/api/sheets/:id/merge', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const { rowId, columnFrom, columnTo } = req.body || {};
  if (rowId == null || columnFrom == null || columnTo == null) {
    return res.status(400).json({ error: 'Не указан диапазон' });
  }
  if (columnFrom === columnTo) {
    return res.status(400).json({ error: 'Нужно минимум две ячейки' });
  }
  const from = Math.min(columnFrom, columnTo);
  const to = Math.max(columnFrom, columnTo);

  // нельзя объединять пересекающиеся диапазоны в одной строке
  const clash = query(
    'SELECT id FROM cell_merges WHERE sheet_id = ? AND row_id = ? AND NOT (column_to < ? OR column_from > ?)',
    [sheetId, rowId, from, to]
  )[0];
  if (clash) return res.status(400).json({ error: 'Ячейки уже объединены' });

  const info = run(
    'INSERT INTO cell_merges (sheet_id, row_id, column_from, column_to) VALUES (?, ?, ?, ?)',
    [sheetId, rowId, from, to]
  );
  res.json({ id: info.lastInsertRowid, rowId, columnFrom: from, columnTo: to });
});

app.post('/api/sheets/:id/unmerge', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const { rowId, columnId } = req.body || {};
  if (rowId == null || columnId == null) {
    return res.status(400).json({ error: 'Не указана ячейка' });
  }
  const m = query(
    'SELECT id FROM cell_merges WHERE sheet_id = ? AND row_id = ? AND column_from <= ? AND column_to >= ?',
    [sheetId, rowId, columnId, columnId]
  )[0];
  if (!m) return res.status(404).json({ error: 'Объединения нет' });
  run('DELETE FROM cell_merges WHERE id = ?', [m.id]);
  res.json({ ok: true });
});

// ---------- Листы ----------
app.post('/api/sheets/:id/duplicate', authenticate, requireEdit, (req, res) => {
  const srcId = parseInt(req.params.id, 10);
  const src = query('SELECT * FROM sheets WHERE id = ?', [srcId])[0];
  if (!src) return res.status(404).json({ error: 'Лист не найден' });

  const name = String((req.body && req.body.name) || '').trim() || (src.name + ' (копия)');
  const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', [name, req.user.id]);
  const newId = info.lastInsertRowid;

  // копируем столбцы, запоминая соответствие id
  const cols = query(
    'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index', [srcId]
  );
  const colMap = {};
  for (const c of cols) {
    const r = run(
      'INSERT INTO columns (sheet_id, name, type, order_index) VALUES (?, ?, ?, ?)',
      [newId, c.name, c.type, c.order_index]
    );
    colMap[c.id] = r.lastInsertRowid;
  }

  // копируем строки и значения
  const rowsSrc = query(
    'SELECT * FROM rows WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index', [srcId]
  );
  for (const row of rowsSrc) {
    const r = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [newId, row.order_index]);
    const newRowId = r.lastInsertRowid;
    const cells = query('SELECT column_id, value FROM cells WHERE row_id = ?', [row.id]);
    for (const cell of cells) {
      const newCol = colMap[cell.column_id];
      if (newCol == null) continue;
      run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)',
        [newRowId, newCol, cell.value]);
    }
    // стили
    const styles = query('SELECT column_id, style_json FROM cell_styles WHERE row_id = ?', [row.id]);
    for (const st of styles) {
      const newCol = colMap[st.column_id];
      if (newCol == null) continue;
      run('INSERT INTO cell_styles (row_id, column_id, style_json) VALUES (?, ?, ?)',
        [newRowId, newCol, st.style_json]);
    }
  }

  // объединения
  const merges = query('SELECT * FROM cell_merges WHERE sheet_id = ?', [srcId]);
  const rowMap = {};
  // восстановим соответствие строк по order_index
  const newRows = query('SELECT * FROM rows WHERE sheet_id = ? ORDER BY order_index', [newId]);
  rowsSrc.forEach((oldRow, i) => {
    if (newRows[i]) rowMap[oldRow.id] = newRows[i].id;
  });
  for (const m of merges) {
    const nr = rowMap[m.row_id];
    const cf = colMap[m.column_from];
    const ct = colMap[m.column_to];
    if (nr == null || cf == null || ct == null) continue;
    run('INSERT INTO cell_merges (sheet_id, row_id, column_from, column_to) VALUES (?, ?, ?, ?)',
      [newId, nr, cf, ct]);
  }

  res.json({ id: newId, name });
});

app.patch('/api/sheets/:id', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const name = String((req.body && req.body.name) || '').trim();
  if (!name) return res.status(400).json({ error: 'Название не может быть пустым' });
  const sheet = query('SELECT id FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Лист не найден' });
  run('UPDATE sheets SET name = ? WHERE id = ?', [name, sheetId]);
  res.json({ ok: true, name });
});

app.delete('/api/sheets/:id', authenticate, requireEdit, (req, res) => {
  const sheetId = parseInt(req.params.id, 10);
  const total = query('SELECT COUNT(*) c FROM sheets')[0].c;
  if (total <= 1) return res.status(400).json({ error: 'Нельзя удалить единственный лист' });

  const sheet = query('SELECT id FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Лист не найден' });

  const rowIds = query('SELECT id FROM rows WHERE sheet_id = ?', [sheetId]).map((r) => r.id);
  for (const rid of rowIds) {
    run('DELETE FROM cells WHERE row_id = ?', [rid]);
    run('DELETE FROM cell_styles WHERE row_id = ?', [rid]);
  }
  run('DELETE FROM rows WHERE sheet_id = ?', [sheetId]);
  run('DELETE FROM columns WHERE sheet_id = ?', [sheetId]);
  run('DELETE FROM cell_merges WHERE sheet_id = ?', [sheetId]);
  run('DELETE FROM sheets WHERE id = ?', [sheetId]);

  res.json({ ok: true });
});

// ---------- Служебное ----------
app.get('/health', (_req, res) => {
  res.json({
    ok: true,
    uptime: Math.round(process.uptime()),
    db: fs.existsSync(DB_PATH) ? 'present' : 'missing',
  });
});

async function start() {
  const SQL = await initSqlJs();
  // каталог для базы может не существовать (например, /var/lib/sheets)
  fs.mkdirSync(path.dirname(DB_PATH), { recursive: true });
  if (fs.existsSync(DB_PATH)) {
    const file = fs.readFileSync(DB_PATH);
    db = new SQL.Database(file);
  } else {
    db = new SQL.Database();
  }
  initSchema();
  migrateRoles();
  seedAdmin();
  seedDefaultSheet();
  app.listen(PORT, () => {
    console.log(`Сервер запущен: http://localhost:${PORT}`);
    console.log(`База: ${DB_PATH}`);
    console.log(`Режим: ${IS_PROD ? 'production' : 'development'}`);
  });
}

start().catch((err) => {
  console.error('Ошибка запуска:', err);
  process.exit(1);
});
