import express, { Request, Response, NextFunction } from 'express';
import cors from 'cors';
import bcrypt from 'bcryptjs';
import jwt from 'jsonwebtoken';
import crypto from 'crypto';
import initSqlJs, { Database, SqlValue } from 'sql.js';
import ExcelJS from 'exceljs';
import fs from 'fs';
import path from 'path';
import type {
  CellMerge,
  CellStyle,
  ColumnRecord,
  HistoryAction,
  RowRecord,
  SheetPayload,
  SheetSummary,
  UserInfo,
  UserRole,
} from '../shared/types';
import {
  WEEKDAYS_RU,
  columnKindByName,
  formatDateRu,
  isMediaChecked,
  normalizeColumnKey,
  normalizeColumnName,
  normalizeImportedBool,
  normalizeTimeValue,
  parseDateValue,
} from '../shared/date-time';

// ---------- Расширение типов Express ----------
declare global {
  namespace Express {
    interface Request {
      user?: UserInfo;
    }
  }
}

interface SseClient {
  res: Response;
  clientId: string;
}

interface LoginFailRecord {
  count: number;
  resetAt: number;
}

interface DbUserRow {
  id: number;
  username: string;
  password_hash: string;
  role: UserRole;
  created_at: string;
}

interface DbHistoryRow {
  id: number;
  sheet_id: number;
  user_id: number | null;
  username: string | null;
  action: HistoryAction;
  before_json: string | null;
  after_json: string | null;
  reverted: number;
  created_at: string;
}

// ---------- Конфигурация ----------
const IS_PROD = process.env.NODE_ENV === 'production';
const PORT = Number(process.env.PORT) || 3000;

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
const MAX_IMPORT_ROWS = 5000;
const MAX_SSE_CLIENTS = 500;
const MAX_LOGIN_FAIL_KEYS = 5000;
const ROLES: readonly UserRole[] = ['admin', 'editor', 'viewer'];
const ALLOWED_ALIGN: readonly string[] = ['left', 'center', 'right'];
// Заглушка для защиты от перебора логинов по времени ответа
const DUMMY_PASSWORD_HASH = bcrypt.hashSync('dummy-timing-guard-password', 10);

// Корень проекта: dist/server -> корень на два уровня выше
const ROOT_DIR = path.resolve(__dirname, '..', '..');
const PUBLIC_DIR = path.join(ROOT_DIR, 'public');
const DB_PATH = process.env.DB_PATH
  ? path.resolve(process.env.DB_PATH)
  : path.join(ROOT_DIR, 'data.sqlite');

const app = express();
app.disable('x-powered-by');
app.set('trust proxy', 1);

// Защитные HTTP-заголовки
app.use((_req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'SAMEORIGIN');
  res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
  res.setHeader(
    'Content-Security-Policy',
    [
      "default-src 'self'",
      "script-src 'self'",
      "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com",
      "font-src 'self' https://fonts.gstatic.com data:",
      "img-src 'self' data:",
      "connect-src 'self'",
      "frame-ancestors 'self'",
      "base-uri 'self'",
      "form-action 'self'",
    ].join('; ')
  );
  next();
});

const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || '')
  .split(',')
  .map((s) => s.trim())
  .filter(Boolean);

app.use(
  cors(
    ALLOWED_ORIGINS.length
      ? { origin: ALLOWED_ORIGINS, credentials: false }
      : { origin: false }
  )
);

app.use(express.json({ limit: '15mb' }));

app.use(
  express.static(PUBLIC_DIR, {
    setHeaders(res, filePath) {
      if (/\.(html|js|css)$/i.test(filePath)) {
        res.setHeader('Cache-Control', 'no-cache, must-revalidate');
      }
    },
  })
);

// ---------- События реального времени (SSE) ----------
const sseClients = new Set<SseClient>();

function sseSend(res: Response, payload: Record<string, unknown>): void {
  try {
    res.write('data: ' + JSON.stringify(payload) + '\n\n');
  } catch {
    // соединение закрылось
  }
}

function broadcast(type: string, data: Record<string, unknown> | null, originClientId: string): void {
  const payload = { type, ...(data || {}), at: Date.now() };
  for (const client of sseClients) {
    if (originClientId && client.clientId === originClientId) continue;
    sseSend(client.res, payload);
  }
}

function clientIdOf(req: Request): string {
  const q = req.query && req.query.client;
  const headerVal = req.headers['x-client-id'];
  const v =
    (typeof headerVal === 'string' ? headerVal : '') ||
    (typeof q === 'string' ? q : '');
  return v.slice(0, 64);
}

app.get('/api/events', (req, res) => {
  if (sseClients.size >= MAX_SSE_CLIENTS) {
    return res.status(503).json({ error: 'Слишком много открытых подключений' });
  }

  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
  });
  res.write('retry: 3000\n\n');

  const client: SseClient = {
    res,
    clientId: clientIdOf(req) || 'anon-' + crypto.randomBytes(6).toString('hex'),
  };
  sseClients.add(client);

  sseSend(res, { type: 'hello', at: Date.now() });

  const ping = setInterval(() => {
    try {
      res.write(': ping\n\n');
    } catch {
      // ignore
    }
  }, 25000);

  req.on('close', () => {
    clearInterval(ping);
    sseClients.delete(client);
  });
});

// Единый middleware для SSE-оповещений после успешных мутаций
app.use((req, res, next) => {
  if (!['POST', 'PUT', 'PATCH', 'DELETE'].includes(req.method)) return next();
  if (!req.path.startsWith('/api/')) return next();
  if (req.path === '/api/login' || req.path === '/api/events') return next();
  if (req.path.startsWith('/api/users') || req.path === '/api/me') return next();

  res.on('finish', () => {
    if (res.statusCode >= 400) return;

    let type = 'data';
    let sheetId: number | null = null;

    const m = req.path.match(/^\/api\/sheets\/(\d+)/);
    if (m) {
      sheetId = Number(m[1]);
      type = 'sheet';
    } else if (req.path === '/api/sheets') {
      type = 'sheets';
    } else if (req.path.startsWith('/api/cells') || req.path.startsWith('/api/cell-styles')) {
      type = 'cells';
    } else if (req.path.startsWith('/api/history')) {
      type = 'history';
    }

    broadcast(type, { sheetId }, clientIdOf(req));
  });
  next();
});

// ---------- SQLite (sql.js) ----------
let db: Database;
let deferSaveDepth = 0;
let dbDirty = false;

function saveDb(): void {
  if (deferSaveDepth > 0) {
    dbDirty = true;
    return;
  }
  const data = db.export();
  const tmp = DB_PATH + '.tmp';
  fs.writeFileSync(tmp, Buffer.from(data));
  fs.renameSync(tmp, DB_PATH);
  dbDirty = false;
}

function withBatchSave<T>(fn: () => T): T {
  deferSaveDepth++;
  try {
    return fn();
  } finally {
    deferSaveDepth--;
    if (deferSaveDepth === 0 && dbDirty) {
      saveDb();
    }
  }
}

function query<T = Record<string, unknown>>(sql: string, params: SqlValue[] = []): T[] {
  const stmt = db.prepare(sql);
  stmt.bind(params);
  const rows: T[] = [];
  while (stmt.step()) {
    rows.push(stmt.getAsObject() as T);
  }
  stmt.free();
  return rows;
}

function run(sql: string, params: SqlValue[] = []): { lastInsertRowid: number } {
  db.run(sql, params);
  const idRow = query<{ id: number }>('SELECT last_insert_rowid() as id')[0];
  saveDb();
  return { lastInsertRowid: idRow ? Number(idRow.id) : 0 };
}

function parseIntParam(raw: unknown): number | null {
  const n = Number.parseInt(String(raw ?? ''), 10);
  return Number.isInteger(n) && n > 0 ? n : null;
}

function parseJsonSafe<T = Record<string, unknown>>(s: string | null | undefined): T | null {
  if (!s) return null;
  try {
    return JSON.parse(s) as T;
  } catch {
    return null;
  }
}

function initSchema(): void {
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

    CREATE TABLE IF NOT EXISTS cell_styles (
      row_id INTEGER NOT NULL,
      column_id INTEGER NOT NULL,
      style_json TEXT NOT NULL,
      PRIMARY KEY (row_id, column_id)
    );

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

function migrateRoles(): void {
  const legacy = query<{ c: number }>("SELECT COUNT(*) as c FROM users WHERE role = 'user'")[0]?.c ?? 0;
  if (legacy > 0) {
    run("UPDATE users SET role = 'editor' WHERE role = 'user'");
    console.log(`Обновлено ролей: ${legacy} (user -> editor)`);
  }
}

function logChange(
  sheetId: number | null,
  user: UserInfo | undefined,
  action: HistoryAction,
  before: Record<string, unknown> | null,
  after: Record<string, unknown> | null
): void {
  if (sheetId == null) return;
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
    console.error('history log failed:', e instanceof Error ? e.message : String(e));
  }
}

function seedAdmin(): void {
  const users = query<{ c: number }>('SELECT COUNT(*) as c FROM users');
  if (!users.length || users[0].c === 0) {
    const initialPassword =
      process.env.ADMIN_PASSWORD || crypto.randomBytes(9).toString('base64url');
    const hash = bcrypt.hashSync(initialPassword, 10);
    run('INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)', [
      'admin',
      hash,
      'admin',
    ]);
    console.log('=====================================================');
    console.log('  Создан администратор');
    console.log('  Логин:  admin');
    console.log('  Пароль: ' + initialPassword);
    console.log('  Смените пароль после первого входа!');
    console.log('=====================================================');
  }
}

function seedDefaultSheet(): void {
  const sheets = query<{ c: number }>('SELECT COUNT(*) as c FROM sheets');
  if (sheets[0] && sheets[0].c > 0) return;
  const admin = query<{ id: number }>("SELECT id FROM users WHERE role = 'admin' ORDER BY id LIMIT 1")[0];
  const ownerId = admin ? admin.id : 1;
  withBatchSave(() => {
    const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', ['Мероприятия', ownerId]);
    const sheetId = info.lastInsertRowid;
    const defaultCols = [
      'Дата',
      'День недели',
      'Время',
      'Мероприятие',
      'Место проведения',
      'Ответственный',
      'Участники мероприятия',
      'Ссылка на материалы к совещаниям',
      'Необходимость освещения мероприятия в СМИ',
    ];
    defaultCols.forEach((name, idx) => {
      run('INSERT INTO columns (sheet_id, name, order_index) VALUES (?, ?, ?)', [sheetId, name, idx]);
    });
    run('INSERT INTO rows (sheet_id, order_index) VALUES (?, 0)', [sheetId]);
  });
  console.log('Создана таблица по умолчанию');
}

// ---------- Auth middleware ----------
function authenticate(req: Request, res: Response, next: NextFunction): void {
  const header = req.headers['authorization'];
  if (!header || !header.startsWith('Bearer ')) {
    res.status(401).json({ error: 'Нужен токен' });
    return;
  }
  const token = header.slice(7);
  try {
    const payload = jwt.verify(token, JWT_SECRET, { algorithms: ['HS256'] }) as { id?: number };
    if (!payload || typeof payload.id !== 'number') {
      res.status(401).json({ error: 'Невалидный токен' });
      return;
    }
    const fresh = query<UserInfo>('SELECT id, username, role FROM users WHERE id = ?', [payload.id])[0];
    if (!fresh) {
      res.status(401).json({ error: 'Пользователь не найден' });
      return;
    }
    req.user = fresh;
    next();
  } catch {
    res.status(401).json({ error: 'Невалидный токен' });
  }
}

function isAdmin(req: Request): boolean {
  return Boolean(req.user && req.user.role === 'admin');
}

function canEdit(req: Request): boolean {
  return Boolean(req.user && (req.user.role === 'admin' || req.user.role === 'editor'));
}

function requireEdit(req: Request, res: Response, next: NextFunction): void {
  if (!canEdit(req)) {
    res.status(403).json({ error: 'Недостаточно прав для изменения' });
    return;
  }
  next();
}

function requireAdmin(req: Request, res: Response, next: NextFunction): void {
  if (!isAdmin(req)) {
    res.status(403).json({ error: 'Только администратор' });
    return;
  }
  next();
}

// ---------- Auth & Rate limit ----------
const LOGIN_WINDOW_MS = 15 * 60 * 1000;
const LOGIN_MAX_FAILS = 10;
const loginFails = new Map<string, LoginFailRecord>();

function loginKey(req: Request): string {
  return req.ip || 'unknown';
}

function isLoginBlocked(req: Request): boolean {
  const k = loginKey(req);
  const rec = loginFails.get(k);
  if (!rec) return false;
  if (Date.now() > rec.resetAt) {
    loginFails.delete(k);
    return false;
  }
  return rec.count >= LOGIN_MAX_FAILS;
}

function noteLoginFail(req: Request): void {
  const k = loginKey(req);
  const now = Date.now();
  const rec = loginFails.get(k);
  if (!rec || now > rec.resetAt) {
    if (loginFails.size >= MAX_LOGIN_FAIL_KEYS) {
      for (const [key, val] of loginFails) {
        if (now > val.resetAt) loginFails.delete(key);
      }
      if (loginFails.size >= MAX_LOGIN_FAIL_KEYS) {
        const oldest = loginFails.keys().next().value;
        if (oldest !== undefined) loginFails.delete(oldest);
      }
    }
    loginFails.set(k, { count: 1, resetAt: now + LOGIN_WINDOW_MS });
    return;
  }
  rec.count += 1;
}

function clearLoginFails(req: Request): void {
  loginFails.delete(loginKey(req));
}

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

  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  const username = typeof body.username === 'string' ? body.username.trim() : '';
  const password = typeof body.password === 'string' ? body.password : '';

  if (!username || !password) {
    noteLoginFail(req);
    return res.status(401).json({ error: 'Неверные данные' });
  }

  const user = query<DbUserRow>('SELECT * FROM users WHERE username = ?', [username])[0];
  const hashToCheck = user ? user.password_hash : DUMMY_PASSWORD_HASH;
  const ok = bcrypt.compareSync(password, hashToCheck);

  if (!user || !ok) {
    noteLoginFail(req);
    return res.status(401).json({ error: 'Неверные данные' });
  }

  clearLoginFails(req);
  const token = jwt.sign(
    { id: user.id, username: user.username, role: user.role },
    JWT_SECRET,
    { expiresIn: '7d', algorithm: 'HS256' }
  );
  return res.json({
    token,
    user: { id: user.id, username: user.username, role: user.role },
  });
});

app.get('/api/me', authenticate, (req, res) => {
  res.json({
    id: req.user!.id,
    username: req.user!.username,
    role: req.user!.role,
  });
});

// ---------- Управление пользователями (только админ) ----------
app.get('/api/users', authenticate, requireAdmin, (_req, res) => {
  const users = query<UserInfo>('SELECT id, username, role, created_at FROM users ORDER BY id');
  res.json(users);
});

app.post('/api/users', authenticate, requireAdmin, (req, res) => {
  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  const name = typeof body.username === 'string' ? body.username.trim() : '';
  const pass = typeof body.password === 'string' ? body.password : '';
  const roleVal = typeof body.role === 'string' && ROLES.includes(body.role as UserRole)
    ? (body.role as UserRole)
    : 'editor';

  if (!name || !pass) return res.status(400).json({ error: 'Заполните логин и пароль' });
  if (name.length < 3 || name.length > 64) {
    return res.status(400).json({ error: 'Логин — от 3 до 64 символов' });
  }
  if (pass.length < 4 || pass.length > 128) {
    return res.status(400).json({ error: 'Пароль — от 4 до 128 символов' });
  }
  if (!/^[a-zA-Zа-яА-ЯёЁ0-9._-]+$/.test(name)) {
    return res.status(400).json({ error: 'В логине допустимы буквы, цифры, точка, дефис, подчёркивание' });
  }
  if (query<{ id: number }>('SELECT id FROM users WHERE username = ?', [name])[0]) {
    return res.status(400).json({ error: 'Такой логин уже занят' });
  }

  try {
    const hash = bcrypt.hashSync(pass, 10);
    const info = run('INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)', [
      name,
      hash,
      roleVal,
    ]);
    return res.json({ id: info.lastInsertRowid, username: name, role: roleVal });
  } catch {
    return res.status(400).json({ error: 'Не удалось создать пользователя' });
  }
});

app.patch('/api/users/:id', authenticate, requireAdmin, (req, res) => {
  const id = parseIntParam(req.params.id);
  if (!id) return res.status(400).json({ error: 'Некорректный ID' });

  const user = query<UserInfo>('SELECT id, username, role FROM users WHERE id = ?', [id])[0];
  if (!user) return res.status(404).json({ error: 'Пользователь не найден' });

  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  const password = typeof body.password === 'string' ? body.password : '';
  const role = typeof body.role === 'string' ? body.role : '';

  if (role && role !== 'admin' && user.role === 'admin') {
    const admins = query<{ c: number }>("SELECT COUNT(*) as c FROM users WHERE role = 'admin'")[0]?.c ?? 0;
    if (admins <= 1) {
      return res.status(400).json({ error: 'Нельзя разжаловать последнего администратора' });
    }
  }
  if (id === req.user!.id && role && role !== 'admin') {
    return res.status(400).json({ error: 'Нельзя изменить свою собственную роль' });
  }

  if (password) {
    if (password.length < 4 || password.length > 128) {
      return res.status(400).json({ error: 'Пароль — от 4 до 128 символов' });
    }
    run('UPDATE users SET password_hash = ? WHERE id = ?', [bcrypt.hashSync(password, 10), id]);
  }
  if (role && ROLES.includes(role as UserRole)) {
    run('UPDATE users SET role = ? WHERE id = ?', [role, id]);
  }
  const updated = query<UserInfo>('SELECT id, username, role FROM users WHERE id = ?', [id])[0];
  return res.json(updated);
});

app.delete('/api/users/:id', authenticate, requireAdmin, (req, res) => {
  const id = parseIntParam(req.params.id);
  if (!id) return res.status(400).json({ error: 'Некорректный ID' });

  const user = query<UserInfo>('SELECT id, username, role FROM users WHERE id = ?', [id])[0];
  if (!user) return res.status(404).json({ error: 'Пользователь не найден' });

  if (id === req.user!.id) {
    return res.status(400).json({ error: 'Нельзя удалить самого себя' });
  }
  if (user.role === 'admin') {
    const admins = query<{ c: number }>("SELECT COUNT(*) as c FROM users WHERE role = 'admin'")[0]?.c ?? 0;
    if (admins <= 1) {
      return res.status(400).json({ error: 'Нельзя удалить последнего администратора' });
    }
  }
  run('DELETE FROM users WHERE id = ?', [id]);
  return res.json({ ok: true });
});

// ---------- Sheets (публичное чтение) ----------
function buildSheetPayload(sheet: SheetSummary & { owner_id: number }): SheetPayload {
  const columns = query<ColumnRecord>(
    'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
    [sheet.id]
  );
  const rows = query<{ id: number; sheet_id: number; order_index: number; is_deleted: number }>(
    'SELECT * FROM rows WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
    [sheet.id]
  );

  // Одним запросом загружаем все ячейки и стили листа (убираем N+1)
  const allCells = query<{
    id: number;
    row_id: number;
    column_id: number;
    value: string | null;
    style_json: string | null;
  }>(
    `SELECT c.id, c.row_id, c.column_id, c.value, cs.style_json
     FROM cells c
     JOIN rows r ON r.id = c.row_id
     LEFT JOIN cell_styles cs ON cs.row_id = c.row_id AND cs.column_id = c.column_id
     WHERE r.sheet_id = ? AND r.is_deleted = 0`,
    [sheet.id]
  );

  const cellsByRow = new Map<number, RowRecord['cells']>();
  for (const c of allCells) {
    let arr = cellsByRow.get(c.row_id);
    if (!arr) {
      arr = [];
      cellsByRow.set(c.row_id, arr);
    }
    arr.push({
      id: c.id,
      column_id: c.column_id,
      value: c.value ?? '',
      style: c.style_json ? parseJsonSafe<CellStyle>(c.style_json) : null,
    });
  }

  const rowsWithCells: RowRecord[] = rows.map((row) => ({
    ...row,
    cells: cellsByRow.get(row.id) || [],
  }));

  const merges = query<CellMerge>(
    'SELECT id, row_id, column_from, column_to FROM cell_merges WHERE sheet_id = ?',
    [sheet.id]
  );

  return { ...sheet, columns, rows: rowsWithCells, merges };
}

app.get('/api/sheet', (_req, res) => {
  let sheet = query<SheetSummary & { owner_id: number }>('SELECT * FROM sheets ORDER BY id LIMIT 1')[0];
  if (!sheet) {
    const admin = query<{ id: number }>('SELECT id FROM users ORDER BY id LIMIT 1')[0];
    const ownerId = admin ? admin.id : 1;
    const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', ['Мероприятия', ownerId]);
    sheet = query<SheetSummary & { owner_id: number }>('SELECT * FROM sheets WHERE id = ?', [
      info.lastInsertRowid,
    ])[0];
  }
  res.json(buildSheetPayload(sheet));
});

app.get('/api/sheets', (_req, res) => {
  const sheets = query<SheetSummary>('SELECT id, name, created_at FROM sheets ORDER BY id');
  res.json(sheets);
});

app.get('/api/sheets/:id', (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });
  const sheet = query<SheetSummary & { owner_id: number }>('SELECT * FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Не найдено' });
  return res.json(buildSheetPayload(sheet));
});

// ---------- Sheets (только авторизация) ----------
app.post('/api/sheets', authenticate, requireEdit, (req, res) => {
  const name = normalizeColumnName((req.body as Record<string, unknown>)?.name);
  if (!name) return res.status(400).json({ error: 'Имя обязательно' });
  const sheetId = withBatchSave(() => {
    const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', [name, req.user!.id]);
    run('INSERT INTO rows (sheet_id, order_index) VALUES (?, 0)', [info.lastInsertRowid]);
    return info.lastInsertRowid;
  });
  return res.json({ id: sheetId, name });
});

app.post('/api/sheets/:id/columns', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });
  if (!query<{ id: number }>('SELECT id FROM sheets WHERE id = ?', [sheetId])[0]) {
    return res.status(404).json({ error: 'Лист не найден' });
  }

  const name = normalizeColumnName((req.body as Record<string, unknown>)?.name);
  if (!name) return res.status(400).json({ error: 'Имя столбца обязательно' });

  const existingCols = query<ColumnRecord>(
    'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
    [sheetId]
  );
  if (existingCols.length >= MAX_COLUMNS) {
    return res.status(400).json({ error: `Достигнут лимит столбцов (${MAX_COLUMNS})` });
  }
  const normKey = normalizeColumnKey(name);
  if (existingCols.some((c) => normalizeColumnKey(c.name) === normKey)) {
    return res.status(400).json({ error: 'Столбец с таким названием уже существует' });
  }

  const maxRow = query<{ m: number | null }>(
    'SELECT MAX(order_index) as m FROM columns WHERE sheet_id = ? AND is_deleted = 0',
    [sheetId]
  )[0];
  const order = maxRow && maxRow.m != null ? maxRow.m + 1 : 0;

  const info = withBatchSave(() => {
    const resIns = run('INSERT INTO columns (sheet_id, name, order_index) VALUES (?, ?, ?)', [
      sheetId,
      name,
      order,
    ]);
    logChange(sheetId, req.user, 'col_add', null, { columnId: resIns.lastInsertRowid, name });
    return resIns;
  });
  return res.json({ id: info.lastInsertRowid, name, order_index: order });
});

app.post('/api/sheets/:id/rows', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });
  if (!query<{ id: number }>('SELECT id FROM sheets WHERE id = ?', [sheetId])[0]) {
    return res.status(404).json({ error: 'Лист не найден' });
  }

  const maxRow = query<{ m: number | null }>(
    'SELECT MAX(order_index) as m FROM rows WHERE sheet_id = ? AND is_deleted = 0',
    [sheetId]
  )[0];
  const order = maxRow && maxRow.m != null ? maxRow.m + 1 : 0;

  const info = withBatchSave(() => {
    const resIns = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, order]);
    logChange(sheetId, req.user, 'row_add', null, { rowId: resIns.lastInsertRowid, order_index: order });
    return resIns;
  });
  return res.json({ id: info.lastInsertRowid, order_index: order });
});

app.post('/api/sheets/:id/rows/:rowId/duplicate', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const rowId = parseIntParam(req.params.rowId);
  if (!sheetId || !rowId) return res.status(400).json({ error: 'Некорректные параметры' });

  const row = query<{ id: number; order_index: number }>(
    'SELECT id, order_index FROM rows WHERE id = ? AND sheet_id = ? AND is_deleted = 0',
    [rowId, sheetId]
  )[0];
  if (!row) return res.status(404).json({ error: 'Строка не найдена' });

  const newOrder = row.order_index + 1;
  const newRowId = withBatchSave(() => {
    run(
      'UPDATE rows SET order_index = order_index + 1 WHERE sheet_id = ? AND is_deleted = 0 AND order_index >= ?',
      [sheetId, newOrder]
    );
    const info = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, newOrder]);
    const createdId = info.lastInsertRowid;
    const cells = query<{ column_id: number; value: string }>(
      'SELECT column_id, value FROM cells WHERE row_id = ?',
      [rowId]
    );
    for (const c of cells) {
      run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [
        createdId,
        c.column_id,
        c.value,
      ]);
    }
    logChange(sheetId, req.user, 'row_add', null, {
      rowId: createdId,
      order_index: newOrder,
      source: 'duplicate',
    });
    return createdId;
  });
  return res.json({ id: newRowId, order_index: newOrder });
});

app.post('/api/sheets/:id/rows/:rowId/insert-below', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const rowId = parseIntParam(req.params.rowId);
  if (!sheetId || !rowId) return res.status(400).json({ error: 'Некорректные параметры' });

  const row = query<{ id: number; order_index: number }>(
    'SELECT id, order_index FROM rows WHERE id = ? AND sheet_id = ? AND is_deleted = 0',
    [rowId, sheetId]
  )[0];
  if (!row) return res.status(404).json({ error: 'Строка не найдена' });

  const newOrder = row.order_index + 1;
  const newRowId = withBatchSave(() => {
    run(
      'UPDATE rows SET order_index = order_index + 1 WHERE sheet_id = ? AND is_deleted = 0 AND order_index >= ?',
      [sheetId, newOrder]
    );
    const info = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, newOrder]);
    logChange(sheetId, req.user, 'row_add', null, {
      rowId: info.lastInsertRowid,
      order_index: newOrder,
      source: 'insert-below',
    });
    return info.lastInsertRowid;
  });
  return res.json({ id: newRowId, order_index: newOrder });
});

app.delete('/api/sheets/:id/rows/:rowId', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const rowId = parseIntParam(req.params.rowId);
  if (!sheetId || !rowId) return res.status(400).json({ error: 'Некорректные параметры' });

  const row = query<{ id: number; sheet_id: number; order_index: number }>(
    'SELECT id, sheet_id, order_index FROM rows WHERE id = ? AND sheet_id = ? AND is_deleted = 0',
    [rowId, sheetId]
  )[0];
  if (!row) return res.status(404).json({ error: 'Строка не найдена' });

  const cells = query<{ column_id: number; value: string }>(
    'SELECT column_id, value FROM cells WHERE row_id = ?',
    [rowId]
  );
  const snapshot = { cells, order_index: row.order_index };

  withBatchSave(() => {
    run('DELETE FROM cells WHERE row_id = ?', [rowId]);
    run('UPDATE rows SET is_deleted = 1 WHERE id = ?', [rowId]);
    logChange(
      row.sheet_id,
      req.user,
      'row_delete',
      { rowId, cells, order_index: snapshot.order_index },
      null
    );
  });
  return res.json({ ok: true, restore: snapshot });
});

app.post('/api/sheets/:id/rows/:rowId/restore', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const rowId = parseIntParam(req.params.rowId);
  if (!sheetId || !rowId) return res.status(400).json({ error: 'Некорректные параметры' });

  const row = query<{ id: number }>(
    'SELECT id FROM rows WHERE id = ? AND sheet_id = ?',
    [rowId, sheetId]
  )[0];
  if (!row) return res.status(404).json({ error: 'Строка не найдена' });

  const snapshot = (req.body as Record<string, unknown>)?.cells;
  withBatchSave(() => {
    run('UPDATE rows SET is_deleted = 0 WHERE id = ?', [rowId]);
    if (Array.isArray(snapshot)) {
      for (const c of snapshot as Array<{ column_id?: number; value?: unknown }>) {
        if (!c || c.column_id == null) continue;
        const val = c.value == null ? '' : String(c.value);
        const exists = query<{ id: number }>(
          'SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
          [rowId, c.column_id]
        )[0];
        if (exists) run('UPDATE cells SET value = ? WHERE id = ?', [val, exists.id]);
        else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [rowId, c.column_id, val]);
      }
    }
  });
  return res.json({ ok: true, id: rowId });
});

app.patch('/api/sheets/:id/columns/:colId', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const colId = parseIntParam(req.params.colId);
  if (!sheetId || !colId) return res.status(400).json({ error: 'Некорректные параметры' });

  const name = normalizeColumnName((req.body as Record<string, unknown>)?.name);
  if (!name) return res.status(400).json({ error: 'Название не может быть пустым' });

  const col = query<ColumnRecord>(
    'SELECT * FROM columns WHERE id = ? AND sheet_id = ? AND is_deleted = 0',
    [colId, sheetId]
  )[0];
  if (!col) return res.status(404).json({ error: 'Столбец не найден' });

  const otherCols = query<ColumnRecord>(
    'SELECT id, name FROM columns WHERE sheet_id = ? AND is_deleted = 0 AND id != ?',
    [sheetId, colId]
  );
  const normKey = normalizeColumnKey(name);
  if (otherCols.some((c) => normalizeColumnKey(c.name) === normKey)) {
    return res.status(400).json({ error: 'Столбец с таким названием уже существует' });
  }

  withBatchSave(() => {
    run('UPDATE columns SET name = ? WHERE id = ?', [name, colId]);
    logChange(
      sheetId,
      req.user,
      'col_rename',
      { columnId: colId, name: col.name },
      { columnId: colId, name }
    );
  });
  return res.json({ ok: true, name });
});

app.delete('/api/sheets/:id/columns/:colId', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const colId = parseIntParam(req.params.colId);
  if (!sheetId || !colId) return res.status(400).json({ error: 'Некорректные параметры' });

  const colInfo = query<ColumnRecord>(
    'SELECT * FROM columns WHERE id = ? AND sheet_id = ? AND is_deleted = 0',
    [colId, sheetId]
  )[0];
  if (!colInfo) return res.status(404).json({ error: 'Столбец не найден' });

  const totalCols =
    query<{ c: number }>('SELECT COUNT(*) as c FROM columns WHERE sheet_id = ? AND is_deleted = 0', [
      sheetId,
    ])[0]?.c ?? 0;
  if (totalCols <= 1) {
    return res.status(400).json({ error: 'Нельзя удалить последний столбец' });
  }

  const colCells = query<{ row_id: number; value: string }>(
    'SELECT row_id, value FROM cells WHERE column_id = ?',
    [colId]
  );

  withBatchSave(() => {
    run('DELETE FROM cells WHERE column_id = ?', [colId]);
    run('UPDATE columns SET is_deleted = 1 WHERE id = ?', [colId]);
    logChange(
      colInfo.sheet_id,
      req.user,
      'col_delete',
      {
        columnId: colId,
        name: colInfo.name,
        order_index: colInfo.order_index,
        cells: colCells,
      },
      null
    );
  });
  return res.json({ ok: true });
});

// ---------- Import (только авторизация) ----------
function normalizeImportedDate(raw: unknown): string {
  if (raw == null) return '';
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const dd = String(raw.getUTCDate()).padStart(2, '0');
    const mm = String(raw.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = raw.getUTCFullYear();
    return `${dd}.${mm}.${yyyy}`;
  }
  const d = parseDateValue(raw);
  if (d) return formatDateRu(d);
  return String(raw).trim();
}

function performSheetImport(
  sheetId: number,
  user: UserInfo | undefined,
  headers: unknown[],
  rows: unknown[]
): number {
  return withBatchSave(() => {
    const existingCols = query<ColumnRecord>(
      'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [sheetId]
    );
    const colMap: Record<string, number> = {};
    const colMeta: Record<number, string> = {};
    existingCols.forEach((c) => {
      const k = normalizeColumnKey(c.name);
      if (!(k in colMap)) {
        colMap[k] = c.id;
        colMeta[c.id] = c.name;
      }
    });

    const validIndices: number[] = [];
    const seenHeaderKeys = new Set<string>();

    headers.forEach((h, i) => {
      const cleanName = normalizeColumnName(h);
      const key = cleanName.toLowerCase();
      if (!key || key === '№' || key === 'n' || key === '#') return;
      if (seenHeaderKeys.has(key)) return;
      seenHeaderKeys.add(key);

      validIndices.push(i);
      if (!colMap[key] && Object.keys(colMap).length < MAX_COLUMNS) {
        const maxColOrder =
          query<{ m: number | null }>(
            'SELECT MAX(order_index) as m FROM columns WHERE sheet_id = ? AND is_deleted = 0',
            [sheetId]
          )[0]?.m ?? null;
        const nextOrder = maxColOrder == null ? 0 : maxColOrder + 1;
        const info = run('INSERT INTO columns (sheet_id, name, order_index) VALUES (?, ?, ?)', [
          sheetId,
          cleanName,
          nextOrder,
        ]);
        colMap[key] = info.lastInsertRowid;
        colMeta[info.lastInsertRowid] = cleanName;
      }
    });

    const allColsNow = query<ColumnRecord>(
      'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [sheetId]
    );
    const dateCol = allColsNow.find((c) => columnKindByName(c.name) === 'date');
    const wdCol = allColsNow.find((c) => columnKindByName(c.name) === 'weekday');

    const maxRowRow = query<{ m: number | null }>(
      'SELECT MAX(order_index) as m FROM rows WHERE sheet_id = ? AND is_deleted = 0',
      [sheetId]
    )[0];
    let rowOrder = maxRowRow && maxRowRow.m != null ? maxRowRow.m : -1;

    let imported = 0;
    const limitedRows = rows.slice(0, MAX_IMPORT_ROWS);

    for (const rowArr of limitedRows) {
      if (!Array.isArray(rowArr)) continue;
      const hasData = validIndices.some((i) => String(rowArr[i] ?? '').trim() !== '');
      if (!hasData) continue;

      rowOrder += 1;
      const rinfo = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [sheetId, rowOrder]);
      const rowId = rinfo.lastInsertRowid;
      let importedDateVal = '';

      for (const i of validIndices) {
        const key = normalizeColumnKey(headers[i]);
        const colId = colMap[key];
        if (!colId) continue;
        const kind = columnKindByName(colMeta[colId]);
        if (kind === 'weekday') continue;

        const rawVal = rowArr[i] == null ? '' : rowArr[i];
        let val = '';
        if (kind === 'date') {
          val = normalizeImportedDate(rawVal);
          if (dateCol && colId === dateCol.id) importedDateVal = val;
        } else if (kind === 'time') {
          val = normalizeTimeValue(rawVal);
        } else if (kind === 'checkbox') {
          val = normalizeImportedBool(rawVal);
        } else {
          val = String(rawVal).trim();
        }
        if (val === '') continue;
        run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [rowId, colId, val]);
      }

      if (wdCol && importedDateVal) {
        const d = parseDateValue(importedDateVal);
        if (d) {
          run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [
            rowId,
            wdCol.id,
            WEEKDAYS_RU[d.getDay()],
          ]);
        }
      }
      imported++;
    }

    logChange(sheetId, user, 'import', null, { count: imported });
    return imported;
  });
}

app.post('/api/sheets/:id/import-xlsx', authenticate, requireEdit, async (req, res) => {
  try {
    const sheetId = parseIntParam(req.params.id);
    if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });
    const sheet = query<{ id: number }>('SELECT id FROM sheets WHERE id = ?', [sheetId])[0];
    if (!sheet) return res.status(404).json({ error: 'Не найдено' });

    const base64 = (req.body as Record<string, unknown>)?.base64;
    if (typeof base64 !== 'string' || !base64) {
      return res.status(400).json({ error: 'Не передан файл Excel' });
    }

    const buf = Buffer.from(base64, 'base64');
    if (buf.length > 10 * 1024 * 1024) {
      return res.status(400).json({ error: 'Файл Excel слишком большой (лимит 10 МБ)' });
    }

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf as unknown as ArrayBuffer);
    const ws = wb.worksheets[0];
    if (!ws) return res.status(400).json({ error: 'В файле Excel нет листов' });

    const rawRows: unknown[][] = [];
    ws.eachRow({ includeEmpty: false }, (row) => {
      if (rawRows.length > MAX_IMPORT_ROWS + 10) return;
      const vals: unknown[] = [];
      const maxC = Math.min(50, Math.max(row.cellCount, row.actualCellCount));
      for (let c = 1; c <= maxC; c++) {
        const cell = row.getCell(c);
        let v: unknown = cell.value;
        if (v && typeof v === 'object') {
          if (v instanceof Date) {
            // оставляем Date
          } else {
            const obj = v as Record<string, unknown>;
            if (typeof obj.hyperlink === 'string' && typeof obj.text === 'string') {
              v = `[${obj.text}](${obj.hyperlink})`;
            } else if (typeof obj.text === 'string') {
              v = obj.text;
            } else if (Array.isArray(obj.richText)) {
              v = (obj.richText as Array<{ text?: string }>).map((t) => t.text || '').join('');
            } else if (obj.result !== undefined) {
              v = obj.result;
            } else {
              v = String(v);
            }
          }
        }
        vals.push(v == null ? '' : v);
      }
      if (vals.some((x) => String(x ?? '').trim() !== '')) {
        rawRows.push(vals);
      }
    });

    if (rawRows.length < 2) {
      return res.status(400).json({ error: 'В файле Excel недостаточно строк с данными' });
    }

    let headerIdx = 0;
    for (let i = 0; i < Math.min(5, rawRows.length - 1); i++) {
      const nonEmpty = rawRows[i].filter((v) => String(v ?? '').trim() !== '');
      const joined = nonEmpty.join(' ').toLowerCase();
      if (
        nonEmpty.length >= 2 &&
        (joined.includes('дата') || joined.includes('мероприят') || joined.includes('время'))
      ) {
        headerIdx = i;
        break;
      }
    }

    const headers = rawRows[headerIdx].map((h) => normalizeColumnName(h));
    const dataRows = rawRows.slice(headerIdx + 1);
    const imported = performSheetImport(sheetId, req.user, headers, dataRows);
    return res.json({ ok: true, imported });
  } catch (err) {
    console.error('Excel import error:', err);
    return res.status(400).json({ error: 'Не удалось прочитать файл Excel (.xlsx)' });
  }
});

app.post('/api/sheets/:id/import', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });
  const sheet = query<{ id: number }>('SELECT id FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Не найдено' });

  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  if (!Array.isArray(body.headers) || !Array.isArray(body.rows)) {
    return res.status(400).json({ error: 'Нужны headers и rows' });
  }

  const imported = performSheetImport(sheetId, req.user, body.headers, body.rows);
  return res.json({ ok: true, imported });
});

// ---------- История изменений: чтение и откат ----------
app.get('/api/sheets/:id/history', authenticate, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });

  const limit = Math.min(500, Math.max(1, Number.parseInt(String(req.query.limit ?? ''), 10) || 200));
  const onlyMine = req.query.mine === '1';

  const params: SqlValue[] = [sheetId];
  let where = 'sheet_id = ?';
  if (onlyMine) {
    where += ' AND user_id = ?';
    params.push(req.user!.id);
  }
  params.push(limit);

  const rowsH = query<DbHistoryRow>(
    `SELECT id, user_id, username, action, before_json, after_json, reverted, created_at
     FROM history WHERE ${where} ORDER BY id DESC LIMIT ?`,
    params
  );

  return res.json(
    rowsH.map((h) => ({
      id: h.id,
      userId: h.user_id,
      username: h.username || 'система',
      action: h.action,
      before: parseJsonSafe(h.before_json),
      after: parseJsonSafe(h.after_json),
      reverted: Boolean(h.reverted),
      createdAt: h.created_at,
    }))
  );
});

function applyRevert(h: DbHistoryRow): void {
  const before = parseJsonSafe<Record<string, unknown>>(h.before_json);
  const after = parseJsonSafe<Record<string, unknown>>(h.after_json);

  switch (h.action) {
    case 'cell': {
      if (!before || before.rowId == null || before.columnId == null) {
        throw new Error('Нет данных для отката');
      }
      const rId = Number(before.rowId);
      const cId = Number(before.columnId);
      const val = before.value == null ? '' : String(before.value);
      const cell = query<{ id: number }>(
        'SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
        [rId, cId]
      )[0];
      if (cell) run('UPDATE cells SET value = ? WHERE id = ?', [val, cell.id]);
      else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [rId, cId, val]);
      break;
    }
    case 'row_add': {
      if (!after || after.rowId == null) throw new Error('Нет данных для отката');
      const rId = Number(after.rowId);
      run('DELETE FROM cells WHERE row_id = ?', [rId]);
      run('UPDATE rows SET is_deleted = 1 WHERE id = ?', [rId]);
      break;
    }
    case 'row_delete': {
      if (!before || before.rowId == null) throw new Error('Нет данных для отката');
      const rId = Number(before.rowId);
      run('UPDATE rows SET is_deleted = 0 WHERE id = ?', [rId]);
      const cells = Array.isArray(before.cells)
        ? (before.cells as Array<{ column_id?: number; value?: unknown }>)
        : [];
      for (const c of cells) {
        if (!c || c.column_id == null) continue;
        const val = c.value == null ? '' : String(c.value);
        const ex = query<{ id: number }>(
          'SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
          [rId, c.column_id]
        )[0];
        if (ex) run('UPDATE cells SET value = ? WHERE id = ?', [val, ex.id]);
        else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [rId, c.column_id, val]);
      }
      break;
    }
    case 'col_add': {
      if (!after || after.columnId == null) throw new Error('Нет данных для отката');
      const cId = Number(after.columnId);
      run('DELETE FROM cells WHERE column_id = ?', [cId]);
      run('UPDATE columns SET is_deleted = 1 WHERE id = ?', [cId]);
      break;
    }
    case 'col_delete': {
      if (!before || before.columnId == null) throw new Error('Нет данных для отката');
      const cId = Number(before.columnId);
      run('UPDATE columns SET is_deleted = 0 WHERE id = ?', [cId]);
      const cells = Array.isArray(before.cells)
        ? (before.cells as Array<{ row_id?: number; value?: unknown }>)
        : [];
      for (const c of cells) {
        if (!c || c.row_id == null) continue;
        const val = c.value == null ? '' : String(c.value);
        const ex = query<{ id: number }>(
          'SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
          [c.row_id, cId]
        )[0];
        if (ex) run('UPDATE cells SET value = ? WHERE id = ?', [val, ex.id]);
        else run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [c.row_id, cId, val]);
      }
      break;
    }
    case 'col_rename': {
      if (!before || before.columnId == null) throw new Error('Нет данных для отката');
      run('UPDATE columns SET name = ? WHERE id = ?', [
        normalizeColumnName(before.name),
        Number(before.columnId),
      ]);
      break;
    }
    default:
      throw new Error('Этот тип изменения нельзя откатить');
  }
}

app.post('/api/history/:id/revert', authenticate, requireEdit, (req, res) => {
  const id = parseIntParam(req.params.id);
  if (!id) return res.status(400).json({ error: 'Некорректный ID' });

  const h = query<DbHistoryRow>('SELECT * FROM history WHERE id = ?', [id])[0];
  if (!h) return res.status(404).json({ error: 'Запись не найдена' });
  if (h.reverted) return res.status(400).json({ error: 'Это изменение уже отменено' });

  try {
    withBatchSave(() => {
      applyRevert(h);
      run('UPDATE history SET reverted = 1 WHERE id = ?', [id]);
      logChange(h.sheet_id, req.user, 'revert', { revertedId: id, action: h.action, count: 1 }, null);
    });
    return res.json({ ok: true, reverted: 1 });
  } catch (err) {
    return res.status(400).json({ error: err instanceof Error ? err.message : 'Ошибка отката' });
  }
});

app.post('/api/history/revert-group', authenticate, requireEdit, (req, res) => {
  const rawIds = (req.body as Record<string, unknown>)?.ids;
  const ids = Array.isArray(rawIds)
    ? [...new Set(rawIds.map((x) => parseIntParam(x)).filter((x): x is number => x !== null))].slice(0, 500)
    : [];
  if (!ids.length) return res.status(400).json({ error: 'Не переданы записи' });

  const placeholders = ids.map(() => '?').join(',');
  const rowsH = query<DbHistoryRow>(
    `SELECT * FROM history WHERE id IN (${placeholders}) ORDER BY id DESC`,
    ids
  );
  if (!rowsH.length) return res.status(404).json({ error: 'Записи не найдены' });

  let done = 0;
  const failed: Array<{ id: number; error: string }> = [];

  withBatchSave(() => {
    for (const h of rowsH) {
      if (h.reverted || h.action === 'revert') continue;
      try {
        applyRevert(h);
        run('UPDATE history SET reverted = 1 WHERE id = ?', [h.id]);
        done++;
      } catch (e) {
        failed.push({ id: h.id, error: e instanceof Error ? e.message : 'Ошибка' });
      }
    }

    const sheetId = rowsH[0].sheet_id;
    logChange(
      sheetId,
      req.user,
      'revert',
      { revertedIds: rowsH.map((h) => h.id), count: done },
      null
    );
  });

  return res.json({ ok: true, reverted: done, failed });
});

// ---------- Excel export ----------
app.get('/api/sheets/:id/export.xlsx', authenticate, async (req, res) => {
  try {
    const sheetId = parseIntParam(req.params.id);
    if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });
    const sheet = query<SheetSummary>('SELECT * FROM sheets WHERE id = ?', [sheetId])[0];
    if (!sheet) return res.status(404).json({ error: 'Не найдено' });

    const columns = query<ColumnRecord>(
      'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [sheetId]
    );
    const rowList = query<{ id: number; order_index: number }>(
      'SELECT id, order_index FROM rows WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [sheetId]
    );
    const allCells = query<{ row_id: number; column_id: number; value: string | null }>(
      `SELECT c.row_id, c.column_id, c.value
       FROM cells c
       JOIN rows r ON r.id = c.row_id
       WHERE r.sheet_id = ? AND r.is_deleted = 0`,
      [sheetId]
    );

    const cellMapByRow = new Map<number, Record<number, string>>();
    const maxLenByCol = new Map<number, number>();
    columns.forEach((c) => maxLenByCol.set(c.id, String(c.name).length));

    for (const c of allCells) {
      const val = c.value ?? '';
      let rowMap = cellMapByRow.get(c.row_id);
      if (!rowMap) {
        rowMap = {};
        cellMapByRow.set(c.row_id, rowMap);
      }
      rowMap[c.column_id] = val;
      if (val) {
        let curMax = maxLenByCol.get(c.column_id) ?? 10;
        for (const line of val.split('\n')) {
          if (line.length > curMax) curMax = line.length;
        }
        maxLenByCol.set(c.column_id, curMax);
      }
    }

    const wb = new ExcelJS.Workbook();
    wb.creator = 'Администрация города Лангепас';
    wb.created = new Date();

    const ws = wb.addWorksheet(sheet.name || 'Мероприятия', {
      pageSetup: {
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        paperSize: 9,
        margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
      },
      views: [{ state: 'frozen', xSplit: 1, ySplit: 2 }],
    });

    const totalCols = columns.length + 1;
    ws.mergeCells(1, 1, 1, totalCols);
    const titleCell = ws.getCell(1, 1);
    titleCell.value = `Единый план мероприятий — ${sheet.name}`;
    titleCell.font = { name: 'Calibri', size: 16, bold: true, color: { argb: 'FF0F3F6E' } };
    titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(1).height = 30;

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

    const dateCol = columns.find((c) => columnKindByName(c.name) === 'date');

    rowList.forEach((row, rowIdx) => {
      const excelRow = ws.getRow(rowIdx + 3);
      const byCol = cellMapByRow.get(row.id) || {};

      const numCell = excelRow.getCell(1);
      numCell.value = rowIdx + 1;
      numCell.alignment = { horizontal: 'center', vertical: 'middle' };
      numCell.font = { name: 'Calibri', size: 10, color: { argb: 'FF6A7C90' } };

      columns.forEach((col, colIdx) => {
        const cell = excelRow.getCell(colIdx + 2);
        const kind = columnKindByName(col.name);
        const raw = byCol[col.id];

        if (kind === 'weekday') {
          const d = dateCol ? parseDateValue(byCol[dateCol.id]) : null;
          cell.value = d ? WEEKDAYS_RU[d.getDay()] : '';
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          cell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF5F6F82' } };
        } else if (kind === 'date') {
          const d = parseDateValue(raw);
          if (d) {
            cell.value = d;
            cell.numFmt = 'DD.MM.YYYY';
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
            cell.font = { name: 'Calibri', size: 10 };
          } else {
            cell.value = raw == null ? '' : String(raw);
            cell.alignment = { vertical: 'middle', wrapText: true };
            cell.font = { name: 'Calibri', size: 10 };
          }
        } else if (kind === 'time') {
          cell.value = raw == null ? '' : normalizeTimeValue(raw);
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          cell.font = { name: 'Calibri', size: 10 };
        } else if (kind === 'checkbox') {
          const checked = isMediaChecked(raw);
          cell.value = checked ? 'Да' : '';
          cell.alignment = { vertical: 'middle', horizontal: 'center' };
          cell.font = {
            name: 'Calibri',
            size: 11,
            bold: checked,
            color: { argb: checked ? 'FF0F6E3F' : 'FF6A7C90' },
          };
        } else {
          const text = raw == null ? '' : String(raw);
          cell.value = text;
          cell.alignment = { vertical: 'top', wrapText: true };
          cell.font = { name: 'Calibri', size: 10 };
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

    ws.getColumn(1).width = 5;
    columns.forEach((col, idx) => {
      const kind = columnKindByName(col.name);
      let w: number;
      if (kind === 'date') w = 13;
      else if (kind === 'weekday') w = 14;
      else if (kind === 'time') w = 16;
      else {
        const maxLen = maxLenByCol.get(col.id) ?? 14;
        w = Math.min(52, Math.max(14, maxLen + 2));
      }
      ws.getColumn(idx + 2).width = w;
    });

    const lastRow = rowList.length + 2;
    if (lastRow >= 3) {
      ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: lastRow, column: totalCols } };
    }
    ws.pageSetup.printTitlesRow = '2:2';
    ws.headerFooter.oddFooter = '&CСтр. &P из &N';
    ws.headerFooter.oddHeader = `&L${sheet.name}&R${new Date().toLocaleDateString('ru-RU')}`;

    const buffer = await wb.xlsx.writeBuffer();
    const stamp = new Date().toISOString().slice(0, 10);
    const safeName = String(sheet.name || 'plan').replace(/[^\wа-яА-ЯёЁ-]+/g, '_');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader(
      'Content-Disposition',
      `attachment; filename="${encodeURIComponent('plan-' + stamp)}.xlsx"; filename*=UTF-8''${encodeURIComponent(safeName + '-' + stamp + '.xlsx')}`
    );
    return res.send(Buffer.from(buffer));
  } catch (err) {
    console.error('Excel export error:', err);
    return res.status(500).json({ error: 'Ошибка формирования Excel' });
  }
});

// ---------- Cells (только авторизация) ----------
app.put('/api/cells', authenticate, requireEdit, (req, res) => {
  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  const rowId = parseIntParam(body.rowId);
  const columnId = parseIntParam(body.columnId);
  if (!rowId || !columnId) {
    return res.status(400).json({ error: 'Не указаны строка/столбец' });
  }

  const row = query<{ id: number; sheet_id: number }>(
    'SELECT id, sheet_id FROM rows WHERE id = ? AND is_deleted = 0',
    [rowId]
  )[0];
  if (!row) return res.status(404).json({ error: 'Строка не найдена' });

  const col = query<{ id: number }>(
    'SELECT id FROM columns WHERE id = ? AND sheet_id = ? AND is_deleted = 0',
    [columnId, row.sheet_id]
  )[0];
  if (!col) return res.status(404).json({ error: 'Столбец не найден' });

  const existing = query<{ id: number; value: string | null }>(
    'SELECT id, value FROM cells WHERE row_id = ? AND column_id = ?',
    [rowId, columnId]
  )[0];
  const beforeValue = existing ? existing.value ?? '' : '';
  const afterValue = body.value == null ? '' : String(body.value);
  const changed = beforeValue !== afterValue;

  const cellId = withBatchSave(() => {
    if (existing) {
      run('UPDATE cells SET value = ? WHERE id = ?', [afterValue, existing.id]);
      if (changed) {
        logChange(
          row.sheet_id,
          req.user,
          'cell',
          { rowId, columnId, value: beforeValue },
          { rowId, columnId, value: afterValue }
        );
      }
      return existing.id;
    } else {
      const info = run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [
        rowId,
        columnId,
        afterValue,
      ]);
      if (changed) {
        logChange(
          row.sheet_id,
          req.user,
          'cell',
          { rowId, columnId, value: '' },
          { rowId, columnId, value: afterValue }
        );
      }
      return info.lastInsertRowid;
    }
  });
  return res.json({ id: cellId });
});

app.put('/api/cells/batch', authenticate, requireEdit, (req, res) => {
  const items = Array.isArray((req.body as Record<string, unknown>)?.cells)
    ? ((req.body as Record<string, unknown>).cells as Array<Record<string, unknown>>)
    : null;
  if (!items || !items.length) {
    return res.status(400).json({ error: 'Не переданы ячейки' });
  }
  if (items.length > 2000) {
    return res.status(400).json({ error: 'Слишком много ячеек за раз' });
  }

  let saved = 0;
  withBatchSave(() => {
    for (const it of items) {
      if (!it) continue;
      const rowId = parseIntParam(it.rowId);
      const columnId = parseIntParam(it.columnId);
      if (!rowId || !columnId) continue;
      const value = it.value == null ? '' : String(it.value);
      const existing = query<{ id: number }>(
        'SELECT id FROM cells WHERE row_id = ? AND column_id = ?',
        [rowId, columnId]
      )[0];
      if (existing) {
        run('UPDATE cells SET value = ? WHERE id = ?', [value, existing.id]);
      } else {
        run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [rowId, columnId, value]);
      }
      saved++;
    }
  });
  return res.json({ ok: true, saved });
});

// ---------- Оформление ячеек ----------
app.put('/api/cell-styles', authenticate, requireEdit, (req, res) => {
  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  const cells = body.cells;
  const style = body.style as Record<string, unknown> | undefined;

  if (!Array.isArray(cells) || !cells.length) {
    return res.status(400).json({ error: 'Не переданы ячейки' });
  }
  if (cells.length > 2000) {
    return res.status(400).json({ error: 'Слишком много ячеек за раз' });
  }
  if (!style || typeof style !== 'object') {
    return res.status(400).json({ error: 'Не передан стиль' });
  }

  const RESET = '__reset__';
  const clean: Record<string, unknown> = {};

  if (style.bold === null) clean.bold = RESET;
  else if (typeof style.bold === 'boolean') clean.bold = style.bold;

  if (style.italic === null) clean.italic = RESET;
  else if (typeof style.italic === 'boolean') clean.italic = style.italic;

  if (style.underline === null) clean.underline = RESET;
  else if (typeof style.underline === 'boolean') clean.underline = style.underline;

  if (style.size === null) clean.size = RESET;
  else if (typeof style.size === 'number' && Number.isFinite(style.size)) {
    clean.size = Math.min(40, Math.max(8, Math.round(style.size)));
  }

  if (style.color === null) clean.color = RESET;
  else if (typeof style.color === 'string' && /^#[0-9a-f]{6}$/i.test(style.color)) {
    clean.color = style.color;
  }

  if (style.bg === null) clean.bg = RESET;
  else if (typeof style.bg === 'string' && /^#[0-9a-f]{6}$/i.test(style.bg)) {
    clean.bg = style.bg;
  }

  if (style.align === null) clean.align = RESET;
  else if (typeof style.align === 'string' && ALLOWED_ALIGN.includes(style.align)) {
    clean.align = style.align;
  }

  if (style.textMode === null) clean.textMode = RESET;
  else if (style.textMode === 'wrap' || style.textMode === 'clip') {
    clean.textMode = style.textMode;
  }

  let saved = 0;
  withBatchSave(() => {
    for (const c of cells as Array<Record<string, unknown>>) {
      if (!c) continue;
      const rowId = parseIntParam(c.rowId);
      const columnId = parseIntParam(c.columnId);
      if (!rowId || !columnId) continue;

      const existing = query<{ style_json: string }>(
        'SELECT style_json FROM cell_styles WHERE row_id = ? AND column_id = ?',
        [rowId, columnId]
      )[0];
      const prev = existing ? parseJsonSafe<Record<string, unknown>>(existing.style_json) || {} : {};
      const merged: Record<string, unknown> = {};
      for (const k of Object.keys(prev)) {
        if (prev[k] !== undefined && prev[k] !== null) merged[k] = prev[k];
      }
      for (const k of Object.keys(clean)) {
        if (clean[k] === RESET) delete merged[k];
        else merged[k] = clean[k];
      }
      const json = JSON.stringify(merged);

      if (existing) {
        run('UPDATE cell_styles SET style_json = ? WHERE row_id = ? AND column_id = ?', [
          json,
          rowId,
          columnId,
        ]);
      } else {
        run('INSERT INTO cell_styles (row_id, column_id, style_json) VALUES (?, ?, ?)', [
          rowId,
          columnId,
          json,
        ]);
      }
      saved++;
    }
  });

  const responseStyle: Record<string, unknown> = {};
  for (const k of Object.keys(clean)) {
    if (clean[k] !== RESET) responseStyle[k] = clean[k];
  }
  return res.json({ ok: true, saved, style: responseStyle });
});

// ---------- Объединение ячеек ----------
app.post('/api/sheets/:id/merge', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  const rowId = parseIntParam(body.rowId);
  const columnFrom = parseIntParam(body.columnFrom);
  const columnTo = parseIntParam(body.columnTo);

  if (!sheetId || !rowId || !columnFrom || !columnTo) {
    return res.status(400).json({ error: 'Не указан диапазон' });
  }
  if (columnFrom === columnTo) {
    return res.status(400).json({ error: 'Нужно минимум две ячейки' });
  }
  const from = Math.min(columnFrom, columnTo);
  const to = Math.max(columnFrom, columnTo);

  const clash = query<{ id: number }>(
    'SELECT id FROM cell_merges WHERE sheet_id = ? AND row_id = ? AND NOT (column_to < ? OR column_from > ?)',
    [sheetId, rowId, from, to]
  )[0];
  if (clash) return res.status(400).json({ error: 'Ячейки уже объединены' });

  const info = run(
    'INSERT INTO cell_merges (sheet_id, row_id, column_from, column_to) VALUES (?, ?, ?, ?)',
    [sheetId, rowId, from, to]
  );
  return res.json({ id: info.lastInsertRowid, rowId, columnFrom: from, columnTo: to });
});

app.post('/api/sheets/:id/unmerge', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
  const rowId = parseIntParam(body.rowId);
  const columnId = parseIntParam(body.columnId);

  if (!sheetId || !rowId || !columnId) {
    return res.status(400).json({ error: 'Не указана ячейка' });
  }
  const m = query<{ id: number }>(
    'SELECT id FROM cell_merges WHERE sheet_id = ? AND row_id = ? AND column_from <= ? AND column_to >= ?',
    [sheetId, rowId, columnId, columnId]
  )[0];
  if (!m) return res.status(404).json({ error: 'Объединения нет' });
  run('DELETE FROM cell_merges WHERE id = ?', [m.id]);
  return res.json({ ok: true });
});

// ---------- Листы ----------
app.post('/api/sheets/:id/duplicate', authenticate, requireEdit, (req, res) => {
  const srcId = parseIntParam(req.params.id);
  if (!srcId) return res.status(400).json({ error: 'Некорректный ID листа' });
  const src = query<SheetSummary>('SELECT * FROM sheets WHERE id = ?', [srcId])[0];
  if (!src) return res.status(404).json({ error: 'Лист не найден' });

  const name =
    normalizeColumnName((req.body as Record<string, unknown>)?.name) || `${src.name} (копия)`;

  const newId = withBatchSave(() => {
    const info = run('INSERT INTO sheets (name, owner_id) VALUES (?, ?)', [name, req.user!.id]);
    const createdSheetId = info.lastInsertRowid;

    const cols = query<ColumnRecord>(
      'SELECT * FROM columns WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [srcId]
    );
    const colMap: Record<number, number> = {};
    for (const c of cols) {
      const r = run('INSERT INTO columns (sheet_id, name, type, order_index) VALUES (?, ?, ?, ?)', [
        createdSheetId,
        c.name,
        c.type,
        c.order_index,
      ]);
      colMap[c.id] = r.lastInsertRowid;
    }

    const rowsSrc = query<{ id: number; order_index: number }>(
      'SELECT id, order_index FROM rows WHERE sheet_id = ? AND is_deleted = 0 ORDER BY order_index',
      [srcId]
    );
    const rowMap: Record<number, number> = {};
    for (const row of rowsSrc) {
      const r = run('INSERT INTO rows (sheet_id, order_index) VALUES (?, ?)', [
        createdSheetId,
        row.order_index,
      ]);
      const newRowId = r.lastInsertRowid;
      rowMap[row.id] = newRowId;

      const cells = query<{ column_id: number; value: string }>(
        'SELECT column_id, value FROM cells WHERE row_id = ?',
        [row.id]
      );
      for (const cell of cells) {
        const newCol = colMap[cell.column_id];
        if (newCol == null) continue;
        run('INSERT INTO cells (row_id, column_id, value) VALUES (?, ?, ?)', [
          newRowId,
          newCol,
          cell.value,
        ]);
      }

      const styles = query<{ column_id: number; style_json: string }>(
        'SELECT column_id, style_json FROM cell_styles WHERE row_id = ?',
        [row.id]
      );
      for (const st of styles) {
        const newCol = colMap[st.column_id];
        if (newCol == null) continue;
        run('INSERT INTO cell_styles (row_id, column_id, style_json) VALUES (?, ?, ?)', [
          newRowId,
          newCol,
          st.style_json,
        ]);
      }
    }

    const merges = query<CellMerge>('SELECT * FROM cell_merges WHERE sheet_id = ?', [srcId]);
    for (const m of merges) {
      const nr = rowMap[m.row_id];
      const cf = colMap[m.column_from];
      const ct = colMap[m.column_to];
      if (nr == null || cf == null || ct == null) continue;
      run(
        'INSERT INTO cell_merges (sheet_id, row_id, column_from, column_to) VALUES (?, ?, ?, ?)',
        [createdSheetId, nr, cf, ct]
      );
    }

    return createdSheetId;
  });

  return res.json({ id: newId, name });
});

app.patch('/api/sheets/:id', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });
  const name = normalizeColumnName((req.body as Record<string, unknown>)?.name);
  if (!name) return res.status(400).json({ error: 'Название не может быть пустым' });
  const sheet = query<{ id: number }>('SELECT id FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Лист не найден' });
  run('UPDATE sheets SET name = ? WHERE id = ?', [name, sheetId]);
  return res.json({ ok: true, name });
});

app.delete('/api/sheets/:id', authenticate, requireEdit, (req, res) => {
  const sheetId = parseIntParam(req.params.id);
  if (!sheetId) return res.status(400).json({ error: 'Некорректный ID листа' });

  const total = query<{ c: number }>('SELECT COUNT(*) as c FROM sheets')[0]?.c ?? 0;
  if (total <= 1) return res.status(400).json({ error: 'Нельзя удалить единственный лист' });

  const sheet = query<{ id: number }>('SELECT id FROM sheets WHERE id = ?', [sheetId])[0];
  if (!sheet) return res.status(404).json({ error: 'Лист не найден' });

  withBatchSave(() => {
    const rowIds = query<{ id: number }>('SELECT id FROM rows WHERE sheet_id = ?', [sheetId]).map(
      (r) => r.id
    );
    for (const rid of rowIds) {
      run('DELETE FROM cells WHERE row_id = ?', [rid]);
      run('DELETE FROM cell_styles WHERE row_id = ?', [rid]);
    }
    run('DELETE FROM rows WHERE sheet_id = ?', [sheetId]);
    run('DELETE FROM columns WHERE sheet_id = ?', [sheetId]);
    run('DELETE FROM cell_merges WHERE sheet_id = ?', [sheetId]);
    run('DELETE FROM history WHERE sheet_id = ?', [sheetId]);
    run('DELETE FROM sheets WHERE id = ?', [sheetId]);
  });

  return res.json({ ok: true });
});

// ---------- Служебное ----------
app.get('/health', (_req, res) => {
  res.json({
    ok: true,
    uptime: Math.round(process.uptime()),
    db: fs.existsSync(DB_PATH) ? 'present' : 'missing',
  });
});

// Глобальный обработчик ошибок (включая битый JSON)
app.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
  if (err && typeof err === 'object' && 'type' in err && (err as { type?: string }).type === 'entity.parse.failed') {
    res.status(400).json({ error: 'Некорректный JSON в запросе' });
    return;
  }
  console.error('Unhandled error:', err);
  res.status(500).json({ error: 'Внутренняя ошибка сервера' });
});

async function start(): Promise<void> {
  const SQL = await initSqlJs();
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
