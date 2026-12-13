(() => {
  'use strict';

  // Базовый путь API. Приложение может отдаваться как с корня (/),
  // так и из подкаталога (например, /lpctl/). Определяем по адресу страницы,
  // иначе запросы к /api/* уйдут мимо приложения и вернут 404.
  const API = (() => {
    const path = window.location.pathname || '/';
    let base = path;
    // если в последнем сегменте есть точка — это файл, отбрасываем его
    if (/\/[^/]*\.[^/]*$/.test(base)) base = base.replace(/\/[^/]*$/, '');
    base = base.replace(/\/+$/, ''); // убираем хвостовые слэши
    return base;
  })();
  const MAX_COLUMNS = 20;
  const STORAGE_TOKEN_KEY = 'sheets_token';
  const STORAGE_USER_KEY = 'sheets_user';

  // идентификатор этой вкладки — чтобы не перезагружаться от собственных правок
  const CLIENT_ID = (() => {
    try {
      let id = sessionStorage.getItem('sheets_client_id');
      if (!id) {
        id = 'c' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
        sessionStorage.setItem('sheets_client_id', id);
      }
      return id;
    } catch {
      return 'c' + Math.random().toString(36).slice(2, 10);
    }
  })();

  // ---------- State ----------
  let token = localStorage.getItem(STORAGE_TOKEN_KEY) || '';
  let currentUser = null;
  try { currentUser = JSON.parse(localStorage.getItem(STORAGE_USER_KEY) || 'null'); } catch { currentUser = null; }

  let sheet = null; // {id, name, columns, rows}
  let columns = [];
  let rows = []; // [{id, order_index, cells:[{id,column_id,value}]}]
  let merges = []; // [{id, row_id, column_from, column_to}]
  let activeSheetId = null;
  let sortState = { columnId: null, dir: 'asc' }; // dir: asc|desc
  let selectedRowIds = new Set();
  let focusedCell = null; // { rowId, columnId } — текущая ячейка для навигации с клавиатуры
  let cellSelection = null; // { anchorRowId, anchorColId, focusRowId, focusColId } — диапазон выделения
  let dragSelect = null; // состояние протягивания мышью

  // история изменений (Ctrl+Z / Ctrl+Y)
  let undoStack = [];
  let redoStack = [];
  const HISTORY_LIMIT = 100;

  // вид таблицы
  let compactMode = localStorage.getItem('sheets_compact') === '1';
  let groupByMonth = localStorage.getItem('sheets_group_month') === '1';
  let collapsedGroups = new Set();
  let internalClipboard = '';
  let measureCtx = null;

  const MONTHS_RU = [
    'Январь', 'Февраль', 'Март', 'Апрель', 'Май', 'Июнь',
    'Июль', 'Август', 'Сентябрь', 'Октябрь', 'Ноябрь', 'Декабрь',
  ];

  function pluralRu(n, one, few, many) {
    const m10 = n % 10;
    const m100 = n % 100;
    if (m10 === 1 && m100 !== 11) return one;
    if (m10 >= 2 && m10 <= 4 && (m100 < 10 || m100 >= 20)) return few;
    return many;
  }

  // ---------- Elements ----------
  const el = (id) => document.getElementById(id);
  const loginModal = el('login-modal');
  const loginOpenBtn = el('login-open-btn');
  const loginCloseBtn = el('login-close');
  const loginCancelBtn = el('login-cancel');
  const loginBackdrop = el('login-backdrop');
  const loginSubmitBtn = el('login-submit');
  const loginUser = el('login-user');
  const loginPass = el('login-pass');
  const loginErr = el('login-err');
  const logoutBtn = el('logout-btn');
  const userBadge = el('user-badge');
  const userNameEl = el('user-name');
  const userRoleEl = el('user-role');
  const usersBtn = el('users-btn');
  const accessHint = el('access-hint');

  // панель управления доступом
  const usersModal = el('users-modal');
  const usersBackdrop = el('users-backdrop');
  const usersCloseBtn = el('users-close');
  const usersDoneBtn = el('users-done');
  const usersListEl = el('users-list');
  const usersCountEl = el('users-count');
  const newUserName = el('new-user-name');
  const newUserPass = el('new-user-pass');
  const newUserRole = el('new-user-role');
  const newUserAddBtn = el('new-user-add');
  const usersCreateErr = el('users-create-err');

  // история изменений
  const historyBtn = el('history-btn');
  const historyPanel = el('history-panel');
  const historyCloseBtn = el('history-close');
  const historyListEl = el('history-list');
  const historyMine = el('history-mine');
  const historyRefreshBtn = el('history-refresh');
  const historyBadge = el('history-badge');

  // форма заполнения строки
  const rowFormModal = el('row-form-modal');
  const rowFormBackdrop = el('row-form-backdrop');
  const rowFormCloseBtn = el('row-form-close');
  const rowFormCancelBtn = el('row-form-cancel');
  const rowFormSubmitBtn = el('row-form-submit');
  const rowFormFields = el('row-form-fields');
  const rowFormErr = el('row-form-err');
  const rowFormHint = el('row-form-hint');
  const fillRowBtn = el('fill-row-btn');

  const searchInput = el('search-input');
  const dateColumnFilter = el('date-column-filter');
  const datePresetFilter = el('date-preset-filter');
  const customDateRange = el('custom-date-range');
  const dateFrom = el('date-from');
  const dateTo = el('date-to');
  const resetFiltersBtn = el('reset-filters-btn');
  const statsEl = el('stats');
  const summaryEl = el('summary');

  const selectionBar = el('selection-bar');
  const selectionInfo = el('selection-info');
  const selectionFillValue = el('selection-fill-value');
  const selectionFillBtn = el('selection-fill-btn');
  const selectionClearBtn = el('selection-clear-btn');
  const autofitBtn = el('autofit-btn');
  const densityBtn = el('density-btn');
  const fullscreenBtn = el('fullscreen-btn');
  const fullscreenExitBtn = el('fullscreen-exit-btn');
  const printBtn = el('print-btn');

  const addRowBtn = el('add-row-btn');
  const addColBtn = el('add-col-btn');
  const exportCsvBtn = el('export-csv-btn');
  const exportXlsxBtn = el('export-xlsx-btn');
  const importCsvBtn = el('import-csv-btn');
  const importFile = el('import-file');
  const insertLinkBtn = el('insert-link-btn');

  const bulkColumn = el('bulk-column');
  const bulkValue = el('bulk-value');
  const bulkApplyBtn = el('bulk-apply-btn');
  const bulkDeleteBtn = el('bulk-delete-btn');

  const gridHead = el('grid-head');
  const gridBody = el('grid-body');
  const toastEl = el('toast');

  // окно гиперссылки
  const linkModal = el('link-modal');
  const linkBackdrop = el('link-backdrop');
  const linkCloseBtn = el('link-close');
  const linkCancelBtn = el('link-cancel');
  const linkSubmitBtn = el('link-submit');
  const linkRemoveBtn = el('link-remove');
  const linkUrl = el('link-url');
  const linkLabel = el('link-label');
  const linkShowUrl = el('link-show-url');
  const linkErr = el('link-err');
  const linkTargetHint = el('link-target-hint');

  // контекстное меню ячейки
  const cellMenu = el('cell-menu');

  // ---------- Utils ----------
  function showToast(message, type = '') {
    toastEl.textContent = message;
    toastEl.className = 'toast ' + (type || '');
    toastEl.classList.remove('hidden');
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => toastEl.classList.add('hidden'), 2600);
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function isLoggedIn() {
    return Boolean(token);
  }

  // может ли текущий пользователь менять данные (не просто «вошёл»)
  function canEditNow() {
    if (!token || !currentUser) return false;
    return currentUser.role === 'admin' || currentUser.role === 'editor';
  }

  function isAdminNow() {
    return Boolean(token && currentUser && currentUser.role === 'admin');
  }

  function authHeaders(extra = {}) {
    return { ...extra, Authorization: `Bearer ${token}`, 'X-Client-Id': CLIENT_ID };
  }

  function setAuth(t, user) {
    token = t || '';
    currentUser = user || null;
    if (token) {
      localStorage.setItem(STORAGE_TOKEN_KEY, token);
      localStorage.setItem(STORAGE_USER_KEY, JSON.stringify(currentUser));
    } else {
      localStorage.removeItem(STORAGE_TOKEN_KEY);
      localStorage.removeItem(STORAGE_USER_KEY);
    }
    syncAuthUI();
  }

  function syncAuthUI() {
    const logged = isLoggedIn();
    const role = currentUser ? currentUser.role : null;
    const admin = role === 'admin';
    const canEdit = role === 'admin' || role === 'editor';

    // кнопки изменения — только для тех, кто реально может менять
    document.querySelectorAll('.auth-only').forEach((node) => {
      node.classList.toggle('hidden', !canEdit);
    });
    // панель доступа — только админу
    document.querySelectorAll('.admin-only').forEach((node) => {
      node.classList.toggle('hidden', !admin);
    });

    loginOpenBtn.classList.toggle('hidden', logged);
    logoutBtn.classList.toggle('hidden', !logged);
    userBadge.classList.toggle('hidden', !logged);
    userNameEl.textContent = currentUser ? currentUser.username : '';
    if (userRoleEl) {
      userRoleEl.textContent = admin ? 'админ' : role === 'editor' ? 'редактор' : role === 'viewer' ? 'чтение' : '';
    }

    if (!logged) {
      accessHint.textContent = 'Режим просмотра. Для внесения изменений выполните вход.';
    } else if (role === 'viewer') {
      accessHint.textContent = 'Учётная запись только для просмотра — изменения недоступны.';
    } else {
      accessHint.textContent = 'Режим редактирования. Изменения сохраняются автоматически.';
    }
  }

  function apiFetch(url, options = {}) {
    // всегда передаём id вкладки, чтобы сервер не будил её её же правками
    const headers = { ...(options.headers || {}), 'X-Client-Id': CLIENT_ID };
    return fetch(url, { ...options, headers });
  }

  function normalizeText(v) {
    return String(v ?? '').toLowerCase().trim();
  }

  function parseDateValue(raw) {
    if (!raw) return null;
    const s = String(raw).trim();
    // DD.MM.YYYY or DD.MM.YY
    let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (m) {
      const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
      if (!isNaN(d.getTime())) return d;
    }
    m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2})$/);
    if (m) {
      const year = Number(m[3]) + 2000;
      const d = new Date(year, Number(m[2]) - 1, Number(m[1]));
      if (!isNaN(d.getTime())) return d;
    }
    // YYYY-MM-DD
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) {
      const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
      if (!isNaN(d.getTime())) return d;
    }
    // DD/MM/YYYY
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) {
      const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
      if (!isNaN(d.getTime())) return d;
    }
    return null;
  }

  const WEEKDAYS_RU = [
    'Воскресенье', 'Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота'
  ];

  // тип столбца по названию
  function columnKind(col) {
    const n = normalizeText(col && col.name);
    if (!n) return 'text';
    if (n.includes('день недели')) return 'weekday';
    if (n.includes('дата')) return 'date';
    if (n.includes('время')) return 'time';
    if (n.includes('ссылка')) return 'link';
    return 'text';
  }

  function weekdayFromDate(raw) {
    const d = parseDateValue(raw);
    if (!d) return '';
    return WEEKDAYS_RU[d.getDay()];
  }

  // DD.MM.YYYY для отображения
  function formatDateDisplay(raw) {
    const d = parseDateValue(raw);
    if (!d) return String(raw ?? '');
    const dd = String(d.getDate()).padStart(2, '0');
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    return `${dd}.${mm}.${d.getFullYear()}`;
  }

  // DD.MM.YYYY -> YYYY-MM-DD (для <input type="date">)
  function toIsoDate(raw) {
    const d = parseDateValue(raw);
    if (!d) return '';
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  // YYYY-MM-DD -> DD.MM.YYYY (для хранения/отображения)
  function fromIsoDate(iso) {
    if (!iso) return '';
    const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return iso;
    return `${m[3]}.${m[2]}.${m[1]}`;
  }

  // "9:5" / "14:30:00" -> "09:05" / "14:30" (для <input type="time">)
  function normalizeTimeForInput(raw) {
    const m = String(raw ?? '').trim().match(/^(\d{1,2}):(\d{1,2})/);
    if (!m) return '';
    const hh = Math.min(23, Number(m[1]));
    const mm = Math.min(59, Number(m[2]));
    return `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
  }

  function startOfDay(d) {
    return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }

  function isSameDay(a, b) {
    return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
  }

  function getQuarter(date) {
    return Math.floor(date.getMonth() / 3) + 1;
  }

  function quarterRange(year, quarter) {
    const startMonth = (quarter - 1) * 3;
    const start = new Date(year, startMonth, 1);
    const end = new Date(year, startMonth + 3, 0); // last day of quarter
    return { start: startOfDay(start), end: startOfDay(end) };
  }

  function inRange(date, start, end) {
    const t = startOfDay(date).getTime();
    return t >= startOfDay(start).getTime() && t <= startOfDay(end).getTime();
  }

  function getCellRaw(row, columnId) {
    const cell = (row.cells || []).find((c) => c.column_id === columnId);
    return cell ? (cell.value ?? '') : '';
  }

  function setCellLocal(rowId, columnId, value) {
    const row = rows.find((r) => r.id === rowId);
    if (!row) return;
    let cell = (row.cells || []).find((c) => c.column_id === columnId);
    if (cell) cell.value = value;
    else row.cells.push({ id: null, column_id: columnId, value });
  }

  // ---------- Column widths / row heights (local) ----------
  function widthsKey() { return `sheet_col_widths_${sheet ? sheet.id : 'x'}`; }
  function heightsKey() { return `sheet_row_heights_${sheet ? sheet.id : 'x'}`; }

  function loadWidths() {
    try { return JSON.parse(localStorage.getItem(widthsKey()) || '{}'); } catch { return {}; }
  }
  function saveWidths(map) { localStorage.setItem(widthsKey(), JSON.stringify(map)); }
  function loadHeights() {
    try { return JSON.parse(localStorage.getItem(heightsKey()) || '{}'); } catch { return {}; }
  }
  function saveHeights(map) { localStorage.setItem(heightsKey(), JSON.stringify(map)); }

  let colWidths = {};
  let rowHeights = {};

  // ---------- Formula evaluation ----------
  function columnIndexById(colId) {
    return columns.findIndex((c) => c.id === colId);
  }
  function rowIndexById(rowId) {
    return rows.findIndex((r) => r.id === rowId);
  }
  function indexToColLetter(n) {
    let s = '';
    let num = n;
    while (num >= 0) {
      s = String.fromCharCode(65 + (num % 26)) + s;
      num = Math.floor(num / 26) - 1;
    }
    return s;
  }
  function colLetterToIndex(col) {
    let num = 0;
    const s = col.toUpperCase();
    for (let i = 0; i < s.length; i++) {
      num = num * 26 + (s.charCodeAt(i) - 64);
    }
    return num - 1;
  }
  function getCellValueByRef(colLetters, rowNum) {
    const cIdx = colLetterToIndex(colLetters);
    const rIdx = parseInt(rowNum, 10) - 1;
    if (cIdx < 0 || cIdx >= columns.length) return 0;
    if (rIdx < 0 || rIdx >= rows.length) return 0;
    return getCellRaw(rows[rIdx], columns[cIdx].id);
  }

  function evaluateFormula(raw) {
    if (!raw || typeof raw !== 'string' || !raw.startsWith('=')) return raw;
    let expr = raw.slice(1);

    // SUM(A1:B2)
    expr = expr.replace(/SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)/gi, (_m, c1, r1, c2, r2) => {
      const startC = colLetterToIndex(c1);
      const endC = colLetterToIndex(c2);
      const startR = parseInt(r1, 10) - 1;
      const endR = parseInt(r2, 10) - 1;
      let sum = 0;
      for (let c = Math.min(startC, endC); c <= Math.max(startC, endC); c++) {
        for (let r = Math.min(startR, endR); r <= Math.max(startR, endR); r++) {
          if (columns[c] && rows[r]) {
            const v = getCellRaw(rows[r], columns[c].id);
            const n = parseFloat(String(v).replace(',', '.').replace(/\s/g, ''));
            if (!isNaN(n)) sum += n;
          }
        }
      }
      return String(sum);
    });

    // Cell refs A1
    expr = expr.replace(/([A-Z]+)(\d+)/g, (_m, c, r) => {
      const v = getCellValueByRef(c, r);
      if (v === '' || v == null) return '0';
      const n = parseFloat(String(v).replace(',', '.').replace(/\s/g, ''));
      if (!isNaN(n) && String(v).trim() !== '') return String(n);
      return '0';
    });

    if (!/^[0-9+\-*/().\s,%]+$/.test(expr)) return '#ОШИБКА';
    try {
      // eslint-disable-next-line no-new-func
      const result = Function('"use strict"; return (' + expr.replace(/,/g, '.') + ')')();
      if (typeof result === 'number' && Number.isFinite(result)) {
        return Number.isInteger(result) ? String(result) : String(Math.round(result * 1000000) / 1000000);
      }
      return '#ОШИБКА';
    } catch {
      return '#ОШИБКА';
    }
  }

  // Поддержка гиперссылок:
  //  - «сырой» URL в любом месте текста: https://...
  //  - markdown-ссылка: [текст](https://...)
  function formatTextWithLinks(value, withHighlight = false) {
    if (value == null) return '';
    let s = String(value);
    const anchors = [];

    // на случай дублирования: «URL[текст](URL)» -> «[текст](URL)»
    s = s.replace(/^(https?:\/\/[^\s\[]+)\[([^\]]+)\]\(\1\)$/i, (_m, url, label) => `[${label}](${url})`);

    // 1) markdown-ссылки [текст](url) -> временные маркеры
    s = s.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, (_m, label, url) => {
      const idx = anchors.length;
      const safeUrl = escapeHtml(url);
      const safeLabel = withHighlight ? highlightText(label) : escapeHtml(label);
      anchors.push(
        `<a class="cell-link" href="${safeUrl}" rel="noopener noreferrer">${safeLabel}</a>`
      );
      return `\u0000L${idx}\u0000`;
    });

    // 2) экранируем остальной текст (и подсвечиваем совпадения поиска)
    s = withHighlight ? highlightText(s) : escapeHtml(s);

    // 3) «сырые» URL в тексте -> ссылки
    //    (не захватываем служебные маркеры \u0000, иначе ломается разметка)
    s = s.replace(/https?:\/\/[^\s<>"'\u0000]+/gi, (url) => {
      // убираем хвостовую пунктуацию из ссылки
      let clean = url;
      let tail = '';
      const m = clean.match(/[.,;:!?)]+$/);
      if (m) {
        tail = m[0];
        clean = clean.slice(0, -m[0].length);
      }
      return (
        `<a class="cell-link" href="${clean}" rel="noopener noreferrer">${clean}</a>` + tail
      );
    });

    // 4) возвращаем markdown-ссылки
    s = s.replace(/\u0000L(\d+)\u0000/g, (_m, i) => anchors[Number(i)] || '');
    return s;
  }

  // ---------- Подсветка поиска ----------
  function searchNeedle() {
    const q = searchInput ? searchInput.value.trim() : '';
    return q.length >= 1 ? q : '';
  }

  function highlightText(text) {
    const s = String(text ?? '');
    const q = searchNeedle();
    if (!q) return escapeHtml(s);
    const lower = s.toLowerCase();
    const needle = q.toLowerCase();
    let out = '';
    let from = 0;
    let idx = lower.indexOf(needle, from);
    while (idx !== -1) {
      out += escapeHtml(s.slice(from, idx));
      out += '<mark class="search-hit">' + escapeHtml(s.slice(idx, idx + q.length)) + '</mark>';
      from = idx + q.length;
      idx = lower.indexOf(needle, from);
    }
    out += escapeHtml(s.slice(from));
    return out;
  }

  function renderCellValue(raw) {
    if (raw == null || raw === '') return '<span class="cell-empty"></span>';
    let display = raw;
    if (typeof raw === 'string' && raw.startsWith('=')) {
      display = evaluateFormula(raw);
    }
    if (searchNeedle()) {
      // в режиме поиска подсвечиваем, но сохраняем ссылки кликабельными
      return formatTextWithLinks(display, true);
    }
    return formatTextWithLinks(display);
  }

  // HTML ячейки с учётом типа столбца (дата, время, день недели, СМИ)
  // ---------- Оформление ячеек ----------
  const FONT_SIZES = [11, 12, 13, 14, 16, 18, 20, 24];
  const TEXT_COLORS = [
    ['#1f2d3d', 'обычный'], ['#b4302a', 'красный'], ['#1f7a55', 'зелёный'],
    ['#1a5a96', 'синий'], ['#a15b1f', 'оранжевый'], ['#5b3fb8', 'фиолетовый'],
    ['#5f6f82', 'серый'],
  ];

  function applyCellStyle(td, style) {
    if (!style) return;
    if (style.bold) td.style.fontWeight = '700';
    if (style.italic) td.style.fontStyle = 'italic';
    if (style.underline) td.style.textDecoration = 'underline';
    if (style.size) td.style.fontSize = style.size + 'px';
    if (style.color) td.style.color = style.color;
    if (style.bg) td.style.background = style.bg;
    if (style.align) td.style.textAlign = style.align;
    if (style.textMode === 'clip') {
      td.style.overflow = 'hidden';
      td.style.whiteSpace = 'nowrap';
      td.style.textOverflow = 'ellipsis';
    } else if (style.textMode === 'wrap') {
      td.style.whiteSpace = 'normal';
      td.style.wordBreak = 'break-word';
    }
  }

  // объединение, накрывающее ячейку (или null)
  function mergeCovering(rowId, columnId) {
    for (const m of merges) {
      if (m.row_id !== rowId) continue;
      const fromIdx = columns.findIndex((c) => c.id === m.column_from);
      const toIdx = columns.findIndex((c) => c.id === m.column_to);
      const idx = columns.findIndex((c) => c.id === columnId);
      if (fromIdx === -1 || toIdx === -1 || idx === -1) continue;
      if (idx >= Math.min(fromIdx, toIdx) && idx <= Math.max(fromIdx, toIdx)) return m;
    }
    return null;
  }

  // стиль текущего выделения
  function currentSelectionStyle() {
    const refs = getSelectedCellRefs();
    if (!refs.length) return {};
    const ref = refs[0];
    const row = rows.find((r) => r.id === ref.rowId);
    const cell = row && (row.cells || []).find((c) => c.column_id === ref.columnId);
    return (cell && cell.style) || {};
  }

  async function applyStyleToSelection(patch) {
    if (!canEditNow()) return;
    const refs = getSelectedCellRefs();
    if (!refs.length) {
      showToast('Сначала выделите ячейки', 'error');
      return;
    }

    // ВАЖНО: снимок «до» — до любых изменений, иначе отмена вернёт уже новое значение
    const prevStyles = refs.map((ref) => {
      const row = rows.find((r) => r.id === ref.rowId);
      const cell = row && (row.cells || []).find((c) => c.column_id === ref.columnId);
      return { ref, style: { ...((cell && cell.style) || {}) } };
    });

    // сохраняем локально
    refs.forEach((ref) => {
      const row = rows.find((r) => r.id === ref.rowId);
      if (!row) return;
      let cell = (row.cells || []).find((c) => c.column_id === ref.columnId);
      if (!cell) {
        cell = { id: null, column_id: ref.columnId, value: '', style: null };
        row.cells.push(cell);
      }
      cell.style = { ...(cell.style || {}), ...patch };
    });

    // применяем на экране без полной перерисовки
    refs.forEach((ref) => {
      const td = gridBody.querySelector(`td[data-row-id="${ref.rowId}"][data-col-id="${ref.columnId}"]`);
      if (!td) return;
      const row = rows.find((r) => r.id === ref.rowId);
      const cell = row && (row.cells || []).find((c) => c.column_id === ref.columnId);
      applyCellStyle(td, cell && cell.style);
    });

    try {
      await apiFetch(`${API}/api/cell-styles`, {
        method: 'PUT',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ cells: refs, style: patch }),
      });

      // снимок «после» для повтора
      const nextStyles = refs.map((ref) => {
        const row = rows.find((r) => r.id === ref.rowId);
        const cell = row && (row.cells || []).find((c) => c.column_id === ref.columnId);
        return { ref, style: { ...((cell && cell.style) || {}) } };
      });

      const restore = async (list) => {
        // приводим каждый стиль к полному набору ключей, чтобы null сбросил лишнее
        const keys = ['bold', 'italic', 'underline', 'size', 'color', 'bg', 'align', 'textMode'];
        for (const item of list) {
          const full = {};
          for (const k of keys) full[k] = item.style && item.style[k] != null ? item.style[k] : null;
          const rr = await apiFetch(API + '/api/cell-styles', {
            method: 'PUT',
            headers: authHeaders({ 'Content-Type': 'application/json' }),
            body: JSON.stringify({ cells: [item.ref], style: full }),
          });
          if (rr.ok) {
            const row = rows.find((r) => r.id === item.ref.rowId);
            if (row) {
              let cell = (row.cells || []).find((c) => c.column_id === item.ref.columnId);
              if (!cell) { cell = { id: null, column_id: item.ref.columnId, value: '', style: null }; row.cells.push(cell); }
              const cleaned = {};
              for (const k of keys) if (item.style && item.style[k] != null) cleaned[k] = item.style[k];
              cell.style = cleaned;
            }
          }
        }
        const MANAGED = ['fontWeight', 'fontStyle', 'textDecoration', 'fontSize', 'color',
          'background', 'textAlign', 'overflow', 'whiteSpace', 'textOverflow'];
        refs.forEach((ref) => {
          const td = gridBody.querySelector(`td[data-row-id="${ref.rowId}"][data-col-id="${ref.columnId}"]`);
          if (!td) return;
          // сбрасываем только управляемые свойства — высоту строки не трогаем
          MANAGED.forEach((k) => { td.style[k] = ''; });
          const row = rows.find((r) => r.id === ref.rowId);
          const cell = row && (row.cells || []).find((c) => c.column_id === ref.columnId);
          applyCellStyle(td, cell && cell.style);
        });
      };

      pushCommand('оформление ячеек', () => restore(prevStyles), () => restore(nextStyles));
    } catch (err) {
      showToast('Не удалось сохранить оформление', 'error');
    }
  }

  function cellDisplayHtml(col, raw, row) {
    const kind = columnKind(col);
    if (kind === 'weekday') {
      const dateColumn = columns.find((c) => columnKind(c) === 'date');
      const dateRaw = dateColumn ? getCellRaw(row, dateColumn.id) : '';
      const wd = weekdayFromDate(dateRaw);
      return wd ? escapeHtml(wd) : '<span class="cell-empty"></span>';
    }
    if (kind === 'date') {
      return parseDateValue(raw) ? highlightText(formatDateDisplay(raw)) : renderCellValue(raw);
    }
    if (kind === 'time') {
      const s = String(raw ?? '').trim();
      if (s && /[-–—]/.test(s)) return renderCellValue(s);
      const t = normalizeTimeForInput(s);
      return t ? highlightText(t) : '<span class="cell-empty"></span>';
    }
    return renderCellValue(raw);
  }

  // ---------- Plain display values / selection helpers ----------
  function toNumber(value) {
    if (typeof value === 'number') return Number.isFinite(value) ? value : null;
    const s = String(value ?? '').trim().replace(/\s/g, '').replace(',', '.');
    if (!s || !/^-?\d+(\.\d+)?$/.test(s)) return null;
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  }

  function formatNumber(n) {
    if (!Number.isFinite(n)) return '';
    return new Intl.NumberFormat('ru-RU', { maximumFractionDigits: 2 }).format(n);
  }

  // Текст ячейки без HTML — для копирования, автоширины и статистики
  function displayValueForCell(row, col) {
    const kind = columnKind(col);
    if (kind === 'weekday') {
      const dateCol = columns.find((c) => columnKind(c) === 'date');
      return weekdayFromDate(dateCol ? getCellRaw(row, dateCol.id) : '');
    }
    let raw = getCellRaw(row, col.id);
    if (typeof raw === 'string' && raw.startsWith('=')) raw = evaluateFormula(raw);
    if (kind === 'date') return parseDateValue(raw) ? formatDateDisplay(raw) : String(raw ?? '');
    if (kind === 'time') {
      const s = String(raw ?? '').trim();
      if (s && /[-–—]/.test(s)) return s;
      return normalizeTimeForInput(s) || '';
    }
    return String(raw ?? '');
  }

  function selectionBounds() {
    if (!cellSelection) return null;
    const visible = getVisibleRows();
    const r1 = visible.findIndex((r) => r.id === cellSelection.anchorRowId);
    const r2 = visible.findIndex((r) => r.id === cellSelection.focusRowId);
    const c1 = columns.findIndex((c) => c.id === cellSelection.anchorColId);
    const c2 = columns.findIndex((c) => c.id === cellSelection.focusColId);
    if (r1 === -1 || r2 === -1 || c1 === -1 || c2 === -1) return null;
    return {
      visible,
      r1: Math.min(r1, r2),
      r2: Math.max(r1, r2),
      c1: Math.min(c1, c2),
      c2: Math.max(c1, c2),
    };
  }

  function getSelectedCellRefs() {
    const b = selectionBounds();
    if (!b) return focusedCell ? [{ rowId: focusedCell.rowId, columnId: focusedCell.columnId }] : [];
    const refs = [];
    for (let r = b.r1; r <= b.r2; r++) {
      for (let c = b.c1; c <= b.c2; c++) {
        refs.push({ rowId: b.visible[r].id, columnId: columns[c].id });
      }
    }
    return refs;
  }

  function paintSelection() {
    if (typeof syncFormatBar === 'function') syncFormatBar();
    const b = selectionBounds();
    const rowIndex = b ? new Map(b.visible.map((row, i) => [row.id, i])) : null;
    const colIndex = new Map(columns.map((col, i) => [col.id, i]));
    gridBody.querySelectorAll('td[data-row-id][data-col-id]').forEach((td) => {
      const rowId = Number(td.dataset.rowId);
      const colId = Number(td.dataset.colId);
      const r = rowIndex ? rowIndex.get(rowId) : -1;
      const c = colIndex.get(colId);
      const selected = Boolean(b) && r >= b.r1 && r <= b.r2 && c >= b.c1 && c <= b.c2;
      td.classList.toggle('cell-selected', selected);
    });
    updateSelectionInfo();
    positionFillHandle();
  }

  // ---------- Автозаполнение протяжкой ----------
  let fillDrag = null;

  function fillHandleEl() {
    let h = document.getElementById('fill-handle');
    if (!h) {
      h = document.createElement('div');
      h.id = 'fill-handle';
      h.className = 'fill-handle hidden';
      h.title = 'Потяните вниз, чтобы продолжить даты или числа';
      h.addEventListener('mousedown', startFillDrag);
      const wrapper = el('table-wrapper');
      if (wrapper) wrapper.appendChild(h);
    }
    return h;
  }

  function positionFillHandle() {
    const h = fillHandleEl();
    if (!h) return;
    const b = selectionBounds();
    if (!b || !canEditNow()) { h.classList.add('hidden'); return; }

    const lastRow = b.visible[b.r2];
    const lastCol = columns[b.c2];
    if (!lastRow || !lastCol) { h.classList.add('hidden'); return; }

    const td = gridBody.querySelector(
      `td[data-row-id="${lastRow.id}"][data-col-id="${lastCol.id}"]`
    );
    const wrapper = el('table-wrapper');
    if (!td || !wrapper) { h.classList.add('hidden'); return; }

    const tr = td.getBoundingClientRect();
    const wr = wrapper.getBoundingClientRect();

    // если ячейка вне видимой области — прячем
    if (tr.bottom < wr.top || tr.top > wr.bottom || tr.right < wr.left || tr.right > wr.right) {
      h.classList.add('hidden');
      return;
    }

    h.classList.remove('hidden');
    h.style.left = (tr.right - wr.left - 4) + 'px';
    h.style.top = (tr.bottom - wr.top - 4) + 'px';
  }

  // определить шаг для значения: дата -> дни, число -> дельта
  function inferFillValue(value, step) {
    const raw = String(value ?? '').trim();
    if (!raw) return '';

    // дата
    const d = parseDateValue(raw);
    if (d) {
      const nd = new Date(d.getTime());
      nd.setDate(nd.getDate() + step);
      return formatDateDisplayFromDate(nd);
    }

    // число (в том числе десятичное с запятой)
    if (/^-?\d+([.,]\d+)?$/.test(raw)) {
      const num = parseFloat(raw.replace(',', '.'));
      if (!Number.isNaN(num)) {
        const next = num + step;
        const decimals = (raw.split(/[.,]/)[1] || '').length;
        const out = decimals ? next.toFixed(decimals).replace('.', ',') : String(next);
        return out;
      }
    }

    // время ЧЧ:ММ — шаг в минутах не поддерживаем, повторяем значение
    return raw;
  }

  function formatDateDisplayFromDate(d) {
    const dd = String(d.getDate()).padStart(2, '0');
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    return `${dd}.${mm}.${d.getFullYear()}`;
  }

  function startFillDrag(e) {
    e.preventDefault();
    e.stopPropagation();
    if (!canEditNow()) return;
    const b = selectionBounds();
    if (!b) return;

    fillDrag = {
      r1: b.r1,
      r2: b.r2,
      c1: b.c1,
      c2: b.c2,
      targetRow: b.r2,
      visible: b.visible,
      startY: e.clientY,
    };

    document.addEventListener('mousemove', onFillMove);
    document.addEventListener('mouseup', onFillEnd);
    document.body.classList.add('fill-dragging');
  }

  function onFillMove(e) {
    if (!fillDrag) return;
    const wrapper = el('table-wrapper');
    if (!wrapper) return;

    // прокрутка при подходе к краю
    const wr = wrapper.getBoundingClientRect();
    if (e.clientY > wr.bottom - 30) wrapper.scrollTop += 12;
    else if (e.clientY < wr.top + 30) wrapper.scrollTop -= 12;

    const el2 = document.elementFromPoint(e.clientX, e.clientY);
    const td = el2 && el2.closest && el2.closest('td[data-row-id]');
    let idx = -1;
    if (td && td.dataset.rowId) {
      idx = fillDrag.visible.findIndex((r) => r.id === Number(td.dataset.rowId));
    }
    if (idx === -1) {
      // по координате вертикали — грубая оценка
      const rows = [...gridBody.querySelectorAll('tr[data-row-id]')];
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i].getBoundingClientRect();
        if (e.clientY >= r.top && e.clientY <= r.bottom) { idx = i; break; }
      }
    }
    if (idx < fillDrag.r2) idx = fillDrag.r2;
    if (idx >= fillDrag.visible.length) idx = fillDrag.visible.length - 1;

    fillDrag.targetRow = idx;
    paintFillPreview();
  }

  function paintFillPreview() {
    gridBody.querySelectorAll('td.fill-preview').forEach((td) => td.classList.remove('fill-preview'));
    if (!fillDrag) return;
    for (let i = fillDrag.r2 + 1; i <= fillDrag.targetRow; i++) {
      const row = fillDrag.visible[i];
      if (!row) continue;
      for (let c = fillDrag.c1; c <= fillDrag.c2; c++) {
        const col = columns[c];
        if (!col) continue;
        const td = gridBody.querySelector(`td[data-row-id="${row.id}"][data-col-id="${col.id}"]`);
        if (td) td.classList.add('fill-preview');
      }
    }
  }

  function onFillEnd() {
    document.removeEventListener('mousemove', onFillMove);
    document.removeEventListener('mouseup', onFillEnd);
    document.body.classList.remove('fill-dragging');

    const st = fillDrag;
    fillDrag = null;
    gridBody.querySelectorAll('td.fill-preview').forEach((td) => td.classList.remove('fill-preview'));
    if (!st || st.targetRow <= st.r2) return;

    fillDown(st);
  }

  async function fillDown(st) {
    const items = [];

    for (let c = st.c1; c <= st.c2; c++) {
      const col = columns[c];
      if (!col || columnKind(col) === 'weekday') continue;

      // значения источника в этом столбце
      const srcRows = [];
      for (let r = st.r1; r <= st.r2; r++) {
        const row = st.visible[r];
        if (row) srcRows.push({ row, value: String(getCellRaw(row, col.id) ?? '') });
      }
      if (!srcRows.length) continue;

      const n = srcRows.length;
      const filled = srcRows.filter((s) => s.value.trim());
      if (!filled.length) continue;

      for (let r = st.r2 + 1; r <= st.targetRow; r++) {
        const row = st.visible[r];
        if (!row) continue;
        // позиция в цикле источника
        const offset = (r - st.r2 - 1);
        const baseIdx = offset % n;
        const cycle = Math.floor(offset / n) + 1;
        const base = srcRows[baseIdx];

        // шаг: на сколько единиц сдвигать относительно источника
        const step = cycle * n;
        const value = inferFillValue(base.value, step);

        setCellLocal(row.id, col.id, value);
        items.push({ rowId: row.id, columnId: col.id, value });
      }
    }

    if (!items.length) return;

    try {
      await apiFetch(`${API}/api/cells/batch`, {
        method: 'PUT',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ cells: items }),
      });

      // пересчитать день недели для затронутых строк
      const dateCol = columns.find((c) => columnKind(c) === 'date');
      const wdCol = columns.find((c) => columnKind(c) === 'weekday');
      if (dateCol && wdCol) {
        const rowIds = new Set(items.filter((i) => i.columnId === dateCol.id).map((i) => i.rowId));
        for (const rid of rowIds) {
          const row = rows.find((r) => r.id === rid);
          if (!row) continue;
          const wd = weekdayFromDate(getCellRaw(row, dateCol.id));
          setCellLocal(rid, wdCol.id, wd);
          await apiFetch(`${API}/api/cells`, {
            method: 'PUT',
            headers: authHeaders({ 'Content-Type': 'application/json' }),
            body: JSON.stringify({ rowId: rid, columnId: wdCol.id, value: wd }),
          });
        }
      }

      renderBody();
      showToast(`Заполнено ячеек: ${items.length}`, 'success');
    } catch (err) {
      showToast('Не удалось заполнить', 'error');
      await loadSheet(sheet ? sheet.id : null);
    }
  }

  function updateSelectionInfo() {
    if (!selectionBar || !selectionInfo) return;
    const refs = getSelectedCellRefs();
    if (!refs.length) {
      selectionBar.classList.add('hidden');
      return;
    }
    if (refs.length < 2) {
      selectionBar.classList.add('hidden');
      return;
    }
    selectionBar.classList.remove('hidden');
    let filled = 0;
    const numeric = [];
    for (const ref of refs) {
      const row = rows.find((r) => r.id === ref.rowId);
      const col = columns.find((c) => c.id === ref.columnId);
      if (!row || !col) continue;
      const text = displayValueForCell(row, col).trim();
      if (text !== '') filled++;
      const n = toNumber(text);
      if (n !== null) numeric.push(n);
    }
    const parts = [`Выделено: ${refs.length} яч.`];
    if (filled !== refs.length) parts.push(`заполнено: ${filled}`);
    if (numeric.length) {
      const sum = numeric.reduce((a, b) => a + b, 0);
      parts.push(`сумма: ${formatNumber(sum)}`);
      parts.push(`среднее: ${formatNumber(sum / numeric.length)}`);
      if (numeric.length > 1) {
        parts.push(`мин: ${formatNumber(Math.min(...numeric))}`);
        parts.push(`макс: ${formatNumber(Math.max(...numeric))}`);
      }
    }
    selectionInfo.textContent = parts.join(' · ');
  }

  function selectAllCells() {
    const visible = getVisibleRows();
    if (!visible.length || !columns.length) return;
    cellSelection = {
      anchorRowId: visible[0].id,
      anchorColId: columns[0].id,
      focusRowId: visible[visible.length - 1].id,
      focusColId: columns[columns.length - 1].id,
    };
    setFocusedCell(visible[0].id, columns[0].id, true);
    paintSelection();
  }

  // ---------- Filters / sorting ----------
  function getDateColumnId() {
    const v = dateColumnFilter.value;
    return v ? Number(v) : null;
  }

  function rowMatchesSearch(row) {
    const q = normalizeText(searchInput.value);
    if (!q) return true;
    const dateCol = columns.find((c) => columnKind(c) === 'date');
    for (const col of columns) {
      const raw = getCellRaw(row, col.id);
      let display;
      if (columnKind(col) === 'weekday') {
        display = weekdayFromDate(dateCol ? getCellRaw(row, dateCol.id) : '');
      } else if (typeof raw === 'string' && raw.startsWith('=')) {
        display = String(evaluateFormula(raw));
      } else {
        display = String(raw ?? '');
      }
      if (normalizeText(display).includes(q)) return true;
      if (normalizeText(raw).includes(q)) return true;
    }
    return false;
  }

  function rowMatchesDateFilter(row) {
    const preset = datePresetFilter.value;
    if (preset === 'all') return true;
    const colId = getDateColumnId();
    if (!colId) return true; // no date column selected -> don't hide

    const raw = getCellRaw(row, colId);
    const d = parseDateValue(raw);

    // «Без даты» — строки, где дата не распознана
    if (preset === 'nodate') return !d;
    // конкретный месяц из выпадающего списка: month:2026-04
    if (preset.startsWith('month:')) {
      if (!d) return false;
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
      return key === preset.slice(6);
    }

    if (!d) return false;

    const now = new Date();
    const today = startOfDay(now);

    if (preset === 'today') return isSameDay(d, today);

    if (preset === 'upcoming') return startOfDay(d).getTime() >= today.getTime();

    if (preset === 'past') return startOfDay(d).getTime() < today.getTime();

    if (preset === 'week') {
      // week starting Monday
      const day = today.getDay(); // 0 Sun
      const diffToMon = (day === 0 ? -6 : 1 - day);
      const start = new Date(today);
      start.setDate(today.getDate() + diffToMon);
      const end = new Date(start);
      end.setDate(start.getDate() + 6);
      return inRange(d, start, end);
    }

    if (preset === 'month') {
      return d.getFullYear() === now.getFullYear() && d.getMonth() === now.getMonth();
    }

    if (preset === 'quarter') {
      return d.getFullYear() === now.getFullYear() && getQuarter(d) === getQuarter(now);
    }

    if (preset === 'prev-quarter') {
      let q = getQuarter(now) - 1;
      let y = now.getFullYear();
      if (q === 0) { q = 4; y -= 1; }
      return d.getFullYear() === y && getQuarter(d) === q;
    }

    if (preset === 'year') {
      return d.getFullYear() === now.getFullYear();
    }

    if (preset === 'prev-year') {
      return d.getFullYear() === now.getFullYear() - 1;
    }

    if (preset === 'custom') {
      const fromVal = dateFrom.value ? new Date(dateFrom.value + 'T00:00:00') : null;
      const toVal = dateTo.value ? new Date(dateTo.value + 'T00:00:00') : null;
      if (fromVal && toVal) return inRange(d, fromVal, toVal);
      if (fromVal) return startOfDay(d).getTime() >= startOfDay(fromVal).getTime();
      if (toVal) return startOfDay(d).getTime() <= startOfDay(toVal).getTime();
      return true;
    }

    return true;
  }

  function getVisibleRows() {
    let list = rows.filter((r) => rowMatchesSearch(r) && rowMatchesDateFilter(r) && rowMatchesValueFilters(r));

    if (sortState.columnId) {
      const colId = sortState.columnId;
      const dir = sortState.dir === 'desc' ? -1 : 1;
      const sortCol = columns.find((c) => c.id === colId);
      const sortKind = columnKind(sortCol);
      const dateCol = columns.find((c) => columnKind(c) === 'date');
      list = list.slice().sort((a, b) => {
        // сортировка по вычисляемому дню недели
        if (sortKind === 'weekday' && dateCol) {
          const da = parseDateValue(getCellRaw(a, dateCol.id));
          const db = parseDateValue(getCellRaw(b, dateCol.id));
          if (da && db) {
            const ia = (da.getDay() + 6) % 7; // Пн=0 ... Вс=6
            const ib = (db.getDay() + 6) % 7;
            return (ia - ib) * dir;
          }
          if (da && !db) return -1 * dir;
          if (!da && db) return 1 * dir;
          return 0;
        }
        const vaRaw = getCellRaw(a, colId);
        const vbRaw = getCellRaw(b, colId);
        const va = (typeof vaRaw === 'string' && vaRaw.startsWith('=')) ? String(evaluateFormula(vaRaw)) : String(vaRaw ?? '');
        const vb = (typeof vbRaw === 'string' && vbRaw.startsWith('=')) ? String(evaluateFormula(vbRaw)) : String(vbRaw ?? '');

        // try date
        const da = parseDateValue(va);
        const db = parseDateValue(vb);
        if (da && db) return (da.getTime() - db.getTime()) * dir;

        // try number
        const na = parseFloat(va.replace(',', '.').replace(/\s/g, ''));
        const nb = parseFloat(vb.replace(',', '.').replace(/\s/g, ''));
        const aNum = va.trim() !== '' && !isNaN(na) && /^-?\d+[\s.,]?\d*$/.test(va.trim());
        const bNum = vb.trim() !== '' && !isNaN(nb) && /^-?\d+[\s.,]?\d*$/.test(vb.trim());
        if (aNum && bNum) return (na - nb) * dir;

        return va.localeCompare(vb, 'ru', { numeric: true, sensitivity: 'base' }) * dir;
      });
    }

    // При группировке по месяцам строки должны идти по дате,
    // иначе один и тот же месяц повторяется несколькими блоками.
    const grpDateCol = getDateColumnId();
    if (groupByMonth && grpDateCol && !sortState.columnId) {
      const dcol = grpDateCol;
      list = list.slice().sort((a, b) => {
        const da = parseDateValue(getCellRaw(a, dcol));
        const db = parseDateValue(getCellRaw(b, dcol));
        if (da && db) return da.getTime() - db.getTime();
        if (da && !db) return -1;   // строки с датой выше «Без даты»
        if (!da && db) return 1;
        return 0;                    // без даты сохраняют исходный порядок
      });
    }

    return list;
  }

  // ---------- Rendering ----------
  function render() {
    renderDateColumnOptions();
    renderMonthFilterOptions();
    renderBulkColumnOptions();
    renderHead();
    updateGridMinWidth();
    renderBody();
    updateStats();
    restoreHistoryHighlight();
  }

  function renderDateColumnOptions() {
    const prev = dateColumnFilter.value;

    // выбирать имеет смысл только когда столбцов с датой несколько
    const dateLikeCols = columns.filter((c) => {
      const n = normalizeText(c.name);
      return n.includes('дата') || n.includes('date');
    });
    const onlyOne = dateLikeCols.length <= 1;

    const opts = ['<option value="">— не выбран —</option>'];
    columns.forEach((c) => {
      opts.push(`<option value="${c.id}">${escapeHtml(c.name)}</option>`);
    });
    dateColumnFilter.innerHTML = opts.join('');

    // restore or auto-detect "Дата"
    if (prev && columns.some(c => String(c.id) === prev)) {
      dateColumnFilter.value = prev;
    } else {
      const dateCol = columns.find(c => normalizeText(c.name) === 'дата');
      if (dateCol) dateColumnFilter.value = String(dateCol.id);
    }

    // один столбец с датой — служебный селектор не нужен, прячем
    const aux = dateColumnFilter;
    if (aux) {
      aux.classList.toggle('hidden', onlyOne && Boolean(aux.value));
      if (onlyOne && !aux.value && dateLikeCols[0]) {
        aux.value = String(dateLikeCols[0].id);
        aux.classList.add('hidden');
      }
    }
  }

  // Список месяцев, реально присутствующих в таблице, — для фильтра «Период»
  function renderMonthFilterOptions() {
    if (!datePresetFilter) return;
    const prev = datePresetFilter.value;
    const colId = getDateColumnId();

    // убираем прежнюю группу месяцев
    const oldGroup = datePresetFilter.querySelector('optgroup[data-months]');
    if (oldGroup) oldGroup.remove();

    if (!colId) {
      if (prev && prev.startsWith('month:')) datePresetFilter.value = 'all';
      return;
    }

    const counts = new Map(); // 'YYYY-MM' -> count
    let noDate = 0;
    for (const row of rows) {
      const d = parseDateValue(getCellRaw(row, colId));
      if (!d) { noDate++; continue; }
      const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
      counts.set(key, (counts.get(key) || 0) + 1);
    }

    if (!counts.size && !noDate) {
      if (prev && prev.startsWith('month:')) datePresetFilter.value = 'all';
      return;
    }

    const group = document.createElement('optgroup');
    group.label = 'Месяцы в таблице';
    group.setAttribute('data-months', '1');

    [...counts.entries()]
      .sort((a, b) => a[0].localeCompare(b[0]))
      .forEach(([key, count]) => {
        const [y, m] = key.split('-');
        const opt = document.createElement('option');
        opt.value = `month:${key}`;
        opt.textContent = `${MONTHS_RU[Number(m) - 1]} ${y} (${count})`;
        group.appendChild(opt);
      });

    if (noDate > 0) {
      const opt = document.createElement('option');
      opt.value = 'nodate';
      opt.textContent = `Без даты (${noDate})`;
      group.appendChild(opt);
    }

    datePresetFilter.appendChild(group);

    // восстанавливаем выбор, если он ещё существует
    if (prev && [...datePresetFilter.options].some(o => o.value === prev)) {
      datePresetFilter.value = prev;
    } else if (prev && prev.startsWith('month:')) {
      datePresetFilter.value = 'all';
    }
  }

  function renderBulkColumnOptions() {
    const prev = bulkColumn.value;
    const opts = ['<option value="">— столбец —</option>'];
    columns.forEach((c) => {
      opts.push(`<option value="${c.id}">${escapeHtml(c.name)}</option>`);
    });
    bulkColumn.innerHTML = opts.join('');
    if (prev && columns.some(c => String(c.id) === prev)) bulkColumn.value = prev;
  }

  function defaultColumnWidth(col) {
    const name = String(col.name || '');
    let w = 110;
    if (name.length > 8) w = 130;
    if (name.length > 14) w = 160;
    if (name.length > 22) w = 200;
    if (name.length > 32) w = 250;
    if (name.length > 44) w = 290;

    // учитываем самое длинное содержимое в столбце
    let maxLen = 0;
    for (const row of rows) {
      const raw = getCellRaw(row, col.id);
      const s = (typeof raw === 'string' && raw.startsWith('='))
        ? String(evaluateFormula(raw))
        : String(raw ?? '');
      if (s.length > maxLen) maxLen = s.length;
    }
    if (maxLen > 24) w = Math.max(w, 180);
    if (maxLen > 40) w = Math.max(w, 240);
    if (maxLen > 70) w = Math.max(w, 300);

    return Math.min(360, Math.max(100, w));
  }

  function updateGridMinWidth() {
    const grid = el('grid');
    if (!grid) return;
    let total = 44 + 52; // checkbox + №
    columns.forEach((c) => {
      total += colWidths[c.id] || defaultColumnWidth(c);
    });
    if (canEditNow()) total += 96; // actions
    grid.style.minWidth = total + 'px';
  }

  // ---------- Autofit / view options ----------
  function measureTextWidth(text, bold = false) {
    if (!measureCtx) {
      const canvas = document.createElement('canvas');
      measureCtx = canvas.getContext('2d');
    }
    measureCtx.font = `${bold ? '700 ' : ''}14px "PT Sans", Arial, sans-serif`;
    return measureCtx.measureText(String(text ?? '')).width;
  }

  // Ширина служебных элементов в шапке столбца:
  // padding 12+12, стрелка сортировки 12 + gap 8, кнопка меню 22 + gap 8, запас 4.
  const HEAD_CHROME = 24 + 20 + 30 + 4;

  function autoWidthForColumn(col) {
    let max = measureTextWidth(col.name, true);
    for (const row of rows) {
      const text = displayValueForCell(row, col);
      for (const line of text.split('\n')) {
        max = Math.max(max, measureTextWidth(line, false));
      }
    }
    return Math.min(460, Math.max(110, Math.ceil(max + HEAD_CHROME)));
  }

  function autofitColumn(col) {
    const before = { ...colWidths };
    colWidths[col.id] = autoWidthForColumn(col);
    saveWidths(colWidths);
    renderHead();
    updateGridMinWidth();

    const applyWidths = (map) => {
      colWidths = { ...map };
      saveWidths(colWidths);
      renderHead();
      updateGridMinWidth();
      renderBody();
    };
    pushCommand('автоширина столбца «' + col.name + '»',
      () => applyWidths(before),
      () => applyWidths({ ...before, [col.id]: autoWidthForColumn(col) }));

    showToast(`Ширина столбца «${col.name}» подобрана — Ctrl+Z чтобы отменить`, 'success');
  }

  function autofitAllColumns() {
    const before = { ...colWidths };
    const widths = {};
    for (const col of columns) widths[col.id] = autoWidthForColumn(col);
    colWidths = { ...colWidths, ...widths };
    saveWidths(colWidths);
    renderHead();
    updateGridMinWidth();
    renderBody();

    const applyWidths = (map) => {
      colWidths = { ...map };
      saveWidths(colWidths);
      renderHead();
      updateGridMinWidth();
      renderBody();
    };
    pushCommand('автоширина столбцов',
      () => applyWidths(before),
      () => applyWidths({ ...before, ...widths }));

    showToast('Ширина столбцов подобрана — Ctrl+Z чтобы отменить', 'success');
  }





  function applyDensity() {
    document.body.classList.toggle('compact', compactMode);
    if (densityBtn) {
      densityBtn.textContent = compactMode ? 'Обычный вид' : 'Компактно';
      densityBtn.classList.toggle('active', compactMode);
    }
  }

  function toggleDensity() {
    compactMode = !compactMode;
    localStorage.setItem('sheets_compact', compactMode ? '1' : '0');
    applyDensity();
    showToast(compactMode ? 'Компактный вид включён' : 'Обычный вид включён');
  }

  function setFullscreen(on) {
    document.body.classList.toggle('table-fullscreen', on);
    if (fullscreenExitBtn) fullscreenExitBtn.classList.toggle('hidden', !on);
    if (fullscreenBtn) {
      fullscreenBtn.textContent = on ? 'Выйти из полного экрана' : 'На весь экран';
      fullscreenBtn.classList.toggle('active', on);
    }
  }

  function toggleFullscreen() {
    setFullscreen(!document.body.classList.contains('table-fullscreen'));
  }

  function renderHead() {
    const logged = canEditNow();
    const tr = document.createElement('tr');

    // checkbox column
    const thCheck = document.createElement('th');
    thCheck.className = 'col-check';
    const master = document.createElement('input');
    master.type = 'checkbox';
    master.className = 'row-check';
    master.id = 'check-all';
    master.title = 'Выбрать все видимые строки';
    master.addEventListener('change', () => {
      const visible = getVisibleRows();
      if (master.checked) visible.forEach(r => selectedRowIds.add(r.id));
      else visible.forEach(r => selectedRowIds.delete(r.id));
      renderBody();
      updateStats();
    });
    thCheck.appendChild(master);
    tr.appendChild(thCheck);

    // number column
    const thNum = document.createElement('th');
    thNum.className = 'col-num';
    thNum.innerHTML = '<div class="th-inner"><span class="th-title">№</span></div>';
    tr.appendChild(thNum);

    columns.forEach((col, idx) => {
      const th = document.createElement('th');
      th.className = 'sortable';
      th.dataset.colId = String(col.id);
      const width = colWidths[col.id] || defaultColumnWidth(col);
      th.style.width = width + 'px';
      if (sortState.columnId === col.id) th.classList.add('sorted');

      const inner = document.createElement('div');
      inner.className = 'th-inner';

      const title = document.createElement('span');
      title.className = 'th-title';
      title.textContent = col.name;
      inner.appendChild(title);

      const ind = document.createElement('span');
      ind.className = 'sort-indicator';
      if (sortState.columnId === col.id) ind.textContent = sortState.dir === 'asc' ? '▲' : '▼';
      else ind.textContent = '↕';
      inner.appendChild(ind);

      // меню столбца (переименовать / удалить)
      if (logged) {
        const menuBtn = document.createElement('button');
        menuBtn.type = 'button';
        menuBtn.className = 'column-menu-btn';
        menuBtn.title = 'Меню столбца';
        menuBtn.textContent = '⋮';
        menuBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          openColumnMenu(col, menuBtn);
        });
        inner.appendChild(menuBtn);
      }

      // resize handle
      const handle = document.createElement('span');
      handle.className = 'col-resizer';
      handle.title = 'Потяните, чтобы изменить ширину';
      handle.addEventListener('mousedown', (e) => startColumnResize(e, col.id, th));
      handle.addEventListener('click', (e) => e.stopPropagation());
      inner.appendChild(handle);

      inner.addEventListener('click', (e) => {
        if (e.target.closest('.col-resizer')) return;
        toggleSort(col.id);
      });

      th.appendChild(inner);
      tr.appendChild(th);
    });

    // actions column (visible for auth)
    if (logged) {
      const thAct = document.createElement('th');
      thAct.className = 'col-actions';
      thAct.innerHTML = '<div class="th-inner" style="justify-content:center;"><span class="th-title" title="Действия"> </span></div>';
      tr.appendChild(thAct);
    }

    gridHead.innerHTML = '';
    gridHead.appendChild(tr);
  }

  function renderBody() {
    const logged = canEditNow();
    const visibleRows = getVisibleRows();
    const today = startOfDay(new Date());
    const dateColId = getDateColumnId();
    const selBounds = selectionBounds();
    const frag = document.createDocumentFragment();

    // группировка по месяцам (если включена)
    const grouped = groupByMonth && dateColId;
    let lastGroupKey = null;

    // заранее считаем ключ и счётчик для каждой строки
    const rowKeys = grouped
      ? visibleRows.map((r) => {
          const d = parseDateValue(getCellRaw(r, dateColId));
          return d ? `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}` : 'none';
        })
      : null;
    const groupCounts = {};
    if (grouped) rowKeys.forEach((k) => { groupCounts[k] = (groupCounts[k] || 0) + 1; });

    visibleRows.forEach((row, idx) => {
      if (grouped) {
        const key = rowKeys[idx];
        const isCollapsed = collapsedGroups.has(key);
        if (key !== lastGroupKey) {
          lastGroupKey = key;
          const d = parseDateValue(getCellRaw(row, dateColId));
          const label = d ? `${MONTHS_RU[d.getMonth()]} ${d.getFullYear()}` : 'Без даты';
          const count = groupCounts[key] || 1;
          const gtr = document.createElement('tr');
          gtr.className = 'group-row' + (isCollapsed ? ' collapsed' : '');
          gtr.dataset.groupKey = key;
          const gtd = document.createElement('td');
          // служебные колонки: чекбокс + № (+ действия, если есть)
          gtd.colSpan = columns.length + 1 + (logged ? 1 : 0) + 1;
          const inner = document.createElement('div');
          inner.className = 'group-cell';
          const tog = document.createElement('span');
          tog.className = 'group-toggle';
          tog.textContent = '▼';
          const txt = document.createElement('span');
          txt.textContent = label;
          const cnt = document.createElement('span');
          cnt.className = 'group-count';
          cnt.textContent = `— ${count} ${pluralRu(count, 'мероприятие', 'мероприятия', 'мероприятий')}`;
          inner.appendChild(tog);
          inner.appendChild(txt);
          inner.appendChild(cnt);
          gtd.appendChild(inner);
          gtr.appendChild(gtd);
          gtr.addEventListener('click', () => {
            if (collapsedGroups.has(key)) collapsedGroups.delete(key);
            else collapsedGroups.add(key);
            renderBody();
          });
          frag.appendChild(gtr);
        }
        // строки свёрнутой группы не рисуем
        if (isCollapsed) return;
      }

      const tr = document.createElement('tr');
      tr.dataset.rowId = String(row.id);
      if (selectedRowIds.has(row.id)) tr.classList.add('row-selected');

      // date-based row highlighting
      if (dateColId) {
        const dv = parseDateValue(getCellRaw(row, dateColId));
        if (dv) {
          if (isSameDay(dv, today)) tr.classList.add('row-today');
          else if (startOfDay(dv).getTime() < today.getTime()) tr.classList.add('row-past');
        }
      }

      // checkbox
      const tdCheck = document.createElement('td');
      tdCheck.className = 'col-check';
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.className = 'row-check';
      cb.checked = selectedRowIds.has(row.id);
      cb.addEventListener('change', () => {
        if (cb.checked) selectedRowIds.add(row.id);
        else selectedRowIds.delete(row.id);
        tr.classList.toggle('row-selected', cb.checked);
        syncMasterCheckbox();
        updateStats();
      });
      tdCheck.appendChild(cb);
      tr.appendChild(tdCheck);

      // number
      const tdNum = document.createElement('td');
      tdNum.className = 'col-num';
      const numWrap = document.createElement('div');
      numWrap.className = 'row-num-wrap';
      numWrap.textContent = String(idx + 1);
      // row resize handle
      const rowHandle = document.createElement('span');
      rowHandle.className = 'row-resizer';
      rowHandle.title = 'Потяните, чтобы изменить высоту';
      rowHandle.addEventListener('mousedown', (e) => startRowResize(e, row.id, tr));
      numWrap.appendChild(rowHandle);
      tdNum.appendChild(numWrap);
      tr.appendChild(tdNum);

      // data cells
      columns.forEach((col, colIdx) => {
        // ячейка поглощена объединением — не рисуем
        const merge = mergeCovering(row.id, col.id);
        if (merge && merge.column_from !== col.id) return;

        const td = document.createElement('td');
        td.dataset.rowId = String(row.id);
        td.dataset.colId = String(col.id);

        // объединение: растягиваем на несколько столбцов
        if (merge) {
          const fromIdx = columns.findIndex((c) => c.id === merge.column_from);
          const toIdx = columns.findIndex((c) => c.id === merge.column_to);
          if (fromIdx !== -1 && toIdx > fromIdx) td.colSpan = toIdx - fromIdx + 1;
          td.classList.add('merged-cell');
        }

        // apply row height
        const rh = rowHeights[row.id];
        if (rh) td.style.height = rh + 'px';

        const kind = columnKind(col);
        const raw = getCellRaw(row, col.id);

        // оформление ячейки (жирный, размер, цвет, выравнивание, обрезка)
        const cellData = (row.cells || []).find((c) => c.column_id === col.id);
        applyCellStyle(td, cellData && cellData.style);

        if (kind === 'weekday') {
          // день недели вычисляется автоматически из даты
          td.innerHTML = cellDisplayHtml(col, raw, row);
          td.classList.add('auto-cell');
          td.title = 'Вычисляется автоматически из даты';
        } else {
          td.innerHTML = cellDisplayHtml(col, raw, row);
          td.classList.add('editable');
          if (kind === 'date') {
            td.classList.add('date-cell');
            td.title = logged ? 'Клик — выбрать, второй клик — календарь' : '';
          } else if (kind === 'time') {
            td.title = logged ? 'Клик — выбрать, второй клик — время' : '';
          } else {
            // ячейка целиком занята ссылкой — растягиваем её на всю площадь
            const anchor = td.querySelector('a.cell-link');
            if (anchor && isWholeCellLink(td, anchor)) {
              td.classList.add('link-only');
              td.title = parseLinkValue(raw)?.url || anchor.getAttribute('href') || '';
            } else {
              td.title = logged ? 'Клик — выбрать, второй клик — изменить' : '';
            }
          }
        }
        attachCellMouseHandlers(td, row.id, col.id);

        // подсветка столбца, выбранного для фильтра по дате
        if (dateColId && col.id === dateColId) td.classList.add('date-cell');

        // текущая ячейка для навигации с клавиатуры
        if (focusedCell && focusedCell.rowId === row.id && focusedCell.columnId === col.id) {
          td.classList.add('cell-focused');
        }

        // выделенный диапазон
        if (selBounds && idx >= selBounds.r1 && idx <= selBounds.r2 &&
            colIdx >= selBounds.c1 && colIdx <= selBounds.c2) {
          td.classList.add('cell-selected');
        }

        tr.appendChild(td);
      });

      // actions
      if (logged) {
        const tdAct = document.createElement('td');
        tdAct.className = 'col-actions';
        const wrap = document.createElement('div');
        wrap.className = 'row-actions';

        const dupBtn = document.createElement('button');
        dupBtn.className = 'row-action-btn';
        dupBtn.type = 'button';
        dupBtn.title = 'Дублировать строку';
        dupBtn.textContent = '⧉';
        dupBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          duplicateRow(row.id);
        });

        const insBtn = document.createElement('button');
        insBtn.className = 'row-action-btn';
        insBtn.type = 'button';
        insBtn.title = 'Вставить строку ниже';
        insBtn.textContent = '＋';
        insBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          insertRowBelow(row.id);
        });

        const delBtn = document.createElement('button');
        delBtn.className = 'row-action-btn danger';
        delBtn.type = 'button';
        delBtn.title = 'Удалить строку';
        delBtn.textContent = '×';
        delBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          deleteRow(row.id);
        });

        wrap.appendChild(dupBtn);
        wrap.appendChild(insBtn);
        wrap.appendChild(delBtn);
        tdAct.appendChild(wrap);
        tr.appendChild(tdAct);
      }

      frag.appendChild(tr);
    });

    gridBody.innerHTML = '';
    gridBody.appendChild(frag);
    syncMasterCheckbox();
  }

  function syncMasterCheckbox() {
    const master = el('check-all');
    if (!master) return;
    const visible = getVisibleRows();
    if (visible.length === 0) {
      master.checked = false;
      master.indeterminate = false;
      return;
    }
    const selectedCount = visible.filter(r => selectedRowIds.has(r.id)).length;
    master.checked = selectedCount === visible.length;
    master.indeterminate = selectedCount > 0 && selectedCount < visible.length;
  }

  function updateStats() {
    const visible = getVisibleRows().length;
    const total = rows.length;
    const selected = selectedRowIds.size;
    let text = `Показано: ${visible} из ${total}`;
    if (selected > 0) text += ` | Выбрано: ${selected}`;
    statsEl.textContent = text;
    renderSummary();
    updateSelectionInfo();
  }


  function renderSummary() {
    if (!summaryEl) return;
    const dateCol = columns.find((c) => columnKind(c) === 'date');
    const today = startOfDay(new Date());
    const weekStart = new Date(today);
    weekStart.setDate(today.getDate() - ((today.getDay() + 6) % 7)); // понедельник
    const weekEnd = new Date(weekStart);
    weekEnd.setDate(weekStart.getDate() + 6);

    let todayCount = 0;
    let weekCount = 0;
    let monthCount = 0;

    for (const row of rows) {
      if (dateCol) {
        const d = parseDateValue(getCellRaw(row, dateCol.id));
        if (d) {
          const ds = startOfDay(d);
          if (isSameDay(ds, today)) todayCount++;
          if (ds.getTime() >= weekStart.getTime() && ds.getTime() <= weekEnd.getTime()) weekCount++;
          if (ds.getFullYear() === today.getFullYear() && ds.getMonth() === today.getMonth()) monthCount++;
        }
      }
    }

    const cards = [
      { label: 'Всего мероприятий', value: rows.length, cls: '', preset: 'all' },
      { label: 'Сегодня', value: todayCount, cls: 'summary-accent', preset: 'today' },
      { label: 'На этой неделе', value: weekCount, cls: '', preset: 'week' },
      { label: 'В этом месяце', value: monthCount, cls: '', preset: 'month' },
    ];

    summaryEl.innerHTML = cards.map((c) =>
      `<div class="summary-card ${c.cls}${c.preset ? ' summary-clickable' : ''}"` +
      `${c.preset ? ` data-preset="${c.preset}" title="Показать записи"` : ''}>` +
      `<span class="summary-label">${escapeHtml(c.label)}</span>` +
      `<span class="summary-value">${c.value}</span></div>`
    ).join('');
  }

  function toggleSort(columnId) {
    if (sortState.columnId === columnId) {
      sortState.dir = sortState.dir === 'asc' ? 'desc' : 'asc';
    } else {
      sortState.columnId = columnId;
      sortState.dir = 'asc';
    }
    render();
  }

  // ---------- Column / row resizing ----------
  function startColumnResize(e, colId, th) {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startWidth = th.getBoundingClientRect().width;
    const prevWidth = colWidths[colId] || startWidth;
    const handle = e.target;
    handle.classList.add('active');

    function onMove(ev) {
      const newWidth = Math.max(80, Math.round(startWidth + (ev.clientX - startX)));
      th.style.width = newWidth + 'px';
      colWidths[colId] = newWidth;
      updateGridMinWidth();
    }
    function onUp() {
      handle.classList.remove('active');
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
      saveWidths(colWidths);
      updateGridMinWidth();
      const newWidth = colWidths[colId];
      if (Math.abs((newWidth || 0) - prevWidth) > 1) {
        const applyWidth = (w) => {
          if (w == null) delete colWidths[colId];
          else colWidths[colId] = w;
          saveWidths(colWidths);
          renderHead();
          updateGridMinWidth();
        };
        pushCommand('ширина столбца', () => applyWidth(prevWidth), () => applyWidth(newWidth));
      }
    }
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  }

  function startRowResize(e, rowId, tr) {
    e.preventDefault();
    e.stopPropagation();
    const startY = e.clientY;
    const startHeight = tr.getBoundingClientRect().height;
    const prevHeight = rowHeights[rowId] || null;
    const handle = e.target;
    handle.classList.add('active');

    function onMove(ev) {
      const newHeight = Math.max(36, Math.round(startHeight + (ev.clientY - startY)));
      tr.querySelectorAll('td').forEach(td => { td.style.height = newHeight + 'px'; });
      rowHeights[rowId] = newHeight;
    }
    function onUp() {
      handle.classList.remove('active');
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
      saveHeights(rowHeights);
      const newHeight = rowHeights[rowId];
      if (newHeight && newHeight !== prevHeight) {
        const applyHeight = (h) => {
          if (h == null) delete rowHeights[rowId];
          else rowHeights[rowId] = h;
          saveHeights(rowHeights);
          renderBody();
        };
        pushCommand('высота строки', () => applyHeight(prevHeight), () => applyHeight(newHeight));
      }
    }
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  }

  // ---------- Editing ----------
  let activeEdit = null; // {td, rowId, columnId, original}

  // Вставка гиперссылки в редактируемую ячейку (Ctrl+K / кнопка «Ссылка»)
  // ---------- Гиперссылки ----------
  // Одна ячейка хранит: либо текст, либо [текст](url), либо [текст](url) — url
  function parseLinkValue(raw) {
    const s = String(raw ?? '').trim();
    if (!s) return null;
    // «[текст](url) — url»
    let m = s.match(/^\[([^\]]*)\]\((https?:\/\/[^\s)]+)\)\s+—\s+https?:\/\/\S+$/i);
    if (m) return { label: m[1], url: m[2], showUrl: true };
    // «[текст](url)»
    m = s.match(/^\[([^\]]*)\]\((https?:\/\/[^\s)]+)\)$/i);
    if (m) return { label: m[1], url: m[2], showUrl: false };
    // голый URL
    m = s.match(/^(https?:\/\/\S+)$/i);
    if (m) return { label: '', url: m[1], showUrl: true };
    return null;
  }

  function buildLinkValue(url, label, showUrl) {
    const cleanUrl = String(url || '').trim();
    const cleanLabel = String(label || '').trim();
    if (!cleanLabel) return showUrl ? cleanUrl : `[${cleanUrl}](${cleanUrl})`;
    const base = `[${cleanLabel}](${cleanUrl})`;
    return showUrl ? `${base} — ${cleanUrl}` : base;
  }

  // какая ячейка сейчас в фокусе (для присвоения ссылки выделенной ячейке)
  function currentTargetCell() {
    if (focusedCell) {
      const row = rows.find((r) => r.id === focusedCell.rowId);
      const col = columns.find((c) => c.id === focusedCell.columnId);
      if (row && col) return { row, col };
    }
    const b = selectionBounds();
    if (b) {
      const row = b.visible[b.r1];
      const col = columns[b.c1];
      if (row && col) return { row, col };
    }
    return null;
  }

  let linkModalCell = null; // { rowId, columnId }

  function openLinkModal(preselect) {
    if (!canEditNow()) {
      showToast('Войдите, чтобы добавлять ссылки', 'error');
      return;
    }
    const target = preselect || currentTargetCell();
    if (!target) {
      showToast('Сначала выделите ячейку', 'error');
      return;
    }
    const col = columns.find((c) => c.id === target.col.id || c.id === target.columnId);
    if (col && columnKind(col) === 'weekday') {
      showToast('День недели вычисляется из даты — ссылку сюда добавить нельзя', 'error');
      return;
    }
    const rowId = target.row ? target.row.id : target.rowId;
    const columnId = target.col ? target.col.id : target.columnId;
    linkModalCell = { rowId, columnId };

    const row = rows.find((r) => r.id === rowId);
    const colObj = columns.find((c) => c.id === columnId);
    const raw = row && colObj ? getCellRaw(row, columnId) : '';
    const existing = parseLinkValue(raw);

    linkTargetHint.textContent = colObj
      ? `Ячейка: «${colObj.name}», строка ${rows.findIndex((r) => r.id === rowId) + 1}`
      : 'Ссылка будет вставлена в выделенную ячейку.';

    if (existing) {
      linkUrl.value = existing.url;
      linkLabel.value = existing.label;
      linkShowUrl.checked = existing.showUrl;
      linkRemoveBtn.classList.remove('hidden');
    } else {
      linkUrl.value = '';
      linkLabel.value = raw ? String(raw) : '';
      linkShowUrl.checked = false;
      linkRemoveBtn.classList.add('hidden');
    }
    linkErr.textContent = '';
    linkModal.classList.remove('hidden');
    setTimeout(() => linkUrl.focus(), 30);
  }

  function closeLinkModal() {
    setTimeout(flushPendingReload, 50);
    linkModal.classList.add('hidden');
    linkErr.textContent = '';
    linkModalCell = null;
    // при отмене возвращаем фокус в редактор, чтобы можно было продолжить правку
    const session = inlineLinkSession;
    inlineLinkSession = null;
    if (session && session.input && document.contains(session.input)) {
      setTimeout(() => {
        try {
          session.input.focus();
          session.input.setSelectionRange(session.start, session.end);
        } catch { /* ignore */ }
      }, 0);
    }
  }

  async function submitLinkModal() {
    if (!linkModalCell) return;
    let url = linkUrl.value.trim();
    if (!url) {
      linkErr.textContent = 'Укажите адрес ссылки';
      linkUrl.focus();
      return;
    }
    if (!/^https?:\/\//i.test(url)) {
      if (/^[\w.-]+\.[a-zа-я]{2,}/i.test(url)) url = 'https://' + url;
      else {
        linkErr.textContent = 'Адрес должен начинаться с http:// или https://';
        linkUrl.focus();
        return;
      }
    }
    if (!/^https?:\/\/[^\s]+$/i.test(url)) {
      linkErr.textContent = 'Проверьте адрес — в нём есть пробелы или недопустимые символы';
      linkUrl.focus();
      return;
    }
    const label = linkLabel.value.trim();
    const value = buildLinkValue(url, label, linkShowUrl.checked);
    await applyCellValue(linkModalCell.rowId, linkModalCell.columnId, value);
    pushHistory({
      type: 'cells',
      changes: [{
        rowId: linkModalCell.rowId,
        columnId: linkModalCell.columnId,
        before: getCellRaw(rows.find((r) => r.id === linkModalCell.rowId) || { cells: [] }, linkModalCell.columnId),
        after: value,
      }],
    });
    closeLinkModal();
    showToast('Ссылка добавлена', 'success');
  }

  async function removeLinkFromModalCell() {
    if (!linkModalCell) return;
    const before = getCellRaw(rows.find((r) => r.id === linkModalCell.rowId) || { cells: [] }, linkModalCell.columnId);
    const parsed = parseLinkValue(before);
    const restored = parsed ? parsed.label : '';
    await applyCellValue(linkModalCell.rowId, linkModalCell.columnId, restored);
    pushHistory({
      type: 'cells',
      changes: [{ rowId: linkModalCell.rowId, columnId: linkModalCell.columnId, before, after: restored }],
    });
    closeLinkModal();
    showToast('Ссылка убрана, текст сохранён');
  }

  // Ctrl+K при редактировании: вставляем ссылку в текст редактора
  // Вставка ссылки в РЕДАКТИРУЕМУЮ ячейку:
  //  - выделен фрагмент -> оборачиваем только его: «Привет [мир](url)»
  //  - ничего не выделено -> вся ячейка становится ссылкой
  let inlineLinkSession = null; // { input, start, end }
  let inlineLinkSel = null;     // выделение, снятое ДО открытия окна

  function insertLinkIntoCell(input) {
    if (!input) {
      // ячейка не в режиме редактирования — открываем окно для выделенной ячейки
      openLinkModal();
      return;
    }
    const fullValue = input.value;
    let start, end;
    if (inlineLinkSel) {
      // используем выделение, снятое до того, как фокус ушёл в окно
      start = inlineLinkSel.start;
      end = inlineLinkSel.end;
      inlineLinkSel = null;
    } else {
      start = input.selectionStart ?? fullValue.length;
      end = input.selectionEnd ?? fullValue.length;
    }
    // ничего не выделено -> вся ячейка
    if (start === end) {
      const parsedWhole = parseLinkValue(fullValue);
      if (!parsedWhole) { start = 0; end = fullValue.length; }
    }
    const selectedText = fullValue.slice(start, end);

    inlineLinkSession = { input, start, end };

    const existing = parseLinkValue(selectedText.trim());
    linkUrl.value = existing ? existing.url : '';
    linkLabel.value = existing ? existing.label : selectedText.trim();
    linkShowUrl.checked = existing ? existing.showUrl : false;
    linkErr.textContent = '';
    linkModalCell = null;
    linkTargetHint.textContent = selectedText.trim()
      ? `Выделено «${selectedText.trim().length > 40 ? selectedText.trim().slice(0, 40) + '…' : selectedText.trim()}» — станет ссылкой`
      : 'Ссылкой станет вся ячейка.';
    linkRemoveBtn.classList.toggle('hidden', !existing);
    linkModal.classList.remove('hidden');

    // НЕ забираем фокус у редактора сразу — иначе сработает blur
    // и ячейка закроется вместе с выделением
    setTimeout(() => {
      try { linkUrl.focus(); linkUrl.select(); } catch { /* ignore */ }
    }, 30);
  }

  function commitInlineLink() {
    if (!inlineLinkSession) return false;
    const { input, start, end } = inlineLinkSession;

    let url = linkUrl.value.trim();
    if (!url) { linkErr.textContent = 'Укажите адрес ссылки'; return true; }
    if (!/^https?:\/\//i.test(url)) {
      if (/^[\w.-]+\.[a-zа-я]{2,}/i.test(url)) url = 'https://' + url;
      else { linkErr.textContent = 'Адрес должен начинаться с http:// или https://'; return true; }
    }

    const label = linkLabel.value.trim();
    const md = `[${label || url}](${url})`;
    const full = input.value;
    // заменяем ТОЛЬКО выделенный фрагмент, остальное сохраняем
    input.value = full.slice(0, start) + md + full.slice(end);

    const pos = start + md.length;
    inlineLinkSession = null;
    closeLinkModal();
    // возвращаем фокус и ставим курсор после вставки
    setTimeout(() => {
      if (input && document.contains(input)) {
        input.focus();
        try { input.setSelectionRange(pos, pos); } catch { /* ignore */ }
      }
    }, 0);
    return true;
  }

  function startCellEdit(td, rowId, columnId) {
    if (!canEditNow()) return;
    if (activeEdit && activeEdit.td === td) return;
    if (activeEdit) finishCellEdit(activeEdit, true);

    const col = columns.find((c) => c.id === columnId);
    let kind = columnKind(col);
    if (kind === 'weekday') {
      showToast('День недели вычисляется автоматически из даты', 'error');
      return;
    }

    const raw = getCellRaw(rows.find(r => r.id === rowId) || { cells: [] }, columnId);
    const original = raw ?? '';

    // если в «дате» лежит не дата или в «времени» диапазон — редактируем как обычный текст
    if (kind === 'date' && original && !parseDateValue(original)) kind = 'text';
    if (kind === 'time' && /[-–—]/.test(original)) kind = 'text';

    setFocusedCell(rowId, columnId, false);
    td.classList.add('editing');
    td.innerHTML = '';

    const editor = document.createElement('input');
    if (kind === 'date') {
      editor.type = 'date';
      editor.className = 'cell-input cell-input-date';
      editor.value = toIsoDate(original);
    } else if (kind === 'time') {
      // своё поле «ЧЧ:ММ» вместо input[type=time]:
      // нативный в узкой колонке обрезает минуты и показывает AM/PM
      editor.type = 'text';
      editor.className = 'cell-input cell-input-time';
      editor.value = normalizeTimeForInput(original);
      editor.maxLength = 5;
      editor.inputMode = 'numeric';
      editor.placeholder = 'ЧЧ:ММ';
      editor.autocomplete = 'off';
    } else {
      editor.type = 'text';
      editor.className = 'cell-input';
      editor.value = original;
    }

    td.appendChild(editor);
    editor.focus();
    if (editor.tagName === 'INPUT') {
      if (kind === 'date') {
        // для даты нативный календарь удобен — оставляем
        try { if (typeof editor.showPicker === 'function') editor.showPicker(); } catch { /* ignore */ }
      } else if (kind === 'time') {
        // ставим курсор в часы, выделяем — можно сразу печатать
        try { editor.setSelectionRange(0, editor.value.length); } catch { /* ignore */ }
      } else {
        editor.select();
      }
    }

    // автоформат времени: печатаешь «930» -> 09:30, «1430» -> 14:30
    if (kind === 'time') {
      editor.addEventListener('input', () => {
        const digits = editor.value.replace(/\D/g, '').slice(0, 4);
        if (!digits) { editor.value = ''; return; }
        let formatted;
        if (digits.length <= 2) {
          formatted = digits;
        } else {
          formatted = digits.slice(0, 2) + ':' + digits.slice(2);
        }
        if (editor.value !== formatted) editor.value = formatted;
      });
      // при уходе из поля добиваем до ЧЧ:ММ
      editor.addEventListener('blur', () => {
        const v = editor.value.trim();
        if (/^\d{1,2}$/.test(v)) {
          editor.value = String(Math.min(23, Number(v))).padStart(2, '0') + ':00';
        } else if (/^\d{1,2}:\d{1,2}$/.test(v)) {
          const [h, m] = v.split(':');
          editor.value = `${String(Math.min(23, Number(h))).padStart(2, '0')}:${String(Math.min(59, Number(m))).padStart(2, '0')}`;
        }
      });
    }

    activeEdit = { td, rowId, columnId, original, kind };

    editor.addEventListener('keydown', (e) => {
      if (editor.tagName === 'INPUT' && (kind === 'text' || kind === 'link') &&
          (e.ctrlKey || e.metaKey) && (e.key === 'k' || e.key === 'K')) {
        e.preventDefault();
        // запоминаем текущее выделение до открытия окна —
        // setSelectionRange вызываем синхронно, пока редактор в фокусе
        inlineLinkSel = {
          start: editor.selectionStart ?? 0,
          end: editor.selectionEnd ?? 0,
        };
        insertLinkIntoCell(editor);
        return;
      }
      if (e.key === 'Enter') {
        e.preventDefault();
        finishAndMove(activeEdit, e.shiftKey ? -1 : 1, 0);
      } else if (e.key === 'Tab') {
        e.preventDefault();
        finishAndMove(activeEdit, 0, e.shiftKey ? -1 : 1);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        cancelCellEdit();
      }
    });

    // пасхалка: слово «коч» в любой ячейке (только если включена кнопкой)
    if (editor.tagName === 'INPUT') {
      editor.addEventListener('input', () => {
        if (kocEnabled && KOC_TRIGGER.test(editor.value)) triggerKoc();
      });
    }

    // для даты/времени сохраняем сразу после выбора
    if (kind === 'date' || kind === 'time') {
      editor.addEventListener('change', () => {
        if (activeEdit && activeEdit.td === td) {
          finishCellEdit(activeEdit, false);
        }
      });
    }

    editor.addEventListener('blur', () => {
      // delay to allow click actions
      setTimeout(() => {
        // если открыто окно ссылки — не закрываем редактор, иначе потеряем выделение
        if (linkModal && !linkModal.classList.contains('hidden')) return;
        if (activeEdit && activeEdit.td === td) finishCellEdit(activeEdit, false);
      }, 0);
    });
  }

  function cancelCellEdit() {
    if (!activeEdit) return;
    const { td, rowId, columnId, original } = activeEdit;
    activeEdit = null;
    td.classList.remove('editing');
    const col = columns.find((c) => c.id === columnId);
    const row = rows.find((r) => r.id === rowId);
    td.innerHTML = col && row ? cellDisplayHtml(col, original, row) : renderCellValue(original);
    setFocusedCell(rowId, columnId, false);
    setTimeout(flushPendingReload, 50);
  }

  async function finishCellEdit(edit, silent) {
    const editor = edit.td.querySelector('.cell-input, .cell-select');
    if (!editor) { activeEdit = null; return; }
    let newValue = editor.value;
    if (edit.kind === 'date') newValue = editor.value ? fromIsoDate(editor.value) : '';
    else if (edit.kind === 'time') newValue = editor.value ? normalizeTimeForInput(editor.value) : '';
    const { td, rowId, columnId, original } = edit;
    activeEdit = null;
    td.classList.remove('editing');

    const col = columns.find((c) => c.id === columnId);
    const row = rows.find((r) => r.id === rowId);
    const display = (value) => (col && row ? cellDisplayHtml(col, value, row) : renderCellValue(value));

    if (newValue === original) {
      td.innerHTML = display(original);
      return;
    }

    // optimistic update
    setCellLocal(rowId, columnId, newValue);
    td.innerHTML = display(newValue);

    try {
      const r = await apiFetch(`${API}/api/cells`, {
        method: 'PUT',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ rowId, columnId, value: newValue }),
      });
      if (!r.ok) {
        const err = await r.json().catch(() => ({}));
        throw new Error(err.error || 'Ошибка сохранения');
      }
      // keep local value; re-render to update formulas/links consistently
      // but avoid full reload for speed
      refreshComputedDisplays();
      if (edit.kind === 'date') {
        await syncWeekdayForRow(rowId, newValue);
      }
      renderSummary();
      reflowRowsIfNeeded();
      pushHistory({
        type: 'cells',
        changes: [{ rowId, columnId, before: original, after: newValue }],
      });
      flushPendingReload();
    } catch (err) {
      setCellLocal(rowId, columnId, original);
      td.innerHTML = display(original);
      if (!silent) showToast(err.message || 'Ошибка сохранения', 'error');
      flushPendingReload();
    }
  }

  // Когда включена группировка по месяцам или сортировка, изменение значения
  // меняет порядок строк. Просто перерисовать ячейку недостаточно —
  // нужно перестроить тело таблицы, иначе строка остаётся в старой группе.
  function reflowRowsIfNeeded() {
    if (!groupByMonth && !sortState.columnId) return;
    // список месяцев в фильтре тоже зависит от данных
    renderMonthFilterOptions();
    renderBody();
    updateStats();
  }

  async function syncWeekdayForRow(rowId, dateRaw) {
    const wdCol = columns.find((c) => columnKind(c) === 'weekday');
    if (!wdCol) return;
    const wd = weekdayFromDate(dateRaw);
    setCellLocal(rowId, wdCol.id, wd);
    const td = gridBody.querySelector(`td[data-row-id="${rowId}"][data-col-id="${wdCol.id}"]`);
    if (td) td.innerHTML = wd ? escapeHtml(wd) : '<span class="cell-empty"></span>';
    try {
      await apiFetch(`${API}/api/cells`, {
        method: 'PUT',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ rowId, columnId: wdCol.id, value: wd }),
      });
    } catch { /* ignore */ }
  }

  // ---------- Focus / keyboard navigation ----------
  function setFocusedCell(rowId, columnId, scroll = true) {
    focusedCell = (rowId == null || columnId == null) ? null : { rowId, columnId };
    gridBody.querySelectorAll('td.cell-focused').forEach((td) => td.classList.remove('cell-focused'));
    if (!focusedCell) return;
    const td = gridBody.querySelector(`td[data-row-id="${rowId}"][data-col-id="${columnId}"]`);
    if (!td) return;
    td.classList.add('cell-focused');
    if (!td.hasAttribute('tabindex')) td.tabIndex = -1;
    try { td.focus({ preventScroll: true }); } catch { td.focus(); }
    if (!scroll) return;
    const wrapper = el('table-wrapper');
    const tdRect = td.getBoundingClientRect();
    const wrapRect = wrapper.getBoundingClientRect();
    if (tdRect.top < wrapRect.top + 40) wrapper.scrollTop -= (wrapRect.top + 40 - tdRect.top);
    else if (tdRect.bottom > wrapRect.bottom - 8) wrapper.scrollTop += (tdRect.bottom - wrapRect.bottom + 8);
    if (tdRect.left < wrapRect.left + 40) wrapper.scrollLeft -= (wrapRect.left + 40 - tdRect.left);
    else if (tdRect.right > wrapRect.right - 8) wrapper.scrollLeft += (tdRect.right - wrapRect.right + 8);
  }

  // ---------- Selection by mouse ----------
  // true, если в ячейке нет ничего, кроме одной ссылки
  function isWholeCellLink(td, anchor) {
    if (!td || !anchor) return false;
    const clone = td.cloneNode(true);
    const a = clone.querySelector('a.cell-link');
    if (!a) return false;
    a.remove();
    // остаётся только пробелы/пустые span'ы — значит ячейка «только ссылка»
    const rest = clone.textContent.replace(/\s+/g, '');
    return rest === '';
  }

  function onCellMouseDown(e, td, rowId, columnId) {
    if (e.button !== 0) return;
    if (e.target.closest('a')) return; // не мешаем переходить по ссылке
    if (activeEdit && activeEdit.td === td) return;

    // Ячейка целиком занята ссылкой: клик по пустому месту тоже должен открывать её,
    // иначе первый клик выделяет, второй открывает редактор с сырым [текст](url).
    const linkOnly = td.querySelector('a.cell-link');
    if (linkOnly && isWholeCellLink(td, linkOnly)) {
      // не начинаем выделение/редактирование — просто даём браузеру обработать клик
      return;
    }

    // завершаем редактирование другой ячейки до preventDefault
    const active = document.activeElement;
    if (active && active !== document.body && typeof active.blur === 'function') {
      try { active.blur(); } catch { /* ignore */ }
    }
    e.preventDefault();

    const alreadyFocused = Boolean(
      focusedCell && focusedCell.rowId === rowId && focusedCell.columnId === columnId
    );
    const extend = e.shiftKey && cellSelection;
    dragSelect = {
      startX: e.clientX,
      startY: e.clientY,
      moved: false,
      wasFocused: alreadyFocused,
      shift: e.shiftKey,
    };
    cellSelection = {
      anchorRowId: extend ? cellSelection.anchorRowId : rowId,
      anchorColId: extend ? cellSelection.anchorColId : columnId,
      focusRowId: rowId,
      focusColId: columnId,
    };
    setFocusedCell(rowId, columnId, false);
    paintSelection();

    document.addEventListener('mousemove', onCellMouseMove);
    document.addEventListener('mouseup', onCellMouseUp);
  }

  function onCellMouseMove(e) {
    if (!dragSelect) return;
    if (Math.abs(e.clientX - dragSelect.startX) > 4 || Math.abs(e.clientY - dragSelect.startY) > 4) {
      dragSelect.moved = true;
    }
    const element = document.elementFromPoint(e.clientX, e.clientY);
    const td = element && element.closest('td[data-row-id][data-col-id]');
    if (!td) return;
    const rowId = Number(td.dataset.rowId);
    const columnId = Number(td.dataset.colId);
    if (cellSelection && cellSelection.focusRowId === rowId && cellSelection.focusColId === columnId) return;
    cellSelection.focusRowId = rowId;
    cellSelection.focusColId = columnId;
    setFocusedCell(rowId, columnId, true);
    paintSelection();
  }

  function onCellMouseUp() {
    document.removeEventListener('mousemove', onCellMouseMove);
    document.removeEventListener('mouseup', onCellMouseUp);
    if (!dragSelect) return;
    const { moved, wasFocused, shift } = dragSelect;
    dragSelect = null;
    // один клик по ячейке сразу открывает редактор — не нужно кликать трижды.
    // Не срабатывает, если: тянули выделение, была клавиша Shift,
    // или это второй клик по уже открытому редактору.
    if (!moved && !shift && canEditNow() && focusedCell && !activeEdit) {
      const td = gridBody.querySelector(
        `td[data-row-id="${focusedCell.rowId}"][data-col-id="${focusedCell.columnId}"]`
      );
      if (td) {
        const col = columns.find((c) => c.id === focusedCell.columnId);
        // «день недели» не редактируется — не открываем на него редактор
        if (col && columnKind(col) !== 'weekday') {
          startCellEdit(td, focusedCell.rowId, focusedCell.columnId);
        }
      }
    }
    updateSelectionInfo();
  }

  function attachCellMouseHandlers(td, rowId, columnId) {
    td.addEventListener('mousedown', (e) => onCellMouseDown(e, td, rowId, columnId));
    td.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      closeColumnMenu();
      const row = rows.find((r) => r.id === rowId);
      const col = columns.find((c) => c.id === columnId);
      if (!row || !col) return;
      // выделяем ячейку, чтобы действия относились именно к ней
      setFocusedCell(rowId, columnId, false);
      cellSelection = {
        anchorRowId: rowId, anchorColId: columnId,
        focusRowId: rowId, focusColId: columnId,
      };
      paintSelection();
      openCellMenu(e.clientX, e.clientY, row, col, getCellRaw(row, columnId));
    });
  }
  function moveFocusFrom(rowId, columnId, dRow, dCol, startEdit = false) {
    const visible = getVisibleRows();
    let r = visible.findIndex((x) => x.id === rowId);
    let c = columns.findIndex((x) => x.id === columnId);
    if (r === -1 || c === -1) return;
    if (dRow) r = Math.max(0, Math.min(visible.length - 1, r + dRow));
    if (dCol) c = Math.max(0, Math.min(columns.length - 1, c + dCol));
    const nextRow = visible[r];
    const nextCol = columns[c];
    if (!nextRow || !nextCol) return;
    cellSelection = {
      anchorRowId: nextRow.id,
      anchorColId: nextCol.id,
      focusRowId: nextRow.id,
      focusColId: nextCol.id,
    };
    setFocusedCell(nextRow.id, nextCol.id, true);
    paintSelection();
    updateSelectionInfo();
    if (startEdit && canEditNow()) {
      const td = gridBody.querySelector(`td[data-row-id="${nextRow.id}"][data-col-id="${nextCol.id}"]`);
      if (td) startCellEdit(td, nextRow.id, nextCol.id);
    }
  }

  function finishAndMove(edit, dRow, dCol) {
    const { rowId, columnId } = edit;
    Promise.resolve(finishCellEdit(edit, false)).then(() => {
      moveFocusFrom(rowId, columnId, dRow, dCol, false);
    });
  }

  function startEditFocused() {
    if (!focusedCell || !canEditNow()) return;
    const td = gridBody.querySelector(`td[data-row-id="${focusedCell.rowId}"][data-col-id="${focusedCell.columnId}"]`);
    if (td) startCellEdit(td, focusedCell.rowId, focusedCell.columnId);
  }

  // ---------- Undo / redo ----------
  function pushHistory(entry) {
    undoStack.push(entry);
    if (undoStack.length > HISTORY_LIMIT) undoStack.shift();
    redoStack = [];
  }

  // Универсальная отменяемая команда: действия, не связанные с правкой ячеек
  // (автоширина, ресайз, объединение, форматирование), кладём в общий стек Ctrl+Z.
  function pushCommand(label, undoFn, redoFn) {
    pushHistory({ type: 'command', label, undo: undoFn, redo: redoFn });
  }

  async function applyCellValue(rowId, columnId, value) {
    setCellLocal(rowId, columnId, value);
    const td = gridBody.querySelector(`td[data-row-id="${rowId}"][data-col-id="${columnId}"]`);
    if (td) {
      const col = columns.find((c) => c.id === columnId);
      const row = rows.find((r) => r.id === rowId);
      td.innerHTML = col && row ? cellDisplayHtml(col, value, row) : renderCellValue(value);
    }
    try {
      await apiFetch(`${API}/api/cells`, {
        method: 'PUT',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ rowId, columnId, value }),
      });
    } catch { /* ignore */ }
  }

  async function applyHistoryEntry(entry, key) {
    if (entry.type === 'command') {
      const fn = key === 'before' ? entry.undo : entry.redo;
      if (typeof fn === 'function') await fn();
      return;
    }

    if (entry.type === 'row-delete') {
      if (key === 'before') {
        // «до» = строка существовала -> восстанавливаем
        await restoreDeletedRow(entry);
      } else {
        // «после» = строки нет -> удаляем снова
        await hardDeleteRow(entry.rowId);
      }
      return;
    }

    for (const ch of entry.changes) {
      await applyCellValue(ch.rowId, ch.columnId, ch[key]);
    }
    const dateCol = columns.find((c) => columnKind(c) === 'date');
    if (dateCol) {
      const rowIds = new Set(
        entry.changes.filter((ch) => ch.columnId === dateCol.id).map((ch) => ch.rowId)
      );
      for (const rowId of rowIds) {
        const row = rows.find((r) => r.id === rowId);
        if (row) await syncWeekdayForRow(rowId, getCellRaw(row, dateCol.id));
      }
    }
    refreshComputedDisplays();
    renderSummary();
    reflowRowsIfNeeded();
  }

  async function undo() {
    if (!canEditNow() || undoStack.length === 0) {
      showToast('Нечего отменять', 'error');
      return;
    }
    const entry = undoStack.pop();
    await applyHistoryEntry(entry, 'before');
    redoStack.push(entry);
    showToast(entry.label ? 'Отменено: ' + entry.label : 'Действие отменено');
  }

  async function redo() {
    if (!canEditNow() || redoStack.length === 0) {
      showToast('Нечего повторять', 'error');
      return;
    }
    const entry = redoStack.pop();
    await applyHistoryEntry(entry, 'after');
    undoStack.push(entry);
    showToast(entry.label ? 'Повторено: ' + entry.label : 'Действие повторено');
  }

  async function persistCellChanges(changes) {
    if (!changes.length) return 0;
    await Promise.all(changes.map(async (ch) => {
      try {
        await apiFetch(`${API}/api/cells`, {
          method: 'PUT',
          headers: authHeaders({ 'Content-Type': 'application/json' }),
          body: JSON.stringify({ rowId: ch.rowId, columnId: ch.columnId, value: ch.after }),
        });
      } catch { /* ignore */ }
    }));
    // пересчитываем день недели для строк, где изменилась дата
    const dateCol = columns.find((c) => columnKind(c) === 'date');
    if (dateCol) {
      const rowIds = new Set(
        changes.filter((ch) => ch.columnId === dateCol.id).map((ch) => ch.rowId)
      );
      for (const rowId of rowIds) {
        const row = rows.find((r) => r.id === rowId);
        if (row) await syncWeekdayForRow(rowId, getCellRaw(row, dateCol.id));
      }
    }
    pushHistory({ type: 'cells', changes });
    return changes.length;
  }

  async function clearFocusedCell() {
    if (!canEditNow()) return;
    const refs = getSelectedCellRefs();
    if (!refs.length) return;
    const changes = [];
    for (const ref of refs) {
      const col = columns.find((c) => c.id === ref.columnId);
      const row = rows.find((r) => r.id === ref.rowId);
      if (!col || !row || columnKind(col) === 'weekday') continue;
      const before = getCellRaw(row, col.id);
      if (before === '') continue;
      setCellLocal(row.id, col.id, '');
      changes.push({ rowId: row.id, columnId: col.id, before, after: '' });
    }
    if (!changes.length) {
      if (refs.length) showToast('Нечего очищать');
      return;
    }
    await persistCellChanges(changes);
    renderBody();
    updateStats();
    showToast(`Очищено ячеек: ${changes.length}`, 'success');
  }

  async function fillSelectedCells() {
    if (!canEditNow()) return;
    const value = selectionFillValue.value;
    if (value === '') {
      showToast('Введите значение для заполнения', 'error');
      return;
    }
    const refs = getSelectedCellRefs();
    if (!refs.length) {
      showToast('Сначала выделите ячейки', 'error');
      return;
    }
    const changes = [];
    for (const ref of refs) {
      const col = columns.find((c) => c.id === ref.columnId);
      const row = rows.find((r) => r.id === ref.rowId);
      if (!col || !row || columnKind(col) === 'weekday') continue;
      const before = getCellRaw(row, col.id);
      setCellLocal(row.id, col.id, value);
      changes.push({ rowId: row.id, columnId: col.id, before, after: value });
    }
    if (!changes.length) {
      showToast('В выделении нет ячеек для заполнения', 'error');
      return;
    }
    await persistCellChanges(changes);
    renderBody();
    updateStats();
    showToast(`Заполнено ячеек: ${changes.length}`, 'success');
  }

  async function writeTextToClipboard(text) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch { /* fallback ниже */ }
    try {
      const area = document.createElement('textarea');
      area.value = text;
      area.setAttribute('readonly', '');
      area.style.position = 'fixed';
      area.style.left = '-9999px';
      area.style.top = '0';
      document.body.appendChild(area);
      area.select();
      const ok = document.execCommand('copy');
      area.remove();
      return ok;
    } catch {
      return false;
    }
  }

  async function copySelectionToClipboard() {
    const text = rangeToTsv();
    if (!text) return;
    internalClipboard = text;
    const ok = await writeTextToClipboard(text);
    showToast(ok ? 'Скопировано' : 'Не удалось скопировать в буфер обмена', ok ? '' : 'error');
  }

  async function cutSelectionToClipboard() {
    if (!canEditNow()) return;
    const text = rangeToTsv();
    if (!text) return;
    internalClipboard = text;
    await writeTextToClipboard(text);
    await clearFocusedCell();
  }

  function rangeToTsv() {
    const b = selectionBounds();
    if (!b) {
      if (!focusedCell) return '';
      const row = rows.find((r) => r.id === focusedCell.rowId);
      const col = columns.find((c) => c.id === focusedCell.columnId);
      return row && col ? displayValueForCell(row, col) : '';
    }
    const lines = [];
    for (let r = b.r1; r <= b.r2; r++) {
      const vals = [];
      for (let c = b.c1; c <= b.c2; c++) {
        vals.push(displayValueForCell(b.visible[r], columns[c]));
      }
      lines.push(vals.join('\t'));
    }
    return lines.join('\n');
  }

  async function pasteMatrix(text) {
    if (!canEditNow()) return;
    const lines = String(text).replace(/\r/g, '').split('\n');
    if (lines.length && lines[lines.length - 1] === '') lines.pop();
    if (!lines.length) return;
    const matrix = lines.map((line) => line.split('\t'));
    const b = selectionBounds();
    const startRowId = b ? b.visible[b.r1].id : (focusedCell ? focusedCell.rowId : null);
    const startColId = b ? columns[b.c1].id : (focusedCell ? focusedCell.columnId : null);
    if (startRowId == null || startColId == null) return;
    const visible = getVisibleRows();
    const r0 = visible.findIndex((r) => r.id === startRowId);
    const c0 = columns.findIndex((c) => c.id === startColId);
    if (r0 === -1 || c0 === -1) return;
    const changes = [];
    for (let dr = 0; dr < matrix.length; dr++) {
      const row = visible[r0 + dr];
      if (!row) break;
      for (let dc = 0; dc < matrix[dr].length; dc++) {
        const col = columns[c0 + dc];
        if (!col) break;
        if (columnKind(col) === 'weekday') continue;
        const value = matrix[dr][dc];
        const before = getCellRaw(row, col.id);
        if (before === value) continue;
        setCellLocal(row.id, col.id, value);
        changes.push({ rowId: row.id, columnId: col.id, before, after: value });
      }
    }
    if (!changes.length) {
      showToast('Нет данных для вставки');
      return;
    }
    await persistCellChanges(changes);
    renderBody();
    updateStats();
    showToast(`Вставлено ячеек: ${changes.length}`, 'success');
  }

  // ---------- Row operations ----------
  async function duplicateRow(rowId) {
    if (!canEditNow() || !sheet) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/rows/${rowId}/duplicate`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: '{}',
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось дублировать строку');
      await loadSheet();
      showToast('Строка продублирована', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function insertRowBelow(rowId) {
    if (!canEditNow() || !sheet) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/rows/${rowId}/insert-below`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: '{}',
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось добавить строку');
      await loadSheet();
      showToast('Строка добавлена', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  // ---------- Контекстное меню ячейки ----------
  // Фильтр по значению (улучшение 1) + копирование строки как текста (улучшение 6)
  let openCellMenuEl = null;

  // активные фильтры по значению: [{ columnId, value }]
  let valueFilters = [];

  function closeCellMenu() {
    // не удаляем узел из DOM — он переиспользуется, просто прячем
    if (cellMenu) {
      cellMenu.classList.add('hidden');
      cellMenu.innerHTML = '';
    }
    openCellMenuEl = null;
  }

  function rowMatchesValueFilters(row) {
    if (!valueFilters.length) return true;
    return valueFilters.every((f) => {
      const raw = String(getCellRaw(row, f.columnId) ?? '').trim();
      const parsed = parseLinkValue(raw);
      const shown = parsed ? (parsed.label || parsed.url) : raw;
      // совпадение по сырому значению или по видимому тексту
      return raw.toLowerCase() === f.value.toLowerCase()
        || shown.trim().toLowerCase() === f.value.toLowerCase();
    });
  }

  function applyValueFilter(columnId, value, displayLabel) {
    if (!valueFilters.some((f) => f.columnId === columnId && f.value === value)) {
      valueFilters.push({ columnId, value, label: displayLabel || value });
    }
    renderChips();
    renderBody();
    updateStats();
  }

  function removeValueFilter(columnId, value) {
    valueFilters = valueFilters.filter((f) => !(f.columnId === columnId && f.value === value));
    renderChips();
    renderBody();
    updateStats();
  }

  function clearValueFilters() {
    valueFilters = [];
    renderChips();
    renderBody();
    updateStats();
  }

  function renderChips() {
    let host = el('filter-chips');
    if (!host) {
      host = document.createElement('div');
      host.id = 'filter-chips';
      host.className = 'filter-chips';
      const tb = document.querySelector('.toolbar-secondary');
      if (tb) tb.parentNode.insertBefore(host, tb.nextSibling);
    }
    if (!valueFilters.length) {
      host.innerHTML = '';
      host.classList.add('hidden');
      return;
    }
    host.classList.remove('hidden');
    host.innerHTML = '';
    valueFilters.forEach((f) => {
      const col = columns.find((c) => c.id === f.columnId);
      const chip = document.createElement('span');
      chip.className = 'filter-chip';
      const label = document.createElement('span');
      const shown = f.label || f.value;
      label.textContent = `${col ? col.name : '—'}: ${shown.length > 40 ? shown.slice(0, 40) + '…' : shown}`;
      const x = document.createElement('button');
      x.type = 'button';
      x.textContent = '×';
      x.title = 'Убрать фильтр';
      x.addEventListener('click', () => removeValueFilter(f.columnId, f.value));
      chip.appendChild(label);
      chip.appendChild(x);
      host.appendChild(chip);
    });
    const clear = document.createElement('button');
    clear.type = 'button';
    clear.className = 'btn btn-ghost btn-small';
    clear.textContent = 'Сбросить все';
    clear.addEventListener('click', clearValueFilters);
    host.appendChild(clear);
  }

  function rowToPlainText(row) {
    const dateCol = columns.find((c) => columnKind(c) === 'date');
    const dateRaw = dateCol ? getCellRaw(row, dateCol.id) : '';
    const parts = [];
    columns.forEach((col) => {
      if (columnKind(col) === 'weekday') return; // дублирует дату
      const text = displayValueForCell(row, col).trim();
      if (!text) return;
      const parsed = parseLinkValue(text);
      const shown = parsed ? (parsed.label || parsed.url) : text;
      parts.push(`${col.name}: ${shown}`);
    });
    return parts.join('\n');
  }

  async function copyRowAsText(rowId) {
    const row = rows.find((r) => r.id === rowId);
    if (!row) return;
    const text = rowToPlainText(row);
    if (!text) {
      showToast('Строка пустая — нечего копировать', 'error');
      return;
    }
    const ok = await writeTextToClipboard(text);
    showToast(ok ? 'Строка скопирована как текст' : 'Не удалось скопировать', ok ? 'success' : 'error');
  }

  function openCellMenu(x, y, row, col, rawValue) {
    closeCellMenu();
    if (!cellMenu) return;

    const items = [];
    const trimmed = String(rawValue ?? '').trim();
    const parsedForMenu = parseLinkValue(trimmed);
    // для показа в меню — текст ссылки, а не сырой markdown
    const displayValue = parsedForMenu ? (parsedForMenu.label || parsedForMenu.url) : trimmed;

    // 1) фильтр по значению
    if (displayValue) {
      const short = displayValue.length > 32 ? displayValue.slice(0, 32) + '…' : displayValue;
      items.push({
        label: `Только «${short}»`,
        icon: '⌕',
        action: () => applyValueFilter(col.id, trimmed, displayValue),
      });
    }

    // ссылка
    if (canEditNow() && columnKind(col) !== 'weekday') {
      items.push({
        label: parsedForMenu ? 'Изменить ссылку' : 'Присвоить ссылку',
        icon: '🔗',
        action: () => openLinkModal({ row, col }),
      });
    }

    // копирование строки как текста
    items.push({
      label: 'Скопировать строку как текст',
      icon: '⧉',
      action: () => copyRowAsText(row.id),
    });

    // фильтры по этому столбцу
    if (valueFilters.some((f) => f.columnId === col.id)) {
      items.push({
        label: 'Убрать фильтр по этому столбцу',
        icon: '×',
        action: () => {
          valueFilters = valueFilters.filter((f) => f.columnId !== col.id);
          renderChips();
          renderBody();
          updateStats();
        },
      });
    }

    if (canEditNow()) {
      items.push({ separator: true });
      items.push({
        label: 'Очистить ячейку',
        icon: '⌫',
        action: () => applyCellValue(row.id, col.id, ''),
      });
    }

    cellMenu.innerHTML = '';
    const title = document.createElement('div');
    title.className = 'cell-menu-title';
    title.textContent = col.name;
    cellMenu.appendChild(title);

    items.forEach((it) => {
      if (it.separator) {
        const sep = document.createElement('div');
        sep.className = 'cell-menu-sep';
        cellMenu.appendChild(sep);
        return;
      }
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'cell-menu-item' + (it.danger ? ' danger' : '');
      btn.setAttribute('role', 'menuitem');
      const ic = document.createElement('span');
      ic.className = 'cell-menu-icon';
      ic.textContent = it.icon || '';
      const tx = document.createElement('span');
      tx.textContent = it.label;
      btn.appendChild(ic);
      btn.appendChild(tx);
      btn.addEventListener('click', () => {
        closeCellMenu();
        it.action();
      });
      cellMenu.appendChild(btn);
    });

    cellMenu.classList.remove('hidden');
    cellMenu.style.left = '0px';
    cellMenu.style.top = '0px';
    // подгоняем, чтобы не вылезало за экран
    const r = cellMenu.getBoundingClientRect();
    const px = Math.min(x, window.innerWidth - r.width - 8);
    const py = Math.min(y, window.innerHeight - r.height - 8);
    cellMenu.style.left = Math.max(8, px) + 'px';
    cellMenu.style.top = Math.max(8, py) + 'px';
    openCellMenuEl = cellMenu;
  }

  // ---------- Column menu ----------
  let openColumnMenuEl = null;

  function closeColumnMenu() {
    if (openColumnMenuEl) {
      openColumnMenuEl.remove();
      openColumnMenuEl = null;
    }
  }

  function openColumnMenu(col, anchor) {
    closeColumnMenu();
    const menu = document.createElement('div');
    menu.className = 'column-menu';
    const rect = anchor.getBoundingClientRect();
    menu.style.top = (rect.bottom + 4) + 'px';
    menu.style.left = Math.max(8, Math.min(rect.left, window.innerWidth - 210)) + 'px';

    const fit = document.createElement('button');
    fit.type = 'button';
    fit.textContent = 'Ширина по содержимому';
    fit.addEventListener('click', () => {
      closeColumnMenu();
      autofitColumn(col);
    });

    const rename = document.createElement('button');
    rename.type = 'button';
    rename.textContent = 'Переименовать столбец';
    rename.addEventListener('click', () => {
      closeColumnMenu();
      renameColumn(col);
    });

    const del = document.createElement('button');
    del.type = 'button';
    del.className = 'menu-danger';
    del.textContent = 'Удалить столбец';
    del.addEventListener('click', () => {
      closeColumnMenu();
      deleteColumn(col);
    });

    menu.appendChild(fit);
    menu.appendChild(rename);
    menu.appendChild(del);
    document.body.appendChild(menu);
    openColumnMenuEl = menu;
  }

  async function renameColumn(col) {
    if (!canEditNow() || !sheet) return;
    const name = prompt('Новое название столбца:', col.name);
    if (!name || !name.trim() || name.trim() === col.name) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/columns/${col.id}`, {
        method: 'PATCH',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ name: name.trim() }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось переименовать столбец');
      await loadSheet();
      showToast('Столбец переименован', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function deleteColumn(col) {
    if (!canEditNow() || !sheet) return;
    if (columns.length <= 1) {
      showToast('Нельзя удалить последний столбец', 'error');
      return;
    }
    if (!confirm(`Удалить столбец «${col.name}» и все данные в нём?`)) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/columns/${col.id}`, {
        method: 'DELETE',
        headers: authHeaders(),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось удалить столбец');
      await loadSheet();
      showToast('Столбец удалён', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  function refreshComputedDisplays() {
    // update cells that show formulas (they may depend on changed cell)
    gridBody.querySelectorAll('td[data-row-id][data-col-id]').forEach((td) => {
      if (td.classList.contains('editing')) return;
      const rowId = Number(td.dataset.rowId);
      const colId = Number(td.dataset.colId);
      const row = rows.find(r => r.id === rowId);
      if (!row) return;
      const raw = getCellRaw(row, colId);
      if (typeof raw === 'string' && raw.startsWith('=')) {
        td.innerHTML = renderCellValue(raw);
      }
    });
    updateSelectionInfo();
  }

  // ---------- Data operations ----------
  async function loadSheet(sheetId) {
    try {
      const url = sheetId ? `${API}/api/sheets/${sheetId}` : `${API}/api/sheet`;
      const r = await apiFetch(url);
      if (!r.ok) throw new Error('Не удалось загрузить таблицу');
      const data = await r.json();
      sheet = { id: data.id, name: data.name, owner_id: data.owner_id };
      activeSheetId = data.id;
      columns = data.columns || [];
      rows = data.rows || [];
      merges = data.merges || [];
      colWidths = loadWidths();
      rowHeights = loadHeights();
      // Clean selected ids that no longer exist
      const rowIdSet = new Set(rows.map(r => r.id));
      selectedRowIds = new Set([...selectedRowIds].filter(id => rowIdSet.has(id)));
      cellSelection = null;
      dragSelect = null;
      render();
      renderSheetTabs();
    } catch (err) {
      console.error(err);
      showToast(err.message || 'Не удалось загрузить таблицу', 'error');
      statsEl.textContent = 'Ошибка загрузки данных';
    }
  }

  // ---------- Вкладки листов ----------
  let sheetList = [];

  async function loadSheetList() {
    try {
      const r = await apiFetch(`${API}/api/sheets`);
      if (!r.ok) return;
      sheetList = await r.json();
      renderSheetTabs();
    } catch { /* ignore */ }
  }

  function renderSheetTabs() {
    const host = el('sheet-tabs');
    if (!host) return;
    host.innerHTML = '';

    sheetList.forEach((s) => {
      const tab = document.createElement('button');
      tab.type = 'button';
      tab.className = 'sheet-tab' + (s.id === activeSheetId ? ' active' : '');
      tab.textContent = s.name;
      tab.title = s.name;
      tab.addEventListener('click', () => {
        if (s.id === activeSheetId) return;
        loadSheet(s.id);
      });
      // контекстное меню: переименовать/удалить
      tab.addEventListener('contextmenu', (e) => {
        e.preventDefault();
        if (!canEditNow()) return;
        openSheetTabMenu(s, e.clientX, e.clientY);
      });
      host.appendChild(tab);
    });

    if (canEditNow()) {
      const add = document.createElement('button');
      add.type = 'button';
      add.className = 'sheet-tab-add';
      add.textContent = '+';
      add.title = 'Добавить лист';
      add.addEventListener('click', createSheet);
      host.appendChild(add);
    }
  }

  async function createSheet() {
    const name = prompt('Название нового листа:', 'Лист ' + (sheetList.length + 1));
    if (!name || !name.trim()) return;
    try {
      const r = await apiFetch(`${API}/api/sheets`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ name: name.trim() }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось создать лист');
      await loadSheetList();
      await loadSheet(data.id);
      showToast('Лист создан', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  let openTabMenu = null;
  function openSheetTabMenu(s, x, y) {
    closeSheetTabMenu();
    const menu = document.createElement('div');
    menu.className = 'cell-menu';
    menu.style.position = 'fixed';

    const makeItem = (label, icon, danger, action) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'cell-menu-item' + (danger ? ' danger' : '');
      const ic = document.createElement('span');
      ic.className = 'cell-menu-icon';
      ic.textContent = icon;
      const tx = document.createElement('span');
      tx.textContent = label;
      b.appendChild(ic);
      b.appendChild(tx);
      b.addEventListener('click', () => { closeSheetTabMenu(); action(); });
      return b;
    };

    const title = document.createElement('div');
    title.className = 'cell-menu-title';
    title.textContent = s.name;
    menu.appendChild(title);

    menu.appendChild(makeItem('Переименовать', '✎', false, () => renameSheet(s)));
    menu.appendChild(makeItem('Дублировать лист', '⧉', false, () => duplicateSheet(s)));
    const sep = document.createElement('div');
    sep.className = 'cell-menu-sep';
    menu.appendChild(sep);
    menu.appendChild(makeItem('Удалить лист', '×', true, () => deleteSheet(s)));

    document.body.appendChild(menu);
    const r = menu.getBoundingClientRect();
    menu.style.left = Math.max(8, Math.min(x, window.innerWidth - r.width - 8)) + 'px';
    menu.style.top = Math.max(8, Math.min(y, window.innerHeight - r.height - 8)) + 'px';
    openTabMenu = menu;
  }

  function closeSheetTabMenu() {
    if (openTabMenu) { openTabMenu.remove(); openTabMenu = null; }
  }

  async function renameSheet(s) {
    const name = prompt('Новое название листа:', s.name);
    if (!name || !name.trim() || name.trim() === s.name) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${s.id}`, {
        method: 'PATCH',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ name: name.trim() }),
      });
      if (!r.ok) throw new Error('Не удалось переименовать');
      await loadSheetList();
      if (s.id === activeSheetId) { sheet.name = name.trim(); }
      showToast('Лист переименован', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function duplicateSheet(s) {
    try {
      const r = await apiFetch(`${API}/api/sheets/${s.id}/duplicate`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({}),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось скопировать');
      await loadSheetList();
      await loadSheet(data.id);
      showToast('Лист скопирован', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function deleteSheet(s) {
    if (sheetList.length <= 1) {
      showToast('Нельзя удалить единственный лист', 'error');
      return;
    }
    if (!confirm(`Удалить лист «${s.name}» со всеми данными?`)) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${s.id}`, {
        method: 'DELETE',
        headers: authHeaders(),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось удалить');
      await loadSheetList();
      if (s.id === activeSheetId && sheetList.length) {
        await loadSheet(sheetList[0].id);
      }
      showToast('Лист удалён');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function addRow() {
    if (!canEditNow() || !sheet) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/rows`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({}),
      });
      if (!r.ok) throw new Error('Не удалось добавить строку');
      await loadSheet();
      // scroll to bottom
      const wrapper = el('table-wrapper');
      wrapper.scrollTop = wrapper.scrollHeight;
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function addColumn() {
    if (!canEditNow() || !sheet) return;
    const name = prompt('Название нового столбца:');
    if (!name || !name.trim()) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/columns`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ name: name.trim() }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось добавить столбец');
      await loadSheet();
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function deleteRow(rowId) {
    if (!canEditNow() || !sheet) return;
    if (!confirm('Удалить строку?')) return;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/rows/${rowId}`, {
        method: 'DELETE',
        headers: authHeaders(),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось удалить строку');
      selectedRowIds.delete(rowId);
      await loadSheet();

      // сохраняем снимок для Ctrl+Z
      const snapshot = data.restore || { cells: [] };
      pushHistory({
        type: 'row-delete',
        rowId,
        cells: snapshot.cells || [],
        orderIndex: snapshot.order_index,
      });
      showToast('Строка удалена — Ctrl+Z чтобы вернуть');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function restoreDeletedRow(entry) {
    if (!canEditNow() || !sheet) return;
    const r = await apiFetch(`${API}/api/sheets/${sheet.id}/rows/${entry.rowId}/restore`, {
      method: 'POST',
      headers: authHeaders({ 'Content-Type': 'application/json' }),
      body: JSON.stringify({ cells: entry.cells || [] }),
    });
    const data = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(data.error || 'Не удалось восстановить строку');
    await loadSheet();
  }

  async function hardDeleteRow(rowId) {
    if (!canEditNow() || !sheet) return;
    try {
      await apiFetch(`${API}/api/sheets/${sheet.id}/rows/${rowId}`, {
        method: 'DELETE',
        headers: authHeaders(),
      });
      selectedRowIds.delete(rowId);
      await loadSheet();
      showToast('Строка удалена');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function deleteSelectedRows() {
    if (!canEditNow() || !sheet) return;
    const ids = [...selectedRowIds];
    if (ids.length === 0) {
      showToast('Сначала выберите строки', 'error');
      return;
    }
    if (!confirm(`Удалить выбранные строки (${ids.length})?`)) return;
    let okCount = 0;
    for (const id of ids) {
      try {
        const r = await apiFetch(`${API}/api/sheets/${sheet.id}/rows/${id}`, {
          method: 'DELETE',
          headers: authHeaders(),
        });
        if (r.ok) { okCount++; selectedRowIds.delete(id); }
      } catch { /* continue */ }
    }
    await loadSheet();
    showToast(`Удалено строк: ${okCount}`, 'success');
  }

  async function bulkApply() {
    if (!canEditNow() || !sheet) return;
    const ids = [...selectedRowIds];
    const colId = Number(bulkColumn.value);
    const value = bulkValue.value;
    if (ids.length === 0) { showToast('Сначала выберите строки', 'error'); return; }
    if (!colId) { showToast('Выберите столбец для заполнения', 'error'); return; }

    let ok = 0;
    const changes = [];
    for (const rowId of ids) {
      const row = rows.find((r) => r.id === rowId);
      if (!row) continue;
      const before = getCellRaw(row, colId);
      try {
        const r = await apiFetch(`${API}/api/cells`, {
          method: 'PUT',
          headers: authHeaders({ 'Content-Type': 'application/json' }),
          body: JSON.stringify({ rowId, columnId: colId, value }),
        });
        if (r.ok) {
          ok++;
          setCellLocal(rowId, colId, value);
          changes.push({ rowId, columnId: colId, before, after: value });
        }
      } catch { /* continue */ }
    }

    const col = columns.find((c) => c.id === colId);
    if (col && columnKind(col) === 'date') {
      for (const ch of changes) {
        await syncWeekdayForRow(ch.rowId, value);
      }
    }
    if (changes.length > 0) {
      pushHistory({ type: 'cells', changes });
    }
    render();
    showToast(`Обновлено ячеек: ${ok}`, 'success');
  }

  // ---------- Import / Export CSV ----------
  function csvEscape(value) {
    const s = String(value ?? '');
    if (/[;"\n\r]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
  }

  function exportCsv() {
    const visible = getVisibleRows();
    const header = columns.map(c => c.name);
    const dateCol = columns.find((c) => columnKind(c) === 'date');
    const lines = [];
    lines.push(header.map(csvEscape).join(';'));
    visible.forEach((row) => {
      const line = columns.map((col) => {
        const raw = getCellRaw(row, col.id);
        let val;
        if (columnKind(col) === 'weekday') {
          val = weekdayFromDate(dateCol ? getCellRaw(row, dateCol.id) : '');
        } else if (typeof raw === 'string' && raw.startsWith('=')) {
          val = String(evaluateFormula(raw));
        } else {
          val = String(raw ?? '');
        }
        return csvEscape(val);
      });
      lines.push(line.join(';'));
    });
    // BOM for Excel
    const bom = '\uFEFF';
    const blob = new Blob([bom + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const date = new Date();
    const stamp = `${date.getFullYear()}-${String(date.getMonth()+1).padStart(2,'0')}-${String(date.getDate()).padStart(2,'0')}`;
    a.href = url;
    a.download = `plan-meropriyatiy-${stamp}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast('CSV-файл сформирован', 'success');
  }

  function parseCsv(text) {
    // Simple CSV parser supporting ; and , and quotes
    const rows = [];
    let i = 0;
    let field = '';
    let row = [];
    let inQuotes = false;

    // detect delimiter by first line
    const firstLine = text.split(/\r?\n/)[0] || '';
    const semis = (firstLine.match(/;/g) || []).length;
    const commas = (firstLine.match(/,/g) || []).length;
    const delim = semis >= commas ? ';' : ',';

    while (i < text.length) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
          inQuotes = false; i++; continue;
        }
        field += ch; i++; continue;
      } else {
        if (ch === '"') { inQuotes = true; i++; continue; }
        if (ch === delim) { row.push(field); field = ''; i++; continue; }
        if (ch === '\n') {
          row.push(field); field = '';
          // skip empty trailing line
          if (!(row.length === 1 && row[0] === '')) rows.push(row);
          row = []; i++; continue;
        }
        if (ch === '\r') { i++; continue; }
        field += ch; i++; continue;
      }
    }
    // last field
    if (field.length > 0 || row.length > 0) {
      row.push(field);
      if (!(row.length === 1 && row[0] === '')) rows.push(row);
    }
    return rows;
  }

  async function importCsvFile(file) {
    if (!canEditNow() || !sheet) return;
    try {
      const text = await file.text();
      const parsed = parseCsv(text.replace(/^\uFEFF/, ''));
      if (parsed.length < 2) {
        showToast('В CSV нет данных для импорта', 'error');
        return;
      }
      const headers = parsed[0].map(h => String(h || '').trim());
      const dataRows = parsed.slice(1);

      if (!confirm(`Импортировать строки: ${dataRows.length}? Данные будут добавлены в таблицу.`)) return;

      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/import`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ headers, rows: dataRows }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Ошибка импорта');
      await loadSheet();
      showToast(`Импортировано строк: ${data.imported ?? 0}`, 'success');
    } catch (err) {
      showToast(err.message || 'Ошибка импорта', 'error');
    } finally {
      importFile.value = '';
    }
  }

  // ---------- Login modal ----------
  function openLogin() {
    loginErr.textContent = '';
    loginModal.classList.remove('hidden');
    loginUser.focus();
  }
  function closeLogin() {
    loginModal.classList.add('hidden');
    loginErr.textContent = '';
    loginPass.value = '';
  }

  async function doLogin() {
    const username = loginUser.value.trim();
    const password = loginPass.value;
    if (!username || !password) {
      loginErr.textContent = 'Введите логин и пароль';
      return;
    }
    loginSubmitBtn.disabled = true;
    loginErr.textContent = '';
    try {
      const r = await apiFetch(`${API}/api/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username, password }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) {
        loginErr.textContent = data.error || 'Неверный логин или пароль';
        return;
      }
      setAuth(data.token, data.user);
      closeLogin();
      render();
      showToast('Вход выполнен', 'success');
    } catch (err) {
      loginErr.textContent = 'Ошибка соединения с сервером';
    } finally {
      loginSubmitBtn.disabled = false;
    }
  }

  function doLogout() {
    setAuth('', null);
    selectedRowIds.clear();
    render();
    showToast('Вы вышли из режима редактирования');
  }

  // ---------- Форма заполнения строки ----------
  let rowFormTarget = null;   // rowId, в который пишем (null = создать новую)
  let rowFormInputs = [];     // { colId, kind, input }

  // поле формы под тип столбца
  function buildFieldForColumn(col) {
    const kind = columnKind(col);
    const wrap = document.createElement('div');
    wrap.className = 'row-form-field';

    const label = document.createElement('label');
    label.className = 'field-label';
    label.textContent = col.name;

    let input;

    if (kind === 'weekday') {
      // день недели считается из даты — только показываем
      input = document.createElement('input');
      input.type = 'text';
      input.className = 'input';
      input.readOnly = true;
      input.value = '';
      input.placeholder = 'вычисляется из даты';
      const tag = document.createElement('span');
      tag.className = 'auto-tag';
      tag.textContent = 'авто';
      label.appendChild(tag);
    } else if (kind === 'date') {
      input = document.createElement('input');
      input.type = 'date';
      input.className = 'input';
    } else if (kind === 'time') {
      input = document.createElement('input');
      input.type = 'text';
      input.className = 'input';
      input.placeholder = 'ЧЧ:ММ';
      input.maxLength = 5;
      input.inputMode = 'numeric';
      input.autocomplete = 'off';
      input.addEventListener('input', () => {
        const digits = input.value.replace(/\D/g, '').slice(0, 4);
        if (!digits) { input.value = ''; return; }
        const formatted = digits.length <= 2 ? digits : digits.slice(0, 2) + ':' + digits.slice(2);
        if (input.value !== formatted) input.value = formatted;
      });
    } else if (kind === 'link') {
      input = document.createElement('input');
      input.type = 'url';
      input.className = 'input';
      input.placeholder = 'https://…';
      input.autocomplete = 'off';
    } else {
      // длинный текст — textarea на всю ширину
      const longCol = /участник|описан|примеч|коммент|мероприят/i.test(col.name);
      if (longCol) {
        input = document.createElement('textarea');
        input.rows = 2;
        wrap.classList.add('wide');
      } else {
        input = document.createElement('input');
        input.type = 'text';
        input.className = 'input';
      }
      input.autocomplete = 'off';
    }

    label.htmlFor = 'rf-' + col.id;
    input.id = 'rf-' + col.id;
    wrap.appendChild(label);
    wrap.appendChild(input);

    return { wrap, input, kind };
  }

  function openRowForm() {
    if (!canEditNow() || !sheet) return;
    rowFormErr.textContent = '';
    rowFormFields.innerHTML = '';
    rowFormInputs = [];

    // куда писать: в последнюю пустую строку, если она есть, иначе создаём новую
    const visible = getVisibleRows();
    const last = visible.length ? visible[visible.length - 1] : null;
    const lastIsEmpty = last
      ? columns.every((c) => !String(getCellRaw(last, c.id) ?? '').trim())
      : false;

    if (last && lastIsEmpty) {
      rowFormTarget = last.id;
      rowFormHint.textContent =
        `Данные попадут в последнюю строку (№${visible.length}) — она пустая.`;
    } else {
      rowFormTarget = null;
      rowFormHint.textContent =
        'Будет создана новая строка в конце таблицы.';
    }

    columns.forEach((col) => {
      const { wrap, input, kind } = buildFieldForColumn(col);
      rowFormFields.appendChild(wrap);
      rowFormInputs.push({ colId: col.id, kind, input, name: col.name });

      // подставляем текущее значение, если пишем в существующую строку
      if (rowFormTarget) {
        const raw = String(getCellRaw(rows.find((r) => r.id === rowFormTarget) || { cells: [] }, col.id) ?? '');
        if (kind === 'date') input.value = toIsoDate(raw);
        else if (kind === 'weekday') input.value = weekdayFromDate(getCellRaw(rows.find((r) => r.id === rowFormTarget) || { cells: [] }, (columns.find((c) => columnKind(c) === 'date') || {}).id)) || '';
        else if (kind === 'time') input.value = normalizeTimeForInput(raw);
        else input.value = raw;
      }
    });

    syncWeekdayPreview();
    rowFormModal.classList.remove('hidden');
    const first = rowFormInputs.find((f) => f.kind !== 'weekday' && !f.input.readOnly);
    if (first) setTimeout(() => first.input.focus(), 40);
  }

  // живой пересчёт дня недели при выборе даты
  function syncWeekdayPreview() {
    const dateField = rowFormInputs.find((f) => f.kind === 'date');
    const wdField = rowFormInputs.find((f) => f.kind === 'weekday');
    if (!dateField || !wdField) return;
    const raw = dateField.input.value; // ISO из input[type=date]
    const ru = raw ? fromIsoDate(raw) : '';
    wdField.input.value = ru ? weekdayFromDate(ru) : '';
  }

  function closeRowForm() {
    setTimeout(flushPendingReload, 50);
    rowFormModal.classList.add('hidden');
    rowFormErr.textContent = '';
    rowFormFields.innerHTML = '';
    rowFormInputs = [];
    rowFormTarget = null;
  }

  async function submitRowForm() {
    if (!canEditNow() || !sheet) return;
    rowFormErr.textContent = '';

    // собираем значения
    const values = [];
    for (const f of rowFormInputs) {
      if (f.kind === 'weekday') continue; // пересчитывается из даты
      let v = String(f.input.value ?? '').trim();
      if (f.kind === 'time' && v) {
        if (/^\d{1,2}$/.test(v)) v = String(Math.min(23, Number(v))).padStart(2, '0') + ':00';
        else if (/^\d{1,2}:\d{1,2}$/.test(v)) {
          const [h, m] = v.split(':');
          v = String(Math.min(23, Number(h))).padStart(2, '0') + ':' + String(Math.min(59, Number(m))).padStart(2, '0');
        }
      }
      if (f.kind === 'date' && v) v = fromIsoDate(v); // ISO -> DD.MM.YYYY
      if (f.kind === 'link' && v && !/^https?:\/\//i.test(v)) {
        if (/^[\w.-]+\.[a-zа-я]{2,}/i.test(v)) v = 'https://' + v;
      }
      if (v) values.push({ columnId: f.colId, value: v });
    }

    // обязательные поля: дата и мероприятие
    const dateCol = columns.find((c) => columnKind(c) === 'date');
    const hasDate = dateCol ? values.some((v) => v.columnId === dateCol.id) : true;
    const titleCol = columns.find((c) => /мероприят/i.test(c.name));
    const hasTitle = titleCol ? values.some((v) => v.columnId === titleCol.id) : true;
    if (!hasDate) {
      rowFormErr.textContent = 'Укажите дату мероприятия';
      return;
    }
    if (!hasTitle) {
      rowFormErr.textContent = 'Укажите название мероприятия';
      return;
    }

    rowFormSubmitBtn.disabled = true;
    const oldLabel = rowFormSubmitBtn.textContent;
    rowFormSubmitBtn.textContent = 'Сохраняю…';

    try {
      let rowId = rowFormTarget;

      // создаём новую строку, только если писать некуда
      if (!rowId) {
        const r = await apiFetch(API + '/api/sheets/' + sheet.id + '/rows', {
          method: 'POST',
          headers: authHeaders({ 'Content-Type': 'application/json' }),
          body: JSON.stringify({}),
        });
        const data = await r.json().catch(() => ({}));
        if (!r.ok) throw new Error(data.error || 'Не удалось создать строку');
        rowId = data.id;
      }

      // пишем значения
      let ok = 0;
      for (const v of values) {
        const r = await apiFetch(API + '/api/cells', {
          method: 'PUT',
          headers: authHeaders({ 'Content-Type': 'application/json' }),
          body: JSON.stringify({ rowId, columnId: v.columnId, value: v.value }),
        });
        if (r.ok) ok++;
      }

      // день недели пересчитываем на сервере через обычный путь
      if (dateCol) {
        const dateVal = values.find((v) => v.columnId === dateCol.id);
        const wdCol = columns.find((c) => columnKind(c) === 'weekday');
        if (dateVal && wdCol) {
          const wd = weekdayFromDate(dateVal.value);
          await apiFetch(API + '/api/cells', {
            method: 'PUT',
            headers: authHeaders({ 'Content-Type': 'application/json' }),
            body: JSON.stringify({ rowId, columnId: wdCol.id, value: wd }),
          });
        }
      }

      closeRowForm();
      await loadSheet();
      showToast('Строка заполнена — ' + ok + ' ' + pluralRu(ok, 'поле', 'поля', 'полей'), 'success');

      // прокручиваем к созданной строке
      const tr = gridBody.querySelector('tr[data-row-id="' + rowId + '"]');
      if (tr) tr.scrollIntoView({ block: 'center', behavior: 'smooth' });
    } catch (err) {
      rowFormErr.textContent = err.message;
    } finally {
      rowFormSubmitBtn.disabled = false;
      rowFormSubmitBtn.textContent = oldLabel;
    }
  }

  // ---------- История изменений ----------
  const ACTION_META = {
    cell: { icon: '✎', label: 'Правка ячейки' },
    row_add: { icon: '＋', label: 'Добавлена строка' },
    row_delete: { icon: '×', label: 'Удалена строка' },
    col_add: { icon: '＋', label: 'Добавлен столбец' },
    col_delete: { icon: '×', label: 'Удалён столбец' },
    col_rename: { icon: '✎', label: 'Переименован столбец' },
    revert: { icon: '↶', label: 'Откат изменения' },
  };

  // цвет автора — стабильный для одного и того же логина
  function authorColor(username) {
    const palette = [
      '#1a5a96', '#b4302a', '#1f7a55', '#8a4b1f', '#5b3fb8',
      '#0e7490', '#a3271f', '#4d7c0f', '#9333ea', '#b45309',
    ];
    const s = String(username || '');
    let h = 0;
    for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) >>> 0;
    return palette[h % palette.length];
  }

  function authorTint(username) {
    const c = authorColor(username);
    // очень мягкий фон того же оттенка
    const r = parseInt(c.slice(1, 3), 16);
    const g = parseInt(c.slice(3, 5), 16);
    const b = parseInt(c.slice(5, 7), 16);
    const mix = (v) => Math.round(v + (255 - v) * 0.9);
    return `rgb(${mix(r)}, ${mix(g)}, ${mix(b)})`;
  }

  function openHistoryPanel() {
    if (!canEditNow()) return;
    historyPanel.classList.remove('hidden');
    document.body.classList.add('history-open');
    loadHistory();
  }

  function closeHistoryPanel() {
    historyPanel.classList.add('hidden');
    document.body.classList.remove('history-open');
    activeHistoryEntry = null;
    clearHistoryHighlight();
  }

  // снять подсветку со всех ячеек
  function clearHistoryHighlight() {
    gridBody.querySelectorAll('td.history-hit, td.history-flash')
      .forEach((td) => td.classList.remove('history-hit', 'history-flash'));
    gridBody.querySelectorAll('tr.history-row-hit').forEach((tr) => tr.classList.remove('history-row-hit'));
    gridHead.querySelectorAll('th.history-col-hit').forEach((th) => th.classList.remove('history-col-hit'));
    if (historyBadge) historyBadge.classList.add('hidden');
    historyListEl.querySelectorAll('.history-row.active').forEach((r) => r.classList.remove('active'));
  }

  // подпись должна следовать за ячейкой при прокрутке
  function keepBadgeAligned() {
    if (historyBadge && !historyBadge.classList.contains('hidden') && historyBadge._place) {
      historyBadge._place();
    }
  }
  window.addEventListener('scroll', keepBadgeAligned, { passive: true });
  if (el('table-wrapper')) el('table-wrapper').addEventListener('scroll', keepBadgeAligned, { passive: true });
  window.addEventListener('resize', keepBadgeAligned);

  // после перерисовки таблицы возвращаем подсветку выбранной записи
  function restoreHistoryHighlight() {
    if (!activeHistoryEntry) return;
    if (!historyPanel || historyPanel.classList.contains('hidden')) return;
    const rowEl = historyListEl.querySelector(`.history-row[data-history-id="${activeHistoryEntry.id}"]`);
    highlightHistoryEntry(activeHistoryEntry, rowEl);
  }

  function setAuthorVars(el, username) {
    el.style.setProperty('--author-color', authorColor(username));
    el.style.setProperty('--author-tint', authorTint(username));
  }

  function showHistoryBadge(targetEl, h) {
    if (!historyBadge || !targetEl) return;
    const r = targetEl.getBoundingClientRect();
    historyBadge.style.setProperty('--author-color', authorColor(h.username));
    historyBadge.innerHTML = '';
    const name = document.createElement('span');
    name.textContent = h.username;
    const time = document.createElement('span');
    time.className = 'hb-time';
    time.textContent = ' · ' + fmtDateTime(h.createdAt);
    historyBadge.appendChild(name);
    historyBadge.appendChild(time);

    historyBadge.classList.remove('hidden');

    const place = () => {
      if (!historyBadge || historyBadge.classList.contains('hidden')) return;
      const rr = targetEl.getBoundingClientRect();
      const br = historyBadge.getBoundingClientRect();
      let left = rr.left + 4;
      if (left + br.width > window.innerWidth - 8) left = window.innerWidth - br.width - 8;
      // если ячейка выше видимой области — ставим подпись под ней
      const above = rr.top - br.height - 8;
      const top = above >= 8 ? above : Math.min(window.innerHeight - br.height - 8, rr.bottom + 8);
      historyBadge.style.left = Math.max(8, left) + 'px';
      historyBadge.style.top = Math.max(8, top) + 'px';
    };

    place();
    // пересчитываем после плавной прокрутки и ресайза
    requestAnimationFrame(place);
    setTimeout(place, 180);
    setTimeout(place, 420);
    historyBadge._place = place;
  }

  // подсветить ячейку/строку/столбец, к которым относится запись
  let activeHistoryEntry = null;

  function highlightHistoryEntry(h, rowEl) {
    clearHistoryHighlight();
    activeHistoryEntry = h;
    if (rowEl) rowEl.classList.add('active');

    if (!h || !sheet) return;

    const scrollTo = (node) => {
      if (!node) return;
      const wrapper = document.getElementById('table-wrapper');
      if (!wrapper) return;

      // 1) сначала прокручиваем саму таблицу к ячейке
      const er = node.getBoundingClientRect();
      const wr = wrapper.getBoundingClientRect();
      if (er.top < wr.top + 44) wrapper.scrollTop -= (wr.top + 44 - er.top);
      else if (er.bottom > wr.bottom - 8) wrapper.scrollTop += (er.bottom - wr.bottom + 8);
      if (er.left < wr.left + 44) wrapper.scrollLeft -= (wr.left + 44 - er.left);
      else if (er.right > wr.right - 8) wrapper.scrollLeft += (er.right - wr.right + 8);

      // 2) потом прокручиваем страницу, если таблица целиком ниже экрана
      const er2 = node.getBoundingClientRect();
      if (er2.top < 64) {
        window.scrollBy({ top: er2.top - 88, behavior: 'smooth' });
      } else if (er2.bottom > window.innerHeight - 16) {
        window.scrollBy({ top: er2.bottom - window.innerHeight + 40, behavior: 'smooth' });
      }
    };

    const before = h.before || {};
    const after = h.after || {};

    if (h.action === 'cell') {
      const rowId = before.rowId ?? after.rowId;
      const colId = before.columnId ?? after.columnId;
      const td = gridBody.querySelector(`td[data-row-id="${rowId}"][data-col-id="${colId}"]`);
      if (td) {
        setAuthorVars(td, h.username);
        td.classList.add('history-hit', 'history-flash');
        scrollTo(td);
        showHistoryBadge(td, h);
      }
      return;
    }

    if (h.action === 'row_add' || h.action === 'row_delete') {
      const rowId = (h.action === 'row_delete' ? before.rowId : after.rowId);
      const tr = gridBody.querySelector(`tr[data-row-id="${rowId}"]`);
      if (tr) {
        setAuthorVars(tr, h.username);
        tr.classList.add('history-row-hit');
        scrollTo(tr);
        showHistoryBadge(tr, h);
      } else if (h.action === 'row_delete') {
        // строки уже нет — показываем бейдж у заголовка таблицы
        showHistoryBadge(gridHead, h);
      }
      return;
    }

    if (h.action === 'col_add' || h.action === 'col_delete' || h.action === 'col_rename') {
      const colId = (h.action === 'col_add' ? after.columnId : before.columnId);
      const th = gridHead.querySelector(`th[data-col-id="${colId}"]`);
      if (th) {
        setAuthorVars(th, h.username);
        th.classList.add('history-col-hit');
        scrollTo(th);
        showHistoryBadge(th, h);
      } else {
        showHistoryBadge(gridHead, h);
      }
      return;
    }

    // откат и прочее — просто бейдж у шапки
    showHistoryBadge(gridHead, h);
  }

  function fmtDateTime(sqlDate) {
    // SQLite: 'YYYY-MM-DD HH:MM:SS' в UTC
    if (!sqlDate) return '';
    const iso = String(sqlDate).replace(' ', 'T') + 'Z';
    const d = new Date(iso);
    if (isNaN(d.getTime())) return String(sqlDate);
    const dd = String(d.getDate()).padStart(2, '0');
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const hh = String(d.getHours()).padStart(2, '0');
    const mi = String(d.getMinutes()).padStart(2, '0');
    return `${dd}.${mm}.${d.getFullYear()} ${hh}:${mi}`;
  }

  function shortValue(v) {
    const s = String(v ?? '').replace(/\n/g, ' ');
    if (!s) return '— пусто —';
    return s.length > 60 ? s.slice(0, 60) + '…' : s;
  }

  function historyRowTitle(h) {
    const before = h.before || {};
    const after = h.after || {};
    const colName = (id) => {
      const c = columns.find((x) => x.id === id);
      return c ? c.name : 'столбец ' + id;
    };
    const rowNum = (id) => {
      const idx = rows.findIndex((r) => r.id === id);
      return idx >= 0 ? `строка ${idx + 1}` : `строка #${id}`;
    };

    switch (h.action) {
      case 'cell':
        return `«${colName(before.columnId ?? after.columnId)}», ${rowNum(before.rowId ?? after.rowId)}`;
      case 'row_add':
        return `Строка ${rows.findIndex((r) => r.id === after.rowId) + 1 || '#' + after.rowId} добавлена`;
      case 'row_delete':
        return `Строка #${before.rowId} удалена`;
      case 'col_add':
        return `Столбец «${after.name || ''}» добавлен`;
      case 'col_delete':
        return `Столбец «${before.name || ''}» удалён`;
      case 'col_rename':
        return `Столбец «${before.name || ''}» → «${after.name || ''}»`;
      case 'revert':
        return `Отменено изменение #${before.revertedId} (${ACTION_META[before.action]?.label || before.action})`;
      default:
        return h.action;
    }
  }

  async function loadHistory() {
    if (!historyListEl || !sheet) return;
    historyListEl.innerHTML = '<div class="history-empty">Загрузка…</div>';
    try {
      const q = historyMine && historyMine.checked ? '&mine=1' : '';
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/history?limit=200${q}`, {
        headers: authHeaders(),
      });
      const list = await r.json().catch(() => []);
      if (!r.ok) throw new Error(list.error || 'Не удалось загрузить историю');
      renderHistory(Array.isArray(list) ? list : []);
    } catch (err) {
      historyListEl.innerHTML = `<div class="history-empty">${escapeHtml(err.message)}</div>`;
    }
  }

  // Группировка истории в сессии: один автор + близкие по времени правки
  const GROUP_GAP_MS = 5 * 60 * 1000; // 5 минут между правками = одна сессия

  function parseSqlDate(sql) {
    if (!sql) return 0;
    const d = new Date(String(sql).replace(' ', 'T') + 'Z');
    return isNaN(d.getTime()) ? 0 : d.getTime();
  }

  function buildHistoryGroups(list) {
    const groups = [];
    let current = null;

    list.forEach((h) => {
      const ts = parseSqlDate(h.createdAt);
      // откаты всегда отдельной строкой
      if (h.action === 'revert') {
        current = null;
        groups.push({ type: 'single', entry: h });
        return;
      }
      if (current && current.username === h.username && Math.abs(current.lastTs - ts) <= GROUP_GAP_MS) {
        current.items.push(h);
        current.lastTs = ts;
      } else {
        current = {
          type: 'group',
          username: h.username,
          firstTs: ts,
          lastTs: ts,
          items: [h],
        };
        groups.push(current);
      }
    });

    return groups;
  }

  function groupSummary(g) {
    const counts = {};
    g.items.forEach((h) => { counts[h.action] = (counts[h.action] || 0) + 1; });
    const parts = [];
    if (counts.cell) parts.push(counts.cell + ' ' + pluralRu(counts.cell, 'правка', 'правки', 'правок') + ' ячеек');
    if (counts.row_add) parts.push('+' + counts.row_add + ' ' + pluralRu(counts.row_add, 'строка', 'строки', 'строк'));
    if (counts.row_delete) parts.push('−' + counts.row_delete + ' ' + pluralRu(counts.row_delete, 'строка', 'строки', 'строк'));
    if (counts.col_add) parts.push('+' + counts.col_add + ' ' + pluralRu(counts.col_add, 'столбец', 'столбца', 'столбцов'));
    if (counts.col_delete) parts.push('−' + counts.col_delete + ' ' + pluralRu(counts.col_delete, 'столбец', 'столбца', 'столбцов'));
    if (counts.col_rename) parts.push(counts.col_rename + ' ' + pluralRu(counts.col_rename, 'переименование', 'переименования', 'переименований'));
    return parts.join(' · ') || (g.items.length + ' изменений');
  }

  function renderHistory(list) {
    historyListEl.innerHTML = '';
    if (!list.length) {
      historyListEl.innerHTML = '<div class="history-empty">Изменений пока не было</div>';
      return;
    }

    const groups = buildHistoryGroups(list);

    groups.forEach((g) => {
      if (g.type === 'single') {
        renderHistoryItem(g.entry, null, true);
        return;
      }
      // одиночное изменение незачем прятать в аккордеон
      if (g.items.length === 1) {
        renderHistoryItem(g.items[0], null, true);
        return;
      }

      const wrap = document.createElement('div');
      wrap.className = 'history-group';
      setAuthorVars(wrap, g.username);

      const head = document.createElement('div');
      head.className = 'history-group-head';

      const dot = document.createElement('div');
      dot.className = 'history-dot';

      const info = document.createElement('div');
      info.className = 'history-body';

      const title = document.createElement('div');
      title.className = 'history-title-line';
      const authorSpan = document.createElement('span');
      authorSpan.className = 'history-author';
      authorSpan.textContent = g.username;
      title.appendChild(authorSpan);
      title.appendChild(document.createTextNode(' — сессия правок'));

      const summary = document.createElement('div');
      summary.className = 'history-meta';
      summary.textContent = groupSummary(g) + ' · ' + fmtDateTime(g.items[g.items.length - 1].createdAt);

      info.appendChild(title);
      info.appendChild(summary);

      const actions = document.createElement('div');
      actions.className = 'history-group-actions';

      const toggle = document.createElement('button');
      toggle.type = 'button';
      toggle.className = 'history-toggle';
      toggle.textContent = '▸';
      toggle.title = 'Показать все правки сессии';

      const undoAll = document.createElement('button');
      undoAll.type = 'button';
      undoAll.className = 'history-undo';
      undoAll.textContent = 'Отменить всё';
      undoAll.disabled = !g.items.some((h) => !h.reverted);
      undoAll.addEventListener('click', (e) => {
        e.stopPropagation();
        revertGroup(g.items, undoAll);
      });

      actions.appendChild(toggle);
      actions.appendChild(undoAll);

      head.appendChild(dot);
      head.appendChild(info);
      head.appendChild(actions);

      const body = document.createElement('div');
      body.className = 'history-group-body hidden';

      g.items.forEach((h) => renderHistoryItem(h, body, false));

      const setOpen = (open) => {
        body.classList.toggle('hidden', !open);
        wrap.classList.toggle('open', open);
        toggle.textContent = open ? '▾' : '▸';
      };
      head.addEventListener('click', () => setOpen(body.classList.contains('hidden')));
      toggle.addEventListener('click', (e) => {
        e.stopPropagation();
        setOpen(body.classList.contains('hidden'));
      });

      wrap.appendChild(head);
      wrap.appendChild(body);
      historyListEl.appendChild(wrap);
    });
  }

  function renderHistoryItem(h, container, standalone) {
    const meta = ACTION_META[h.action] || { icon: '•', label: h.action };
    const row = document.createElement('div');
    row.className = 'history-row' + (h.reverted ? ' reverted' : '') + (standalone ? '' : ' in-group');
    setAuthorVars(row, h.username);
    row.dataset.historyId = String(h.id);

    const dot = document.createElement('div');
    dot.className = 'history-dot';

    const body = document.createElement('div');
    body.className = 'history-body';

    const title = document.createElement('div');
    title.className = 'history-title-line';
    title.textContent = historyRowTitle(h);

    const metaLine = document.createElement('div');
    metaLine.className = 'history-meta';
    const authorSpan = document.createElement('span');
    authorSpan.className = 'history-author';
    authorSpan.textContent = h.username;
    metaLine.appendChild(authorSpan);
    metaLine.appendChild(document.createTextNode(
      ' · ' + meta.label + ' · ' + fmtDateTime(h.createdAt) + (h.reverted ? ' · отменено' : '')
    ));

    body.appendChild(title);
    body.appendChild(metaLine);

    if (h.action === 'cell' && (h.before || h.after)) {
      const vals = document.createElement('div');
      vals.className = 'history-values';
      vals.innerHTML =
        '<b>было:</b> ' + escapeHtml(shortValue(h.before && h.before.value)) + '<br>' +
        '<b>стало:</b> ' + escapeHtml(shortValue(h.after && h.after.value));
      body.appendChild(vals);
    }

    const undo = document.createElement('button');
    undo.type = 'button';
    undo.className = 'history-undo';
    undo.textContent = 'Отменить';
    undo.disabled = h.reverted || h.action === 'revert';
    if (h.reverted) undo.title = 'Уже отменено';
    undo.addEventListener('click', (e) => {
      e.stopPropagation();
      revertHistory(h.id, undo);
    });

    row.addEventListener('click', (e) => {
      e.stopPropagation();
      highlightHistoryEntry(h, row);
    });

    row.appendChild(dot);
    row.appendChild(body);
    row.appendChild(undo);
    (container || historyListEl).appendChild(row);
  }

  async function revertGroup(items, btn) {
    const ids = items.filter((h) => !h.reverted).map((h) => h.id);
    if (!ids.length) return;
    const n = ids.length;
    if (!confirm('Отменить ' + n + ' ' + pluralRu(n, 'изменение', 'изменения', 'изменений') + ' этой сессии?')) return;
    btn.disabled = true;
    const old = btn.textContent;
    btn.textContent = '…';
    try {
      const r = await apiFetch(API + '/api/history/revert-group', {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ ids }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось откатить');
      showToast('Отменено изменений: ' + data.reverted, 'success');
      clearHistoryHighlight();
      await loadSheet();
      await loadHistory();
    } catch (err) {
      showToast(err.message, 'error');
      btn.disabled = false;
      btn.textContent = old;
    }
  }


  async function revertHistory(id, btn) {
    if (!confirm('Откатить это изменение? Данные вернутся к предыдущему состоянию.')) return;
    btn.disabled = true;
    btn.textContent = '…';
    try {
      const r = await apiFetch(`${API}/api/history/${id}/revert`, {
        method: 'POST',
        headers: authHeaders(),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось откатить');
      showToast('Изменение отменено', 'success');
      clearHistoryHighlight();
      await loadSheet();
      await loadHistory();
    } catch (err) {
      showToast(err.message, 'error');
      btn.disabled = false;
      btn.textContent = 'Отменить';
    }
  }

  // ---------- Управление доступом ----------
  const ROLE_LABELS = { admin: 'Администратор', editor: 'Редактор', viewer: 'Только чтение' };

  function openUsersModal() {
    if (!isAdminNow()) {
      showToast('Управление доступом доступно только администратору', 'error');
      return;
    }
    usersCreateErr.textContent = '';
    newUserName.value = '';
    newUserPass.value = '';
    newUserRole.value = 'editor';
    usersModal.classList.remove('hidden');
    loadUsers();
  }

  function closeUsersModal() {
    setTimeout(flushPendingReload, 50);
    usersModal.classList.add('hidden');
  }

  async function loadUsers() {
    if (!usersListEl) return;
    usersListEl.innerHTML = '<div class="users-empty">Загрузка…</div>';
    try {
      const r = await apiFetch(`${API}/api/users`, { headers: authHeaders() });
      const list = await r.json().catch(() => []);
      if (!r.ok) throw new Error(list.error || 'Не удалось загрузить список');
      renderUsers(Array.isArray(list) ? list : []);
    } catch (err) {
      usersListEl.innerHTML = `<div class="users-empty">${escapeHtml(err.message)}</div>`;
    }
  }

  function renderUsers(list) {
    usersListEl.innerHTML = '';
    usersCountEl.textContent = `${list.length} ${pluralRu(list.length, 'запись', 'записи', 'записей')}`;

    if (!list.length) {
      usersListEl.innerHTML = '<div class="users-empty">Пока никого нет</div>';
      return;
    }

    list.forEach((u) => {
      const isMe = currentUser && u.id === currentUser.id;
      const row = document.createElement('div');
      row.className = 'user-row' + (isMe ? ' is-me' : '');

      const name = document.createElement('div');
      name.className = 'user-row-name';
      name.textContent = u.username;
      if (isMe) {
        const mark = document.createElement('span');
        mark.className = 'user-row-me';
        mark.textContent = '(это вы)';
        name.appendChild(mark);
      }

      // роль
      const roleWrap = document.createElement('div');
      roleWrap.className = 'user-row-role';
      const sel = document.createElement('select');
      Object.entries(ROLE_LABELS).forEach(([value, label]) => {
        const opt = document.createElement('option');
        opt.value = value;
        opt.textContent = label;
        if (u.role === value) opt.selected = true;
        sel.appendChild(opt);
      });
      sel.disabled = Boolean(isMe);
      sel.title = isMe ? 'Нельзя менять свою роль' : 'Изменить роль';
      sel.addEventListener('change', () => changeUserRole(u.id, sel.value, sel));
      roleWrap.appendChild(sel);

      // смена пароля
      const passWrap = document.createElement('div');
      passWrap.className = 'user-row-pass';
      const passInput = document.createElement('input');
      passInput.type = 'text';
      passInput.placeholder = 'новый пароль';
      passInput.autocomplete = 'off';
      const passBtn = document.createElement('button');
      passBtn.type = 'button';
      passBtn.textContent = '↻';
      passBtn.title = 'Задать новый пароль';
      passBtn.addEventListener('click', () => changeUserPassword(u.id, passInput));
      passInput.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') { e.preventDefault(); changeUserPassword(u.id, passInput); }
      });
      passWrap.appendChild(passInput);
      passWrap.appendChild(passBtn);

      // удаление
      const del = document.createElement('button');
      del.type = 'button';
      del.className = 'user-row-del';
      del.textContent = '×';
      del.title = isMe ? 'Нельзя удалить себя' : 'Удалить учётную запись';
      del.disabled = Boolean(isMe);
      del.addEventListener('click', () => deleteUser(u.id, u.username));

      row.appendChild(name);
      row.appendChild(roleWrap);
      row.appendChild(passWrap);
      row.appendChild(del);
      usersListEl.appendChild(row);
    });
  }

  async function changeUserRole(id, role, selEl) {
    try {
      const r = await apiFetch(`${API}/api/users/${id}`, {
        method: 'PATCH',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ role }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось изменить роль');
      showToast('Роль обновлена', 'success');
      // если поменяли себе — обновляем интерфейс
      if (currentUser && id === currentUser.id) {
        currentUser.role = data.role;
        localStorage.setItem(STORAGE_USER_KEY, JSON.stringify(currentUser));
        syncAuthUI();
        render();
      }
    } catch (err) {
      showToast(err.message, 'error');
      loadUsers(); // откатываем селект к реальному состоянию
    }
  }

  async function changeUserPassword(id, inputEl) {
    const pass = inputEl.value.trim();
    if (!pass) {
      showToast('Введите новый пароль', 'error');
      inputEl.focus();
      return;
    }
    if (pass.length < 4) {
      showToast('Пароль — минимум 4 символа', 'error');
      inputEl.focus();
      return;
    }
    try {
      const r = await apiFetch(`${API}/api/users/${id}`, {
        method: 'PATCH',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ password: pass }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось сменить пароль');
      inputEl.value = '';
      showToast('Пароль изменён', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function deleteUser(id, username) {
    if (!confirm(`Удалить учётную запись «${username}»?\nОна больше не сможет войти.`)) return;
    try {
      const r = await apiFetch(`${API}/api/users/${id}`, {
        method: 'DELETE',
        headers: authHeaders(),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось удалить');
      showToast(`Учётная запись «${username}» удалена`);
      loadUsers();
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function createUser() {
    usersCreateErr.textContent = '';
    const username = newUserName.value.trim();
    const password = newUserPass.value;
    const role = newUserRole.value;

    if (!username || !password) {
      usersCreateErr.textContent = 'Заполните логин и пароль';
      return;
    }

    newUserAddBtn.disabled = true;
    try {
      const r = await apiFetch(`${API}/api/users`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ username, password, role }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось создать');
      newUserName.value = '';
      newUserPass.value = '';
      newUserName.focus();
      showToast(`Создан: ${data.username} (${ROLE_LABELS[data.role] || data.role})`, 'success');
      loadUsers();
    } catch (err) {
      usersCreateErr.textContent = err.message;
    } finally {
      newUserAddBtn.disabled = false;
    }
  }

  // ---------- Пасхалка: «коч» -> КОБИЛДЖОН ----------
  const KOC_TRIGGER = /(^|[^a-zа-яё])коч([^a-zа-яё]|$)/i;
  let kocRunning = false;
  let kocEnabled = false; // выключено по умолчанию — включается секретной кнопкой

  function playKocSound() {
    let ctx;
    try {
      const AC = window.AudioContext || window.webkitAudioContext;
      if (!AC) return;
      ctx = new AC();
    } catch { return; }

    const now = ctx.currentTime;

    // 1) Рёв: низкий пилообразный с падающей высотой
    const growl = ctx.createOscillator();
    const growlGain = ctx.createGain();
    growl.type = 'sawtooth';
    growl.frequency.setValueAtTime(180, now);
    growl.frequency.exponentialRampToValueAtTime(38, now + 1.5);
    growlGain.gain.setValueAtTime(0.0001, now);
    growlGain.gain.exponentialRampToValueAtTime(0.55, now + 0.03);
    growlGain.gain.exponentialRampToValueAtTime(0.0001, now + 1.6);
    growl.connect(growlGain).connect(ctx.destination);
    growl.start(now);
    growl.stop(now + 1.7);

    // 2) Визг: высокий треугольник с вибрато
    const scream = ctx.createOscillator();
    const screamGain = ctx.createGain();
    const vibrato = ctx.createOscillator();
    const vibratoGain = ctx.createGain();
    scream.type = 'triangle';
    scream.frequency.setValueAtTime(880, now);
    scream.frequency.exponentialRampToValueAtTime(2100, now + 0.5);
    screamGain.gain.setValueAtTime(0.0001, now);
    screamGain.gain.exponentialRampToValueAtTime(0.2, now + 0.08);
    screamGain.gain.exponentialRampToValueAtTime(0.0001, now + 1.1);
    vibrato.frequency.value = 26;
    vibratoGain.gain.value = 220;
    vibrato.connect(vibratoGain).connect(scream.frequency);
    scream.connect(screamGain).connect(ctx.destination);
    vibrato.start(now);
    scream.start(now);
    vibrato.stop(now + 1.2);
    scream.stop(now + 1.2);

    // 3) Шум: «рык» через фильтр
    const dur = 1.4;
    const buf = ctx.createBuffer(1, Math.floor(ctx.sampleRate * dur), ctx.sampleRate);
    const data = buf.getChannelData(0);
    for (let i = 0; i < data.length; i++) {
      data[i] = (Math.random() * 2 - 1) * (1 - i / data.length);
    }
    const noise = ctx.createBufferSource();
    noise.buffer = buf;
    const filter = ctx.createBiquadFilter();
    filter.type = 'lowpass';
    filter.frequency.setValueAtTime(2400, now);
    filter.frequency.exponentialRampToValueAtTime(180, now + dur);
    filter.Q.value = 9;
    const noiseGain = ctx.createGain();
    noiseGain.gain.setValueAtTime(0.35, now);
    noiseGain.gain.exponentialRampToValueAtTime(0.0001, now + dur);
    noise.connect(filter).connect(noiseGain).connect(ctx.destination);
    noise.start(now);
    noise.stop(now + dur);

    // 4) Удар в конце
    const boom = ctx.createOscillator();
    const boomGain = ctx.createGain();
    boom.type = 'sine';
    boom.frequency.setValueAtTime(120, now + 1.15);
    boom.frequency.exponentialRampToValueAtTime(28, now + 1.9);
    boomGain.gain.setValueAtTime(0.0001, now + 1.15);
    boomGain.gain.exponentialRampToValueAtTime(0.7, now + 1.2);
    boomGain.gain.exponentialRampToValueAtTime(0.0001, now + 2.1);
    boom.connect(boomGain).connect(ctx.destination);
    boom.start(now + 1.15);
    boom.stop(now + 2.15);

    setTimeout(() => { try { ctx.close(); } catch { /* ignore */ } }, 2600);
  }

  function spawnKocEmojis(container) {
    const glyphs = ['🐸', '💀', '🔥', '⚡', '👹', '💥', '🪲', '😱'];
    const count = 22;
    for (let i = 0; i < count; i++) {
      const span = document.createElement('span');
      span.className = 'koc-emoji';
      span.textContent = glyphs[Math.floor(Math.random() * glyphs.length)];
      const startX = Math.random() * 100;
      const startY = Math.random() * 100;
      const dx = (Math.random() - 0.5) * 140;
      const dy = (Math.random() - 0.5) * 140;
      span.style.left = startX + 'vw';
      span.style.top = startY + 'vh';
      span.style.setProperty('--dx', dx + 'vw');
      span.style.setProperty('--dy', dy + 'vh');
      span.style.setProperty('--rot', (Math.random() * 720 - 360) + 'deg');
      span.style.animationDelay = (i * 45) + 'ms';
      container.appendChild(span);
      setTimeout(() => span.remove(), 2600 + i * 45);
    }
  }

  function triggerKoc() {
    if (kocRunning) return;
    const overlay = el('koc-overlay');
    const emojisEl = el('koc-emojis');
    const textEl = el('koc-text');
    if (!overlay) return;

    kocRunning = true;
    document.body.classList.add('koc-active');
    overlay.classList.remove('hidden');
    overlay.setAttribute('aria-hidden', 'false');

    // рандомный вариант надписи
    const variants = ['КОБИЛДЖОН', 'КОБИЛДЖОН', 'КОБИЛДЖОН!', 'КОБИЛДЖООООН'];
    textEl.textContent = variants[Math.floor(Math.random() * variants.length)];

    playKocSound();
    spawnKocEmojis(emojisEl);

    const stop = () => {
      overlay.classList.add('hidden');
      overlay.setAttribute('aria-hidden', 'true');
      document.body.classList.remove('koc-active');
      emojisEl.innerHTML = '';
      kocRunning = false;
      window.removeEventListener('keydown', onKey, true);
      overlay.removeEventListener('click', stop);
    };
    const onKey = (e) => {
      if (e.key === 'Escape' || e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        stop();
      }
    };
    window.addEventListener('keydown', onKey, true);
    overlay.addEventListener('click', stop);
    setTimeout(stop, 4200);
  }

  // ---------- Events ----------
  loginOpenBtn.addEventListener('click', openLogin);

  // история изменений
  if (historyBtn) historyBtn.addEventListener('click', openHistoryPanel);
  if (historyCloseBtn) historyCloseBtn.addEventListener('click', closeHistoryPanel);
  if (historyRefreshBtn) historyRefreshBtn.addEventListener('click', loadHistory);
  if (historyMine) historyMine.addEventListener('change', loadHistory);

  // управление доступом
  if (usersBtn) usersBtn.addEventListener('click', openUsersModal);
  if (usersCloseBtn) usersCloseBtn.addEventListener('click', closeUsersModal);
  if (usersDoneBtn) usersDoneBtn.addEventListener('click', closeUsersModal);
  if (usersBackdrop) usersBackdrop.addEventListener('click', closeUsersModal);
  if (newUserAddBtn) newUserAddBtn.addEventListener('click', createUser);
  if (newUserPass) {
    newUserPass.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); createUser(); }
    });
  }
  if (newUserName) {
    newUserName.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); newUserPass.focus(); }
    });
  }
  loginCloseBtn.addEventListener('click', closeLogin);
  loginCancelBtn.addEventListener('click', closeLogin);
  loginBackdrop.addEventListener('click', closeLogin);
  loginSubmitBtn.addEventListener('click', doLogin);
  logoutBtn.addEventListener('click', doLogout);
  loginPass.addEventListener('keydown', (e) => { if (e.key === 'Enter') doLogin(); });
  loginUser.addEventListener('keydown', (e) => { if (e.key === 'Enter') loginPass.focus(); });

  searchInput.addEventListener('input', () => { renderBody(); updateStats(); });
  dateColumnFilter.addEventListener('change', () => {
    renderMonthFilterOptions(); // месяцы зависят от выбранного столбца
    renderBody();
    updateStats();
  });
  datePresetFilter.addEventListener('change', () => {
    customDateRange.classList.toggle('hidden', datePresetFilter.value !== 'custom');
    renderBody(); updateStats();
  });
  dateFrom.addEventListener('change', () => { renderBody(); updateStats(); });
  dateTo.addEventListener('change', () => { renderBody(); updateStats(); });

  // клик по карточке сводки — быстрый фильтр по периоду
  summaryEl.addEventListener('click', (e) => {
    const card = e.target.closest('.summary-card[data-preset]');
    if (!card) return;
    datePresetFilter.value = card.dataset.preset;
    customDateRange.classList.toggle('hidden', datePresetFilter.value !== 'custom');
    renderBody();
    updateStats();
  });

  resetFiltersBtn.addEventListener('click', () => {
    searchInput.value = '';
    datePresetFilter.value = 'all';
    dateFrom.value = '';
    dateTo.value = '';
    customDateRange.classList.add('hidden');
    // reset date column to default (Дата)
    const dateCol = columns.find(c => normalizeText(c.name) === 'дата');
    dateColumnFilter.value = dateCol ? String(dateCol.id) : '';
    sortState = { columnId: null, dir: 'asc' };
    render();
  });

  addRowBtn.addEventListener('click', addRow);
  addColBtn.addEventListener('click', addColumn);

  // форма заполнения строки
  if (fillRowBtn) fillRowBtn.addEventListener('click', openRowForm);
  if (rowFormCloseBtn) rowFormCloseBtn.addEventListener('click', closeRowForm);
  if (rowFormCancelBtn) rowFormCancelBtn.addEventListener('click', closeRowForm);
  if (rowFormBackdrop) rowFormBackdrop.addEventListener('click', closeRowForm);
  if (rowFormSubmitBtn) rowFormSubmitBtn.addEventListener('click', submitRowForm);
  // живой пересчёт дня недели при смене даты
  if (rowFormFields) {
    rowFormFields.addEventListener('change', (e) => {
      if (e.target && e.target.type === 'date') syncWeekdayPreview();
    });
    rowFormFields.addEventListener('input', (e) => {
      if (e.target && e.target.type === 'date') syncWeekdayPreview();
    });
    // Enter отправляет форму (кроме textarea)
    rowFormFields.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && e.target && e.target.tagName !== 'TEXTAREA') {
        e.preventDefault();
        submitRowForm();
      }
    });
  }
  exportCsvBtn.addEventListener('click', exportCsv);
  importCsvBtn.addEventListener('click', () => importFile.click());
  importFile.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) importCsvFile(file);
  });

  // не даём кнопке «украсть» фокус у редактируемой ячейки
  insertLinkBtn.addEventListener('mousedown', (e) => e.preventDefault());
  insertLinkBtn.addEventListener('click', () => {
    const input = document.querySelector('.cell-input');
    insertLinkIntoCell(input);
  });

  // ---- окно гиперссылки ----
  linkCloseBtn.addEventListener('click', closeLinkModal);
  linkCancelBtn.addEventListener('click', closeLinkModal);
  linkBackdrop.addEventListener('click', closeLinkModal);
  linkSubmitBtn.addEventListener('click', () => {
    // редактируемая ячейка — вставляем на место выделения
    if (commitInlineLink()) return;
    submitLinkModal();
  });
  linkRemoveBtn.addEventListener('click', removeLinkFromModalCell);
  linkUrl.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); linkLabel.focus(); }
  });
  linkLabel.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); linkSubmitBtn.click(); }
  });

  bulkApplyBtn.addEventListener('click', bulkApply);
  bulkDeleteBtn.addEventListener('click', deleteSelectedRows);

  // действия с выделенным диапазоном
  selectionFillBtn.addEventListener('click', fillSelectedCells);
  selectionClearBtn.addEventListener('click', clearFocusedCell);
  selectionFillValue.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      fillSelectedCells();
    }
  });

  // вид таблицы
  autofitBtn.addEventListener('click', autofitAllColumns);

  // группировка по месяцам
  const groupBtn = el('group-btn');
  function syncGroupButton() {
    if (!groupBtn) return;
    groupBtn.textContent = groupByMonth ? 'Без групп' : 'По месяцам';
    groupBtn.classList.toggle('active', groupByMonth);
  }
  if (groupBtn) {
    groupBtn.addEventListener('click', () => {
      if (!getDateColumnId()) {
        showToast('Выберите столбец с датой — без него группировать не по чему', 'error');
        return;
      }
      groupByMonth = !groupByMonth;
      localStorage.setItem('sheets_group_month', groupByMonth ? '1' : '0');
      collapsedGroups.clear();
      syncGroupButton();
      renderBody();
      updateStats();
    });
  }
  densityBtn.addEventListener('click', toggleDensity);
  fullscreenBtn.addEventListener('click', toggleFullscreen);
  fullscreenExitBtn.addEventListener('click', () => setFullscreen(false));
  printBtn.addEventListener('click', () => window.print());

  // ---------- Панель оформления ----------
  function initFormatBar() {
    const colorsHost = el('fmt-colors');
    if (colorsHost) {
      TEXT_COLORS.forEach(([hex, label]) => {
        const sw = document.createElement('button');
        sw.type = 'button';
        sw.className = 'fmt-swatch';
        sw.style.background = hex;
        sw.title = label;
        sw.dataset.color = hex;
        sw.addEventListener('click', () => {
          applyStyleToSelection({ color: hex });
          syncFormatBar();
        });
        colorsHost.appendChild(sw);
      });
    }

    const boldBtn = el('fmt-bold');
    boldBtn && boldBtn.addEventListener('click', () => {
      const cur = currentSelectionStyle();
      applyStyleToSelection({ bold: !cur.bold });
      syncFormatBar();
    });

    const italicBtn = el('fmt-italic');
    italicBtn && italicBtn.addEventListener('click', () => {
      const cur = currentSelectionStyle();
      applyStyleToSelection({ italic: !cur.italic });
      syncFormatBar();
    });

    const underBtn = el('fmt-underline');
    underBtn && underBtn.addEventListener('click', () => {
      const cur = currentSelectionStyle();
      applyStyleToSelection({ underline: !cur.underline });
      syncFormatBar();
    });

    const alignMap = { 'fmt-align-left': 'left', 'fmt-align-center': 'center', 'fmt-align-right': 'right' };
    Object.entries(alignMap).forEach(([id, align]) => {
      const b = el(id);
      b && b.addEventListener('click', () => {
        applyStyleToSelection({ align });
        syncFormatBar();
      });
    });

    const sizeSel = el('fmt-size');
    sizeSel && sizeSel.addEventListener('change', () => {
      applyStyleToSelection({ size: Number(sizeSel.value) });
    });

    const wrapBtn = el('fmt-wrap');
    wrapBtn && wrapBtn.addEventListener('click', () => {
      const cur = currentSelectionStyle();
      applyStyleToSelection({ textMode: cur.textMode === 'wrap' ? null : 'wrap' });
      syncFormatBar();
    });

    const clipBtn = el('fmt-clip');
    clipBtn && clipBtn.addEventListener('click', () => {
      const cur = currentSelectionStyle();
      applyStyleToSelection({ textMode: cur.textMode === 'clip' ? null : 'clip' });
      syncFormatBar();
    });

    const mergeBtn = el('fmt-merge');
    mergeBtn && mergeBtn.addEventListener('click', mergeSelection);

    const unmergeBtn = el('fmt-unmerge');
    unmergeBtn && unmergeBtn.addEventListener('click', unmergeSelection);
  }

  function syncFormatBar() {
    const cur = currentSelectionStyle();
    const set = (id, on) => {
      const b = el(id);
      if (b) b.classList.toggle('active', Boolean(on));
    };
    set('fmt-bold', cur.bold);
    set('fmt-italic', cur.italic);
    set('fmt-underline', cur.underline);
    set('fmt-align-left', cur.align === 'left');
    set('fmt-align-center', cur.align === 'center');
    set('fmt-align-right', cur.align === 'right');
    set('fmt-wrap', cur.textMode === 'wrap');
    set('fmt-clip', cur.textMode === 'clip');

    const sizeSel = el('fmt-size');
    if (sizeSel && cur.size) sizeSel.value = String(cur.size);

    document.querySelectorAll('.fmt-swatch').forEach((sw) => {
      sw.classList.toggle('active', sw.dataset.color === cur.color);
    });
  }

  async function mergeSelection() {
    if (!canEditNow() || !sheet) return;
    const b = selectionBounds();
    if (!b) { showToast('Выделите ячейки в одной строке', 'error'); return; }
    if (b.r1 !== b.r2) {
      showToast('Объединять можно только ячейки в одной строке', 'error');
      return;
    }
    if (b.c1 === b.c2) { showToast('Выделите минимум две ячейки', 'error'); return; }
    const rowId = b.visible[b.r1].id;
    const colFrom = columns[b.c1].id;
    const colTo = columns[b.c2].id;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/merge`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ rowId, columnFrom: colFrom, columnTo: colTo }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось объединить');
      const saved = { id: data.id, row_id: rowId, column_from: data.columnFrom, column_to: data.columnTo };
      merges.push(saved);
      renderBody();

      const doMerge = async () => {
        const rr = await apiFetch(API + '/api/sheets/' + sheet.id + '/merge', {
          method: 'POST',
          headers: authHeaders({ 'Content-Type': 'application/json' }),
          body: JSON.stringify({ rowId, columnFrom: colFrom, columnTo: colTo }),
        });
        const dd = await rr.json().catch(() => ({}));
        if (!rr.ok) { showToast(dd.error || 'Не удалось объединить', 'error'); return; }
        if (!merges.some((m) => m.id === dd.id)) {
          merges.push({ id: dd.id, row_id: rowId, column_from: dd.columnFrom, column_to: dd.columnTo });
        }
        renderBody();
      };
      const doUnmerge = async () => {
        const rr = await apiFetch(API + '/api/sheets/' + sheet.id + '/unmerge', {
          method: 'POST',
          headers: authHeaders({ 'Content-Type': 'application/json' }),
          body: JSON.stringify({ rowId, columnId: colFrom }),
        });
        const dd = await rr.json().catch(() => ({}));
        if (!rr.ok) { showToast(dd.error || 'Не удалось разъединить', 'error'); return; }
        merges = merges.filter((m) => m.row_id !== rowId
          || !(m.column_from <= colTo && m.column_to >= colFrom));
        renderBody();
      };
      pushCommand('объединение ячеек', doUnmerge, doMerge);
      showToast('Ячейки объединены — Ctrl+Z чтобы отменить', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }

  async function unmergeSelection() {
    if (!canEditNow() || !sheet) return;
    const b = selectionBounds();
    if (!b) { showToast('Выделите объединённую ячейку', 'error'); return; }
    const rowId = b.visible[b.r1].id;
    const colId = columns[b.c1].id;
    try {
      const r = await apiFetch(`${API}/api/sheets/${sheet.id}/unmerge`, {
        method: 'POST',
        headers: authHeaders({ 'Content-Type': 'application/json' }),
        body: JSON.stringify({ rowId, columnId: colId }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(data.error || 'Не удалось разъединить');
      // запомним, что было объединено, чтобы можно было вернуть
      const removed = merges.filter((m) => m.row_id === rowId
        && m.column_from <= colId && m.column_to >= colId);
      merges = merges.filter((m) => !removed.includes(m));
      await loadSheet(sheet.id);

      const redoMerge = async () => {
        for (const m of removed) {
          const rr = await apiFetch(API + '/api/sheets/' + sheet.id + '/merge', {
            method: 'POST',
            headers: authHeaders({ 'Content-Type': 'application/json' }),
            body: JSON.stringify({ rowId: m.row_id, columnFrom: m.column_from, columnTo: m.column_to }),
          });
          const dd = await rr.json().catch(() => ({}));
          if (rr.ok) merges.push({ id: dd.id, row_id: rowId, column_from: dd.columnFrom, column_to: dd.columnTo });
        }
        renderBody();
      };
      const undoMerge = async () => {
        for (const m of removed) {
          await apiFetch(API + '/api/sheets/' + sheet.id + '/unmerge', {
            method: 'POST',
            headers: authHeaders({ 'Content-Type': 'application/json' }),
            body: JSON.stringify({ rowId: m.row_id, columnId: m.column_from }),
          });
        }
        merges = merges.filter((m) => !removed.some((r0) => r0.column_from === m.column_from && r0.row_id === m.row_id));
        renderBody();
      };
      pushCommand('разъединение ячеек', redoMerge, undoMerge);
      showToast('Ячейки разъединены — Ctrl+Z чтобы отменить', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
  }


  // экспорт в Excel — скачиваем через fetch, чтобы ушёл токен авторизации
  if (exportXlsxBtn) {
    exportXlsxBtn.addEventListener('click', async () => {
      if (!canEditNow() || !sheet) {
        showToast('Войдите, чтобы скачать Excel', 'error');
        return;
      }
      exportXlsxBtn.disabled = true;
      const original = exportXlsxBtn.innerHTML;
      exportXlsxBtn.innerHTML = '<span class="btn-icon">↓</span> Готовлю…';
      try {
        const r = await apiFetch(`${API}/api/sheets/${sheet.id}/export.xlsx`, {
          headers: authHeaders(),
        });
        if (!r.ok) throw new Error('Не удалось сформировать файл');
        const blob = await r.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        const date = new Date();
        const stamp = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
        a.href = url;
        a.download = `План мероприятий ${stamp}.xlsx`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 2000);
        showToast('Excel-файл скачан', 'success');
      } catch (err) {
        showToast(err.message || 'Ошибка экспорта', 'error');
      } finally {
        exportXlsxBtn.disabled = false;
        exportXlsxBtn.innerHTML = original;
      }
    });
  }

  // секретная кнопка: вкл/выкл пасхалку по слову «коч»
  function syncKocButton() {
    const btn = el('koc-btn');
    if (!btn) return;
    btn.classList.toggle('active', kocEnabled);
    btn.title = kocEnabled ? 'Пасхалка включена — напишите «коч»' : '…';
    btn.setAttribute('aria-label', kocEnabled ? 'Выключить пасхалку' : 'Включить пасхалку');
  }

  function toggleKoc() {
    kocEnabled = !kocEnabled;
    syncKocButton();
    showToast(
      kocEnabled ? 'Режим «коч» включён' : 'Режим «коч» выключен',
      kocEnabled ? 'success' : ''
    );
  }

  const kocBtnEl = el('koc-btn');
  if (kocBtnEl) kocBtnEl.addEventListener('click', toggleKoc);
  syncKocButton();

  // Копирование / вставка диапазона
  function isTextInputTarget(target) {
    if (!target) return false;
    const tag = (target.tagName || '').toLowerCase();
    return tag === 'input' || tag === 'textarea' || tag === 'select' || Boolean(target.isContentEditable);
  }

  document.addEventListener('copy', (e) => {
    if (isTextInputTarget(e.target)) return;
    if (!cellSelection && !focusedCell) return;
    const text = rangeToTsv();
    if (!text) return;
    e.preventDefault();
    e.clipboardData.setData('text/plain', text);
    internalClipboard = text;
    showToast('Скопировано');
  });

  document.addEventListener('cut', (e) => {
    if (isTextInputTarget(e.target)) return;
    if (!canEditNow() || (!cellSelection && !focusedCell)) return;
    const text = rangeToTsv();
    if (!text) return;
    e.preventDefault();
    e.clipboardData.setData('text/plain', text);
    internalClipboard = text;
    clearFocusedCell();
  });

  document.addEventListener('paste', (e) => {
    if (isTextInputTarget(e.target)) return;
    if (!canEditNow() || (!cellSelection && !focusedCell)) return;
    const text = e.clipboardData ? e.clipboardData.getData('text/plain') : '';
    if (!text) return;
    e.preventDefault();
    pasteMatrix(text);
  });

  // Клавиатура: навигация по ячейкам, отмена/повтор, удаление
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      closeColumnMenu();
      closeCellMenu();
      if (rowFormModal && !rowFormModal.classList.contains('hidden')) {
        closeRowForm();
        return;
      }
      if (historyPanel && !historyPanel.classList.contains('hidden')) {
        closeHistoryPanel();
        return;
      }
      if (usersModal && !usersModal.classList.contains('hidden')) {
        closeUsersModal();
        return;
      }
      if (!linkModal.classList.contains('hidden')) {
        closeLinkModal();
        return;
      }
      if (!loginModal.classList.contains('hidden')) {
        closeLogin();
        return;
      }
      if (document.body.classList.contains('table-fullscreen')) {
        setFullscreen(false);
        return;
      }
    }

    if (!loginModal.classList.contains('hidden')) return;
    if (!linkModal.classList.contains('hidden')) return;

    const target = e.target;
    const tag = (target && target.tagName || '').toLowerCase();
    if (tag === 'input' || tag === 'textarea' || tag === 'select' || (target && target.isContentEditable)) return;

    const mod = e.ctrlKey || e.metaKey;
    if (mod && !e.altKey && (e.key === 'z' || e.key === 'Z')) {
      e.preventDefault();
      if (e.shiftKey) redo();
      else undo();
      return;
    }
    if (mod && !e.altKey && (e.key === 'y' || e.key === 'Y')) {
      e.preventDefault();
      redo();
      return;
    }
    if (mod && !e.altKey && (e.key === 'a' || e.key === 'A')) {
      e.preventDefault();
      selectAllCells();
      return;
    }
    if (mod && !e.altKey && (e.key === 'c' || e.key === 'C')) {
      if (cellSelection || focusedCell) {
        e.preventDefault();
        copySelectionToClipboard();
      }
      return;
    }
    if (mod && !e.altKey && (e.key === 'x' || e.key === 'X')) {
      if (cellSelection || focusedCell) {
        e.preventDefault();
        cutSelectionToClipboard();
      }
      return;
    }

    if (!focusedCell) return;
    if (e.key === 'ArrowUp') {
      e.preventDefault();
      moveFocusFrom(focusedCell.rowId, focusedCell.columnId, -1, 0);
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      moveFocusFrom(focusedCell.rowId, focusedCell.columnId, 1, 0);
    } else if (e.key === 'ArrowLeft') {
      e.preventDefault();
      moveFocusFrom(focusedCell.rowId, focusedCell.columnId, 0, -1);
    } else if (e.key === 'ArrowRight') {
      e.preventDefault();
      moveFocusFrom(focusedCell.rowId, focusedCell.columnId, 0, 1);
    } else if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault();
      startEditFocused();
    } else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      clearFocusedCell();
    } else if (e.key.length === 1 && !mod && !e.altKey && canEditNow()) {
      const col = columns.find((c) => c.id === focusedCell.columnId);
      if (!col || columnKind(col) === 'weekday') return;
      const td = gridBody.querySelector(
        `td[data-row-id="${focusedCell.rowId}"][data-col-id="${focusedCell.columnId}"]`
      );
      if (!td) return;
      e.preventDefault();
      startCellEdit(td, focusedCell.rowId, focusedCell.columnId);
      const editor = td.querySelector('.cell-input, .cell-select');
      if (editor && editor.tagName === 'INPUT') editor.value = e.key;
    }
  });

  // клик вне меню столбца — закрыть
  document.addEventListener('mousedown', (e) => {
    if (openCellMenuEl && !e.target.closest('#cell-menu')) closeCellMenu();
    if (!openColumnMenuEl) return;
    if (e.target.closest('.column-menu') || e.target.closest('.column-menu-btn')) return;
    closeColumnMenu();
  });

  // ---------- Init ----------
  // ---------- Напоминание о предстоящих мероприятиях ----------
  const UPCOMING_DAYS = 7;
  const UPCOMING_DISMISS_KEY = 'sheets_upcoming_dismissed';

  function showUpcomingBanner() {
    const banner = el('upcoming-banner');
    const textEl = el('upcoming-text');
    const listEl = el('upcoming-list');
    if (!banner || !textEl || !listEl) return;

    const dateCol = columns.find((c) => columnKind(c) === 'date');
    if (!dateCol) { banner.classList.add('hidden'); return; }

    const timeCol = columns.find((c) => columnKind(c) === 'time');
    const titleCol = columns.find((c) => /мероприят/i.test(c.name));

    const today = startOfDay(new Date());
    const horizon = new Date(today);
    horizon.setDate(horizon.getDate() + UPCOMING_DAYS);

    const upcoming = [];
    for (const row of rows) {
      const d = parseDateValue(getCellRaw(row, dateCol.id));
      if (!d) continue;
      const ds = startOfDay(d);
      if (ds.getTime() < today.getTime()) continue;
      if (ds.getTime() > horizon.getTime()) continue;
      upcoming.push({
        date: ds,
        time: timeCol ? normalizeTimeForInput(getCellRaw(row, timeCol.id)) : '',
        title: titleCol ? String(getCellRaw(row, titleCol.id) || '') : '',
      });
    }

    // сегодняшние — важнее, сортируем по дате
    upcoming.sort((a, b) => a.date.getTime() - b.date.getTime());

    if (!upcoming.length) { banner.classList.add('hidden'); return; }

    // не показываем повторно до завтра, если закрыли
    const dismissed = localStorage.getItem(UPCOMING_DISMISS_KEY);
    const todayKey = today.toISOString().slice(0, 10);
    if (dismissed === todayKey) { banner.classList.add('hidden'); return; }

    const todayCount = upcoming.filter((u) => isSameDay(u.date, today)).length;
    textEl.textContent = todayCount
      ? `Сегодня ${todayCount} ${pluralRu(todayCount, 'мероприятие', 'мероприятия', 'мероприятий')}, на неделе — ещё ${upcoming.length - todayCount}`
      : `На этой неделе — ${upcoming.length} ${pluralRu(upcoming.length, 'мероприятие', 'мероприятия', 'мероприятий')}`;

    listEl.innerHTML = '';
    upcoming.slice(0, 3).forEach((u) => {
      const item = document.createElement('div');
      item.className = 'upcoming-item';

      const d = document.createElement('span');
      d.className = 'u-date';
      d.textContent = isSameDay(u.date, today) ? 'Сегодня' : formatDateDisplayFromDate(u.date);

      const t = document.createElement('span');
      t.className = 'u-time';
      t.textContent = u.time ? u.time : '';

      const title = document.createElement('span');
      title.textContent = u.title ? '— ' + u.title : '';

      item.appendChild(d);
      if (u.time) item.appendChild(t);
      item.appendChild(title);
      listEl.appendChild(item);
    });

    if (upcoming.length > 3) {
      const more = document.createElement('div');
      more.className = 'upcoming-item';
      more.textContent = `…и ещё ${upcoming.length - 3}`;
      listEl.appendChild(more);
    }

    banner.classList.remove('hidden');
  }

  // ---------- Реальное время ----------
  let sseSource = null;
  let pendingReload = false;
  let reloadTimer = null;

  function connectRealtime() {
    if (sseSource) return;
    try {
      sseSource = new EventSource(API + '/api/events?client=' + encodeURIComponent(CLIENT_ID));
    } catch { return; }

    sseSource.onmessage = (ev) => {
      let payload = null;
      try { payload = JSON.parse(ev.data); } catch { return; }
      if (!payload) return;
      if (payload.type === 'hello') {
        markLiveBadge();
        return;
      }
      markLiveBadge(true);
      scheduleRemoteReload(payload);
    };

    sseSource.onerror = () => {
      // Браузер сам переподключится (retry: 3000).
      // Но если SSE блокирует прокси/расширение — включаем страховочный опрос.
      startFallbackPolling();
    };

    sseSource.onopen = () => {
      stopFallbackPolling();
    };
  }

  function markLiveBadge(flash) {
    const badge = document.getElementById('live-badge');
    const text = document.getElementById('live-text');
    if (!badge) return;
    badge.classList.remove('hidden');
    if (flash) {
      if (text) text.textContent = 'Обновлено';
      badge.classList.remove('flash');
      void badge.offsetWidth;
      badge.classList.add('flash');
      clearTimeout(markLiveBadge._t);
      markLiveBadge._t = setTimeout(() => {
        if (text) text.textContent = 'Обновляется';
        badge.classList.remove('flash');
      }, 1800);
    }
  }

  // Страховка на случай, если SSE не проходит через прокси.
  // Опрашивает сервер раз в 15 секунд и обновляет, если данные изменились.
  let fallbackTimer = null;
  let lastFingerprint = '';

  function dataFingerprint() {
    // дешёвый отпечаток состояния: количество строк + значение первой ячейки каждого ряда
    return rows.length + '|' + rows.map((r) => {
      const c = (r.cells || []).find((x) => String(x.value || '').trim());
      return r.id + ':' + (c ? c.value : '');
    }).join(';');
  }

  function startFallbackPolling() {
    if (fallbackTimer) return;
    lastFingerprint = dataFingerprint();
    fallbackTimer = setInterval(async () => {
      if (!sheet) return;
      if (document.hidden) return;
      if (riskOfLosingInput()) return;
      try {
        const r = await apiFetch(API + '/api/sheets/' + sheet.id);
        if (!r.ok) return;
        const data = await r.json();
        const nextRows = data.rows || [];
        const fp = nextRows.length + '|' + nextRows.map((x) => {
          const c = (x.cells || []).find((y) => String(y.value || '').trim());
          return x.id + ':' + (c ? c.value : '');
        }).join(';');
        if (fp !== lastFingerprint) {
          lastFingerprint = fp;
          markLiveBadge(true);
          refreshSilently();
        }
      } catch { /* ignore */ }
    }, 15000);
  }

  function stopFallbackPolling() {
    if (fallbackTimer) {
      clearInterval(fallbackTimer);
      fallbackTimer = null;
    }
  }

  function scheduleRemoteReload(payload) {
    // свои изменения не перезагружаем (на всякий случай — сервер их и так не шлёт)
    clearTimeout(reloadTimer);
    reloadTimer = setTimeout(() => applyRemoteChange(payload), 350);
  }

  function applyRemoteChange(payload) {
    // если пользователь редактирует ячейку — откладываем, чтобы не потерять ввод
    if (activeEdit) {
      pendingReload = true;
      return;
    }
    if (riskOfLosingInput()) {
      pendingReload = true;
      return;
    }

    const targetSheet = payload && payload.sheetId;

    // изменения на другом листе — только обновляем список вкладок
    if (targetSheet && sheet && targetSheet !== sheet.id) {
      loadSheetList();
      return;
    }

    if (payload && payload.type === 'sheets') {
      loadSheetList();
      return;
    }

    refreshSilently();
  }

  // есть ли незавершённый ввод (модалка, редактор)
  function riskOfLosingInput() {
    const modalOpen = ['row-form-modal', 'link-modal', 'users-modal', 'history-panel']
      .some((id) => {
        const e = document.getElementById(id);
        return e && !e.classList.contains('hidden');
      });
    if (modalOpen) return true;
    const inp = document.querySelector('.cell-input, .cell-select');
    return Boolean(inp);
  }

  // перечитать данные, сохранив позицию прокрутки и выделение
  async function refreshSilently() {
    if (!sheet) return;
    const wrapper = el('table-wrapper');
    const scrollTop = wrapper ? wrapper.scrollTop : 0;
    const scrollLeft = wrapper ? wrapper.scrollLeft : 0;
    const keepFocus = focusedCell ? { ...focusedCell } : null;
    const keepSel = cellSelection ? { ...cellSelection } : null;

    try {
      const r = await apiFetch(API + '/api/sheets/' + sheet.id);
      if (!r.ok) return;
      const data = await r.json();

      columns = data.columns || [];
      rows = data.rows || [];
      merges = data.merges || [];
      sheet = { id: data.id, name: data.name, owner_id: data.owner_id };

      // восстановить фокус, если ячейка ещё существует
      if (keepFocus && rows.some((x) => x.id === keepFocus.rowId)) focusedCell = keepFocus;
      if (keepSel && rows.some((x) => x.id === keepSel.anchorRowId)) cellSelection = keepSel;

      render();
      if (wrapper) {
        wrapper.scrollTop = scrollTop;
        wrapper.scrollLeft = scrollLeft;
      }
      if (sheet && historyPanel && !historyPanel.classList.contains('hidden')) {
        loadHistory();
      }
    } catch { /* сеть недоступна — попробуем в следующий раз */ }
  }

  // если во время ввода пришли чужие изменения — применяем после завершения
  function flushPendingReload() {
    if (!pendingReload) return;
    pendingReload = false;
    refreshSilently();
  }

  async function init() {
    applyDensity();
    syncAuthUI();
    syncGroupButton();

    // роль всегда сверяем с сервером: если админ её понизил,
    // интерфейс не должен показывать кнопки редактирования
    if (token) {
      try {
        const r = await apiFetch(`${API}/api/me`, { headers: authHeaders() });
        if (r.ok) {
          const me = await r.json();
          currentUser = { id: me.id, username: me.username, role: me.role };
          localStorage.setItem(STORAGE_USER_KEY, JSON.stringify(currentUser));
        } else if (r.status === 401) {
          setAuth('', null); // токен протух или учётку удалили
        }
      } catch { /* оффлайн — работаем на локальных данных */ }
    }
    syncAuthUI();
    initFormatBar();
    await loadSheet();
    await loadSheetList();
    connectRealtime();
    showUpcomingBanner();

    const closeBtn = el('upcoming-close');
    if (closeBtn) {
      closeBtn.addEventListener('click', () => {
        const banner = el('upcoming-banner');
        if (banner) banner.classList.add('hidden');
        localStorage.setItem(UPCOMING_DISMISS_KEY, new Date().toISOString().slice(0, 10));
      });
    }
  }

  init();
})();
