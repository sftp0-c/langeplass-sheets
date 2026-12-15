import type { ColumnKind } from './types';

export const WEEKDAYS_RU: readonly string[] = [
  'Воскресенье',
  'Понедельник',
  'Вторник',
  'Среда',
  'Четверг',
  'Пятница',
  'Суббота',
];

export const MONTHS_RU: readonly string[] = [
  'Январь',
  'Февраль',
  'Март',
  'Апрель',
  'Май',
  'Июнь',
  'Июль',
  'Август',
  'Сентябрь',
  'Октябрь',
  'Ноябрь',
  'Декабрь',
];

const RU_MONTH_WORDS: Record<string, number> = {
  январ: 1,
  феврал: 2,
  март: 3,
  апрел: 4,
  ма: 5,
  июн: 6,
  июл: 7,
  август: 8,
  сентябр: 9,
  октябр: 10,
  ноябр: 11,
  декабр: 12,
};

/** Схлопывает любые пробелы, переносы строк и неразрывные пробелы в один пробел */
export function normalizeColumnName(name: unknown): string {
  return String(name ?? '')
    .replace(/[\s\u00A0]+/g, ' ')
    .trim();
}

export function normalizeColumnKey(name: unknown): string {
  return normalizeColumnName(name).toLowerCase();
}

export function normalizeText(v: unknown): string {
  return String(v ?? '').toLowerCase().trim();
}

export function columnKindByName(name: unknown): ColumnKind {
  const n = normalizeColumnKey(name);
  if (!n) return 'text';
  if (n.includes('день недели')) return 'weekday';
  if (n.includes('дата')) return 'date';
  if (n.includes('время')) return 'time';
  if (n.includes('ссылка')) return 'link';
  if (n.includes('освещ') || n.includes('сми')) return 'checkbox';
  return 'text';
}

export function makeValidDate(year: number, month: number, day: number): Date | null {
  if (year < 1900 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return null;
  const d = new Date(year, month - 1, day, 12, 0, 0, 0);
  if (d.getFullYear() !== year || d.getMonth() !== month - 1 || d.getDate() !== day) return null;
  return d;
}

export function parseDateValue(raw: unknown): Date | null {
  if (raw == null) return null;
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return makeValidDate(raw.getFullYear(), raw.getMonth() + 1, raw.getDate());
  }
  const s = String(raw).trim().replace(/\s+/g, ' ');
  if (!s) return null;

  // Серийный номер даты Excel (1900 epoch)
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num >= 20000 && num <= 90000) {
      const utc = new Date(Math.round((num - 25569) * 86400 * 1000));
      if (!Number.isNaN(utc.getTime())) {
        return makeValidDate(utc.getUTCFullYear(), utc.getUTCMonth() + 1, utc.getUTCDate());
      }
    }
  }

  // DD.MM.YYYY / DD/MM/YY / DD-MM-YYYY
  let m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})(?:\b|T|\s|$)/);
  if (m) {
    let y = Number(m[3]);
    if (y < 100) y += 2000;
    const d = makeValidDate(y, Number(m[2]), Number(m[1]));
    if (d) return d;
  }

  // YYYY-MM-DD / YYYY.MM.DD
  m = s.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})(?:\b|T|\s|$)/);
  if (m) {
    const d = makeValidDate(Number(m[1]), Number(m[2]), Number(m[3]));
    if (d) return d;
  }

  // «14 декабря 2026» / «14 дек»
  m = s.toLowerCase().match(/^(\d{1,2})\s+([а-яё]+)(?:\s+(\d{4}))?/);
  if (m) {
    const day = Number(m[1]);
    const monWord = m[2];
    const year = m[3] ? Number(m[3]) : new Date().getFullYear();
    for (const [stem, monNum] of Object.entries(RU_MONTH_WORDS)) {
      if (monWord.startsWith(stem)) {
        const d = makeValidDate(year, monNum, day);
        if (d) return d;
      }
    }
  }

  return null;
}

export function formatDateRu(d: Date): string {
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  return `${dd}.${mm}.${d.getFullYear()}`;
}

export function formatDateDisplay(raw: unknown): string {
  const d = parseDateValue(raw);
  return d ? formatDateRu(d) : String(raw ?? '');
}

export function toIsoDate(raw: unknown): string {
  const d = parseDateValue(raw);
  if (!d) return '';
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

export function fromIsoDate(iso: string): string {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return iso;
  return `${m[3]}.${m[2]}.${m[1]}`;
}

export function weekdayFromDate(raw: unknown): string {
  const d = parseDateValue(raw);
  return d ? WEEKDAYS_RU[d.getDay()] : '';
}

export function formatSingleClock(raw: unknown): string {
  const s = String(raw ?? '').trim();
  if (!s) return '';
  if (/^\d{1,2}$/.test(s)) {
    return `${String(Math.min(23, Number(s))).padStart(2, '0')}:00`;
  }
  const m = s.match(/^(\d{1,2})[:.](\d{1,2})/);
  if (!m) return '';
  const hh = Math.min(23, Number(m[1]));
  const mm = Math.min(59, Number(m[2]));
  return `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
}

export function parseTimeRangeParts(raw: unknown): { start: string; end: string } {
  const s = String(raw ?? '').trim();
  if (!s) return { start: '', end: '' };
  const rangeM = s.match(
    /^(?:с\s*)?(\d{1,2}[:.]\d{1,2}|\d{1,2})\s*(?:-|–|—|до)\s*(\d{1,2}[:.]\d{1,2}|\d{1,2})$/i
  );
  if (rangeM) {
    return {
      start: formatSingleClock(rangeM[1]),
      end: formatSingleClock(rangeM[2]),
    };
  }
  return { start: formatSingleClock(s), end: '' };
}

export function buildTimeRangeValue(startRaw: unknown, endRaw: unknown): string {
  const s = formatSingleClock(startRaw);
  const e = formatSingleClock(endRaw);
  if (s && e) return `с ${s} до ${e}`;
  return s || e || '';
}

export function normalizeTimeValue(raw: unknown): string {
  if (raw == null) return '';
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return `${String(raw.getUTCHours()).padStart(2, '0')}:${String(raw.getUTCMinutes()).padStart(2, '0')}`;
  }
  const s = String(raw).trim();
  if (!s) return '';
  // Дробная доля суток из Excel (например, 0.625 -> 15:00)
  if (/^0?\.\d+$/.test(s)) {
    const mins = Math.round(Number(s) * 24 * 60);
    const hh = Math.floor(mins / 60) % 24;
    const mm = mins % 60;
    return `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
  }
  const parts = parseTimeRangeParts(s);
  if (parts.start && parts.end) return `с ${parts.start} до ${parts.end}`;
  if (parts.start) return parts.start;
  return s;
}

const CHECKBOX_TRUE_VALUES = new Set([
  '1',
  'true',
  'да',
  'yes',
  'y',
  '+',
  '✓',
  '✔',
  '☑',
  'нужно',
  'требуется',
  'освещение в сми',
  'освещение',
]);

const CHECKBOX_FALSE_VALUES = new Set([
  '0',
  'false',
  'нет',
  'no',
  'n',
  '-',
  'не нужно',
  'не требуется',
]);

export function isMediaChecked(raw: unknown): boolean {
  const s = normalizeColumnKey(raw);
  if (!s) return false;
  return CHECKBOX_TRUE_VALUES.has(s);
}

export function normalizeImportedBool(raw: unknown): string {
  const s = normalizeColumnKey(raw);
  if (!s) return '';
  if (CHECKBOX_TRUE_VALUES.has(s)) return '1';
  if (CHECKBOX_FALSE_VALUES.has(s)) return '';
  return String(raw ?? '').trim();
}
