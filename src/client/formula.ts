export function colLetterToIndex(col: string): number {
  let idx = 0;
  const upper = col.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx - 1;
}

/**
 * Безопасный рекурсивный парсер арифметических выражений без eval / Function.
 * Поддерживает числа (включая дробные с . или ,), +, -, *, /, %, унарные +/-, скобки.
 */
export function safeEvaluateArithmetic(input: string): number | null {
  const src = input.replace(/,/g, '.');
  let pos = 0;

  function skipWs(): void {
    while (pos < src.length && /\s/.test(src[pos])) pos++;
  }

  function parseExpression(): number | null {
    let left = parseTerm();
    if (left === null) return null;
    while (true) {
      skipWs();
      const ch = src[pos];
      if (ch === '+' || ch === '-') {
        pos++;
        const right = parseTerm();
        if (right === null) return null;
        left = ch === '+' ? left + right : left - right;
      } else {
        break;
      }
    }
    return left;
  }

  function parseTerm(): number | null {
    let left = parseUnary();
    if (left === null) return null;
    while (true) {
      skipWs();
      const ch = src[pos];
      if (ch === '*' || ch === '/' || ch === '%') {
        pos++;
        const right = parseUnary();
        if (right === null) return null;
        if (ch === '*') left = left * right;
        else if (ch === '/') {
          if (right === 0) return null;
          left = left / right;
        } else {
          if (right === 0) return null;
          left = left % right;
        }
      } else {
        break;
      }
    }
    return left;
  }

  function parseUnary(): number | null {
    skipWs();
    if (src[pos] === '+') {
      pos++;
      return parseUnary();
    }
    if (src[pos] === '-') {
      pos++;
      const val = parseUnary();
      return val === null ? null : -val;
    }
    return parsePrimary();
  }

  function parsePrimary(): number | null {
    skipWs();
    if (src[pos] === '(') {
      pos++;
      const val = parseExpression();
      skipWs();
      if (val === null || src[pos] !== ')') return null;
      pos++;
      return val;
    }
    const start = pos;
    let hasDot = false;
    while (pos < src.length) {
      const ch = src[pos];
      if (ch >= '0' && ch <= '9') {
        pos++;
      } else if (ch === '.' && !hasDot) {
        hasDot = true;
        pos++;
      } else {
        break;
      }
    }
    if (pos === start) return null;
    const num = Number(src.slice(start, pos));
    return Number.isFinite(num) ? num : null;
  }

  const result = parseExpression();
  skipWs();
  if (result === null || pos !== src.length || !Number.isFinite(result)) return null;
  return result;
}
