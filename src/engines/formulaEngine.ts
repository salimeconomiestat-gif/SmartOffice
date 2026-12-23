import type { CellData, NamedRange } from '../types/office';

export function colIndexToLetter(col: number): string {
  let result = '';
  let n = col;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}

export function letterToColIndex(letters: string): number {
  let col = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    col = col * 26 + (upper.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function parseCellRef(ref: string): { col: number; row: number } | null {
  const cleaned = ref.replace(/\$/g, '').trim();
  const match = /^([A-Za-z]+)(\d+)$/.exec(cleaned);
  if (!match) return null;
  return {
    col: letterToColIndex(match[1]),
    row: parseInt(match[2], 10),
  };
}

export function makeCellRef(col: number, row: number): string {
  return `${colIndexToLetter(col)}${row}`;
}

export function expandRange(rangeStr: string): string[] {
  const parts = rangeStr.replace(/\$/g, '').split(':').map((p) => p.trim().toUpperCase());
  if (parts.length === 1) {
    return parseCellRef(parts[0]) ? [parts[0]] : [];
  }
  if (parts.length !== 2) return [];
  const start = parseCellRef(parts[0]);
  const end = parseCellRef(parts[1]);
  if (!start || !end) return [];

  const minC = Math.min(start.col, end.col);
  const maxC = Math.max(start.col, end.col);
  const minR = Math.min(start.row, end.row);
  const maxR = Math.max(start.row, end.row);
  const refs: string[] = [];
  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      refs.push(makeCellRef(c, r));
    }
  }
  return refs;
}

export function extractFormulaReferences(raw: string): string[] {
  if (!raw.startsWith('=')) return [];
  const refs = new Set<string>();
  const rangeMatches = raw.match(/\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+/g) || [];
  for (const r of rangeMatches) {
    for (const c of expandRange(r)) refs.add(c);
  }
  const singleMatches = raw.match(/\$?[A-Za-z]{1,3}\$?\d+/g) || [];
  for (const s of singleMatches) {
    const clean = s.replace(/\$/g, '').toUpperCase();
    if (parseCellRef(clean)) refs.add(clean);
  }
  return Array.from(refs);
}

function splitTopLevelArgs(argsStr: string): string[] {
  const args: string[] = [];
  let depth = 0;
  let inQuotes = false;
  let current = '';
  for (let i = 0; i < argsStr.length; i++) {
    const ch = argsStr[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      current += ch;
    } else if (!inQuotes && ch === '(') {
      depth++;
      current += ch;
    } else if (!inQuotes && ch === ')') {
      depth--;
      current += ch;
    } else if (!inQuotes && depth === 0 && ch === ',') {
      args.push(current.trim());
      current = '';
    } else {
      current += ch;
    }
  }
  if (current.trim() !== '' || argsStr.endsWith(',')) {
    args.push(current.trim());
  }
  return args;
}

function toNumber(val: string | number): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const cleaned = String(val).replace(/[$,%]/g, '').trim();
  if (!cleaned) return 0;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function isNumericString(val: string | number): boolean {
  if (typeof val === 'number') return Number.isFinite(val);
  const cleaned = String(val).replace(/[$,%\s]/g, '');
  return cleaned !== '' && !Number.isNaN(Number(cleaned));
}

function toDateObj(val: string | number): Date | null {
  if (typeof val === 'number') {
    const epoch = new Date(Date.UTC(1899, 11, 30));
    epoch.setUTCDate(epoch.getUTCDate() + val);
    return epoch;
  }
  const d = new Date(String(val));
  return Number.isNaN(d.getTime()) ? null : d;
}

function matchesCriteria(cellVal: string | number, criteriaRaw: string): boolean {
  const crit = criteriaRaw.replace(/^"|"$/g, '').trim();
  const strVal = String(cellVal).trim();
  const opMatch = /^(>=|<=|<>|>|<|=)(.*)$/.exec(crit);
  if (opMatch) {
    const op = opMatch[1];
    const targetStr = opMatch[2].trim();
    const aNum = isNumericString(strVal) ? toNumber(strVal) : NaN;
    const bNum = isNumericString(targetStr) ? toNumber(targetStr) : NaN;
    if (!Number.isNaN(aNum) && !Number.isNaN(bNum)) {
      if (op === '>') return aNum > bNum;
      if (op === '<') return aNum < bNum;
      if (op === '>=') return aNum >= bNum;
      if (op === '<=') return aNum <= bNum;
      if (op === '<>') return aNum !== bNum;
      if (op === '=') return aNum === bNum;
    }
    if (op === '<>') return strVal.toLowerCase() !== targetStr.toLowerCase();
    if (op === '=') return strVal.toLowerCase() === targetStr.toLowerCase();
  }
  if (isNumericString(strVal) && isNumericString(crit)) {
    return toNumber(strVal) === toNumber(crit);
  }
  return strVal.toLowerCase() === crit.toLowerCase();
}

export function evaluateCell(
  ref: string,
  cells: Record<string, CellData>,
  visited: Set<string> = new Set(),
  namedRanges: NamedRange[] = []
): string | number {
  const upperRef = ref.replace(/\$/g, '').toUpperCase();
  if (visited.has(upperRef)) return '#REF!';
  const cell = cells[upperRef];
  if (!cell) return '';
  let raw = (cell.raw ?? '').trim();
  if (!raw.startsWith('=')) {
    return isNumericString(raw) ? toNumber(raw) : raw;
  }

  // Resolve named ranges inside formula
  for (const nr of namedRanges) {
    if (nr.name) {
      const re = new RegExp(`\\b${nr.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'gi');
      raw = raw.replace(re, nr.range);
    }
  }

  const nextVisited = new Set(visited);
  nextVisited.add(upperRef);

  try {
    return evaluateExpression(raw.slice(1).trim(), cells, nextVisited, namedRanges);
  } catch {
    return '#ERROR!';
  }
}

function evaluateExpression(
  expr: string,
  cells: Record<string, CellData>,
  visited: Set<string>,
  namedRanges: NamedRange[]
): string | number {
  const trimmed = expr.trim();
  if (!trimmed) return '';

  if (trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2) {
    return trimmed.slice(1, -1);
  }

  // Handle top-level string concatenation with &
  const ampIdx = findTopLevelOperator(trimmed, '&');
  if (ampIdx !== -1) {
    const left = evaluateExpression(trimmed.slice(0, ampIdx), cells, visited, namedRanges);
    const right = evaluateExpression(trimmed.slice(ampIdx + 1), cells, visited, namedRanges);
    return `${left}${right}`;
  }

  // Handle comparison operators at top level
  const cmpIdx = findTopLevelComparison(trimmed);
  if (cmpIdx) {
    const left = evaluateExpression(trimmed.slice(0, cmpIdx.index), cells, visited, namedRanges);
    const right = evaluateExpression(
      trimmed.slice(cmpIdx.index + cmpIdx.op.length),
      cells,
      visited,
      namedRanges
    );
    const lNum = isNumericString(left) ? toNumber(left) : NaN;
    const rNum = isNumericString(right) ? toNumber(right) : NaN;
    const bothNum = !Number.isNaN(lNum) && !Number.isNaN(rNum);
    switch (cmpIdx.op) {
      case '>=':
        return bothNum ? (lNum >= rNum ? 1 : 0) : String(left) >= String(right) ? 1 : 0;
      case '<=':
        return bothNum ? (lNum <= rNum ? 1 : 0) : String(left) <= String(right) ? 1 : 0;
      case '<>':
        return bothNum ? (lNum !== rNum ? 1 : 0) : String(left) !== String(right) ? 1 : 0;
      case '>':
        return bothNum ? (lNum > rNum ? 1 : 0) : String(left) > String(right) ? 1 : 0;
      case '<':
        return bothNum ? (lNum < rNum ? 1 : 0) : String(left) < String(right) ? 1 : 0;
      case '=':
        return bothNum
          ? lNum === rNum
            ? 1
            : 0
          : String(left).toLowerCase() === String(right).toLowerCase()
          ? 1
          : 0;
    }
  }

  const resolvedExpr = replaceFunctionsAndRefs(trimmed, cells, visited, namedRanges);
  if (typeof resolvedExpr === 'string' && resolvedExpr.startsWith('#')) {
    return resolvedExpr;
  }

  if (typeof resolvedExpr === 'string' && /^"[^"]*"$/.test(resolvedExpr.trim())) {
    return resolvedExpr.trim().slice(1, -1);
  }

  if (typeof resolvedExpr === 'string' && !/^[0-9+\-*/().\s^eE]+$/.test(resolvedExpr)) {
    return resolvedExpr;
  }

  const sanitized = String(resolvedExpr).replace(/\^/g, '**');
  const fn = new Function(`"use strict"; return (${sanitized});`);
  const val = fn();
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return '#DIV/0!';
    return val;
  }
  return String(val);
}

function findTopLevelOperator(expr: string, op: string): number {
  let depth = 0;
  let inQuotes = false;
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes && ch === '(') depth++;
    else if (!inQuotes && ch === ')') depth--;
    else if (!inQuotes && depth === 0 && expr.startsWith(op, i)) return i;
  }
  return -1;
}

function findTopLevelComparison(expr: string): { index: number; op: string } | null {
  let depth = 0;
  let inQuotes = false;
  const ops = ['>=', '<=', '<>', '>', '<', '='];
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes && ch === '(') depth++;
    else if (!inQuotes && ch === ')') depth--;
    else if (!inQuotes && depth === 0) {
      for (const op of ops) {
        if (expr.startsWith(op, i)) {
          return { index: i, op };
        }
      }
    }
  }
  return null;
}

function replaceFunctionsAndRefs(
  expr: string,
  cells: Record<string, CellData>,
  visited: Set<string>,
  namedRanges: NamedRange[]
): string {
  let out = '';
  let i = 0;
  let inQuotes = false;

  while (i < expr.length) {
    const ch = expr[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
      out += ch;
      i++;
      continue;
    }
    if (inQuotes) {
      out += ch;
      i++;
      continue;
    }

    const fnMatch = /^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/.exec(expr.slice(i));
    if (fnMatch) {
      const fnName = fnMatch[1].toUpperCase();
      const openIdx = i + fnMatch[0].length - 1;
      let depth = 1;
      let j = openIdx + 1;
      let q = false;
      while (j < expr.length && depth > 0) {
        if (expr[j] === '"') q = !q;
        else if (!q && expr[j] === '(') depth++;
        else if (!q && expr[j] === ')') depth--;
        j++;
      }
      const inner = expr.slice(openIdx + 1, j - 1);
      const val = executeFunction(fnName, inner, cells, visited, namedRanges);
      if (typeof val === 'string' && !isNumericString(val)) {
        if (val.startsWith('#')) return val;
        out += JSON.stringify(val);
      } else {
        out += String(val);
      }
      i = j;
      continue;
    }

    const refMatch = /^(\$?[A-Za-z]{1,3}\$?\d+)(?![A-Za-z0-9_:(])/.exec(expr.slice(i));
    if (refMatch) {
      const cellVal = evaluateCell(refMatch[1], cells, visited, namedRanges);
      if (typeof cellVal === 'string' && cellVal.startsWith('#')) return cellVal;
      if (typeof cellVal === 'string' && cellVal !== '') {
        out += JSON.stringify(cellVal);
      } else if (cellVal === '') {
        out += '0';
      } else {
        out += String(cellVal);
      }
      i += refMatch[1].length;
      continue;
    }

    out += ch;
    i++;
  }

  return out;
}

function collectRangeValues(
  arg: string,
  cells: Record<string, CellData>,
  visited: Set<string>,
  namedRanges: NamedRange[]
): Array<string | number> {
  const trimmed = arg.trim();
  if (trimmed.includes(':')) {
    return expandRange(trimmed).map((r) => evaluateCell(r, cells, visited, namedRanges));
  }
  if (parseCellRef(trimmed)) {
    return [evaluateCell(trimmed, cells, visited, namedRanges)];
  }
  return [evaluateExpression(trimmed, cells, visited, namedRanges)];
}

function collectNumericRange(
  args: string[],
  cells: Record<string, CellData>,
  visited: Set<string>,
  namedRanges: NamedRange[]
): number[] {
  const nums: number[] = [];
  for (const a of args) {
    for (const v of collectRangeValues(a, cells, visited, namedRanges)) {
      if (v !== '' && isNumericString(v)) nums.push(toNumber(v));
    }
  }
  return nums;
}

function isTruthy(cond: string | number): boolean {
  if (typeof cond === 'number') return cond !== 0;
  const s = String(cond).trim().toUpperCase();
  return Boolean(s) && s !== '0' && s !== 'FALSE';
}

function executeFunction(
  name: string,
  argsRaw: string,
  cells: Record<string, CellData>,
  visited: Set<string>,
  namedRanges: NamedRange[]
): string | number {
  const args = argsRaw.trim() === '' ? [] : splitTopLevelArgs(argsRaw);
  const evalArg = (idx: number, fallback: string | number = '') =>
    args[idx] !== undefined ? evaluateExpression(args[idx], cells, visited, namedRanges) : fallback;

  // --- MATHEMATICAL ---
  if (name === 'SUM') {
    return collectNumericRange(args, cells, visited, namedRanges).reduce((a, b) => a + b, 0);
  }
  if (name === 'PRODUCT') {
    const nums = collectNumericRange(args, cells, visited, namedRanges);
    return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
  }
  if (name === 'ROUND') {
    const val = toNumber(evalArg(0, 0));
    const digits = toNumber(evalArg(1, 0));
    const f = 10 ** digits;
    return Math.round(val * f) / f;
  }
  if (name === 'ABS') return Math.abs(toNumber(evalArg(0, 0)));
  if (name === 'MOD') {
    const n = toNumber(evalArg(0, 0));
    const d = toNumber(evalArg(1, 1));
    return d === 0 ? '#DIV/0!' : n % d;
  }
  if (name === 'POWER') return Math.pow(toNumber(evalArg(0, 0)), toNumber(evalArg(1, 1)));
  if (name === 'SQRT') {
    const val = toNumber(evalArg(0, 0));
    return val < 0 ? '#NUM!' : Math.sqrt(val);
  }
  if (name === 'RAND') return Number(Math.random().toFixed(4));
  if (name === 'RANDBETWEEN') {
    const lo = Math.ceil(toNumber(evalArg(0, 0)));
    const hi = Math.floor(toNumber(evalArg(1, 100)));
    return Math.floor(Math.random() * (hi - lo + 1)) + lo;
  }

  // --- STATISTICAL ---
  if (name === 'AVERAGE' || name === 'AVG') {
    const nums = collectNumericRange(args, cells, visited, namedRanges);
    return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : '#DIV/0!';
  }
  if (name === 'MIN') {
    const nums = collectNumericRange(args, cells, visited, namedRanges);
    return nums.length ? Math.min(...nums) : 0;
  }
  if (name === 'MAX') {
    const nums = collectNumericRange(args, cells, visited, namedRanges);
    return nums.length ? Math.max(...nums) : 0;
  }
  if (name === 'COUNT') {
    return collectNumericRange(args, cells, visited, namedRanges).length;
  }
  if (name === 'COUNTA') {
    let count = 0;
    for (const a of args) {
      for (const v of collectRangeValues(a, cells, visited, namedRanges)) {
        if (String(v).trim() !== '') count++;
      }
    }
    return count;
  }
  if (name === 'COUNTBLANK') {
    let count = 0;
    for (const a of args) {
      for (const v of collectRangeValues(a, cells, visited, namedRanges)) {
        if (String(v).trim() === '') count++;
      }
    }
    return count;
  }
  if (name === 'MEDIAN') {
    const nums = collectNumericRange(args, cells, visited, namedRanges).sort((a, b) => a - b);
    if (!nums.length) return 0;
    const mid = Math.floor(nums.length / 2);
    return nums.length % 2 !== 0 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
  }
  if (name === 'MODE') {
    const nums = collectNumericRange(args, cells, visited, namedRanges);
    if (!nums.length) return '#N/A';
    const counts = new Map<number, number>();
    let best = nums[0];
    let bestCount = 0;
    for (const n of nums) {
      const c = (counts.get(n) || 0) + 1;
      counts.set(n, c);
      if (c > bestCount) {
        bestCount = c;
        best = n;
      }
    }
    return best;
  }
  if (name === 'VAR' || name === 'VAR.S' || name === 'VAR.P') {
    const nums = collectNumericRange(args, cells, visited, namedRanges);
    if (nums.length < 2) return 0;
    const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
    const denom = name === 'VAR.P' ? nums.length : nums.length - 1;
    return nums.reduce((acc, n) => acc + (n - mean) ** 2, 0) / denom;
  }
  if (name === 'STDEV' || name === 'STDEV.S' || name === 'STDEV.P') {
    const nums = collectNumericRange(args, cells, visited, namedRanges);
    if (nums.length < 2) return 0;
    const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
    const denom = name === 'STDEV.P' ? nums.length : nums.length - 1;
    return Math.sqrt(nums.reduce((acc, n) => acc + (n - mean) ** 2, 0) / denom);
  }
  if (name === 'CORREL' || name === 'COVARIANCE') {
    const xs = collectNumericRange([args[0] || ''], cells, visited, namedRanges);
    const ys = collectNumericRange([args[1] || ''], cells, visited, namedRanges);
    const n = Math.min(xs.length, ys.length);
    if (n < 2) return '#N/A';
    const mx = xs.slice(0, n).reduce((a, b) => a + b, 0) / n;
    const my = ys.slice(0, n).reduce((a, b) => a + b, 0) / n;
    let num = 0;
    let dx2 = 0;
    let dy2 = 0;
    for (let i = 0; i < n; i++) {
      const dx = xs[i] - mx;
      const dy = ys[i] - my;
      num += dx * dy;
      dx2 += dx * dx;
      dy2 += dy * dy;
    }
    if (name === 'COVARIANCE') return num / n;
    return dx2 === 0 || dy2 === 0 ? '#DIV/0!' : num / Math.sqrt(dx2 * dy2);
  }
  if (name === 'PERCENTILE' || name === 'QUARTILE') {
    const nums = collectNumericRange([args[0] || ''], cells, visited, namedRanges).sort((a, b) => a - b);
    if (!nums.length) return '#NUM!';
    let k = toNumber(evalArg(1, 0));
    if (name === 'QUARTILE') k = k / 4;
    if (k < 0 || k > 1) return '#NUM!';
    const pos = k * (nums.length - 1);
    const lo = Math.floor(pos);
    const hi = Math.ceil(pos);
    return lo === hi ? nums[lo] : nums[lo] + (nums[hi] - nums[lo]) * (pos - lo);
  }
  if (name === 'RANK') {
    const val = toNumber(evalArg(0, 0));
    const nums = collectNumericRange([args[1] || ''], cells, visited, namedRanges);
    const order = toNumber(evalArg(2, 0));
    const sorted = [...nums].sort((a, b) => (order === 0 ? b - a : a - b));
    const idx = sorted.indexOf(val);
    return idx === -1 ? '#N/A' : idx + 1;
  }
  if (name === 'COUNTIF') {
    const refs = expandRange(args[0] || '');
    const critEval = String(evalArg(1, ''));
    let count = 0;
    for (const r of refs) {
      if (matchesCriteria(evaluateCell(r, cells, visited, namedRanges), critEval)) count++;
    }
    return count;
  }
  if (name === 'COUNTIFS') {
    if (args.length < 2) return 0;
    const firstRefs = expandRange(args[0]);
    let count = 0;
    for (let idx = 0; idx < firstRefs.length; idx++) {
      let ok = true;
      for (let p = 0; p + 1 < args.length; p += 2) {
        const rangeRefs = expandRange(args[p]);
        const crit = String(evalArg(p + 1, ''));
        const val = rangeRefs[idx] ? evaluateCell(rangeRefs[idx], cells, visited, namedRanges) : '';
        if (!matchesCriteria(val, crit)) {
          ok = false;
          break;
        }
      }
      if (ok) count++;
    }
    return count;
  }
  if (name === 'SUMIF' || name === 'AVERAGEIF') {
    const refs = expandRange(args[0] || '');
    const critEval = String(evalArg(1, ''));
    const targetRefs = args[2] ? expandRange(args[2]) : refs;
    let total = 0;
    let count = 0;
    refs.forEach((r, idx) => {
      const val = evaluateCell(r, cells, visited, namedRanges);
      if (matchesCriteria(val, critEval)) {
        const target = targetRefs[idx] ? evaluateCell(targetRefs[idx], cells, visited, namedRanges) : 0;
        if (isNumericString(target)) {
          total += toNumber(target);
          count++;
        }
      }
    });
    if (name === 'AVERAGEIF') return count ? total / count : '#DIV/0!';
    return total;
  }
  if (name === 'AVERAGEIFS') {
    if (args.length < 3) return '#VALUE!';
    const sumRefs = expandRange(args[0]);
    let total = 0;
    let count = 0;
    for (let idx = 0; idx < sumRefs.length; idx++) {
      let ok = true;
      for (let p = 1; p + 1 < args.length; p += 2) {
        const rRefs = expandRange(args[p]);
        const crit = String(evalArg(p + 1, ''));
        const v = rRefs[idx] ? evaluateCell(rRefs[idx], cells, visited, namedRanges) : '';
        if (!matchesCriteria(v, crit)) {
          ok = false;
          break;
        }
      }
      if (ok) {
        const tv = evaluateCell(sumRefs[idx], cells, visited, namedRanges);
        if (isNumericString(tv)) {
          total += toNumber(tv);
          count++;
        }
      }
    }
    return count ? total / count : '#DIV/0!';
  }

  // --- LOGICAL ---
  if (name === 'IF') {
    return isTruthy(evalArg(0, 0)) ? evalArg(1, 'TRUE') : evalArg(2, 'FALSE');
  }
  if (name === 'IFS') {
    for (let i = 0; i + 1 < args.length; i += 2) {
      if (isTruthy(evalArg(i, 0))) return evalArg(i + 1, '');
    }
    return '#N/A';
  }
  if (name === 'AND') {
    return args.every((_, idx) => isTruthy(evalArg(idx, 0))) ? 'TRUE' : 'FALSE';
  }
  if (name === 'OR') {
    return args.some((_, idx) => isTruthy(evalArg(idx, 0))) ? 'TRUE' : 'FALSE';
  }
  if (name === 'NOT') {
    return isTruthy(evalArg(0, 0)) ? 'FALSE' : 'TRUE';
  }
  if (name === 'IFERROR') {
    try {
      const v = evalArg(0, '');
      if (typeof v === 'string' && v.startsWith('#')) return evalArg(1, '');
      return v;
    } catch {
      return evalArg(1, '');
    }
  }
  if (name === 'SWITCH') {
    const exprVal = String(evalArg(0, ''));
    for (let i = 1; i + 1 < args.length; i += 2) {
      if (String(evalArg(i, '')) === exprVal) return evalArg(i + 1, '');
    }
    return args.length % 2 === 0 ? evalArg(args.length - 1, '#N/A') : '#N/A';
  }

  // --- LOOKUP ---
  if (name === 'VLOOKUP') {
    const key = String(evalArg(0, '')).toLowerCase();
    const parts = (args[1] || '').replace(/\$/g, '').split(':');
    if (parts.length !== 2) return '#N/A';
    const start = parseCellRef(parts[0]);
    const end = parseCellRef(parts[1]);
    const colOffset = toNumber(evalArg(2, 1)) - 1;
    if (!start || !end || colOffset < 0) return '#N/A';
    for (let r = start.row; r <= end.row; r++) {
      const candidate = String(evaluateCell(makeCellRef(start.col, r), cells, visited, namedRanges)).toLowerCase();
      if (candidate === key) {
        return evaluateCell(makeCellRef(start.col + colOffset, r), cells, visited, namedRanges);
      }
    }
    return '#N/A';
  }
  if (name === 'HLOOKUP') {
    const key = String(evalArg(0, '')).toLowerCase();
    const parts = (args[1] || '').replace(/\$/g, '').split(':');
    if (parts.length !== 2) return '#N/A';
    const start = parseCellRef(parts[0]);
    const end = parseCellRef(parts[1]);
    const rowOffset = toNumber(evalArg(2, 1)) - 1;
    if (!start || !end || rowOffset < 0) return '#N/A';
    for (let c = start.col; c <= end.col; c++) {
      const candidate = String(evaluateCell(makeCellRef(c, start.row), cells, visited, namedRanges)).toLowerCase();
      if (candidate === key) {
        return evaluateCell(makeCellRef(c, start.row + rowOffset), cells, visited, namedRanges);
      }
    }
    return '#N/A';
  }
  if (name === 'XLOOKUP') {
    const key = String(evalArg(0, '')).toLowerCase();
    const lookupRefs = expandRange(args[1] || '');
    const returnRefs = expandRange(args[2] || '');
    const notFound = args[3] ? evalArg(3, '#N/A') : '#N/A';
    for (let idx = 0; idx < lookupRefs.length; idx++) {
      const candidate = String(evaluateCell(lookupRefs[idx], cells, visited, namedRanges)).toLowerCase();
      if (candidate === key) {
        return returnRefs[idx] ? evaluateCell(returnRefs[idx], cells, visited, namedRanges) : '#N/A';
      }
    }
    return notFound;
  }
  if (name === 'MATCH' || name === 'XMATCH') {
    const key = String(evalArg(0, '')).toLowerCase();
    const refs = expandRange(args[1] || '');
    for (let i = 0; i < refs.length; i++) {
      if (String(evaluateCell(refs[i], cells, visited, namedRanges)).toLowerCase() === key) {
        return i + 1;
      }
    }
    return '#N/A';
  }
  if (name === 'INDEX') {
    const parts = (args[0] || '').replace(/\$/g, '').split(':');
    const rowIdx = Math.max(1, toNumber(evalArg(1, 1))) - 1;
    const colIdx = args[2] ? Math.max(1, toNumber(evalArg(2, 1))) - 1 : 0;
    const start = parseCellRef(parts[0] || '');
    if (!start) return '#REF!';
    return evaluateCell(makeCellRef(start.col + colIdx, start.row + rowIdx), cells, visited, namedRanges);
  }

  // --- TEXT ---
  if (name === 'LEFT') {
    const s = String(evalArg(0, ''));
    const n = toNumber(evalArg(1, 1));
    return s.slice(0, Math.max(0, n));
  }
  if (name === 'RIGHT') {
    const s = String(evalArg(0, ''));
    const n = toNumber(evalArg(1, 1));
    return n <= 0 ? '' : s.slice(-n);
  }
  if (name === 'MID') {
    const s = String(evalArg(0, ''));
    const start = Math.max(1, toNumber(evalArg(1, 1))) - 1;
    const len = Math.max(0, toNumber(evalArg(2, 1)));
    return s.slice(start, start + len);
  }
  if (name === 'LEN') return String(evalArg(0, '')).length;
  if (name === 'TRIM') return String(evalArg(0, '')).trim().replace(/\s+/g, ' ');
  if (name === 'UPPER') return String(evalArg(0, '')).toUpperCase();
  if (name === 'LOWER') return String(evalArg(0, '')).toLowerCase();
  if (name === 'PROPER') {
    return String(evalArg(0, '')).replace(/\w\S*/g, (w) => w[0].toUpperCase() + w.slice(1).toLowerCase());
  }
  if (name === 'CONCAT' || name === 'CONCATENATE') {
    return args
      .flatMap((a) => collectRangeValues(a, cells, visited, namedRanges))
      .map(String)
      .join('');
  }
  if (name === 'TEXTJOIN') {
    const delim = String(evalArg(0, ''));
    const ignoreEmpty = isTruthy(evalArg(1, 1));
    const vals = args
      .slice(2)
      .flatMap((a) => collectRangeValues(a, cells, visited, namedRanges))
      .map(String)
      .filter((s) => !ignoreEmpty || s.trim() !== '');
    return vals.join(delim);
  }
  if (name === 'SUBSTITUTE') {
    const text = String(evalArg(0, ''));
    const oldStr = String(evalArg(1, ''));
    const newStr = String(evalArg(2, ''));
    return oldStr ? text.split(oldStr).join(newStr) : text;
  }
  if (name === 'SEARCH' || name === 'FIND') {
    const needle = String(evalArg(0, ''));
    const hay = String(evalArg(1, ''));
    const start = Math.max(1, toNumber(evalArg(2, 1))) - 1;
    const idx =
      name === 'SEARCH'
        ? hay.toLowerCase().indexOf(needle.toLowerCase(), start)
        : hay.indexOf(needle, start);
    return idx === -1 ? '#VALUE!' : idx + 1;
  }

  // --- DATE & TIME ---
  if (name === 'TODAY') return new Date().toISOString().slice(0, 10);
  if (name === 'NOW') return new Date().toISOString().replace('T', ' ').slice(0, 16);
  if (name === 'DATE') {
    const y = toNumber(evalArg(0, 2026));
    const m = toNumber(evalArg(1, 1));
    const d = toNumber(evalArg(2, 1));
    return new Date(Date.UTC(y, m - 1, d)).toISOString().slice(0, 10);
  }
  if (name === 'YEAR' || name === 'MONTH' || name === 'DAY') {
    const d = toDateObj(evalArg(0, ''));
    if (!d) return '#VALUE!';
    if (name === 'YEAR') return d.getUTCFullYear();
    if (name === 'MONTH') return d.getUTCMonth() + 1;
    return d.getUTCDate();
  }
  if (name === 'DATEDIF') {
    const d1 = toDateObj(evalArg(0, ''));
    const d2 = toDateObj(evalArg(1, ''));
    const unit = String(evalArg(2, 'D')).toUpperCase();
    if (!d1 || !d2) return '#VALUE!';
    const days = Math.round((d2.getTime() - d1.getTime()) / 86400000);
    if (unit === 'Y') return Math.floor(days / 365);
    if (unit === 'M') return Math.floor(days / 30);
    return days;
  }
  if (name === 'EOMONTH') {
    const d = toDateObj(evalArg(0, ''));
    const months = toNumber(evalArg(1, 0));
    if (!d) return '#VALUE!';
    const res = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months + 1, 0));
    return res.toISOString().slice(0, 10);
  }
  if (name === 'WORKDAY' || name === 'NETWORKDAYS') {
    const d1 = toDateObj(evalArg(0, ''));
    if (!d1) return '#VALUE!';
    if (name === 'NETWORKDAYS') {
      const d2 = toDateObj(evalArg(1, ''));
      if (!d2) return '#VALUE!';
      let count = 0;
      const cur = new Date(d1);
      const step = d1 <= d2 ? 1 : -1;
      while ((step > 0 && cur <= d2) || (step < 0 && cur >= d2)) {
        const day = cur.getUTCDay();
        if (day !== 0 && day !== 6) count += step;
        cur.setUTCDate(cur.getUTCDate() + step);
      }
      return count;
    }
    let remaining = toNumber(evalArg(1, 0));
    const cur = new Date(d1);
    const dir = remaining >= 0 ? 1 : -1;
    remaining = Math.abs(remaining);
    while (remaining > 0) {
      cur.setUTCDate(cur.getUTCDate() + dir);
      const day = cur.getUTCDay();
      if (day !== 0 && day !== 6) remaining--;
    }
    return cur.toISOString().slice(0, 10);
  }

  // --- FINANCIAL ---
  if (name === 'PMT') {
    const rate = toNumber(evalArg(0, 0));
    const nper = toNumber(evalArg(1, 1));
    const pv = toNumber(evalArg(2, 0));
    const fv = toNumber(evalArg(3, 0));
    if (rate === 0) return -(pv + fv) / nper;
    const pvif = Math.pow(1 + rate, nper);
    return -(rate * (pv * pvif + fv)) / (pvif - 1);
  }
  if (name === 'PV') {
    const rate = toNumber(evalArg(0, 0));
    const nper = toNumber(evalArg(1, 1));
    const pmt = toNumber(evalArg(2, 0));
    const fv = toNumber(evalArg(3, 0));
    if (rate === 0) return -(pmt * nper + fv);
    return -(pmt * (1 - Math.pow(1 + rate, -nper)) / rate + fv * Math.pow(1 + rate, -nper));
  }
  if (name === 'FV') {
    const rate = toNumber(evalArg(0, 0));
    const nper = toNumber(evalArg(1, 1));
    const pmt = toNumber(evalArg(2, 0));
    const pv = toNumber(evalArg(3, 0));
    if (rate === 0) return -(pv + pmt * nper);
    const pvif = Math.pow(1 + rate, nper);
    return -(pv * pvif + pmt * ((pvif - 1) / rate));
  }
  if (name === 'NPV') {
    const rate = toNumber(evalArg(0, 0));
    const flows = collectNumericRange(args.slice(1), cells, visited, namedRanges);
    return flows.reduce((acc, cf, idx) => acc + cf / Math.pow(1 + rate, idx + 1), 0);
  }
  if (name === 'IRR') {
    const flows = collectNumericRange([args[0] || ''], cells, visited, namedRanges);
    if (flows.length < 2) return '#NUM!';
    let guess = toNumber(evalArg(1, 0.1));
    for (let iter = 0; iter < 50; iter++) {
      let npv = 0;
      let dnpv = 0;
      for (let t = 0; t < flows.length; t++) {
        npv += flows[t] / Math.pow(1 + guess, t);
        dnpv -= (t * flows[t]) / Math.pow(1 + guess, t + 1);
      }
      if (Math.abs(npv) < 1e-6) return guess;
      if (Math.abs(dnpv) < 1e-9) break;
      guess -= npv / dnpv;
    }
    return guess;
  }
  if (name === 'NPER') {
    const rate = toNumber(evalArg(0, 0));
    const pmt = toNumber(evalArg(1, 0));
    const pv = toNumber(evalArg(2, 0));
    const fv = toNumber(evalArg(3, 0));
    if (rate === 0) return -(pv + fv) / pmt;
    return Math.log((pmt - fv * rate) / (pmt + pv * rate)) / Math.log(1 + rate);
  }
  if (name === 'RATE') {
    const nper = toNumber(evalArg(0, 1));
    const pmt = toNumber(evalArg(1, 0));
    const pv = toNumber(evalArg(2, 0));
    const fv = toNumber(evalArg(3, 0));
    let r = 0.05;
    for (let i = 0; i < 40; i++) {
      const f = pv * Math.pow(1 + r, nper) + pmt * ((Math.pow(1 + r, nper) - 1) / r) + fv;
      const df =
        pv * nper * Math.pow(1 + r, nper - 1) +
        pmt * ((nper * r * Math.pow(1 + r, nper - 1) - (Math.pow(1 + r, nper) - 1)) / (r * r));
      if (Math.abs(f) < 1e-6) return r;
      if (Math.abs(df) < 1e-9) break;
      r -= f / df;
    }
    return r;
  }
  if (name === 'SLN') {
    const cost = toNumber(evalArg(0, 0));
    const salvage = toNumber(evalArg(1, 0));
    const life = toNumber(evalArg(2, 1));
    return life === 0 ? '#DIV/0!' : (cost - salvage) / life;
  }
  if (name === 'DB') {
    const cost = toNumber(evalArg(0, 0));
    const salvage = toNumber(evalArg(1, 0));
    const life = toNumber(evalArg(2, 1));
    const period = toNumber(evalArg(3, 1));
    const rate = 1 - Math.pow(salvage / Math.max(1, cost), 1 / Math.max(1, life));
    let val = cost;
    let dep = 0;
    for (let p = 1; p <= period; p++) {
      dep = val * rate;
      val -= dep;
    }
    return dep;
  }

  // --- DYNAMIC ARRAY SUMMARY ---
  if (name === 'UNIQUE') {
    const vals = collectRangeValues(args[0] || '', cells, visited, namedRanges).map(String).filter(Boolean);
    return Array.from(new Set(vals)).join(', ');
  }
  if (name === 'SEQUENCE') {
    const rows = Math.min(20, Math.max(1, toNumber(evalArg(0, 5))));
    const start = toNumber(evalArg(2, 1));
    const step = toNumber(evalArg(3, 1));
    return Array.from({ length: rows }, (_, i) => start + i * step).join(', ');
  }

  return '#NAME?';
}

export function formatCellValue(
  val: string | number,
  format?: CellData['format'],
  decimals = 2
): string {
  if (val === '' || val === undefined || val === null) return '';
  if (typeof val === 'string' && val.startsWith('#')) return val;
  if (format === 'date') {
    const d = toDateObj(val);
    return d ? d.toISOString().slice(0, 10) : String(val);
  }
  if (typeof val === 'number' || isNumericString(val)) {
    const num = toNumber(val);
    if (format === 'currency') {
      return new Intl.NumberFormat('en-US', {
        style: 'currency',
        currency: 'USD',
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals,
      }).format(num);
    }
    if (format === 'percent') {
      return `${(num * 100).toFixed(decimals)}%`;
    }
    if (format === 'number') {
      return new Intl.NumberFormat('en-US', {
        minimumFractionDigits: decimals,
        maximumFractionDigits: decimals,
      }).format(num);
    }
    return Number.isInteger(num) ? String(num) : String(Number(num.toFixed(4)));
  }
  return String(val);
}
