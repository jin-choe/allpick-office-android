import ExcelJS from 'exceljs';

export interface CellModel {
  raw: string;
  display: string;
  bold?: boolean;
  italic?: boolean;
  fontSize?: number;
  color?: string;
  bg?: string;
  align?: 'left' | 'center' | 'right';
}

export interface SheetSnapshot {
  id: string;
  name: string;
  rowCount: number;
  colCount: number;
  colWidths?: Record<number, number>;
  cells: Record<string, CellModel>;
}

export function cellKey(r: number, c: number): string {
  return `${r},${c}`;
}

export function colIndexToLetter(col: number): string {
  let n = col;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function colLetterToIndex(letters: string): number {
  let num = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return num;
}

function argbToCss(argb?: string): string | undefined {
  if (!argb) return undefined;
  const clean = argb.replace('#', '');
  if (clean.length === 8) {
    return `#${clean.slice(2)}`;
  }
  if (clean.length === 6) {
    return `#${clean}`;
  }
  return undefined;
}

function cssToArgb(css?: string): string | undefined {
  if (!css) return undefined;
  const clean = css.replace('#', '').toUpperCase();
  if (clean.length === 6) return `FF${clean}`;
  if (clean.length === 8) return clean;
  return undefined;
}

function extractRawAndDisplay(value: ExcelJS.CellValue): { raw: string; display: string } {
  if (value === null || value === undefined) {
    return { raw: '', display: '' };
  }
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
    const s = String(value);
    return { raw: s, display: s };
  }
  if (value instanceof Date) {
    const s = value.toISOString().slice(0, 10);
    return { raw: s, display: s };
  }
  if (typeof value === 'object') {
    if ('formula' in value && typeof value.formula === 'string') {
      const f = value.formula.startsWith('=') ? value.formula : `=${value.formula}`;
      const res = value.result !== undefined && value.result !== null ? String(value.result) : '';
      return { raw: f, display: res || f };
    }
    if ('richText' in value && Array.isArray(value.richText)) {
      const text = value.richText.map((r) => r.text).join('');
      return { raw: text, display: text };
    }
    if ('text' in value && typeof value.text === 'string') {
      return { raw: value.text, display: value.text };
    }
    if ('result' in value && value.result !== undefined && value.result !== null) {
      const s = String(value.result);
      return { raw: s, display: s };
    }
  }
  const s = String(value);
  return { raw: s, display: s };
}

/** Safe recursive-descent arithmetic evaluator (no eval/Function) */
function evalArithmetic(expr: string): number {
  let pos = 0;
  const s = expr.replace(/\s+/g, '');

  function parseExpression(): number {
    let left = parseTerm();
    while (pos < s.length && (s[pos] === '+' || s[pos] === '-')) {
      const op = s[pos++];
      const right = parseTerm();
      left = op === '+' ? left + right : left - right;
    }
    return left;
  }

  function parseTerm(): number {
    let left = parseFactor();
    while (pos < s.length && (s[pos] === '*' || s[pos] === '/')) {
      const op = s[pos++];
      const right = parseFactor();
      left = op === '*' ? left * right : right === 0 ? NaN : left / right;
    }
    return left;
  }

  function parseFactor(): number {
    if (s[pos] === '+') {
      pos++;
      return parseFactor();
    }
    if (s[pos] === '-') {
      pos++;
      return -parseFactor();
    }
    if (s[pos] === '(') {
      pos++;
      const val = parseExpression();
      if (s[pos] === ')') pos++;
      return val;
    }
    const start = pos;
    while (pos < s.length && /[0-9.]/.test(s[pos])) pos++;
    if (start === pos) return NaN;
    return Number(s.slice(start, pos));
  }

  const result = parseExpression();
  return pos === s.length ? result : NaN;
}

export function evaluateSheetFormulas(cells: Record<string, CellModel>): Record<string, CellModel> {
  const next: Record<string, CellModel> = {};
  for (const [k, v] of Object.entries(cells)) {
    next[k] = { ...v };
  }

  const resolveNum = (r: number, c: number, visited: Set<string>): number => {
    const k = cellKey(r, c);
    if (visited.has(k)) return 0;
    const cell = next[k];
    if (!cell || !cell.raw) return 0;
    if (cell.raw.startsWith('=')) {
      const nextVisited = new Set(visited);
      nextVisited.add(k);
      const val = evalFormula(cell.raw, nextVisited);
      const n = Number(val);
      return Number.isFinite(n) ? n : 0;
    }
    const cleaned = cell.raw.replace(/,/g, '');
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : 0;
  };

  const expandRange = (rangeStr: string, visited: Set<string>): number[] => {
    const parts = rangeStr.split(',').map((p) => p.trim());
    const nums: number[] = [];
    for (const part of parts) {
      const rangeMatch = part.match(/^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i);
      if (rangeMatch) {
        const c1 = colLetterToIndex(rangeMatch[1]);
        const r1 = Number(rangeMatch[2]);
        const c2 = colLetterToIndex(rangeMatch[3]);
        const r2 = Number(rangeMatch[4]);
        for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
          for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
            const cell = next[cellKey(r, c)];
            if (cell && cell.raw !== '') {
              nums.push(resolveNum(r, c, visited));
            }
          }
        }
        continue;
      }
      const singleMatch = part.match(/^\$?([A-Z]+)\$?(\d+)$/i);
      if (singleMatch) {
        const c = colLetterToIndex(singleMatch[1]);
        const r = Number(singleMatch[2]);
        nums.push(resolveNum(r, c, visited));
        continue;
      }
      const n = Number(part);
      if (Number.isFinite(n)) nums.push(n);
    }
    return nums;
  };

  const evalFormula = (raw: string, visited: Set<string>): string => {
    let expr = raw.slice(1).trim();
    if (!expr) return '';

    // Evaluate aggregate functions SUM, AVERAGE, AVG, MIN, MAX, COUNT
    expr = expr.replace(
      /\b(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\(([^()]+)\)/gi,
      (_match, fn: string, args: string) => {
        const values = expandRange(args, visited);
        const upper = fn.toUpperCase();
        if (values.length === 0) return '0';
        if (upper === 'SUM') return String(values.reduce((a, b) => a + b, 0));
        if (upper === 'AVERAGE' || upper === 'AVG') {
          return String(values.reduce((a, b) => a + b, 0) / values.length);
        }
        if (upper === 'MIN') return String(Math.min(...values));
        if (upper === 'MAX') return String(Math.max(...values));
        if (upper === 'COUNT') return String(values.length);
        return '0';
      },
    );

    // Replace cell references like A1, B2 with numeric values
    expr = expr.replace(/\$?([A-Z]+)\$?(\d+)/gi, (_m, colL: string, rowStr: string) => {
      const c = colLetterToIndex(colL);
      const r = Number(rowStr);
      return String(resolveNum(r, c, visited));
    });

    const num = evalArithmetic(expr);
    if (Number.isFinite(num)) {
      const rounded = Math.round(num * 10000) / 10000;
      return String(rounded);
    }
    return '#ERR';
  };

  for (const [k, cell] of Object.entries(next)) {
    if (cell.raw.startsWith('=')) {
      const res = evalFormula(cell.raw, new Set([k]));
      cell.display = res === '#ERR' && cell.display && !cell.display.startsWith('=') ? cell.display : res;
    } else {
      cell.display = cell.raw;
    }
  }

  return next;
}

export class ExcelSession {
  private workbook: ExcelJS.Workbook;

  private constructor(workbook: ExcelJS.Workbook) {
    this.workbook = workbook;
  }

  static async load(bytes: Uint8Array): Promise<{ session: ExcelSession; sheets: SheetSnapshot[] }> {
    const workbook = new ExcelJS.Workbook();
    const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    await workbook.xlsx.load(arrayBuffer);

    if (workbook.worksheets.length === 0) {
      workbook.addWorksheet('Sheet1');
    }

    const session = new ExcelSession(workbook);
    return { session, sheets: session.toSnapshots() };
  }

  toSnapshots(): SheetSnapshot[] {
    return this.workbook.worksheets.map((ws) => {
      const cells: Record<string, CellModel> = {};
      let maxDataRow = 0;
      let maxDataCol = 0;

      ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
          const { raw, display } = extractRawAndDisplay(cell.value);
          const fill = cell.fill;
          let bg: string | undefined;
          if (fill && fill.type === 'pattern' && fill.fgColor?.argb) {
            const parsedBg = argbToCss(fill.fgColor.argb);
            if (parsedBg && parsedBg.toUpperCase() !== '#FFFFFF' && parsedBg.toUpperCase() !== '#000000') {
              bg = parsedBg;
            }
          }
          const color = cell.font?.color?.argb ? argbToCss(cell.font.color.argb) : undefined;
          const hAlign = cell.alignment?.horizontal;
          const align =
            hAlign === 'center' || hAlign === 'right' || hAlign === 'left' ? hAlign : undefined;
          const fontSize = typeof cell.font?.size === 'number' && cell.font.size > 0 ? cell.font.size : undefined;

          if (raw !== '' || bg) {
            if (rowNumber > maxDataRow) maxDataRow = rowNumber;
            if (colNumber > maxDataCol) maxDataCol = colNumber;
          }

          if (raw !== '' || bg || cell.font?.bold || cell.font?.italic) {
            cells[cellKey(rowNumber, colNumber)] = {
              raw,
              display,
              bold: cell.font?.bold,
              italic: cell.font?.italic,
              fontSize,
              color,
              bg,
              align,
            };
          }
        });
      });

      const rowCount = Math.max(25, maxDataRow + 5);
      const colCount = Math.max(8, maxDataCol + 2);

      // Extract real Excel column widths (in base 100% pixels)
      const colWidths: Record<number, number> = {};
      for (let c = 1; c <= colCount; c++) {
        const w = ws.getColumn(c)?.width;
        if (typeof w === 'number' && Number.isFinite(w) && w > 0) {
          colWidths[c] = Math.round(Math.max(44, Math.min(220, w * 7.5 + 12)));
        }
      }

      return {
        id: String(ws.id),
        name: ws.name,
        rowCount,
        colCount,
        colWidths,
        cells: evaluateSheetFormulas(cells),
      };
    });
  }

  syncAndExport(sheets: SheetSnapshot[]): Promise<Uint8Array> {
    // Sync sheet names, additions, deletions, and cell mutations onto the original workbook
    const existingIds = new Set(this.workbook.worksheets.map((w) => String(w.id)));
    const nextIds = new Set(sheets.map((s) => s.id));

    for (const id of existingIds) {
      if (!nextIds.has(id)) {
        const ws = this.workbook.worksheets.find((w) => String(w.id) === id);
        if (ws) this.workbook.removeWorksheet(ws.id);
      }
    }

    for (const snap of sheets) {
      let ws = this.workbook.worksheets.find((w) => String(w.id) === snap.id);
      if (!ws) {
        ws = this.workbook.addWorksheet(snap.name);
      } else if (ws.name !== snap.name) {
        ws.name = snap.name;
      }

      // Clear values of cells that were deleted
      ws.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
          const model = snap.cells[cellKey(rowNumber, colNumber)];
          if (!model || (model.raw === '' && !model.bg && !model.bold && !model.italic)) {
            cell.value = null;
          }
        });
      });

      // Apply all cells in snapshot
      for (const [key, model] of Object.entries(snap.cells)) {
        const [rStr, cStr] = key.split(',');
        const r = Number(rStr);
        const c = Number(cStr);
        const cell = ws.getCell(r, c);

        if (model.raw === '') {
          cell.value = null;
        } else if (model.raw.startsWith('=')) {
          const numResult = Number(model.display);
          cell.value = {
            formula: model.raw.slice(1),
            result: Number.isFinite(numResult) ? numResult : model.display,
          };
        } else {
          const maybeNum = Number(model.raw);
          if (model.raw.trim() !== '' && Number.isFinite(maybeNum) && !/^0\d+/.test(model.raw.trim())) {
            cell.value = maybeNum;
          } else {
            cell.value = model.raw;
          }
        }

        const existingFont = cell.font ?? {};
        cell.font = {
          ...existingFont,
          bold: Boolean(model.bold),
          italic: Boolean(model.italic),
          color: model.color ? { argb: cssToArgb(model.color) } : existingFont.color,
        };

        if (model.bg) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: cssToArgb(model.bg) },
          };
        }
        if (model.align) {
          cell.alignment = { ...(cell.alignment ?? {}), horizontal: model.align };
        }
      }
    }

    return this.workbook.xlsx.writeBuffer().then((buf) => new Uint8Array(buf as ArrayBuffer));
  }
}
