import * as XLSX from 'xlsx';

export type ColumnKind = 'date' | 'amount' | 'general';
export type CellValue = string | number | boolean | Date | null | undefined;

export interface ParsedSheetView {
  sheetName: string;
  sheetNames: string[];
  headers: string[];
  rows: CellValue[][];
  headerKinds: ColumnKind[];
}

export interface SummaryStat {
  title: string;
  total: number;
  formattedTotal: string;
}

const groupedNumberFormat = new Intl.NumberFormat('en-US', {
  maximumFractionDigits: 8,
});

const ungroupedNumberFormat = new Intl.NumberFormat('en-US', {
  maximumFractionDigits: 8,
  useGrouping: false,
});

export function formatNumber(value: number | string, useGrouping = true): string {
  const num = Number(value);
  if (!Number.isFinite(num)) return String(value);
  return (useGrouping ? groupedNumberFormat : ungroupedNumberFormat).format(num);
}

export function normalizeDigits(value: string): string {
  return String(value)
    .replace(/[٠-٩]/g, (d) => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)))
    .replace(/[۰-۹]/g, (d) => String('۰۱۲۳۴۵۶۷۸۹'.indexOf(d)));
}

export function detectColumnKind(header: unknown): ColumnKind {
  const normalized = String(header ?? '')
    .toLowerCase()
    .normalize('NFKC')
    .replace(/[\u064B-\u065F\u0670]/g, '')
    .trim();

  if (/تاريخ|date|day|وقت|time/.test(normalized)) return 'date';
  if (/ديون|دين|debt|(?:آخر|اخر)\s*(?:دفع|دفعة)|last\s+(?:payment|paid)/.test(normalized)) {
    return 'amount';
  }
  return 'general';
}

export function formatExcelDate(value: CellValue): string {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${String(value.getDate()).padStart(2, '0')}/${String(value.getMonth() + 1).padStart(2, '0')}/${value.getFullYear()}`;
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed?.y && parsed?.m && parsed?.d) {
      return `${String(parsed.d).padStart(2, '0')}/${String(parsed.m).padStart(2, '0')}/${parsed.y}`;
    }
  }

  if (typeof value === 'string') {
    const isoMatch = value.trim().match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\D.*)?$/);
    if (isoMatch) {
      return `${isoMatch[3].padStart(2, '0')}/${isoMatch[2].padStart(2, '0')}/${isoMatch[1]}`;
    }
    const dmyMatch = value.trim().match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
    if (dmyMatch) {
      return `${dmyMatch[1].padStart(2, '0')}/${dmyMatch[2].padStart(2, '0')}/${dmyMatch[3]}`;
    }
  }

  return String(value ?? '');
}

export function formatCellDisplay(
  value: CellValue,
  header?: string,
  kind?: ColumnKind
): string {
  if (value === null || value === undefined || value === '') return '—';

  const resolvedKind = kind ?? detectColumnKind(header);
  if (resolvedKind === 'date' || value instanceof Date) {
    return formatExcelDate(value);
  }

  if (typeof value === 'number') {
    return formatNumber(value, resolvedKind === 'amount');
  }

  if (typeof value === 'string') {
    const normalized = normalizeDigits(value);
    const trimmed = normalized.trim();
    if (resolvedKind === 'amount') {
      const numeric = trimmed.replace(/[,$\s]/g, '');
      if (numeric && /^[-+]?\d+(\.\d+)?$/.test(numeric)) {
        return formatNumber(Number(numeric), true);
      }
    }
    return normalized;
  }

  return String(value);
}

const ARABIC_OR_PERSIAN_DIGIT_RE = /[٠-٩۰-۹]/;

export function buildSearchToken(value: CellValue, kind: ColumnKind): string {
  if (value === null || value === undefined || value === '') return '';
  if (kind === 'date') return `${String(value)} ${formatExcelDate(value)}`;
  if (value instanceof Date) return formatExcelDate(value);

  if (typeof value === 'number') {
    const rawStr = String(value);
    return kind === 'amount' && (value >= 1000 || value <= -1000)
      ? `${rawStr} ${formatNumber(value, true)}`
      : rawStr;
  }

  const rawText = String(value);
  const normalized = ARABIC_OR_PERSIAN_DIGIT_RE.test(rawText)
    ? normalizeDigits(rawText)
    : rawText;
  if (kind === 'amount') {
    const numeric = normalized.trim().replace(/[,$\s]/g, '');
    if (numeric && /^[-+]?\d+(\.\d+)?$/.test(numeric)) {
      const parsedNum = Number(numeric);
      return parsedNum >= 1000 || parsedNum <= -1000
        ? `${normalized} ${formatNumber(parsedNum, true)}`
        : normalized;
    }
  }

  return normalized;
}

function hasNonEmptyCell(row: CellValue[]): boolean {
  for (let i = 0; i < row.length; i += 1) {
    const cell = row[i];
    if (cell !== '' && cell !== null && cell !== undefined) {
      if (typeof cell !== 'string' || cell.trim() !== '') return true;
    }
  }
  return false;
}

function isNonEmptyValue(cell: CellValue): boolean {
  if (cell === '' || cell === null || cell === undefined) return false;
  if (typeof cell === 'string') return cell.trim() !== '';
  return true;
}

type DenseCell = {t?: string; v?: CellValue} | undefined | null;

function extractDenseCellValue(cell: DenseCell): CellValue {
  if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null) return '';
  return cell.v;
}

const NEEDS_NFKC_RE = /[^\u0020-\u007E\u0621-\u064A\s]/;
const HAS_UPPER_RE = /[A-Z\u00C0-\u024F]/;
const QUERY_DATE_HINT_RE = /[\d/\-.]/;
const QUERY_HAS_DIGIT_RE = /\d/;
export const SEARCH_INDEX_ROW_LIMIT = 40000;

export function rowMatchesQuery(
  row: CellValue[],
  headerKinds: ColumnKind[],
  normalizedQuery: string,
  queryHasDigits = QUERY_HAS_DIGIT_RE.test(normalizedQuery),
  checkDate = QUERY_DATE_HINT_RE.test(normalizedQuery),
  queryHasComma = normalizedQuery.includes(',')
): boolean {
  if (!normalizedQuery) return true;

  for (let j = 0; j < row.length; j += 1) {
    const val = row[j];
    if (val === null || val === undefined || val === '') continue;

    if (typeof val === 'string') {
      if (val.includes(normalizedQuery)) return true;
      const hasArabicDigits = ARABIC_OR_PERSIAN_DIGIT_RE.test(val);
      const needsNfkc = NEEDS_NFKC_RE.test(val);
      const hasUpper = HAS_UPPER_RE.test(val);
      if (hasArabicDigits || needsNfkc || hasUpper) {
        const base = hasArabicDigits ? normalizeDigits(val) : val;
        const norm = needsNfkc ? base.normalize('NFKC') : base;
        const lower = hasUpper ? norm.toLowerCase() : norm;
        if (lower.includes(normalizedQuery)) return true;
      }
      const kind = headerKinds[j] ?? 'general';
      if (checkDate && kind === 'date') {
        if (formatExcelDate(val).includes(normalizedQuery)) return true;
      }
      if (queryHasComma && kind === 'amount') {
        const numeric = (hasArabicDigits ? normalizeDigits(val) : val).trim().replace(/[,$\s]/g, '');
        if (numeric && /^[-+]?\d+(\.\d+)?$/.test(numeric)) {
          if (formatNumber(Number(numeric), true).includes(normalizedQuery)) return true;
        }
      }
      continue;
    }

    if (typeof val === 'number') {
      if (!queryHasDigits && !checkDate) continue;
      if (queryHasDigits && String(val).includes(normalizedQuery)) return true;
      const kind = headerKinds[j] ?? 'general';
      if (queryHasComma && kind === 'amount' && (val >= 1000 || val <= -1000)) {
        if (formatNumber(val, true).includes(normalizedQuery)) return true;
      }
      if (checkDate && kind === 'date') {
        if (formatExcelDate(val).includes(normalizedQuery)) return true;
      }
      continue;
    }

    const kind = headerKinds[j] ?? 'general';
    const token = buildSearchToken(val, kind);
    if (token && token.normalize('NFKC').toLowerCase().includes(normalizedQuery)) {
      return true;
    }
  }
  return false;
}

export function buildSearchIndex(rows: CellValue[][], headerKinds: ColumnKind[]): string[] {
  if (rows.length > SEARCH_INDEX_ROW_LIMIT) {
    return [];
  }
  const index = new Array<string>(rows.length);
  for (let i = 0; i < rows.length; i += 1) {
    const row = rows[i];
    let combined = '';
    for (let j = 0; j < row.length; j += 1) {
      const token = buildSearchToken(row[j], headerKinds[j] ?? 'general');
      if (token) {
        combined += combined ? ` ${token}` : token;
      }
    }
    if (!combined) {
      index[i] = '';
    } else {
      const normalized = NEEDS_NFKC_RE.test(combined) ? combined.normalize('NFKC') : combined;
      index[i] = HAS_UPPER_RE.test(normalized) ? normalized.toLowerCase() : normalized;
    }
  }
  return index;
}

export function extractSheetView(
  workbook: XLSX.WorkBook,
  sheetName: string,
  releaseSheetData = false
): {
  view: ParsedSheetView;
  searchIndex: string[];
} {
  const sheet = workbook.Sheets[sheetName];
  let headers: string[] = [];
  let rows: CellValue[][] = [];
  let headerKinds: ColumnKind[] = [];

  if (Array.isArray(sheet)) {
    const denseRows = sheet as unknown as DenseCell[][];
    const sampleRows: CellValue[][] = [];
    let headerRowIndex = -1;
    let firstDataRowIndex = -1;
    let maxColCount = 0;

    for (let r = 0; r < denseRows.length; r += 1) {
      const denseRow = denseRows[r];
      if (!denseRow || !denseRow.length) continue;

      let rowHasContent = false;
      const values = new Array<CellValue>(denseRow.length);
      for (let c = 0; c < denseRow.length; c += 1) {
        const val = extractDenseCellValue(denseRow[c]);
        values[c] = val;
        if (isNonEmptyValue(val)) {
          rowHasContent = true;
        }
      }

      if (!rowHasContent) continue;

      if (headerRowIndex === -1) {
        headerRowIndex = r;
        sampleRows.push(values);
        maxColCount = Math.max(maxColCount, values.length);
      } else {
        firstDataRowIndex = r;
        sampleRows.push(values);
        maxColCount = Math.max(maxColCount, values.length);
        break;
      }
    }

    if (sampleRows.length > 0 && maxColCount > 0) {
      // Pass 1: find maximum column width and which columns have at least one non-empty data cell
      const colHasData = new Uint8Array(maxColCount);
      let dataRowCount = 0;

      if (firstDataRowIndex !== -1) {
        for (let r = firstDataRowIndex; r < denseRows.length; r += 1) {
          const denseRow = denseRows[r];
          if (!denseRow || !denseRow.length) continue;

          let rowNonEmpty = false;
          for (let c = 0; c < denseRow.length; c += 1) {
            const val = extractDenseCellValue(denseRow[c]);
            if (isNonEmptyValue(val)) {
              rowNonEmpty = true;
              if (c < maxColCount) {
                colHasData[c] = 1;
              }
            }
          }
          if (rowNonEmpty) {
            dataRowCount += 1;
          }
        }
      }

      const rawHeaders = Array.from({length: maxColCount}, (_, colIdx) => {
        const cell = sampleRows[0]?.[colIdx];
        return cell === '' || cell === null || cell === undefined
          ? `عمود ${colIdx + 1}`
          : String(cell);
      });

      const keepIndices: number[] = [];
      if (dataRowCount === 0) {
        for (let c = 0; c < maxColCount; c += 1) {
          const headerText = rawHeaders[c].trim();
          if (headerText && !/^عمود \d+$/.test(headerText)) {
            keepIndices.push(c);
          }
        }
        if (
          sampleRows[0].some((cell) => typeof cell === 'number' || cell instanceof Date)
        ) {
          const singleRow = keepIndices.map((idx) => sampleRows[0][idx] ?? '');
          rows = [singleRow];
          headers = keepIndices.map((idx) =>
            /^عمود \d+$/.test(rawHeaders[idx]) ? `حقل ${idx + 1}` : rawHeaders[idx]
          );
        } else {
          headers = keepIndices.map((idx) => rawHeaders[idx]);
        }
      } else {
        for (let c = 0; c < maxColCount; c += 1) {
          if (colHasData[c] === 1) {
            keepIndices.push(c);
          }
        }
        headers = keepIndices.map((idx) => rawHeaders[idx]);
        rows = new Array<CellValue[]>(dataRowCount);
        let writeIdx = 0;

        for (let r = firstDataRowIndex; r < denseRows.length; r += 1) {
          const denseRow = denseRows[r];
          if (!denseRow || !denseRow.length) continue;

          let rowNonEmpty = false;
          for (let c = 0; c < denseRow.length; c += 1) {
            if (isNonEmptyValue(extractDenseCellValue(denseRow[c]))) {
              rowNonEmpty = true;
              break;
            }
          }
          if (!rowNonEmpty) {
            if (releaseSheetData) {
              denseRows[r] = [];
            }
            continue;
          }

          const projected = new Array<CellValue>(keepIndices.length);
          for (let k = 0; k < keepIndices.length; k += 1) {
            projected[k] = extractDenseCellValue(denseRow[keepIndices[k]]);
          }
          rows[writeIdx] = projected;
          writeIdx += 1;

          if (releaseSheetData) {
            denseRows[r] = [];
          }
        }

        if (writeIdx < rows.length) {
          rows.length = writeIdx;
        }
      }

      if (releaseSheetData) {
        delete workbook.Sheets[sheetName];
      }

      headerKinds = headers.map(detectColumnKind);
      const searchIndex = buildSearchIndex(rows, headerKinds);
      return {
        view: {
          sheetName,
          sheetNames: workbook.SheetNames,
          headers,
          rows,
          headerKinds,
        },
        searchIndex,
      };
    }
  }

  // Fallback for non-dense worksheets
  const rawRows = XLSX.utils.sheet_to_json<CellValue[]>(sheet, {
    header: 1,
    defval: '',
    raw: true,
    blankrows: false,
  });

  if (releaseSheetData) {
    delete workbook.Sheets[sheetName];
  }

  const sampleRows: CellValue[][] = [];
  for (const row of rawRows) {
    if (hasNonEmptyCell(row)) {
      sampleRows.push(row);
      if (sampleRows.length === 2) break;
    }
  }

  if (sampleRows.length > 0) {
    const columnCount = Math.max(sampleRows[0].length, sampleRows[1]?.length ?? 0);
    headers = Array.from({length: columnCount}, (_, colIdx) => {
      const cell = sampleRows[0]?.[colIdx];
      return cell === '' || cell === null || cell === undefined
        ? `عمود ${colIdx + 1}`
        : String(cell);
    });

    let skippedHeader = false;
    for (let i = 0; i < rawRows.length; i += 1) {
      const row = rawRows[i];
      rawRows[i] = [];
      if (!hasNonEmptyCell(row)) continue;
      if (!skippedHeader) {
        skippedHeader = true;
        continue;
      }
      if (row.length === columnCount) {
        rows.push(row);
      } else {
        const padded = new Array<CellValue>(columnCount);
        for (let c = 0; c < columnCount; c += 1) {
          padded[c] = row[c] ?? '';
        }
        rows.push(padded);
      }
    }

    if (
      rows.length === 0 &&
      sampleRows[0].some((cell) => typeof cell === 'number' || cell instanceof Date)
    ) {
      rows = [sampleRows[0]];
      headers = headers.map((h, idx) => (/^عمود \d+$/.test(h) ? `حقل ${idx + 1}` : h));
    }
  }

  const rawHeaderKinds = headers.map(detectColumnKind);
  const cleaned = stripEmptyColumns(headers, rows, rawHeaderKinds);
  const searchIndex = buildSearchIndex(cleaned.rows, cleaned.headerKinds);

  return {
    view: {
      sheetName,
      sheetNames: workbook.SheetNames,
      headers: cleaned.headers,
      rows: cleaned.rows,
      headerKinds: cleaned.headerKinds,
    },
    searchIndex,
  };
}

export function stripEmptyColumns(
  headers: string[],
  rows: CellValue[][],
  headerKinds: ColumnKind[]
): {
  headers: string[];
  rows: CellValue[][];
  headerKinds: ColumnKind[];
} {
  if (headers.length === 0) {
    return {headers, rows, headerKinds};
  }

  const keepIndices: number[] = [];

  for (let colIdx = 0; colIdx < headers.length; colIdx += 1) {
    if (rows.length === 0) {
      const headerText = String(headers[colIdx] ?? '').trim();
      if (headerText && !/^عمود \d+$/.test(headerText)) {
        keepIndices.push(colIdx);
      }
      continue;
    }

    let hasValue = false;
    for (let rowIdx = 0; rowIdx < rows.length; rowIdx += 1) {
      const cell = rows[rowIdx]?.[colIdx];
      if (cell !== '' && cell !== null && cell !== undefined) {
        if (typeof cell !== 'string' || cell.trim() !== '') {
          hasValue = true;
          break;
        }
      }
    }

    if (hasValue) {
      keepIndices.push(colIdx);
    }
  }

  if (keepIndices.length === headers.length) {
    return {headers, rows, headerKinds};
  }

  const nextHeaders = keepIndices.map((idx) => headers[idx]);
  const nextKinds = keepIndices.map((idx) => headerKinds[idx] ?? detectColumnKind(headers[idx]));
  const nextRows = rows.map((row) => keepIndices.map((idx) => row[idx] ?? ''));

  return {
    headers: nextHeaders,
    rows: nextRows,
    headerKinds: nextKinds,
  };
}

export class PasswordRequiredError extends Error {
  wrongPassword: boolean;
  constructor(wrongPassword = false) {
    super(wrongPassword ? 'كلمة المرور غير صحيحة.' : 'هذا الملف محمي بكلمة مرور للفتح.');
    this.name = 'PasswordRequiredError';
    this.wrongPassword = wrongPassword;
  }
}

export interface SliceableSource {
  readonly size: number;
  readonly name: string;
  readonly type?: string;
  readonly lastModified?: number;
  slice(start?: number, end?: number): Blob | {arrayBuffer(): Promise<ArrayBuffer>};
  arrayBuffer(): Promise<ArrayBuffer>;
}

export async function readFileAsArrayBuffer(file: SliceableSource): Promise<ArrayBuffer> {
  if (typeof file.arrayBuffer === 'function') {
    try {
      const buf = await file.arrayBuffer();
      if (buf.byteLength > 0 || file.size === 0) {
        return buf;
      }
    } catch {
      // Fallback to FileReader for older Android WebViews or iOS file providers
    }
  }

  return new Promise((resolve, reject) => {
    if (typeof FileReader === 'undefined' || !(file instanceof Blob)) {
      reject(new Error('قراءة الملفات غير مدعومة في هذا المتصفح.'));
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      if (reader.result instanceof ArrayBuffer) {
        resolve(reader.result);
      } else {
        reject(new Error('تعذر تحويل الملف إلى بيانات قابلة للقراءة.'));
      }
    };
    reader.onerror = () => reject(reader.error ?? new Error('تعذر قراءة الملف من هذا الجهاز.'));
    reader.onabort = () => reject(new Error('أُلغيت قراءة الملف.'));
    reader.readAsArrayBuffer(file);
  });
}

function isBinarySpreadsheetBytes(bytes: Uint8Array): boolean {
  if (bytes.length < 4) return false;
  // ZIP (.xlsx, .xlsm, .xlsb, .ods)
  if (bytes[0] === 0x50 && bytes[1] === 0x4b && (bytes[2] === 0x03 || bytes[2] === 0x05)) {
    return true;
  }
  // OLE2 / CFB (.xls or encrypted Office package)
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
    return true;
  }
  // Legacy BIFF2-BIFF5 (.xls)
  if ((bytes[0] === 0x09 && (bytes[1] === 0x00 || bytes[1] === 0x02 || bytes[1] === 0x04 || bytes[1] === 0x08))) {
    return true;
  }
  return false;
}

function decodeTextSpreadsheet(bytes: Uint8Array): string {
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes);
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes);
  }
  try {
    return new TextDecoder('utf-8', {fatal: true}).decode(bytes);
  } catch {
    try {
      return new TextDecoder('windows-1256').decode(bytes);
    } catch {
      return new TextDecoder().decode(bytes);
    }
  }
}

export function parseWorkbookBuffer(
  buffer: ArrayBuffer,
  targetSheet: string | null = null,
  password?: string
): XLSX.WorkBook {
  const bytes = new Uint8Array(buffer);
  const isBinary = isBinarySpreadsheetBytes(bytes);

  const readOnce = (opts: XLSX.ParsingOptions): XLSX.WorkBook => {
    if (!isBinary) {
      const text = decodeTextSpreadsheet(bytes);
      return XLSX.read(text, {...opts, type: 'string'});
    }
    return XLSX.read(buffer, {...opts, type: 'array'});
  };

  const baseOptions: XLSX.ParsingOptions = {
    dense: true,
    WTF: false,
    cellFormula: false,
    cellHTML: false,
    cellNF: false,
    cellStyles: false,
    cellText: false,
  };

  const tryWithSheetFallback = (pass?: string): XLSX.WorkBook => {
    const opts: XLSX.ParsingOptions = {
      ...baseOptions,
      ...(pass !== undefined ? {password: pass} : {}),
      ...(isBinary ? {sheets: targetSheet ?? 0} : {}),
    };
    try {
      const wb = readOnce(opts);
      if (wb.SheetNames.length > 0 && wb.Sheets[targetSheet ?? wb.SheetNames[0]]) {
        return wb;
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : '';
      if (/password|encrypt|FilePass/i.test(msg)) {
        throw err;
      }
      // Fall through to full workbook read if single-sheet read failed on unusual format
    }

    const fullOpts: XLSX.ParsingOptions = {
      ...baseOptions,
      ...(pass !== undefined ? {password: pass} : {}),
    };
    return readOnce(fullOpts);
  };

  const passwordsToTry: Array<string | undefined> = password
    ? [password]
    : [undefined, 'VelvetSweatshop', ''];

  let lastPasswordErr: unknown = null;
  for (const candidate of passwordsToTry) {
    try {
      const workbook = tryWithSheetFallback(candidate);
      if (!workbook.SheetNames.length) {
        throw new Error('الملف لا يحتوي على أوراق عمل قابلة للقراءة.');
      }
      return workbook;
    } catch (err) {
      const msg = err instanceof Error ? err.message : '';
      if (/password|encrypt|FilePass/i.test(msg)) {
        lastPasswordErr = err;
        continue;
      }
      throw err;
    }
  }

  if (lastPasswordErr) {
    throw new PasswordRequiredError(Boolean(password));
  }

  throw new Error('الملف لا يحتوي على أوراق عمل قابلة للقراءة.');
}

export function findTitleColumnIndex(headers: string[]): number {
  return headers.findIndex((h) =>
    /^(?:الاسم|اسم العميل|اسم الزبون|name|customer name)$/i.test(String(h).trim())
  );
}

const CURRENT_DEBT_PATTERN = /الديون\s*الحالية|current\s*debt/i;
const FROZEN_DEBT_PATTERN = /الديون\s*المجمدة|الديون\s*المجمده|frozen\s*debt/i;

export function isDebtHighlightColumn(header: string): boolean {
  const normalized = String(header ?? '')
    .normalize('NFKC')
    .replace(/[\u064B-\u065F\u0670]/g, '')
    .trim();
  return CURRENT_DEBT_PATTERN.test(normalized) || FROZEN_DEBT_PATTERN.test(normalized);
}

export function computeSummaryStats(
  headers: string[],
  rows: CellValue[][],
  filteredIndices: number[] | null
): SummaryStat[] {
  const definitions = [
    {title: 'الديون الحالية', pattern: CURRENT_DEBT_PATTERN},
    {title: 'الديون المجمدة', pattern: FROZEN_DEBT_PATTERN},
  ];

  const stats: SummaryStat[] = [];
  const count = filteredIndices ? filteredIndices.length : rows.length;
  for (const def of definitions) {
    const colIndex = headers.findIndex((h) => def.pattern.test(h));
    if (colIndex < 0) continue;

    let sum = 0;
    for (let i = 0; i < count; i += 1) {
      const row = filteredIndices ? rows[filteredIndices[i]] : rows[i];
      const raw = row?.[colIndex];
      if (typeof raw === 'number') {
        if (Number.isFinite(raw)) sum += raw;
      } else if (typeof raw === 'string' && raw !== '') {
        const clean = ARABIC_OR_PERSIAN_DIGIT_RE.test(raw) ? normalizeDigits(raw) : raw;
        const num = Number(clean.replace(/[,$\s]/g, ''));
        if (Number.isFinite(num)) {
          sum += num;
        }
      }
    }

    stats.push({
      title: def.title,
      total: sum,
      formattedTotal: formatNumber(sum, true),
    });
  }

  return stats;
}
