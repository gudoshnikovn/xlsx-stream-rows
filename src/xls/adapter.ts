/**
 * XLS adapter — thin wrapper over the optional `xlsx` peer dependency.
 *
 * XLS uses Microsoft BIFF inside an OLE2 Compound Document container; both
 * formats predate ZIP and require a full FAT-table parse, so there is no
 * streaming path. We load the entire file into memory, hand it to `xlsx`,
 * and yield rows from the resulting workbook.
 *
 * Because XLS reads are unbounded by design, the adapter enforces a default
 * 50 MiB cap (`xlsMaxBytes`). Callers can opt in to larger files by passing
 * `Infinity` — the memory cost is on them.
 *
 * `xlsx` is loaded via dynamic import so consumers who only read XLSX/CSV
 * never pay its bundle cost. If the package is missing we surface
 * `XlsxPackageMissingError` with an actionable install hint.
 */

import {
  XlsFileTooLargeError,
  XlsxPackageMissingError,
  SheetNotFoundError,
} from '../errors.js';
import type { CellValue, Row } from '../types.js';
import { checkAbort } from '../utils/abort.js';
import { applyKeepBlankRows } from '../utils/blankRow.js';
import { excelSerialToDate } from '../utils/excelDate.js';

export interface XlsStreamOptions {
  maxRows?: number;
  sheetName?: string;
  /** Hard cap on file size. Default 50 MiB. Set Infinity to disable. */
  xlsMaxBytes?: number;
  parseDates?: boolean;
  /**
   * Yield blank rows as `[]`, including those above the sheet's used range,
   * so the row at index `i` is spreadsheet row `i + 1`. Default `false`.
   */
  keepBlankRows?: boolean;
  signal?: AbortSignal;
}

export interface XlsWorkbookInfo {
  filename: string;
  sheetNames: string[];
  format: 'xls';
}

/** Options accepted by `openXlsWorkbook`. */
export interface XlsOpenOptions {
  /** Hard cap on file size. Default 50 MiB. Set Infinity to disable. */
  xlsMaxBytes?: number;
  /** Cancel the operation. */
  signal?: AbortSignal;
}

const DEFAULT_XLS_MAX = 50 * 1024 * 1024;

interface ResolvedXlsOptions {
  maxRows: number;
  sheetName: string | undefined;
  xlsMaxBytes: number;
  parseDates: boolean;
  keepBlankRows: boolean;
  signal: AbortSignal | undefined;
}

function resolveOptions(o: XlsStreamOptions | undefined): ResolvedXlsOptions {
  return {
    maxRows: o?.maxRows ?? Number.POSITIVE_INFINITY,
    sheetName: o?.sheetName,
    xlsMaxBytes: o?.xlsMaxBytes ?? DEFAULT_XLS_MAX,
    parseDates: o?.parseDates ?? true,
    keepBlankRows: o?.keepBlankRows ?? false,
    signal: o?.signal,
  };
}

interface XlsxModule {
  read: (data: ArrayBuffer | Uint8Array, opts?: { type?: string; cellNF?: boolean }) => XlsxWorkbook;
  SSF: { is_date: (fmt: string) => boolean };
  utils: {
    sheet_to_json: (
      sheet: XlsxSheet,
      opts?: { header?: 1; raw?: boolean; defval?: unknown; blankrows?: boolean },
    ) => unknown[][];
    decode_range: (ref: string) => { s: { r: number; c: number } };
    decode_cell: (address: string) => { r: number; c: number };
  };
}

interface XlsxWorkbook {
  SheetNames: string[];
  Sheets: Record<string, XlsxSheet>;
  Workbook?: { WBProps?: { date1904?: boolean } };
}

type XlsxSheet = Record<string, unknown>;

async function loadXlsx(): Promise<XlsxModule> {
  try {
    // Dynamic import keeps `xlsx` out of the static dep graph for consumers
    // who only need XLSX/CSV. The string literal is intentionally
    // non-resolvable at bundle time; tsup will leave it for the runtime.
    // Module-level caching is handled by the JS runtime — no manual cache needed.
    const mod = (await import('xlsx')) as unknown as XlsxModule | { default: XlsxModule };
    return 'default' in mod ? mod.default : mod;
  } catch {
    throw new XlsxPackageMissingError();
  }
}

interface LoadedWorkbook {
  wb: XlsxWorkbook;
  xlsx: XlsxModule;
}

async function loadWorkbook(file: Blob, opts: ResolvedXlsOptions): Promise<LoadedWorkbook> {
  if (file.size > opts.xlsMaxBytes) {
    throw new XlsFileTooLargeError(file.size, opts.xlsMaxBytes);
  }
  checkAbort(opts.signal);
  const xlsx = await loadXlsx();
  checkAbort(opts.signal);
  const buf = await file.arrayBuffer();
  checkAbort(opts.signal);
  // cellNF keeps each cell's number format (`z`) so date cells can be found;
  // we convert their serials ourselves (see utcDates).
  return { wb: xlsx.read(buf, { type: 'array', cellNF: opts.parseDates }), xlsx };
}

export async function openXlsWorkbook(
  file: File,
  options?: XlsOpenOptions,
): Promise<XlsWorkbookInfo> {
  const opts = resolveOptions(options);
  const { wb } = await loadWorkbook(file, opts);
  return { filename: file.name, sheetNames: [...wb.SheetNames], format: 'xls' };
}

export function streamXlsRows(file: File, options?: XlsStreamOptions): AsyncIterable<Row> {
  const opts = resolveOptions(options);
  return {
    [Symbol.asyncIterator](): AsyncIterator<Row> {
      return streamXlsRowsImpl(file, opts);
    },
  };
}

async function* streamXlsRowsImpl(
  file: File,
  opts: ResolvedXlsOptions,
): AsyncGenerator<Row, void, unknown> {
  const { signal } = opts;
  const { wb, xlsx } = await loadWorkbook(file, opts);

  const sheetName = opts.sheetName ?? wb.SheetNames[0];
  if (sheetName === undefined) {
    throw new SheetNotFoundError('(none)', wb.SheetNames);
  }
  const sheet = wb.Sheets[sheetName];
  if (sheet === undefined) {
    throw new SheetNotFoundError(sheetName, wb.SheetNames);
  }

  const dates = opts.parseDates
    ? takeDates(sheet, xlsx, wb.Workbook?.WBProps?.date1904 === true)
    : new Map<number, [number, Date][]>();

  // header: 1 → array-of-arrays. raw: true → keep numeric values as-is rather
  // than stringifying. blankrows: true → blank rows are filtered below, by the
  // same rule as XLSX/CSV (SheetJS keeps rows of "" cells).
  const rows = xlsx.utils.sheet_to_json(sheet, {
    header: 1,
    raw: true,
    blankrows: true,
  });
  // SheetJS starts at the first row and column of `!ref` (e.g. B3), not at A1.
  const ref = sheet['!ref'];
  const start = typeof ref === 'string' ? xlsx.utils.decode_range(ref).s : { r: 0, c: 0 };
  const leading = opts.keepBlankRows ? start.r : 0;

  let yielded = 0;
  for (let i = -leading; i < rows.length; i++) {
    checkAbort(signal);
    if (i >= 0) {
      for (const [c, d] of dates.get(start.r + i) ?? []) rows[i]![c - start.c] = d;
    }
    const row = i < 0 ? [] : applyKeepBlankRows(normaliseRow(rows[i]!), opts.keepBlankRows);
    if (row === undefined) continue;
    yield row;
    yielded++;
    if (yielded >= opts.maxRows) return;
  }
}

/**
 * Convert date-formatted numeric cells with our own converter, so XLS dates
 * are the same UTC instants the XLSX reader returns, whatever the SheetJS
 * version (its own Dates are local time in some versions, differ at serial 60
 * and drop milliseconds). Drops each cell's format so sheet_to_json leaves the
 * number alone, and returns the Dates as row → [column, Date][].
 */
function takeDates(
  sheet: XlsxSheet,
  xlsx: XlsxModule,
  date1904: boolean,
): Map<number, [number, Date][]> {
  const dates = new Map<number, [number, Date][]>();
  for (const key in sheet) {
    if (key.startsWith('!')) continue;
    const cell = sheet[key] as { t?: string; v?: unknown; z?: unknown };
    if (cell.t !== 'n' || typeof cell.v !== 'number' || typeof cell.z !== 'string') continue;
    if (!xlsx.SSF.is_date(cell.z)) continue;
    delete cell.z;
    const { r, c } = xlsx.utils.decode_cell(key);
    // 1904 serial + 1462 = 1900 serial for the same day (as in rowParser).
    const d = excelSerialToDate(date1904 ? cell.v + 1462 : cell.v);
    dates.get(r)?.push([c, d]) ?? dates.set(r, [[c, d]]);
  }
  return dates;
}

function normaliseRow(raw: unknown[]): Row {
  const out: CellValue[] = new Array(raw.length);
  for (let i = 0; i < raw.length; i++) {
    out[i] = normaliseCell(raw[i]);
  }
  return out;
}

function normaliseCell(v: unknown): CellValue {
  if (v === undefined || v === null) return null;
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  if (typeof v === 'boolean') return v;
  if (v instanceof Date) return v;
  // Anything else (e.g. xlsx's error-cell objects) → string fallback.
  return String(v);
}
