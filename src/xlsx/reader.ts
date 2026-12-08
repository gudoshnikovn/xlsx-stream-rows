/**
 * XLSX I/O orchestration — wires the ZIP layer, OPC resolver, XML parsers,
 * and incremental row parser into a streaming `AsyncIterable<Row>`.
 *
 * Lifecycle:
 *   1. Read the ZIP Central Directory (~64 KiB tail read).
 *   2. Read `_rels/.rels` and `[Content_Types].xml`. Resolve workbook part
 *      via OPC (no hardcoded paths — see `opcResolver.ts`).
 *   3. Read workbook.xml + its .rels. Resolve sharedStrings, styles,
 *      and the target sheet path.
 *   4. Fetch sharedStrings and (when `parseDates`) styles in parallel.
 *   5. Open a decompression stream over the target sheet, pipe through
 *      `TextDecoderStream`, feed the row parser, yield rows.
 *
 * Cancellation: three equivalent stop mechanisms tear the pipeline down:
 *   - `maxRows` reached → generator returns; `finally` cancels the reader.
 *   - `for await … break` → iterator `return()` runs the `finally`.
 *   - `AbortSignal.aborted` → next read rejects with `signal.reason`.
 *
 * Aborting before the first row is yielded works too: we check the signal
 * after every async step, so callers can abort during sharedStrings fetch.
 */

import {
  InvalidOpcPackageError,
  SharedStringsTooLargeError,
  SheetNotFoundError,
  XlsxStreamError,
} from '../errors.js';
import {
  type ZipEntry,
  openDecompressedStream,
  readEntryToString,
  readZipEntries,
} from '../zip/reader.js';
import {
  type PackagePaths,
  relsPathFor,
  resolvePackagePaths,
  resolveWorkbookPath,
} from '../zip/opcResolver.js';
import {
  isDate1904,
  parseSharedStrings,
  parseSingleSharedString,
  parseSheets,
} from './xmlParser.js';
import { parseDateFormatMask } from './styles.js';
import { createRowParser } from './rowParser.js';
import { checkAbort, abortable } from '../utils/abort.js';
import { applyKeepBlankRows } from '../utils/blankRow.js';
import type { Row } from '../types.js';

const ROOT_RELS_PATH = '_rels/.rels';
const DEFAULT_SHARED_STRINGS_MAX = 64 * 1024 * 1024; // 64 MiB
const SMALL_PART_LIMIT = 4 * 1024 * 1024; // workbook.xml / .rels / styles cap

export interface WorkbookInfo {
  filename: string;
  sheetNames: string[];
  format: 'xlsx';
}

export interface XlsxStreamOptions {
  maxRows?: number;
  sheetName?: string;
  parseDates?: boolean;
  sharedStringsMaxBytes?: number;
  /**
   * Yield blank rows as `[]`, including rows the sheet XML omits, so the row
   * at index `i` is spreadsheet row `i + 1`. Default `false`: skip them.
   */
  keepBlankRows?: boolean;
  signal?: AbortSignal;
}

interface ResolvedOptions {
  maxRows: number;
  sheetName: string | undefined;
  parseDates: boolean;
  sharedStringsMaxBytes: number;
  keepBlankRows: boolean;
  signal: AbortSignal | undefined;
}

function resolveOptions(o: XlsxStreamOptions | undefined): ResolvedOptions {
  return {
    maxRows: o?.maxRows ?? Number.POSITIVE_INFINITY,
    sheetName: o?.sheetName,
    parseDates: o?.parseDates ?? true,
    sharedStringsMaxBytes: o?.sharedStringsMaxBytes ?? DEFAULT_SHARED_STRINGS_MAX,
    keepBlankRows: o?.keepBlankRows ?? false,
    signal: o?.signal,
  };
}

interface Resolved {
  paths: PackagePaths;
  workbookXml: string;
  entryByPath: Map<string, ZipEntry>;
  sheetEntryByName: Map<string, ZipEntry>;
  sheetNames: string[];
}

/**
 * Walk the OPC indirection: read `_rels/.rels`, workbook part, workbook
 * rels; build the PackagePaths and the (sheet name → ZIP entry) map the
 * caller actually needs.
 */
async function resolvePackage(
  file: Blob,
  signal: AbortSignal | undefined,
): Promise<Resolved> {
  const entries = await abortable(readZipEntries(file), signal);
  checkAbort(signal);

  const entryByPath = new Map<string, ZipEntry>();
  for (const e of entries) entryByPath.set(e.filename.toLowerCase(), e);

  const rootRelsEntry = entryByPath.get(ROOT_RELS_PATH);
  if (rootRelsEntry === undefined) {
    throw new InvalidOpcPackageError(`Missing ${ROOT_RELS_PATH} — not a valid OPC package`);
  }
  const rootRels = await abortable(
    readEntryToString(file, rootRelsEntry, SMALL_PART_LIMIT),
    signal,
  );
  checkAbort(signal);

  const workbookPath = resolveWorkbookPath(rootRels);
  if (workbookPath === undefined) {
    throw new InvalidOpcPackageError(
      'Root rels has no relationship of type ".../officeDocument" — not an XLSX',
    );
  }
  const workbookEntry = entryByPath.get(workbookPath.toLowerCase());
  if (workbookEntry === undefined) {
    throw new InvalidOpcPackageError(
      `Workbook part "${workbookPath}" referenced by rels is not in the archive`,
    );
  }

  const workbookRelsPath = relsPathFor(workbookPath);
  const workbookRelsEntry = entryByPath.get(workbookRelsPath.toLowerCase());
  if (workbookRelsEntry === undefined) {
    throw new InvalidOpcPackageError(`Missing workbook rels at "${workbookRelsPath}"`);
  }

  const [workbookXml, workbookRelsXml] = await abortable(
    Promise.all([
      readEntryToString(file, workbookEntry, SMALL_PART_LIMIT),
      readEntryToString(file, workbookRelsEntry, SMALL_PART_LIMIT),
    ]),
    signal,
  );
  checkAbort(signal);

  const paths = resolvePackagePaths(rootRels, workbookXml, workbookRelsXml);
  if (paths === undefined) {
    throw new InvalidOpcPackageError('Failed to resolve OPC package layout');
  }

  // Build (sheet name → ZIP entry) by joining workbook.xml's sheet list
  // (which gives name + rId in document order) with paths.sheetByRId.
  const sheetEntryByName = new Map<string, ZipEntry>();
  const sheetNames: string[] = [];
  for (const sheet of parseSheets(workbookXml)) {
    sheetNames.push(sheet.name);
    const partPath = paths.sheetByRId.get(sheet.rId);
    if (partPath === undefined) continue; // dangling rId — skip
    const entry = entryByPath.get(partPath.toLowerCase());
    if (entry === undefined) continue;
    sheetEntryByName.set(sheet.name, entry);
  }

  return { paths, workbookXml, entryByPath, sheetEntryByName, sheetNames };
}

/**
 * Return sheet names without reading any row data.
 *
 * Reads only the OPC indirection chain: ~64 KiB tail (Central Directory) +
 * `_rels/.rels` + workbook part + workbook rels. Total ≈ 100 KiB on a
 * typical workbook regardless of file size.
 */
export async function openXlsxWorkbook(
  file: File,
  signal?: AbortSignal,
): Promise<WorkbookInfo> {
  const { sheetNames } = await resolvePackage(file, signal);
  return { filename: file.name, sheetNames, format: 'xlsx' };
}

/**
 * Stream rows from the chosen sheet.
 *
 * Memory profile (1 GB workbook with small sharedStrings):
 *   ~ sharedStrings size + 64 KiB DecompressionStream window + one Row
 *   = a few MiB peak, independent of sheet length.
 *
 * Note: the function returns a fresh AsyncIterable each call. Iterating
 * twice will run the pipeline twice.
 */
export function streamXlsxRows(
  file: File,
  options?: XlsxStreamOptions,
): AsyncIterable<Row> {
  const opts = resolveOptions(options);
  return {
    [Symbol.asyncIterator](): AsyncIterator<Row> {
      return streamXlsxRowsImpl(file, opts);
    },
  };
}

async function* streamXlsxRowsImpl(
  file: File,
  opts: ResolvedOptions,
): AsyncGenerator<Row, void, unknown> {
  const { signal } = opts;
  checkAbort(signal);

  const { paths, workbookXml, entryByPath, sheetEntryByName, sheetNames } = await resolvePackage(
    file,
    signal,
  );

  const targetName = opts.sheetName ?? sheetNames[0];
  if (targetName === undefined) {
    // No sheets in workbook — return empty iterator
    return;
  }
  const sheetEntry = sheetEntryByName.get(targetName);
  if (sheetEntry === undefined) {
    throw new SheetNotFoundError(targetName, sheetNames);
  }

  const stylesPromise =
    opts.parseDates && paths.styles
      ? loadDateFormatMask(file, entryByPath, paths.styles)
      : Promise.resolve(new Set<number>());

  let sharedStrings: string[];
  let dateFormatStyleIds: Set<number>;

  if (paths.sharedStrings !== undefined && opts.maxRows < Number.POSITIVE_INFINITY) {
    // Two-pass lazy loading: collect only the shared-string indices used by
    // the first maxRows rows, then load just those entries. Memory is
    // proportional to the number of rows read, not to sharedStrings size.
    const { indices: neededIndices, atRiskRows } = await abortable(
      collectSharedStringIndices(file, sheetEntry, opts.maxRows, opts.keepBlankRows, signal),
      signal,
    );
    checkAbort(signal);
    [sharedStrings, dateFormatStyleIds] = await abortable(
      Promise.all([
        loadSharedStringsSelective(
          file,
          entryByPath,
          paths.sharedStrings,
          neededIndices,
          opts.sharedStringsMaxBytes,
          signal,
        ),
        stylesPromise,
      ]),
      signal,
    );
    // Pass 1 counted rows made only of shared strings as data; if one of them
    // is all "" or missing, the reader skips it and needs strings pass 1 never saw.
    if (atRiskRows.some((row) => row.every((i) => !sharedStrings[i]))) {
      sharedStrings = await abortable(
        loadSharedStrings(file, entryByPath, paths.sharedStrings, opts.sharedStringsMaxBytes),
        signal,
      );
    }
  } else {
    [sharedStrings, dateFormatStyleIds] = await abortable(
      Promise.all([
        paths.sharedStrings
          ? loadSharedStrings(file, entryByPath, paths.sharedStrings, opts.sharedStringsMaxBytes)
          : Promise.resolve<string[]>([]),
        stylesPromise,
      ]),
      signal,
    );
  }
  checkAbort(signal);

  const stream = await abortable(openDecompressedStream(file, sheetEntry), signal);
  // DOM lib types TextDecoderStream's writable as WritableStream<BufferSource>
  // but pipeThrough expects matching <Uint8Array, …> — same shim used in
  // zip/reader.ts. The runtime contract is identical.
  const td = new TextDecoderStream('utf-8') as unknown as ReadableWritablePair<
    string,
    Uint8Array
  >;
  const reader = stream.pipeThrough(td).getReader();

  const parser = createRowParser({
    sharedStrings,
    dateFormatStyleIds,
    parseDates: opts.parseDates,
    date1904: isDate1904(workbookXml),
    trackRowGaps: opts.keepBlankRows,
  });

  let yielded = 0;

  try {
    while (yielded < opts.maxRows) {
      checkAbort(signal);
      const { done, value } = await abortable(reader.read(), signal);
      if (done) {
        for (const parsed of withGaps(parser.end(), parser.lastGaps())) {
          const row = applyKeepBlankRows(parsed, opts.keepBlankRows);
          if (row === undefined) continue;
          yield row;
          yielded++;
          if (yielded >= opts.maxRows) return;
          checkAbort(signal);
        }
        return;
      }
      for (const parsed of withGaps(parser.push(value), parser.lastGaps())) {
        const row = applyKeepBlankRows(parsed, opts.keepBlankRows);
        if (row === undefined) continue;
        yield row;
        yielded++;
        if (yielded >= opts.maxRows) return;
        // Re-check between buffered rows: when the parser drains many rows
        // from a single chunk, the consumer may have aborted in between.
        checkAbort(signal);
      }
    }
  } finally {
    // Triggered on natural completion, maxRows return, iterator break,
    // and abort. Cancelling the reader propagates cancellation up the
    // pipeline (DecompressionStream → Blob slice), so no further bytes
    // are fetched or decompressed.
    try {
      await reader.cancel();
    } catch {
      /* the reader may already be closed; ignore */
    }
  }
}

// ─── helpers ────────────────────────────────────────────────────────────────

/** Yields each parsed row, preceded by one `[]` per missing row before it. */
function* withGaps(rows: Row[], gaps: readonly number[]): Generator<Row> {
  for (let i = 0; i < rows.length; i++) {
    for (let g = gaps[i] ?? 0; g > 0; g--) yield [];
    yield rows[i]!;
  }
}

async function loadSharedStrings(
  file: Blob,
  entryByPath: Map<string, ZipEntry>,
  path: string,
  maxBytes: number,
): Promise<string[]> {
  const entry = entryByPath.get(path.toLowerCase());
  if (entry === undefined) return [];
  if (entry.uncompressedSize > maxBytes) {
    throw new SharedStringsTooLargeError(entry.uncompressedSize, maxBytes);
  }
  const xml = await readEntryToString(file, entry, maxBytes);
  return parseSharedStrings(xml);
}

async function loadDateFormatMask(
  file: Blob,
  entryByPath: Map<string, ZipEntry>,
  path: string,
): Promise<Set<number>> {
  const entry = entryByPath.get(path.toLowerCase());
  if (entry === undefined) return new Set();
  const xml = await readEntryToString(file, entry, SMALL_PART_LIMIT);
  return parseDateFormatMask(xml);
}

// ─── lazy sharedStrings helpers ──────────────────────────────────────────────

/**
 * Pass 1 of the lazy-sharedStrings path: run the real row parser over the
 * sheet and collect the shared-string indices referenced by the rows the
 * reader will yield first (`maxRows` of them, counted as the reader counts).
 *
 * Each lookup is recorded and answered with a non-empty stand-in, so blank-row
 * decisions match the reader's except for rows whose strings turn out to be
 * `""` or missing. Counted rows whose only values are shared strings are
 * returned in `atRiskRows` (their indices) so the caller can check them.
 */
async function collectSharedStringIndices(
  file: Blob,
  sheetEntry: ZipEntry,
  maxRows: number,
  keepBlankRows: boolean,
  signal: AbortSignal | undefined,
): Promise<{ indices: Set<number>; atRiskRows: number[][] }> {
  const indices = new Set<number>();
  const atRiskRows: number[][] = [];
  const recorder = new Proxy<string[]>([], {
    get(target, key) {
      if (typeof key === 'string') {
        const idx = Number(key);
        if (Number.isInteger(idx) && idx >= 0) {
          indices.add(idx);
          // NUL cannot occur in XML text, so no real cell value starts with it.
          return `\0${idx}`;
        }
      }
      return Reflect.get(target, key);
    },
  });
  const parser = createRowParser({
    sharedStrings: recorder,
    dateFormatStyleIds: new Set(),
    parseDates: false,
    trackRowGaps: keepBlankRows,
  });

  const stream = await abortable(openDecompressedStream(file, sheetEntry), signal);
  const td = new TextDecoderStream('utf-8') as unknown as ReadableWritablePair<string, Uint8Array>;
  const reader = stream.pipeThrough(td).getReader();

  let counted = 0;
  // Returns true once `maxRows` rows are covered.
  function count(rows: Row[]): boolean {
    const gaps = parser.lastGaps();
    for (let i = 0; i < rows.length; i++) {
      if (keepBlankRows) counted += (gaps[i] ?? 0) + 1;
      else if (applyKeepBlankRows(rows[i]!, false) !== undefined) {
        counted++;
        const row = rows[i]!.filter((v) => v !== null && v !== '');
        if (row.every((v) => typeof v === 'string' && v[0] === '\0')) {
          atRiskRows.push(row.map((v) => Number((v as string).slice(1))));
        }
      }
      if (counted >= maxRows) return true;
    }
    return false;
  }

  try {
    while (true) {
      checkAbort(signal);
      const { done, value } = await abortable(reader.read(), signal);
      if (done) {
        count(parser.end());
        break;
      }
      if (count(parser.push(value))) break;
    }
  } finally {
    try { await reader.cancel(); } catch { /* already closed */ }
  }

  return { indices, atRiskRows };
}

// Regex to find <si> (or <ns:si>) opening and closing tags in sharedStrings.xml.
const SI_OPEN_RE = /<(?:[a-zA-Z][\w-]*:)?si(?:\s[^>]*|\/?)>/;
const SI_CLOSE_RE = /<\/(?:[a-zA-Z][\w-]*:)?si>/;

/**
 * Pass 2 of the lazy-sharedStrings path: stream sharedStrings.xml and keep
 * only the entries whose indices appear in `needed`. Returns a sparse array
 * (unneeded indices are `undefined`) so that `sharedStrings[idx] ?? null`
 * in the row parser continues to work without changes.
 */
async function loadSharedStringsSelective(
  file: Blob,
  entryByPath: Map<string, ZipEntry>,
  path: string,
  needed: Set<number>,
  maxBytes: number,
  signal: AbortSignal | undefined,
): Promise<string[]> {
  const entry = entryByPath.get(path.toLowerCase());
  if (entry === undefined) return [];

  const result: string[] = [];
  if (needed.size === 0) return result;

  let maxNeeded = -1;
  for (const idx of needed) if (idx > maxNeeded) maxNeeded = idx;

  const stream = await openDecompressedStream(file, entry);
  const td = new TextDecoderStream('utf-8') as unknown as ReadableWritablePair<string, Uint8Array>;
  const reader = stream.pipeThrough(td).getReader();

  let buf = '';
  let siIdx = 0;
  let inSi = false;
  let siAccum = '';
  let done = false;

  function processBuf(): void {
    while (!done && buf.length > 0) {
      if (!inSi) {
        const m = SI_OPEN_RE.exec(buf);
        if (!m) {
          // Keep from last '<' to handle tags that span chunk boundaries.
          const lt = buf.lastIndexOf('<');
          buf = lt >= 0 ? buf.slice(lt) : '';
          return;
        }
        const selfClose = m[0].endsWith('/>');
        buf = buf.slice(m.index + m[0].length);
        if (selfClose) {
          if (needed.has(siIdx)) result[siIdx] = '';
          siIdx++;
          if (siIdx > maxNeeded) done = true;
        } else {
          inSi = true;
          siAccum = '';
        }
      } else {
        const m = SI_CLOSE_RE.exec(buf);
        if (!m) {
          // Accumulate all but a trailing window that might hold a partial tag.
          const lt = buf.lastIndexOf('<');
          if (lt > 0) {
            siAccum += buf.slice(0, lt);
            buf = buf.slice(lt);
          } else if (lt === -1) {
            siAccum += buf;
            buf = '';
          }
          // lt === 0: '<' is at the start — keep buf as-is until more data.
          return;
        }
        siAccum += buf.slice(0, m.index);
        buf = buf.slice(m.index + m[0].length);
        inSi = false;
        if (needed.has(siIdx)) result[siIdx] = parseSingleSharedString(siAccum);
        siIdx++;
        siAccum = '';
        if (siIdx > maxNeeded) done = true;
      }
    }
  }

  try {
    while (true) {
      const { done: readDone, value } = await abortable(reader.read(), signal);
      if (readDone) break;
      buf += value;
      processBuf();
      if (done) break;
      // One unfinished <si> (e.g. endless <r><t> runs) or tag must not grow without bound.
      if (siAccum.length + buf.length > maxBytes) {
        throw new XlsxStreamError(
          `A single shared string exceeds sharedStringsMaxBytes (${maxBytes}); sharedStrings.xml is malformed`,
        );
      }
    }
  } finally {
    try { await reader.cancel(); } catch { /* already closed */ }
  }

  return result;
}
