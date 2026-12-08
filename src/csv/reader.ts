/**
 * CSV streaming reader. Pipes `File.stream()` through `TextDecoderStream`
 * into the incremental CSV parser, yielding rows on demand.
 *
 * Memory profile: the parser keeps at most one in-flight row, the decoder
 * keeps a small internal window, and the `Blob.stream()` underneath pulls
 * bytes lazily. A 1 GB CSV reads in the same memory envelope as a 1 KB one.
 */

import { createCsvParser } from './parser.js';
import { checkAbort, abortable } from '../utils/abort.js';
import { applyKeepBlankRows } from '../utils/blankRow.js';
import type { Row } from '../types.js';

export interface CsvStreamOptions {
  /** Stop after yielding this many rows. */
  maxRows?: number;
  /**
   * Text encoding to use. When omitted, a UTF-8 / UTF-16 LE / UTF-16 BE BOM
   * selects the encoding, else 'utf-8'. An explicit encoding always wins; a
   * leading BOM is still skipped.
   */
  encoding?: string;
  /**
   * Field separator character. Defaults to `'\t'` for `.tsv` files, `','`
   * for everything else. Pass any single character to override.
   */
  separator?: string;
  /** Yield blank lines as `[]` instead of skipping them. Default `false`. */
  keepBlankRows?: boolean;
  signal?: AbortSignal;
}

export interface CsvWorkbookInfo {
  filename: string;
  sheetNames: string[];
  format: 'csv';
}

interface ResolvedCsvOptions {
  maxRows: number;
  encoding: string | undefined;
  separator: string | undefined;
  keepBlankRows: boolean;
  signal: AbortSignal | undefined;
}

function resolveOptions(o: CsvStreamOptions | undefined): ResolvedCsvOptions {
  return {
    maxRows: o?.maxRows ?? Number.POSITIVE_INFINITY,
    encoding: o?.encoding,
    separator: o?.separator,
    keepBlankRows: o?.keepBlankRows ?? false,
    signal: o?.signal,
  };
}

function separatorForFile(file: File, explicit: string | undefined): string {
  if (explicit !== undefined) return explicit;
  const ext = file.name.slice(file.name.lastIndexOf('.') + 1).toLowerCase();
  return ext === 'tsv' ? '\t' : ',';
}

interface BomDetect {
  encoding: string;
  skip: number;
}

/**
 * Detect a leading BOM (UTF-8 EF BB BF, UTF-16 LE FF FE, UTF-16 BE FE FF).
 *
 * If found, returns the corresponding encoding and the byte count to skip.
 * Otherwise returns the caller-provided encoding with skip = 0. UTF-8 BOM
 * is in principle stripped by `TextDecoderStream` automatically, but doing
 * it ourselves keeps behaviour uniform across browsers.
 */
async function detectBom(file: Blob, fallback: string): Promise<BomDetect> {
  const head = new Uint8Array(await file.slice(0, 3).arrayBuffer());
  if (head.length >= 3 && head[0] === 0xef && head[1] === 0xbb && head[2] === 0xbf) {
    return { encoding: 'utf-8', skip: 3 };
  }
  if (head.length >= 2) {
    if (head[0] === 0xff && head[1] === 0xfe) return { encoding: 'utf-16le', skip: 2 };
    if (head[0] === 0xfe && head[1] === 0xff) return { encoding: 'utf-16be', skip: 2 };
  }
  return { encoding: fallback, skip: 0 };
}

export async function openCsvWorkbook(file: File, signal?: AbortSignal): Promise<CsvWorkbookInfo> {
  if (signal?.aborted) throw signal.reason ?? new DOMException('Aborted', 'AbortError');
  const baseName = file.name.replace(/\.[^./\\]+$/, '');
  return {
    filename: file.name,
    sheetNames: [baseName.length > 0 ? baseName : file.name],
    format: 'csv',
  };
}

/**
 * Stream rows from a CSV file. Each row is `string[]` because CSV has no
 * type information; values are returned to the caller verbatim. The function
 * still returns `Row` (`CellValue[]`) so the unified `streamRows` API can
 * mix CSV with XLSX/XLS without a type discriminator.
 */
export function streamCsvRows(file: File, options?: CsvStreamOptions): AsyncIterable<Row> {
  const opts = resolveOptions(options);
  return {
    [Symbol.asyncIterator](): AsyncIterator<Row> {
      return streamCsvRowsImpl(file, opts);
    },
  };
}

async function* streamCsvRowsImpl(
  file: File,
  opts: ResolvedCsvOptions,
): AsyncGenerator<Row, void, unknown> {
  const { signal } = opts;
  checkAbort(signal);

  const bom = await abortable(detectBom(file, 'utf-8'), signal);
  checkAbort(signal);
  const explicit = opts.encoding !== undefined;
  const encoding = opts.encoding ?? bom.encoding;

  const bytes = bom.skip > 0 ? file.slice(bom.skip) : file;
  // DOM lib types TextDecoderStream's writable as WritableStream<BufferSource>;
  // pipeThrough wants <Uint8Array, …>. Same shim as elsewhere.
  // ignoreBOM for explicit encodings: the BOM was already sliced off above, so
  // the decoder must not strip a second one.
  const td = new TextDecoderStream(encoding, {
    ignoreBOM: explicit,
  }) as unknown as ReadableWritablePair<
    string,
    Uint8Array
  >;
  const reader = bytes.stream().pipeThrough(td).getReader();
  const parser = createCsvParser(separatorForFile(file, opts.separator));

  let yielded = 0;

  try {
    while (yielded < opts.maxRows) {
      checkAbort(signal);
      const { done, value } = await abortable(reader.read(), signal);
      if (done) {
        for (const parsed of parser.end()) {
          const row = applyKeepBlankRows(parsed, opts.keepBlankRows);
          if (row === undefined) continue;
          yield row;
          yielded++;
          if (yielded >= opts.maxRows) return;
          checkAbort(signal);
        }
        return;
      }
      for (const parsed of parser.push(value)) {
        const row = applyKeepBlankRows(parsed, opts.keepBlankRows);
        if (row === undefined) continue;
        yield row;
        yielded++;
        if (yielded >= opts.maxRows) return;
        checkAbort(signal);
      }
    }
  } finally {
    try {
      await reader.cancel();
    } catch {
      /* ignore */
    }
  }
}
