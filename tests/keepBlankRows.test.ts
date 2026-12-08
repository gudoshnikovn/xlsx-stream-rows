/**
 * `keepBlankRows` (#8): blank rows are skipped by default in every format;
 * with `keepBlankRows: true` they are yielded as `[]` and the row index
 * matches the spreadsheet row number.
 */

import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';

import { SharedStringsTooLargeError, XlsxStreamError, readRows } from '../src/index.js';
import { buildXlsx } from './helpers/buildXlsx.js';

function asNamedFile(bytes: Uint8Array, name: string): File {
  return new File([bytes.slice().buffer], name);
}

const csv = (s: string): File => asNamedFile(new TextEncoder().encode(s), 'data.csv');

async function xlsx(sheetData: string, sharedStrings?: string[], deflate = false): Promise<File> {
  const bytes = await buildXlsx({
    sheets: [{ name: 'S', sheetData }],
    ...(sharedStrings ? { sharedStrings } : {}),
    deflate,
  });
  return asNamedFile(bytes, 'data.xlsx');
}

// Row 1 header, row 2 absent, row 3 formatted but empty, row 4 styled empty
// cells, row 6 data (row 5 absent).
const SPARSE = `<sheetData>
  <row r="1"><c r="A1" t="inlineStr"><is><t>h</t></is></c></row>
  <row r="3" s="1" customFormat="1"/>
  <row r="4"><c r="A4" s="1"/><c r="B4" t="str"><v></v></c></row>
  <row r="6"><c r="A6"><v>1</v></c></row>
</sheetData>`;

describe('keepBlankRows — CSV', () => {
  const text = 'h\n\n,,\nd\n';

  it('skips blank lines and separator-only lines by default', async () => {
    expect(await readRows(csv(text))).toEqual([['h'], ['d']]);
  });

  it('yields blank lines as [] when kept; final newline adds no row', async () => {
    expect(await readRows(csv(text), { keepBlankRows: true })).toEqual([
      ['h'],
      [],
      [],
      ['d'],
    ]);
  });

  it('maxRows counts kept blank rows', async () => {
    expect(await readRows(csv(text), { keepBlankRows: true, maxRows: 2 })).toEqual([
      ['h'],
      [],
    ]);
  });
});

describe('keepBlankRows — XLSX', () => {
  it('skips missing, formatted-empty and all-empty rows by default', async () => {
    expect(await readRows(await xlsx(SPARSE))).toEqual([['h'], [1]]);
  });

  it('fills missing rows so index i is row i + 1', async () => {
    const rows = await readRows(await xlsx(SPARSE), { keepBlankRows: true });
    expect(rows).toEqual([['h'], [], [], [], [], [1]]);
  });

  it('fills a leading gap before the first row', async () => {
    const sheet = '<sheetData><row r="3"><c r="A3"><v>7</v></c></row></sheetData>';
    expect(await readRows(await xlsx(sheet), { keepBlankRows: true })).toEqual([[], [], [7]]);
  });

  it('treats a row without r as previous + 1 and does not fill backwards', async () => {
    const sheet = `<sheetData>
      <row r="2"><c><v>2</v></c></row>
      <row><c><v>3</v></c></row>
      <row r="2"><c><v>9</v></c></row>
      <row r="5"><c><v>5</v></c></row>
    </sheetData>`;
    expect(await readRows(await xlsx(sheet), { keepBlankRows: true })).toEqual([
      [],
      [2],
      [3],
      [9],
      [],
      [5],
    ]);
  });

  it('yields trailing formatted empty rows as []', async () => {
    const sheet = '<sheetData><row r="1"><c><v>1</v></c></row><row r="2" s="1"/></sheetData>';
    expect(await readRows(await xlsx(sheet), { keepBlankRows: true })).toEqual([[1], []]);
  });

  it('throws XlsxStreamError for a row number beyond 1048576', async () => {
    const sheet = '<sheetData><row r="1048577"><c><v>1</v></c></row></sheetData>';
    await expect(readRows(await xlsx(sheet), { keepBlankRows: true })).rejects.toThrow(
      XlsxStreamError,
    );
  });

  it('streams a huge gap lazily: maxRows stops after 5 rows', async () => {
    const sheet = '<sheetData><row r="1000000"><c><v>1</v></c></row></sheetData>';
    const rows = await readRows(await xlsx(sheet), { keepBlankRows: true, maxRows: 5 });
    expect(rows).toEqual([[], [], [], [], []]);
  });

  it('keeps the whole gap when not limited', async () => {
    const sheet = '<sheetData><row r="1000"><c><v>1</v></c></row></sheetData>';
    const rows = await readRows(await xlsx(sheet), { keepBlankRows: true });
    expect(rows.length).toBe(1000);
    expect(rows[999]).toEqual([1]);
  });

  it('maxRows does not lose text when a row holds only an empty shared string', async () => {
    // Deflate plus the comment push row 3 into a later chunk, so the prescan
    // stops before seeing it unless it re-checks for "" strings.
    const sheet = `<sheetData>
      <row r="1"><c t="s"><v>0</v></c></row>
      <row r="2"><c t="s"><v>1</v></c></row>
      <!--${'pad '.repeat(500_000)}-->
      <row r="3"><c t="s"><v>2</v></c></row>
    </sheetData>`;
    const file = await xlsx(sheet, ['a', '', 'b'], true);
    expect(await readRows(file, { maxRows: 2 })).toEqual([['a'], ['b']]);
  });

  // Filler makes sharedStrings.xml exceed sharedStringsMaxBytes, so a full
  // load throws: the reads below show whether the fallback ran.
  const filler = 'x'.repeat(2000);

  it('maxRows skips the full shared-strings load when an empty string row has other data', async () => {
    const sheet = `<sheetData>
      <row r="1"><c><v>1</v></c><c t="s"><v>0</v></c></row>
      <row r="2"><c t="s"><v>1</v></c></row>
    </sheetData>`;
    const file = await xlsx(sheet, ['', 'b', filler]);
    expect(await readRows(file, { maxRows: 2, sharedStringsMaxBytes: 1000 })).toEqual([
      [1, ''],
      ['b'],
    ]);
  });

  it('maxRows falls back to the full load when a row of shared strings is blank', async () => {
    const sheet = `<sheetData>
      <row r="1"><c t="s"><v>0</v></c><c t="s"><v>9</v></c></row>
      <row r="2"><c t="s"><v>1</v></c></row>
    </sheetData>`;
    const file = await xlsx(sheet, ['', 'b', filler]);
    await expect(readRows(file, { maxRows: 1, sharedStringsMaxBytes: 1000 })).rejects.toThrow(
      SharedStringsTooLargeError,
    );
    expect(await readRows(file, { maxRows: 1 })).toEqual([['b']]);
  });

  it('maxRows with shared strings still resolves rows after skipped blanks', async () => {
    const sheet = `<sheetData>
      <row r="1"><c t="s"><v>0</v></c></row>
      <row r="2" s="1"/>
      <row r="3"><c s="1"/></row>
      <row r="4"><c t="s"><v>1</v></c></row>
    </sheetData>`;
    const file = await xlsx(sheet, ['a', 'b']);
    expect(await readRows(file, { maxRows: 2 })).toEqual([['a'], ['b']]);
  });
});

describe('keepBlankRows — XLS', () => {
  function xls(ws: XLSX.WorkSheet): File {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'S');
    const out = XLSX.write(wb, { bookType: 'xls', type: 'array' }) as ArrayBuffer;
    return asNamedFile(new Uint8Array(out), 'data.xls');
  }

  // Used range starts at A3: rows 1–2 are outside it, row 4 is blank.
  const sheet = (): XLSX.WorkSheet => ({
    '!ref': 'A3:B6',
    A3: { t: 's', v: 'h' },
    A5: { t: 's', v: '' },
    B5: { t: 's', v: '' },
    A6: { t: 'n', v: 1 },
  });

  it('skips blank rows by default', async () => {
    expect(await readRows(xls(sheet()))).toEqual([['h'], [1]]);
  });

  it('yields blank rows as [], including those above the used range', async () => {
    expect(await readRows(xls(sheet()), { keepBlankRows: true })).toEqual([
      [],
      [],
      ['h'],
      [],
      [],
      [1],
    ]);
  });
});
