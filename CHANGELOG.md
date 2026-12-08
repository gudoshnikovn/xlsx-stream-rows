# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

Earlier versions are documented in [GitHub Releases](https://github.com/gudoshnikovn/xlsx-stream-rows/releases).

## [1.4.1] - 2026-12-08

### Fixed

- **`maxRows` previews of large XLSX files are fast again when the file contains empty shared strings.** In 1.4.0 a single empty shared string in the preview rows made the reader load the entire shared-strings table, so a 10-row preview of a large file could take hundreds of milliseconds and several hundred MB of memory instead of a few milliseconds. The full load now happens only when a preview row may actually turn out blank. ([#14](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/14))

## [1.4.0] - 2026-12-08

> **⚠️ Behaviour changes — read before upgrading**
>
> - **Blank rows are now skipped by default in every format.** CSV blank lines no longer yield `[""]`, and lines made only of separators (e.g. `,,`) no longer yield a row of empty strings. XLSX rows that exist only for formatting no longer yield `[]`. Pass `keepBlankRows: true` to get blank rows back.
> - **XLS dates are now UTC, like XLSX.** Previously they were built in the machine's local time zone. Code that reads XLS dates with local getters (`getHours()`, `toLocaleString()` without `timeZone`) must switch to `getUTC*()` / `toISOString()`.
> - **An explicit `csvEncoding` now wins over a BOM.** If you pass `csvEncoding` for a file whose BOM indicates a different encoding, your encoding is now used.
> - **More malformed files are rejected.** Files that exceed Excel's limits or look corrupted now throw an `XlsxStreamError` instead of being read partially or exhausting memory. See Security below.

### Added

- **`keepBlankRows` option** (default `false`). When `true`, every blank row is yielded as `[]`, so the row at index `i` is spreadsheet row `i + 1` and validation errors can cite real row numbers. XLSX also fills in rows the file omits, and XLS includes the rows above the sheet's used range. Kept blank rows count toward `maxRows`. ([#8](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/8))

### Changed

- **Blank rows are skipped by default in every format.** A row is blank when it has no cells or every value is empty. Previously CSV yielded blank lines as `[""]` (or a row of empty strings for lines like `,,`) and XLSX yielded formatted-but-empty rows as `[]`. XLS already skipped empty rows; rows holding only empty strings are now skipped too. ([#8](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/8))
- **An explicit `csvEncoding` takes precedence over a byte order mark.** Previously a UTF-8 or UTF-16 BOM overrode the encoding you passed. The BOM bytes are still skipped, and without `csvEncoding` the BOM still selects the encoding. ([#6](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/6))
- **XLS dates are returned as UTC instants, the same as XLSX.** Previously they came from SheetJS in the machine's local time zone, so the same file gave different instants on different machines. The library now converts XLS date serials itself, so an XLS file and an XLSX file with the same cells return identical dates.
- **Documented that returned `Date` values are UTC.** XLSX and XLS dates and times are UTC instants: read them with `getUTC*()` / `toISOString()` or format them with `{ timeZone: 'UTC' }`. Time-only cells come back on 1899-12-31 with the time of day in the UTC fields. See "Dates are UTC" in the README. ([#1](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/1))

### Fixed

- **Workbooks using the 1904 date system** (common for files created on older Macs) now return the correct dates instead of dates about four years too early. ([#4](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/4))
- **Number formats with escaped letters**, such as `0.0\ \h`, are no longer mistaken for date formats, so those cells stay numbers. ([#5](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/5))
- **Custom date formats containing a slash**, such as `dd/mm/yyyy`, are now detected, so those cells are returned as `Date` instead of numbers. ([#11](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/11))
- **XLSX cells whose reference has no column letters** (e.g. `r="1"`) were silently dropped; they now throw a clear error.

### Security

These changes harden the reader against malformed or malicious files. All new errors are thrown as `XlsxStreamError` (or a subclass), so a single `instanceof XlsxStreamError` check catches them.

- **The ZIP entry size cap is enforced on the actual decompressed data.** Previously a forged size in the ZIP directory could bypass the cap and make the reader decompress far more than allowed. ([#2](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/2))
- **Cell references beyond column XFD** (Excel's last column) now throw a clear error instead of crashing or allocating huge arrays. ([#3](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/3))
- **CSV fields and XLSX tag and text data are capped at 32 MiB.** Malformed input, such as an unterminated quote, now fails with a clear error instead of consuming memory without bound, and it fails much faster than before. ([#7](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/7))
- **Rows are capped at 16,384 cells** (Excel's column count) and inline string text is length-capped. With `maxRows`, shared strings loaded on demand now respect `sharedStringsMaxBytes`, so a malformed `sharedStrings.xml` can no longer grow memory without bound. ([#12](https://github.com/gudoshnikovn/xlsx-stream-rows/issues/12))

[1.4.1]: https://github.com/gudoshnikovn/xlsx-stream-rows/compare/v1.4.0...v1.4.1
[1.4.0]: https://github.com/gudoshnikovn/xlsx-stream-rows/compare/v.1.3.2...v1.4.0
