# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [3.0.0] - 2026-12-18

### Breaking Changes
- Require Bun 1.4.5+ for its `DecompressionStream`/zlib security fixes and `CompressionStream` compression levels; upgrade application, CI, and Docker runtimes before updating
- Worksheet names are validated against Excel's rules when writing: non-empty, at most 31 characters, none of `[ ] : * ? / \`, no control characters, no leading/trailing apostrophe, not `History`, and unique case-insensitively. Invalid names now throw instead of producing a workbook Excel reports as corrupt. Streaming writers check `sheetName` and `addSheet()` names up front

### Changed
- Streaming XLSX writers compress entries with native `CompressionStream('deflate-raw')` instead of `node:zlib` streams (about 7–12% faster compression, identical output)
- CSV writers quote fields containing `,`, `;`, tab, or `|` even when they are not the configured delimiter
- Reading now rejects workbooks whose sparse cell references would materialize more than 16,777,216 empty filler cells per worksheet (67,108,864 when streaming)
- Cell references outside Excel bounds (row > 1,048,576 or column > XFD) now throw instead of being accepted
- `NaN`, `Infinity`, and invalid `Date` cell values are written as empty cells instead of producing an unreadable workbook
- XML-invalid control characters (U+0000–U+0008, U+000B, U+000C, U+000E–U+001F, U+FFFE, U+FFFF) are stripped from written text
- Runtime image formats other than `png`, `jpeg`, `jpg`, and `gif` now throw when writing; such images are skipped when reading
- CSV rows are limited to 65,536 fields
- `Content-Disposition` now adds an RFC 6266 `filename*` UTF-8 value with an ASCII fallback for non-ASCII filenames
- Upgrade dev tooling to TypeScript 7.1, Biome 2.6, and `@types/bun` 1.4.5

### Fixed
- CSV writers no longer prefix real negative numbers such as `-5` with `'`; formula neutralization applies to strings only
- `Content-Disposition` no longer throws for filenames containing characters outside Latin-1, such as Vietnamese or Chinese
- Cancel the source reader when uncompressed streaming ZIP entries fail mid-copy

### Security
- Escape hyperlink targets in worksheet relationships; crafted URLs could inject external relationships and URLs containing `&` produced corrupt workbooks
- Prevent memory exhaustion from sparse cell references, negative `<col min>` ranges, and out-of-bounds comment references in crafted XLSX files
- Enforce the XML node limit before building the parse tree
- Avoid quadratic number-format analysis on every numeric cell
- Bound fields per CSV row to stop memory exhaustion from delimiter-only input
- Prevent CSV formula injection through a second field when spreadsheet apps split on `;`, tab, or `|` (e.g. `x;=cmd`)
- Reject image formats that could place `../` paths into the ZIP output
- Upgrade `fflate` to 0.8.4

## [2.0.0] - 2026-09-06

### Breaking Changes
- Require Bun 1.4.0+; upgrade application, CI, and Docker runtimes before updating
- Reject malformed XML and DTDs that the previous parser could accept
- Local streaming exports use owner-only file permissions (`0600`); explicitly grant access when another OS user needs to read the output

### Added
- Add `readExcelValuesStream()` for bounded values-only batches without intermediate cell/row objects
- Add password-to-open encryption for XLSX file/buffer and template exports using Office Agile AES-256/SHA-512
- Add `readExcelObjectsStream()` with typed header mapping, explicit coercion, and per-cell validation errors
- Add cancellation and awaited stage/row progress callbacks to `readExcelStream()`
- Add `readExcelInfo()` to inspect sheet names, visibility, and workbook metadata without loading worksheet data
- Add `includeImages`, `includeComments`, and `includeTables` options to skip unused resources during buffered XLSX reads
- Add row ranges, per-sheet row limits, and column selection to `readExcelStream()` via `ExcelReadStreamOptions`, preserving original row and column indices

### Changed
- Reduce encrypted file export memory with a 1 MiB threshold and encrypted-only temporary staging for larger ZIP output
- Replace the custom XML parser with Bun's native parser
- Optimize XLSX reads and buffered/streaming writes with native compression, CRC32, and XML escaping
- Reduce streaming read time and peak memory with bounded XML batches and backpressure
- Skip decompression of unselected worksheets and disabled styles when reading XLSX
- Reduce export memory with batched XML assembly, sequential worksheet packaging, and disk staging for large file writes

### Fixed
- Clean up temporary XLSX responses on export, header, and stream failures
- Enforce CSV field limits consistently and preserve escaped quotes, CRLF, and UTF-8 across stream chunks
- Restrict temporary files to private directories with owner-only permissions
- Upgrade `fflate` to 0.8.3 to fix malformed ZIP64 archives hanging synchronous extraction (CVE-2026-45820)
- Release the ZIP source reader even when stream cancellation fails
- Preserve CDATA and whitespace-only text, reject malformed XML, and clean up temporary files on errors or cancellation
- Stop queued flushes after output errors and cancel native compression on source or destination failures

## [1.2.1] - 2026-03-17

### Fixed
- Resolve XML entity decoding and template-mode cell patch handling
- Remove redundant runtime patterns that triggered IDE warnings in ZIP and streaming writer code paths

### Security
- Prevent double-unescape issues when decoding XML entities
- Harden template mode further against prototype-polluting input keys

## [1.2.0] - 2026-03-17

### Added
- Initial public release of `bun-excel`, renamed from `bun-spreadsheet`
- Core Excel (.xlsx) read/write with full styling support
- CSV read/write with auto-type detection
- Streaming CSV (read + write) with `AsyncGenerator` and `FileSink`
- Streaming Excel write with immediate row serialization (`createExcelStream`)
- Chunked streaming Excel write with disk-backed low-memory output (`createChunkedExcelStream`)
- Multi-sheet Excel streaming (`createMultiSheetExcelStream`)
- Bun-native `readExcelStream()` for row-by-row XLSX reads from local files, `Bun.file(...)`, and `S3File` sources
- Template mode via `loadExcelTemplate()` and `ExcelTemplate` for loading an existing workbook, updating cells or named ranges, and writing the result back out
- Production-oriented Excel export helpers via `exportExcelRows()`, `exportMultiSheetExcel()`, `buildExcelResponse()`, and streaming `Response` helpers with progress callbacks, abort support, and export diagnostics
- Cell styles: font, fill, border, alignment, number formats
- Rich text support for partial cell formatting
- Cell comments / notes support across normal, streaming, chunked, and multi-sheet Excel writers
- Hyperlinks (external URL, mailto, internal sheet references)
- Worksheet image embedding support for PNG, JPEG, and GIF assets via `worksheet.images`
- Structured table support via `worksheet.tables`, including read/write of table definitions and streaming writer support
- Merged cells (read + write)
- Freeze panes and split views (read + write)
- Formula support (read + write with cached results)
- Data validation support for dropdown lists, number ranges, date limits, and custom formulas
- Conditional formatting support for highlight rules, color scales, data bars, and icon sets
- Auto filter support via worksheet-level `autoFilter`
- Workbook metadata read/write support for `creator`, `created`, and `modified`
- Workbook and worksheet view settings, page setup, header/footer, outline levels, sheet state, protection, and defined names
- Worksheet row/column utility operations
- Bun-native file target support for local paths, `Bun.file(...)`, and `S3File`
- Direct Bun S3 object-target support for CSV and Excel streaming writers via `S3File.writer()`
- Comprehensive benchmarks, examples, and API documentation

### Changed
- Publish built runtime files from `dist/` instead of exposing TypeScript source files directly
- Use standard `dist/index.js` + `dist/index.d.ts` entrypoints for normal npm consumption
- Replace the publish-time `prepare` hook setup with a dedicated `setup:hooks` development script
- Switch `createExcelStream()` to the same disk-backed Bun `FileSink`/temp-file path instead of buffering serialized row XML in memory
- Refactor `createChunkedExcelStream()` to stream worksheet XML and ZIP output incrementally instead of materializing the full worksheet/archive in memory at `end()`
- Refactor multi-sheet streaming writes to assemble worksheets from disk-backed temp files rather than buffering all rows in memory
- Use `Bun.file().bytes()` for XLSX reads and `Bun.file(path).delete()` for temp-file cleanup on Bun runtime paths
- Add `FileSource` / `FileTarget` support so CSV/XLSX read and write APIs accept `BunFile` and `S3File` in addition to local path strings
- Rename the project and npm package from `bun-spreadsheet` to `bun-excel`
- Add Bun-only runtime compatibility notes to the README files

### Security
- Harden CSV export against formula injection
- Add ZIP bomb and oversized input guards for CSV/XLSX reading paths
- Sanitize numeric runtime values before writing XML attributes
- Clean up temp worksheet files on `readExcelStream()` failure paths
- Validate image coordinates and template-mode worksheet bounds against Excel limits
