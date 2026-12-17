# Changelog

All notable changes to `docs-scribe` are written here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the package follows
[Semantic Versioning](https://semver.org/spec/v2.0.0.html): while the version is `0.x`, a minor
version may break the published surface, and a patch never does. Dates are the publication dates on
the npm registry (UTC).

## [0.13.6] - 2026-12-17

- doc-ir 0.9.0 (cards sur un bloc table).

## [0.13.5] - 2026-12-17

### Changed

- Requires `doc-ir` 0.8.0 (an `image` block may carry `align`).

## [0.13.4] - 2026-12-15

### Changed

- Requires `doc-ir` 0.7.1 (the text conservation check reads a list number glued to its item's first word).

## [0.13.3] - 2026-12-13

### Changed

- Requires `doc-ir` 0.7.0 (a table may carry `keepsBlankColumns`).

## [0.13.2] - 2026-12-13

### Removed

- The `parse5` dependency. Google's HTML export of a Google Doc (the pictures of its drawings) is read by a small
  tokenizer of our own, its character references by the WHATWG table (2 125 names); the reading is identical on ten
  real exports.

## [0.13.1] - 2026-12-12

### Changed

- Needs `doc-ir` 0.6.0 (which adds the Wingdings table read by `pdf-skryba`); no change in what this reader publishes.

## [0.13.0] - 2026-12-03

### Removed

- The `PageTextReader` and `PageText` types (`docs-scribe/light`): no AI in this reader, and an Office file is never
  read by one; the port lives with `pdf-vizyr`. Needs `doc-ir` 0.5.0.

## [0.12.0] - 2026-12-02

The published surface is unchanged. Every JPEG this package re-encodes (a reduced or a cropped picture) gets new
bytes: libjpeg-turbo's encoder's.

### Changed

- `jpeg-skryba` 0.5.0. A re-encoded picture is now the file libjpeg-turbo writes for the same pixels, quality and
  4:2:0 sampling, byte for byte: its integer forward DCT and quantisation, one DQT and one DHT segment per table (16
  bytes more per file). The pixels read from a JPEG do not change (every picture is decoded at its full size here:
  the reduced-size decoding of 0.5.0 is not used). On the 31 JPEGs of the public fixtures, decoded then re-encoded at
  quality 80: 1 498 743 bytes in total (1 495 701 before, +0.20 %), 1 588 707 with the example tables (1 585 924);
  the round trip's PSNR is 40.17 dB on average (40.12 before).
- The tolerant reading of 0.5.0 (a damaged JPEG read as libjpeg reads it) is not used: a damaged JPEG is kept as it
  is, as before.

## [0.11.0] - 2026-12-02

The published surface is unchanged. The pixels read from a JPEG change by at most one level, so every JPEG this
package re-encodes (a reduced or a cropped picture) gets new bytes.

### Changed

- The colours of a grey, YCbCr or RGB JPEG are `jpeg-skryba`'s (0.4.0), libjpeg-turbo's fixed-point conversion,
  rounded; the float conversion of this package truncated. On the 31 JPEGs of the public fixtures, 47 % of the pixels
  are one level lighter in at least one channel (0 to 99 % of a picture), never more than one level, mean 0.27. Such a
  picture is decoded straight to RGBA, each row converted as it is decoded: the buffer of components is no longer
  held beside the pixels (36 MB at 12 megapixels).
- A YCCK JPEG is turned into CMYK by `jpeg-skryba` (libjpeg's conversion), then into RGB by the rule kept here
  (jpeg-js's formula), as a CMYK one.
- The JPEG encoder is `jpeg-skryba`'s: this package's encoder, moved there, the same bytes for the same pixels.
  `src/extractor/jpeg/encode.ts` leaves; the notice of jpeg-js's encoder leaves `THIRD-PARTY.md` with it.
- The fixture JPEGs decoded then re-encoded at quality 80 total 1 495 701 bytes (1 497 959 before), 1 585 924 with the
  example tables (1 587 560).

### Fixed

- A two-component JPEG is refused (`JpegNotHandledError`, `component-count`) instead of being converted as if it
  were CMYK, which read the next pixel's samples and past the buffer on the last one and returned a garbage picture
  (a regression of 0.10.0; this package's own decoder refused it before). Prepared as 0.10.1, never published.
- Encoder (through `jpeg-skryba` 0.4.0): symbol counts whose Huffman tree is deeper than 32 bits made a table that
  missed a symbol, and a corrupt JPEG; such a picture is written with the standard's example tables.

### Removed

- Three test files no test read: `fixtures/jpeg/ours-420-64x48.jpg`, `ours-420-64x48.pillow-rgb.bin`,
  `pillow-422-baseline-2144x1424.bin`.

## [0.10.0] - 2026-12-02

### Changed

- The JPEG decoding is the `jpeg-skryba` dependency (0.3.0), no longer a decoder of this package: about 3 000 lines
  fewer, one decoder kept for the PDF and the Office readers. Pictures are rendered as libjpeg-turbo renders them
  (accurate integer inverse DCT, fancy upsampling): on the 31 JPEGs of the public fixtures, the decoded pixels moved by
  at most 3 levels of 255 (mean 0.15 at worst), no refusal changed. The decoder bounds the work of progressive scans
  (`work-limit`), as this package's did.
- Three components with an Adobe APP14 transform 0 are read as RGB, as libjpeg reads them; they were refused (two
  readings disagreed).
- The conversion of the decoded components to RGBA stays here, with jpeg-js's colour formulas; the encoder is unchanged.

## [0.9.1] - 2026-12-02

Documentation only: no change to the code or the published surface.

### Fixed

- README: the refusal example reads `code` through a type guard, as a TypeScript caller must (it did not compile).

### Added

- A repository test that type-checks every code example of the README against the public entries and runs the
  complete example on a fixture.

## [0.9.0] - 2026-11-30

Moves to `doc-ir` 0.4.0 (a dependency at exactly `0.4.0`): the types the readers hand back state facts of the document,
in the words of the norms the formats follow. Every change below breaks the published surface; no deprecated alias is
kept.

### Changed (breaking)

- Chart drawing (`ChartDrawing`, re-exported): `type` → `plot`, `barDirection`, `grouping`, in the words of ECMA-376
  Part 1 §21.2. `"bar"` → `{ plot: "bar", barDirection: "col", grouping: "clustered" }`, `"stackBar"` →
  `{ plot: "bar", barDirection: "col", grouping: "stacked" }`, `"hBar"` →
  `{ plot: "bar", barDirection: "bar", grouping: "clustered" }`, `"hStackBar"` →
  `{ plot: "bar", barDirection: "bar", grouping: "stacked" }`, `"line"` → `{ plot: "line", grouping: "standard" }`,
  `"pie"` → `{ plot: "pie" }`, `"donut"` → `{ plot: "doughnut" }`. A bar group whose `c:grouping` is absent or
  `standard` is read as `clustered`. `ChartDrawing` is an intersection type, no longer an interface.
- `PageLanguage` (re-exported): `"fr" | "en"` → `string`, a BCP 47 language tag. The readers fold it by its primary
  subtag, case ignored: French for `fr` (`fr-FR`, `fr-CA`…), English for any other language. `"fr"` and `"en"` give the
  same output as before.
- Number formats: a spreadsheet's locale words are folded the same way, so a locale written `fr_FR` or `fr-CA` now
  reads French; only `fr` did before.
- `VisionPort` → `PageTextReader`, `VisionResult` → `PageText` (re-exported from `docs-scribe/light`).
- Links: a link target the file writes as `drive:<id>` is an ordinary href, passed through as the file writes it; it
  used to be dropped (text, no link). Only the anchor form the library mints (`#<name>`) is still refused from a file.
  A consumer that rewrites hrefs into a `drive:` form guards that form itself.

### Removed (breaking)

- The `layout` field of a Word `columns` block (`two_equal`, `two_left_sidebar`, `two_right_sidebar`, `three_equal`,
  `three_with_sidebars`): the cells hold the facts a layout needs (their number, a cell holding only a picture), and a
  consumer deduces its layout from them. Which tables become `columns` is unchanged.
- `ImageRef.payloadRef` (re-exported `ImageRef`): written by no reader.

## [0.8.0] - 2026-11-29

### Added

- Two notices, from `doc-ir` 0.3.0 (now a dependency at exactly `0.3.0`): `number-format-unsupported` (per sheet, the
  cells published empty because their number format code is outside what the reader writes) and
  `conditional-format-unread` (per sheet, the numeric cells whose number format a conditional-formatting rule the
  reader does not evaluate could have changed). The re-exported notice union gains both kinds: an exhaustive `switch`
  may break, hence a minor version.
- Word: a plain-text content control bound to data (`w:dataBinding`) shows the bound value when its path is a simple
  absolute path into a Custom XML Data part; otherwise its cached content stays. Which controls take their value is
  decided once per document, in document order, under a total budget of characters published and nodes walked.
- Excel: a `cellIs` conditional format with constant operands whose differential format carries a number format now
  changes the cell's text, by priority and `stopIfTrue`; the work is bounded per sheet.

### Changed

- Excel: a number under a format code outside what the reader writes is published empty and counted, no longer as its
  stored value; a code the reader writes that cannot show the value keeps the stored value, as before. A `t="d"` date
  cell follows the same rule, in the workbook's own date system (`date1904`).
- The word-loss check follows the reader on each of these points (bound controls, conditional formats, emptied cells,
  the date system, the `mc:AlternateContent` branch PowerPoint renders), so no published difference is counted as a
  lost word.

### Fixed

- Word: a text box wholly off the page is no longer published when it is placed from the margin (`w:pgMar`), or when it
  is a VML box placed from the page or the margin; a box partly on the page is still published.
- PowerPoint, word-loss check: the `mc:AlternateContent` branch is chosen by the reader's own rule (the first
  `mc:Choice` whose `Requires` PowerPoint understands), so the words of a Choice PowerPoint does not show are no longer
  counted lost.
- Reading a part with many namespace declarations is linear: the scope is no longer copied per declaring element, nor
  walked link by link, and the XML reader's namespace checker no longer re-hashes its map at each declaring element
  (a 603 KB part of 10 × 900 declarations took 63 s).

### Documented

- Written as limits at the code: a formula cell publishes its cached value, never a recalculation; an image's
  description (alternative text) is never read in Word, PowerPoint or Excel; the image-only `mc:Fallback` of a Choice
  Office understands but the reader cannot read stays published.

## [0.7.1] - 2026-11-28

### Changed

- No change to the published code. The tests that read only public documents are back in this repository, and
  the development dependencies are at their latest (TypeScript 7 checks the types beside TypeScript 6).

## [0.7.0] - 2026-11-24

### Changed

- `doc-ir` moves to `^0.2.0`. Its notice union gains the PDF kind `pdf-part-unread`, which this
  package never produces; the re-exported union may still break an exhaustive `switch`, hence a
  minor version. No change to what this package reads or returns.

## [0.6.0] - 2026-11-20

### Changed

- `doc-ir` becomes a dependency taken from the npm registry (`^0.1.0`): the base both readers share
  — the representation a read document comes back in, and the measure that says no word was lost —
  now installs as its own package instead of shipping inside this one.
- Licence: MIT (was AGPL-3.0-or-later up to 0.5.0). The versions already published keep their
  licence. A new `THIRD-PARTY.md` carries the third-party notices the bundle owes: SheetJS SSF,
  jpeg-js, the Adobe glyph list, pdf.js, and the text of the Apache License 2.0.
- The type declarations of the package's own modules moved inside the archive, from
  `dist/types/packages/doc-read/src/…` to `dist/types/packages/docs-scribe/src/…`. The `exports` map
  follows, so the four entries resolve as before; only a deep import of a declaration file sees it.
- The declarations of the slide layout, of the PNG decoder and of the zip gate that only this reader
  uses moved too, from `dist/types/packages/doc-ir/src/…` and `dist/types/packages/doc-gate/src/…`
  to `dist/types/packages/docs-scribe/src/…`. What stays under `dist/types/packages/doc-ir/` is what
  both readers share. The four entries resolve as before.

## [0.5.0] - 2026-11-17

### Added

- `require("docs-scribe")` works from CommonJS on the announced Node.js versions: every entry is
  served under the `default` condition of `exports`. It is the same ES module; no CommonJS build is
  added.
- `"sideEffects": false` in `package.json`: importing any entry only declares, so a bundler may drop
  what you do not use.
- This changelog ships in the package.

### Changed

- The package announces Node.js 24 or later (`engines`), instead of 20: these are the versions its
  checks run on. npm warns on an older Node and still installs.

### Fixed

- The type declarations name their files with an extension (`./docx.js`). A project compiled with
  `moduleResolution` set to `node16` or `nodenext` resolved none of the package's internal type
  imports, so every type of the package became `any`.

## [0.4.2] - 2026-11-17

### Changed

- No change in behaviour. The code was made easier to read (PowerPoint reader restructured,
  formatting, lint fixes); the output is identical before and after on 205 Office documents.

## [0.4.1] - 2026-11-17

### Changed

- The package ships readable code: `dist/index.js` is the default entry, with its source map, and
  the same code minified is available as `docs-scribe/min` and `docs-scribe/light/min`.

### Added

- A chart whose category axis runs last to first carries `categoriesReversed`; its table keeps the
  order of the sheet.

### Fixed

- A chart that carries no copy of its values: a range shared by several series is counted once,
  and a chart set aside by its cell ceiling is reported by a `chart-withheld` notice instead of
  being published as a title and an empty table.
- An Office file whose compound-file sector table holds a value that is not a sector number reads
  that entry as empty instead of failing.

## [0.4.0] - 2026-11-16

### Added

- A chart that carries no copy of its values is read from its sheet, within a ceiling on the cells
  it may read.

### Fixed

- The published type declarations no longer import a package that is not published, so they
  resolve.

## [0.3.1] - 2026-11-14

### Changed

- `repository` points to the public source repository, and the licence section says the
  Corresponding Source is published there. No code change.

## [0.3.0] - 2026-11-13

### Changed

- No nameable change in behaviour: the bundle differs from 0.2.0 by two bytes (one renamed
  minified identifier). The version was raised to keep both packages in step.

## [0.2.0] - 2026-11-10

### Added

- Direct colours of Word text: `color` and `background`.

## [0.1.1] - 2026-11-09

### Changed

- Nothing but the number: the first version published from continuous integration, to prove that
  path.

## [0.1.0] - 2026-11-09

### Added

- First release: the readers of Word, PowerPoint and Excel files and of Google Docs and Sheets
  payloads, split from the PDF package (then `skryba`, now `pdf-skryba`), which carried them until
  this day.

The registry also lists `0.0.0-stage`, a placeholder npm creates for staged publishing. It is not a
release.

[Unreleased]: https://github.com/numiastowski-design/docs-scribe
[0.13.0]: https://www.npmjs.com/package/docs-scribe/v/0.13.0
[0.12.0]: https://www.npmjs.com/package/docs-scribe/v/0.12.0
[0.11.0]: https://www.npmjs.com/package/docs-scribe/v/0.11.0
[0.10.0]: https://www.npmjs.com/package/docs-scribe/v/0.10.0
[0.9.1]: https://www.npmjs.com/package/docs-scribe/v/0.9.1
[0.9.0]: https://www.npmjs.com/package/docs-scribe/v/0.9.0
[0.8.0]: https://www.npmjs.com/package/docs-scribe/v/0.8.0
[0.7.1]: https://www.npmjs.com/package/docs-scribe/v/0.7.1
[0.7.0]: https://www.npmjs.com/package/docs-scribe/v/0.7.0
[0.6.0]: https://www.npmjs.com/package/docs-scribe/v/0.6.0
[0.5.0]: https://www.npmjs.com/package/docs-scribe/v/0.5.0
[0.4.2]: https://www.npmjs.com/package/docs-scribe/v/0.4.2
[0.4.1]: https://www.npmjs.com/package/docs-scribe/v/0.4.1
[0.4.0]: https://www.npmjs.com/package/docs-scribe/v/0.4.0
[0.3.1]: https://www.npmjs.com/package/docs-scribe/v/0.3.1
[0.3.0]: https://www.npmjs.com/package/docs-scribe/v/0.3.0
[0.2.0]: https://www.npmjs.com/package/docs-scribe/v/0.2.0
[0.1.1]: https://www.npmjs.com/package/docs-scribe/v/0.1.1
[0.1.0]: https://www.npmjs.com/package/docs-scribe/v/0.1.0
