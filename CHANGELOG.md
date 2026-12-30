# Changelog

All notable changes to this project are documented in this file. The project
follows [Semantic Versioning](https://semver.org/).

## [1.0.11] - 2026-12-30

### Changed

- Lower the minimum Node.js version for the published ESM package to 16.0.0.

## [1.0.10] - 2026-12-29

### Changed

- Update TypeScript to 7.1.2, oxfmt to 0.83.0, oxlint to 1.98.0, and
  oxlint-tsgolint to 7.1.2000 for development.

## [1.0.9] - 2026-12-19

### Changed

- Update development tooling to oxfmt 0.82.0, oxlint 1.97.0, and tsx 4.23.16.
- Update `@types/node` to 26.6.12 for development. The minimum supported
  runtime remains Node.js 22.

## [1.0.8] - 2026-12-14

### Changed

- Update development tooling to oxfmt 0.81.0, oxlint 1.96.0, and
  oxlint-tsgolint 7.0.2009.
- Update the Node.js 22 type declarations to 22.20.8.

## [1.0.7] - 2026-11-30

### Changed

- Update development tooling to oxfmt 0.79.0, oxlint 1.89.0, and
  oxlint-tsgolint 7.0.2008.
- Update the Node.js 22 type declarations to 22.20.7.

## [1.0.6] - 2026-10-25

### Changed

- Update development tooling to oxfmt 0.73.0, oxlint 1.88.0, and
  oxlint-tsgolint 7.0.2004.
- Create a GitHub Release automatically after a successful npm publication.

## [1.0.5] - 2026-10-11

### Changed

- Simplify the README to focus on installation, usage, options, errors, and
  supported workbook limitations.

## [1.0.4] - 2026-10-09

### Fixed

- Preserve existing output files when exclusive creation fails and remove only
  partial files created by the current write.
- Reject source-file aliases through symbolic links and hard links, and preserve
  existing output permissions during atomic overwrite.
- Preserve worksheet text, CDATA, XML comments, and unrelated elements during
  namespace-aware drawing and comment cleanup.
- Resolve sheet relationship IDs by namespace URI and reject missing or invalid
  relationships before pruning styles.
- Decode UTF-8 and UTF-16 XML consistently and update encoding declarations when
  writing UTF-8 output.
- Enforce the actual aggregate uncompressed size of all retained ZIP parts,
  including binary VBA projects with forged ZIP size metadata.

### Changed

- Replace Vite with one NodeNext TypeScript build for modular ESM output and
  declarations, eliminating the duplicate bundled `cfb` dependency.
- Clean build artifacts before compilation, embed sources in JavaScript maps,
  and stop publishing declaration maps that reference unavailable source files.
- Move the transitive `uuid` override to pnpm workspace configuration.
- Verify the installed package with real `.xls`, `.xlsx`, and `.xlsm` workbooks
  through both APIs, including retained values, formulas, merges, and macros.

## [1.0.0] - 2026-08-19

### Changed

- Rebuilt the package as a strict TypeScript, ESM-only library with bundled
  declarations.
- Documented the CommonJS-to-ESM migration while keeping the public sanitizer
  APIs, options, error codes, and behavior compatible with 0.1.
- Added package-content verification and CI coverage for supported Node.js
  versions.

## [0.1.0] - 2026-08-17

### Added

- Initial release with buffer and file APIs for sanitizing `.xls`, `.xlsx`,
  and `.xlsm` workbooks.

[1.0.8]: https://www.npmjs.com/package/clear-excel/v/1.0.8
[1.0.7]: https://www.npmjs.com/package/clear-excel/v/1.0.7
[1.0.6]: https://www.npmjs.com/package/clear-excel/v/1.0.6
[1.0.5]: https://www.npmjs.com/package/clear-excel/v/1.0.5
[1.0.4]: https://www.npmjs.com/package/clear-excel/v/1.0.4
[1.0.0]: https://www.npmjs.com/package/clear-excel/v/1.0.0
[0.1.0]: https://www.npmjs.com/package/clear-excel/v/0.1.0
