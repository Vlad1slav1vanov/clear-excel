# runtime-compatibility Specification

## Purpose

Define the supported Node.js version floor and the contract consumers can rely on when running the installed `clear-excel` package.

## Requirements

### Requirement: Node.js version floor

The published `clear-excel` package SHALL declare Node.js 16.0.0 as its minimum runtime and expose its public ESM entry point and TypeScript declarations.

#### Scenario: Import on the minimum version

- **WHEN** a consumer installs the published package and imports it by name in a native ESM program running on Node.js 16.0.0
- **THEN** the public exports load with the stock Node.js module loader

#### Scenario: Existing ESM consumers

- **WHEN** a consumer on a newer supported Node.js version imports the package or type-checks existing imports against its declarations
- **THEN** the package exposes the same public functions, constants, error class, and types

### Requirement: Workbook processing on supported runtimes

The installed package SHALL preserve its sanitization and file safety behavior on supported Node.js versions for XLS, XLSX, and XLSM workbooks.

#### Scenario: Sanitize buffer and file inputs

- **WHEN** a consumer calls `sanitizeExcel` and `sanitizeExcelFile` on valid XLS, XLSX, and XLSM workbooks on Node.js 16.0.0
- **THEN** each result opens in its original format with the intended elements removed and workbook values, supported formulas, merged cells, and retained VBA preserved
- **AND** the input buffer and input file retain their original bytes

#### Scenario: Replace an existing output file

- **WHEN** a consumer calls `sanitizeExcelFile` with an existing valid output path
- **THEN** the call rejects with `ERR_OUTPUT_EXISTS` by default
- **AND** the call atomically replaces the output when `overwrite: true` is supplied

#### Scenario: Read encoded OOXML parts

- **WHEN** a valid OOXML input uses supported UTF-16LE or UTF-16BE XML parts
- **THEN** the package sanitizes the workbook and preserves the decoded cell values

### Requirement: Error contract on supported runtimes

The installed package SHALL expose the same `ExcelSanitizationError` codes, details, and optional original cause on supported Node.js versions.

#### Scenario: Invalid workbook with an underlying error

- **WHEN** workbook parsing fails with an underlying error on Node.js 16.0.0
- **THEN** the public API rejects with an instance of `ExcelSanitizationError` with the applicable invalid-workbook code and the original error in `cause`

#### Scenario: Configured workbook limit is exceeded

- **WHEN** a workbook exceeds a configured limit
- **THEN** the public API rejects with `ERR_LIMIT_EXCEEDED` and the existing limit details
