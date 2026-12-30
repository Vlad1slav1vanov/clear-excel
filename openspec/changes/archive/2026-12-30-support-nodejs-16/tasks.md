# Tasks

## 1. Runtime compatibility

- [x] 1.1 Replace the `.at(-1)` calls in `src/ooxml/xml.ts` and verify the existing OOXML parser and XML encoding tests.
- [x] 1.2 Preserve `ExcelSanitizationError.cause` using an optional own property on Node.js 16.0.0. Verify the original error, its property descriptor, and the absence of an own `cause` when no cause is supplied. Include a declaration check for `cause` on the exported error class.
- [x] 1.3 Set the production TypeScript emit target to ES2021 with the existing ESM, declaration, sourcemap, and class-field semantics. Run `pnpm run build` and check the package's existing entry point and declarations.

## 2. Published package

- [x] 2.1 Update `engines.node`, the README, and the changelog to state the 16.0.0 consumer minimum. Verify that the packed manifest and consumer documentation agree and that the contributor requirements still describe the development toolchain.
- [x] 2.2 Allow the package verifier to execute the native ESM consumer with a selected Node binary. Verify a clean tarball installation and both public APIs on 16.0.0 using fixtures for XLS, XLSX, and XLSM. Cover UTF-16LE and UTF-16BE, input preservation, the overwrite contract, a parsing error with `cause`, and a configured limit error. Validate the workbook outputs and public declarations with the current toolchain.

## 3. CI integration

- [x] 3.1 Add CI coverage for the installed package on 16.0.0, 16.20.2, and the 18, 20, and 26 release lines. Verify each job logs the Node version that runs the consumer and uses the modern toolchain for package preparation.
- [x] 3.2 Run `pnpm run check` on the existing Node.js 22 and 24 jobs and verify the packed-consumer matrix passes before release.
