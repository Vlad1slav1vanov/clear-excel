# Design

## Context

`package.json` publishes a single ESM entry point with declarations and currently sets `engines.node` to `>=22`. `tsconfig.build.json` inherits an ES2022 target. `scripts/verify-package.ts` packs and installs the package in a temporary project and runs the generated consumer with the same Node executable as the verification script.

The runtime audit found two features introduced after Node.js 16.0.0. The XML parser calls `Array.prototype.at`, added in 16.6.0, and `ExcelSanitizationError` passes a cause to the native `Error` constructor, added in 16.9.0. Node.js 16.0.0 supports the ESM loader and the built-in APIs used by the file and XML paths. [Node.js 16.0.0 ESM documentation](https://nodejs.org/download/release/v16.0.0/docs/api/esm.html), [Node.js 16.6.0](https://nodejs.org/en/blog/release/v16.6.0), [Node.js 16.9.0](https://nodejs.org/en/blog/release/v16.9.0).

## Goals / Non-Goals

The target is the existing published ESM package, including its type declarations and ZIP and CFB code paths, on Node.js 16.0.0 and later. The compatibility check covers consumption of the npm artifact. Repository development and publishing use their current modern Node.js and pnpm tooling.

## Decisions

### Build one compatible ESM artifact

Use ES2021 for the production emit and retain NodeNext module resolution, declarations, source maps, and class-field semantics. Set `engines.node` to `>=16` and verify the resulting packed package on the exact minimum. Lowering the emit target handles syntax. Availability of built-in APIs is checked independently by running the artifact on Node.js 16.0.0.

### Use APIs available on Node.js 16.0.0

Replace the XML parser's last-element lookups with indexed access and derive XML local names from the suffix after the final colon. Preserve namespace inheritance, parent links, and malformed XML handling. Construct errors with `super(message)` and define each non-`undefined` cause with its existing non-enumerable, writable, and configurable descriptor. Keep `cause` optional in the published declarations.

### Run the packed consumer on each target runtime

Extend the existing package verifier so the JavaScript consumer can run with a selected Node executable. Build and pack with the current toolchain, generate fixtures there, and install the tarball and its production dependencies in a clean temporary project. Use the selected executable for the native `.mjs` consumer and use the modern executable for TypeScript checking and independent output validation. The consumer imports by package name and exercises both sanitizing APIs on XLS, XLSX, and XLSM fixtures, supported UTF-16 parts, output replacement, preserved input bytes, and representative error codes and causes.

Keep the full existing CI checks on Node.js 22 and 24. Add packed-consumer coverage on 16.0.0, 16.20.2, and the 18, 20, and 26 release lines. Testing 16.0.0 explicitly catches APIs added during the 16.x line. The later 16.x patch and other release lines exercise dependency loading and workbook behavior across the advertised range.

## Risks / Trade-offs

- An ES2021 build can still call runtime APIs added after Node.js 16.0.0. Gate the minimum on the actual installed artifact and log the consumer Node version in CI.
- The installed package can fail even when source tests pass because the entry point, emitted files, or dependency resolution differ. Exercise a clean tarball installation and check its public type declarations separately on the modern toolchain.
- Node.js 16 has reached end of life upstream. Document the consumer compatibility floor separately from the contributor toolchain requirements. [Node.js release status](https://nodejs.org/en/about/previous-releases).
