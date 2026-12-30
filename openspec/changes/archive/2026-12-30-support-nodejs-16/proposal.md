# Proposal

## Why

The published ESM package currently requires Node.js 22. Lowering the declared consumer minimum to 16.0.0 lets projects on earlier Node.js versions use `clear-excel` through its existing API.

## What Changes

- Set the published package's Node.js minimum to 16.0.0 and document it in the README and changelog.
- Adapt the runtime code and emitted JavaScript for early Node.js 16 releases. Preserve the ESM exports, TypeScript declarations, workbook behavior, and error contract.
- Verify the packed npm artifact on Node.js 16.0.0, the latest 16.x patch, and later Node.js lines. Run repository builds, fixture generation, and the full development suite on current tooling.

## Capabilities

### New Capabilities

- `runtime-compatibility` defines the Node.js version floor and the behavior of the installed ESM package across supported versions.

### Modified Capabilities

## Impact

- Runtime changes are concentrated in `src/ooxml/xml.ts`, `src/errors.ts`, and the production TypeScript build configuration.
- Package metadata and docs describe consumer compatibility. CI and package verification exercise the installed tarball with its existing `cfb` and `jszip` dependencies.
