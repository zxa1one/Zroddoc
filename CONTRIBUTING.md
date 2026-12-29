# Contributing to IntactOffice

Thank you for your interest in contributing to **IntactOffice**!

## Core Principle: Surgical Lossless OOXML Preservation

Every edit feature added to `@intact-office/core` MUST follow three invariants:

1. **Zero full-tree serialization**: Never parse `word/document.xml` into an AST and re-serialize the whole file. Patch exact UTF-16 character ranges with `applyXmlPatches` and validate well-formedness via `assertValidXml`.
2. **Byte-exact passthrough**: Untouched ZIP entries (`word/styles.xml`, themes, VBA macros `vbaProject.bin`, embedded media, charts, SmartArt, custom XML) must remain SHA-256 identical after save.
3. **Roundtrip regression tests**: Every new OOXML patcher must ship with Vitest tests in `packages/core/test/` asserting `report.validZip === true`, `report.untouchedSha256Verified === true`, and roundtrip reload parity.

## Development Workflow

```bash
npm install
npm test          # Build @intact-office/core and run all Vitest suites
npm run typecheck # Strict TypeScript checks for core + desktop
npm run build     # Build core, Vite renderer, and Electron main/preload bundles
npm run dev       # Start desktop development build
```

## Packaging on macOS

```bash
# Build IntactOffice.app and IntactOffice-1.0.0-arm64.dmg locally (ad-hoc signed):
CSC_IDENTITY_AUTO_DISCOVERY=false npm run package:dmg
```

## Pull Request Checklist

- [ ] `npm test` passes (100% green)
- [ ] `npm run typecheck` reports 0 errors
- [ ] `npm run build` succeeds cleanly
- [ ] New core OOXML features include lossless roundtrip tests and undo/redo coverage
