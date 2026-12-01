# Office Preview POC

Client-side React 19 + TypeScript + Vite 8 application for previewing **DOCX**, **PPTX**, and **XLSX** files directly in the browser with zero server uploads.

## Key Capabilities

- **Zero-upload client-side rendering**: All file validation, decompression, and rendering happen in browser memory and Web Workers.
- **Lazy-loaded format engines**:
  - **DOCX**: `docx-preview` (`^0.4.1`) with off-DOM rendering, `renderAltChunks: false`, and post-render DOM/CSS sanitization.
  - **PPTX**: `@aiden0z/pptx-renderer` (`^1.4.0`) with `externalMedia: 'block'`, `zipLimits: RECOMMENDED_ZIP_LIMITS`, `pdfjs: false`, and virtualized slide thumbnails.
  - **XLSX**: Custom streaming OOXML/ZIP Web Worker parser (`fflate` + `numfmt`) transferring columnar typed arrays to a virtualized grid (`SheetGrid.tsx`) with frozen rows/columns, merged cells, and number formatting.
- **Chrome-style multi-document tabs**: Open multiple DOCX/PPTX/XLSX files simultaneously, switch tabs while preserving scroll/zoom/slide/worksheet state, and close individual, other, or all tabs.
- **Persistent recent-document history**: Local IndexedDB history (`office-preview-history`) with search, type filter (`DOCX`/`PPTX`/`XLSX`), reopen (when cached copy is available), individual removal, clear history, and graceful quota/permission error handling.

## Scripts

```bash
npm run dev            # Start Vite dev server (port 5173)
npm run build          # Type-check and build production bundle to dist/
npm run preview        # Serve production build (port 4173)
npm run lint           # Run oxlint on src/ (0 errors, 0 warnings)
npm run test:parser    # Run XLSX parser & SheetJS parity tests (20/20)
npm run test:detect    # Run file detection & package validation tests (7/7)
npm run test:security  # Run DOM/CSS sanitization tests in Microsoft Edge
npm run test:e2e       # Run full Playwright E2E suite across all samples
npm run test:features  # Run tabs, history, frozen cols, timeout & mobile E2E tests
npm run bench:parser   # Run 100k / 300k row XLSX Node parser benchmarks
```

## Documentation

- [Architecture](docs/ARCHITECTURE.md)
- [Technical Comparison](docs/TECHNICAL_COMPARISON.md)
- [Security Audit](docs/SECURITY_AUDIT.md)
- [Performance Report](docs/PERFORMANCE_REPORT.md)
- [Test Results](docs/TEST_RESULTS.md)
- [Limitations](docs/LIMITATIONS.md)
- [Final POC Audit](docs/FINAL_POC_AUDIT.md)
- [Remaining Work Register](docs/REMAINING_WORK_REGISTER.md)
