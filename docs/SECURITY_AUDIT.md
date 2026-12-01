# Security Audit

## Defense-in-Depth Controls

1. **Strict Production CSP** (`vite.config.ts`, injected into `dist/index.html`):
   - `default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' blob: data:; font-src 'self' blob: data:; media-src 'self' blob:; worker-src 'self' blob:; connect-src 'self' blob: data:; object-src 'none'; frame-src 'none'; base-uri 'none'; form-action 'none'`
2. **Pre-Render Package Validation** (`src/core/detect.ts`):
   - Enforces `50 MB` max file size, rejects macro-enabled extensions (`.docm`, `.xlsm`, `.pptm`, etc.) and legacy binary formats (`.doc`, `.xls`, `.ppt`, `.rtf`).
   - Validates ZIP magic bytes, central-directory entry count (`<= 10,000`), per-entry uncompressed size (`<= 100 MB`), total uncompressed size (`<= 250 MB`), compression ratio (`<= 100:1`), and `[Content_Types].xml` compressed/uncompressed bounds (`< 4 MB`).
   - Uses `Object.hasOwn` guards for all dictionary lookups (`MAIN_CONTENT_TYPES`, `BORDER_CSS`, `IMAGE_MIME`, `NAMED_COLORS`) to prevent prototype-key pollution (`toString`, `constructor`, `__proto__`).
   - Supports both double- and single-quoted XML attributes in `[Content_Types].xml`.
3. **DOCX Off-DOM Rendering & Sanitization** (`DocxViewer.tsx`, `sanitize.ts`):
   - `renderAltChunks: false` prevents `<iframe srcdoc>` injection.
   - `body` and `styles` containers remain detached off-DOM until `sanitizeRenderedDom(styles)` and `sanitizeRenderedDom(body)` complete.
   - Strips active tags (`script`, `iframe`, `frame`, `object`, `embed`, `applet`, `form`, `base`, `meta`, `link`), `on*` event attributes, SVG `<animate>`/`<set>` targeting URL or event attributes, unsafe `srcset` candidates, CSS `@import`/`expression()`/external `url()`, and unsafe link protocols (`javascript:`, `data:` on `<a>`).
4. **PPTX Isolation** (`PptxViewer.tsx`, `Thumbnail.tsx`):
   - Configures `externalMedia: 'block'`, `zipLimits: RECOMMENDED_ZIP_LIMITS`, and `pdfjs: false`.
   - Runs `sanitizeRenderedDom` on rendered slides and thumbnails.
5. **XLSX Worker & ZIP Hardening** (`zip.ts`, `drawing.ts`, `workbook.ts`, `SheetGrid.tsx`):
   - Custom streaming XML scanner (no DTD/XXE parsing); React text-node rendering (no `innerHTML`).
   - `ZipReader` enforces entry/size caps on the ZIP64 `unzipSync` fallback, bounds-checks local headers (`compressedData`), checks `zip.size(path)` before inflating media in `drawing.ts`, and caps `sharedStrings` at `2,000,000` entries.

## Verification

- `npm run test:security`: Verified `sanitizeRenderedDom` in Microsoft Edge against `<style>@import`, external CSS `url()`, `expression()`, `<iframe srcdoc>`, `<script>`, `onerror`, mixed `srcset`, SVG `<animate attributeName="href">`, and `javascript:` links.
- `npm run test:detect`: 7/7 tests pass, including prototype-key (`toString`), single-quoted `Override`, macro-content-type spoofing, and all 11 invalid samples.
- `npm run test:e2e`: 0 script executions, 0 dialogs, and 0 external network requests across all samples (including `security-altchunk.docx`, `security-injection.docx`, `security-injection.pptx`, and `zip-bomb.xlsx`).
