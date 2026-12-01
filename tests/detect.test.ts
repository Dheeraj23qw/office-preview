/**
 * Unit tests for file-type detection, pre-render safety limits, and package warnings.
 *
 * Run: npm run test:detect
 */
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { zipSync } from 'fflate';
import { LIMITS } from '../src/config.ts';
import { checkMetadata, inspectPackage, OOXML_MIME } from '../src/core/detect.ts';
import { DocumentError } from '../src/core/errors.ts';

const root = path.resolve(import.meta.dirname, '..');
const enc = new TextEncoder();

function assertDocError(fn: () => unknown, expectedCode: string) {
  assert.throws(
    fn,
    (err: unknown) => err instanceof DocumentError && err.code === expectedCode,
    `Expected DocumentError(${expectedCode})`,
  );
}

test('checkMetadata accepts valid OOXML extensions and generic/exact MIME types', () => {
  assert.deepEqual(checkMetadata({ name: 'report.docx', type: OOXML_MIME.docx, size: 1024 }), { kind: 'docx', warnings: [] });
  assert.deepEqual(checkMetadata({ name: 'deck.PPTX', type: '', size: 2048 }), { kind: 'pptx', warnings: [] });

  const generic = checkMetadata({ name: 'book.xlsx', type: 'application/octet-stream', size: 512 });
  assert.equal(generic.kind, 'xlsx');
  assert.equal(generic.warnings.length, 1);
  assert.equal(generic.warnings[0].code, 'MIME_UNUSUAL');
});

test('checkMetadata rejects macro, legacy, unsupported, empty, oversized, and mismatched MIME files', () => {
  for (const ext of ['docm', 'xlsm', 'xlsb', 'pptm']) {
    assertDocError(() => checkMetadata({ name: `bad.${ext}`, type: '', size: 100 }), 'MACRO_FORMAT');
  }
  for (const ext of ['doc', 'xls', 'ppt', 'rtf']) {
    assertDocError(() => checkMetadata({ name: `old.${ext}`, type: '', size: 100 }), 'LEGACY_FORMAT');
  }
  for (const name of ['notes.txt', 'manual.pdf', 'noext']) {
    assertDocError(() => checkMetadata({ name, type: '', size: 100 }), 'UNSUPPORTED_TYPE');
  }
  assertDocError(() => checkMetadata({ name: 'empty.docx', type: OOXML_MIME.docx, size: 0 }), 'EMPTY_FILE');
  assertDocError(() => checkMetadata({ name: 'huge.xlsx', type: OOXML_MIME.xlsx, size: LIMITS.maxFileBytes + 1 }), 'FILE_TOO_LARGE');
  assertDocError(() => checkMetadata({ name: 'spoof.docx', type: 'text/plain', size: 100 }), 'MIME_MISMATCH');
  assertDocError(() => checkMetadata({ name: 'wrong.xlsx', type: OOXML_MIME.docx, size: 100 }), 'MIME_MISMATCH');
});

test('inspectPackage rejects all invalid sample files with expected error codes', () => {
  const cases: [string, 'docx' | 'pptx' | 'xlsx', string][] = [
    ['truncated.docx', 'docx', 'CORRUPTED_ARCHIVE'],
    ['random-bytes.xlsx', 'xlsx', 'NOT_A_ZIP'],
    ['plain-text-renamed.pptx', 'pptx', 'NOT_A_ZIP'],
    ['docx-renamed-as.xlsx', 'xlsx', 'TYPE_MISMATCH'],
    ['legacy-or-encrypted.docx', 'docx', 'ENCRYPTED_OR_LEGACY'],
    ['missing-main-part.docx', 'docx', 'MISSING_MAIN_PART'],
    ['zip-bomb.xlsx', 'xlsx', 'ARCHIVE_LIMIT'],
  ];
  for (const [file, kind, code] of cases) {
    const bytes = new Uint8Array(fs.readFileSync(path.join(root, 'samples/invalid', file)));
    assertDocError(() => inspectPackage(kind, bytes), code);
  }
});

test('inspectPackage does not flag embedded chart workbooks as OLE objects', () => {
  const chartFiles: [string, 'docx' | 'pptx'][] = [
    ['samples/generated/pptx-mixed-content.pptx', 'pptx'],
    ['samples/real-world/bar-chart.pptx', 'pptx'],
    ['samples/real-world/pie-chart.pptx', 'pptx'],
    ['samples/real-world/chart-picture-bg.pptx', 'pptx'],
    ['samples/real-world/chartex.docx', 'docx'],
  ];
  for (const [rel, kind] of chartFiles) {
    const bytes = new Uint8Array(fs.readFileSync(path.join(root, rel)));
    const res = inspectPackage(kind, bytes);
    assert.equal(
      res.warnings.some((w) => w.code === 'EMBEDDED_OBJECTS'),
      false,
      `${rel} should not emit EMBEDDED_OBJECTS for embedded chart data`,
    );
  }
});

test('inspectPackage warns on VBA macros, ActiveX controls, and genuine embedded OLE objects', () => {
  const vbaBytes = new Uint8Array(fs.readFileSync(path.join(root, 'samples/generated/docx-with-vba-part.docx')));
  const vbaRes = inspectPackage('docx', vbaBytes);
  assert.ok(vbaRes.warnings.some((w) => w.code === 'MACROS_PRESENT'));

  const olePptx = zipSync({
    '[Content_Types].xml': enc.encode(
      '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '</Types>',
    ),
    'ppt/presentation.xml': enc.encode('<p:presentation/>'),
    'ppt/embeddings/oleObject1.bin': new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]),
    'ppt/activeX/activeX1.xml': enc.encode('<ax:ocx/>'),
  });
  const oleRes = inspectPackage('pptx', olePptx);
  assert.ok(oleRes.warnings.some((w) => w.code === 'EMBEDDED_OBJECTS'));
  assert.ok(oleRes.warnings.some((w) => w.code === 'ACTIVEX_PRESENT'));
});

test('inspectPackage rejects macro-enabled content types even when renamed to .docx', () => {
  const macroDocx = zipSync({
    '[Content_Types].xml': enc.encode(
      '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroenabled.main+xml"/>' +
      '</Types>',
    ),
    'word/document.xml': enc.encode('<w:document/>'),
  });
  assertDocError(() => inspectPackage('docx', macroDocx), 'MACRO_FORMAT');
});

test('inspectPackage handles single-quoted Content_Types and ignores prototype keys', () => {
  const singleQuotedDocx = zipSync({
    '[Content_Types].xml': enc.encode(
      "<?xml version='1.0'?><Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
        "<Override PartName='/word/document.xml' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/>" +
      '</Types>',
    ),
    'word/document.xml': enc.encode('<w:document/>'),
  });
  const ok = inspectPackage('docx', singleQuotedDocx);
  assert.equal(ok.entries.length, 2);

  const protoDocx = zipSync({
    '[Content_Types].xml': enc.encode(
      '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Override PartName="/word/document.xml" ContentType="toString"/>' +
      '</Types>',
    ),
    'word/document.xml': enc.encode('<w:document/>'),
  });
  assertDocError(() => inspectPackage('docx', protoDocx), 'MISSING_MAIN_PART');
});
