import test from 'node:test';
import assert from 'node:assert/strict';
import { crc32, createZipUint8Array } from './zip';
import { generateExtensionFiles } from '../extension/templates';
import { getExtensionIconFiles } from '../extension/icons';

test('crc32 matches standard IEEE 802.3 test vector for "123456789"', () => {
  const bytes = new TextEncoder().encode('123456789');
  assert.equal(crc32(bytes), 0xcbf43926);
});

test('createZipUint8Array produces a valid PKZIP archive containing text files and binary PNG icons', () => {
  const files = generateExtensionFiles();
  const icons = getExtensionIconFiles();
  assert.equal(files.length, 7);
  assert.equal(icons.length, 4);

  // Verify every icon starts with the standard 8-byte PNG signature
  const pngSig = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  for (const icon of icons) {
    assert.deepEqual(Array.from(icon.bytes.slice(0, 8)), pngSig);
  }

  const entries = [
    ...files.map((file) => ({
      name: `autocomplete-manager-for-outlook/${file.filename}`,
      content: file.content,
    })),
    ...icons.map((icon) => ({
      name: `autocomplete-manager-for-outlook/${icon.filename}`,
      content: icon.bytes,
    })),
  ];

  const zipBytes = createZipUint8Array(entries, new Date('2026-01-15T12:00:00Z'));
  const view = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);

  // Starts with Local File Header signature PK\x03\x04
  assert.equal(view.getUint32(0, true), 0x04034b50);

  // Ends with End of Central Directory signature PK\x05\x06 (no comment -> 22 bytes from end)
  const eocdOffset = zipBytes.length - 22;
  assert.equal(view.getUint32(eocdOffset, true), 0x06054b50);
  assert.equal(view.getUint16(eocdOffset + 8, true), 11);
  assert.equal(view.getUint16(eocdOffset + 10, true), 11);

  // Verify manifest.json and icon entries are present verbatim in Store mode
  const decoded = new TextDecoder().decode(zipBytes);
  assert.ok(decoded.includes('autocomplete-manager-for-outlook/manifest.json'));
  assert.ok(decoded.includes('"manifest_version": 3'));
  assert.ok(decoded.includes('"128": "icons/icon-128.png"'));
  assert.ok(decoded.includes('https://outlook.cloud.microsoft/*'));
  assert.ok(decoded.includes('autocomplete-manager-for-outlook/content.js'));
  assert.ok(decoded.includes('oam-hidden-bar'));
  assert.ok(decoded.includes('oam-restore-btn'));
  assert.ok(decoded.includes('autocomplete-manager-for-outlook/popup.js'));
  assert.ok(decoded.includes('autocomplete-manager-for-outlook/icons/icon-128.png'));
});

