import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { getExtensionIconFiles } from '../src/extension/icons';
import { generateExtensionFiles } from '../src/extension/templates';
import { DEFAULT_ADAPTER_CONFIG } from '../src/utils/blacklist';
import { createZipUint8Array } from '../src/utils/zip';
import { isValidExtensionVersion } from './release-utils';

function writeBinaryOrTextFile(baseDir: string, relativePath: string, data: string | Uint8Array): void {
  const fullPath = path.join(baseDir, relativePath);
  fs.mkdirSync(path.dirname(fullPath), { recursive: true });
  if (data instanceof Uint8Array) {
    fs.writeFileSync(fullPath, data);
  } else {
    fs.writeFileSync(fullPath, data, 'utf8');
  }
}

function main(): void {
  const rootDir = process.cwd();
  const pkgPath = path.resolve(rootDir, 'package.json');
  const pkg = JSON.parse(fs.readFileSync(pkgPath, 'utf8')) as { version?: string };
  const version = typeof pkg.version === 'string' ? pkg.version.trim() : '';

  if (!isValidExtensionVersion(version)) {
    throw new Error(
      `Invalid Manifest V3 version "${version}" in package.json. Use numeric X.Y.Z (e.g. "1.0.0").`
    );
  }

  const files = generateExtensionFiles(DEFAULT_ADAPTER_CONFIG, version);
  const icons = getExtensionIconFiles();

  // 1. Keep unpacked extension/ directory in sync with package.json version & icons
  const extensionDir = path.resolve(rootDir, 'extension');
  fs.mkdirSync(extensionDir, { recursive: true });
  for (const file of files) {
    writeBinaryOrTextFile(extensionDir, file.filename, file.content);
  }
  for (const icon of icons) {
    writeBinaryOrTextFile(extensionDir, icon.filename, icon.bytes);
  }

  // 2. Write clean release staging folder & ZIP archives into release/
  const releaseDir = path.resolve(rootDir, 'release');
  const unpackedDir = path.join(releaseDir, 'autocomplete-manager-for-outlook');
  fs.rmSync(releaseDir, { recursive: true, force: true });
  fs.mkdirSync(unpackedDir, { recursive: true });

  for (const file of files) {
    writeBinaryOrTextFile(unpackedDir, file.filename, file.content);
  }
  for (const icon of icons) {
    writeBinaryOrTextFile(unpackedDir, icon.filename, icon.bytes);
  }

  // Archive A: Unpacked developer ZIP (nested folder for easy extraction + Load unpacked)
  const unpackedZipName = `autocomplete-manager-for-outlook-v${version}.zip`;
  const unpackedZipPath = path.join(releaseDir, unpackedZipName);
  const unpackedZipBytes = createZipUint8Array([
    ...files.map((file) => ({
      name: `autocomplete-manager-for-outlook/${file.filename}`,
      content: file.content,
    })),
    ...icons.map((icon) => ({
      name: `autocomplete-manager-for-outlook/${icon.filename}`,
      content: icon.bytes,
    })),
  ]);
  fs.writeFileSync(unpackedZipPath, unpackedZipBytes);

  // Archive B: Chrome Web Store upload ZIP (manifest.json at archive root)
  const storeZipName = `autocomplete-manager-for-outlook-v${version}-chrome-web-store.zip`;
  const storeZipPath = path.join(releaseDir, storeZipName);
  const storeZipBytes = createZipUint8Array([
    ...files.map((file) => ({
      name: file.filename,
      content: file.content,
    })),
    ...icons.map((icon) => ({
      name: icon.filename,
      content: icon.bytes,
    })),
  ]);
  fs.writeFileSync(storeZipPath, storeZipBytes);

  const unpackedSha256 = crypto.createHash('sha256').update(unpackedZipBytes).digest('hex');
  const storeSha256 = crypto.createHash('sha256').update(storeZipBytes).digest('hex');
  const checksumPath = path.join(releaseDir, 'SHA256SUMS.txt');
  fs.writeFileSync(
    checksumPath,
    `${unpackedSha256}  ${unpackedZipName}\n${storeSha256}  ${storeZipName}\n`,
    'utf8'
  );

  console.log(`Built ${unpackedZipPath} (${unpackedZipBytes.length} bytes)`);
  console.log(`Built ${storeZipPath} (${storeZipBytes.length} bytes)`);
  console.log(`SHA-256 (${unpackedZipName}): ${unpackedSha256}`);
  console.log(`SHA-256 (${storeZipName}): ${storeSha256}`);
}

main();

