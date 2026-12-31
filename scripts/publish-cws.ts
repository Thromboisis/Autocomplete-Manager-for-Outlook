import fs from 'node:fs';
import path from 'node:path';
import {
  buildCwsEndpoints,
  buildPublishRequestBody,
  resolveCwsConfig,
} from './cws-utils';
import { isValidExtensionVersion } from './release-utils';

interface TokenResponse {
  access_token?: string;
  error?: string;
  error_description?: string;
}

interface UploadResponse {
  name?: string;
  itemId?: string;
  crxVersion?: string;
  uploadState?: string;
  error?: { message?: string; status?: string };
}

interface FetchStatusResponse {
  itemId?: string;
  lastAsyncUploadState?: string;
  publishedItemRevisionStatus?: { state?: string };
  submittedItemRevisionStatus?: { state?: string };
  error?: { message?: string };
}

interface PublishResponse {
  name?: string;
  itemId?: string;
  state?: string;
  error?: { message?: string; status?: string };
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function fetchAccessToken(
  tokenUrl: string,
  clientId: string,
  clientSecret: string,
  refreshToken: string
): Promise<string> {
  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    refresh_token: refreshToken,
    grant_type: 'refresh_token',
  });

  const response = await fetch(tokenUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body,
  });

  const data = (await response.json()) as TokenResponse;
  if (!response.ok || !data.access_token) {
    throw new Error(
      `OAuth token exchange failed (${response.status}): ${data.error_description || data.error || 'unknown error'}`
    );
  }
  return data.access_token;
}

async function waitForAsyncUpload(
  statusUrl: string,
  accessToken: string
): Promise<void> {
  const maxAttempts = 12;
  for (let attempt = 1; attempt <= maxAttempts; attempt += 1) {
    await sleep(3000);
    const response = await fetch(statusUrl, {
      method: 'GET',
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    const data = (await response.json()) as FetchStatusResponse;
    if (!response.ok) {
      throw new Error(
        `Status check failed (${response.status}): ${data.error?.message || JSON.stringify(data)}`
      );
    }

    const state = data.lastAsyncUploadState ?? 'UNKNOWN';
    console.log(`[cws] Async upload poll ${attempt}/${maxAttempts}: ${state}`);

    if (state === 'SUCCEEDED') {
      return;
    }
    if (state === 'FAILED' || state === 'NOT_FOUND') {
      throw new Error(`Chrome Web Store async upload ended in state: ${state}`);
    }
  }

  throw new Error('Timed out waiting for Chrome Web Store async upload processing.');
}

async function main(): Promise<void> {
  const { config, missing } = resolveCwsConfig(process.env);
  if (!config) {
    console.error(
      `[cws] Missing required Chrome Web Store credentials: ${missing.join(', ')}`
    );
    process.exit(1);
  }

  const rootDir = process.cwd();
  const pkgPath = path.resolve(rootDir, 'package.json');
  const pkg = JSON.parse(fs.readFileSync(pkgPath, 'utf8')) as { version?: string };
  const version = typeof pkg.version === 'string' ? pkg.version.trim() : '';

  if (!isValidExtensionVersion(version)) {
    throw new Error(`Invalid package.json version "${version}".`);
  }

  const zipPath =
    process.env.CWS_ZIP_PATH?.trim() ||
    path.resolve(
      rootDir,
      'release',
      `autocomplete-manager-for-outlook-v${version}-chrome-web-store.zip`
    );

  if (!fs.existsSync(zipPath)) {
    throw new Error(
      `Store ZIP not found at ${zipPath}. Run "npm run build:extension" first.`
    );
  }

  const zipBytes = fs.readFileSync(zipPath);
  const endpoints = buildCwsEndpoints(config.publisherId, config.extensionId);

  console.log(
    `[cws] Authenticating with Google OAuth (mode=${config.publishMode}, version=${version})...`
  );
  const accessToken = await fetchAccessToken(
    endpoints.tokenUrl,
    config.clientId,
    config.clientSecret,
    config.refreshToken
  );

  console.log(`[cws] Uploading ${path.basename(zipPath)} (${zipBytes.length} bytes)...`);
  const uploadRes = await fetch(endpoints.uploadUrl, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/zip',
    },
    body: zipBytes,
  });

  const uploadJson = (await uploadRes.json()) as UploadResponse;
  if (!uploadRes.ok) {
    throw new Error(
      `Chrome Web Store upload failed (${uploadRes.status}): ${uploadJson.error?.message || JSON.stringify(uploadJson)}`
    );
  }

  const uploadState = uploadJson.uploadState ?? 'UNKNOWN';
  console.log(
    `[cws] Upload response: state=${uploadState}, crxVersion=${uploadJson.crxVersion ?? version}`
  );

  if (uploadState === 'FAILED') {
    throw new Error(`Chrome Web Store rejected the uploaded package: ${JSON.stringify(uploadJson)}`);
  }

  if (uploadState === 'IN_PROGRESS') {
    await waitForAsyncUpload(endpoints.statusUrl, accessToken);
  }

  if (config.publishMode === 'draft') {
    console.log(
      '[cws] Draft upload complete. Review and submit manually in the Chrome Web Store Developer Dashboard.'
    );
    return;
  }

  const publishBody = buildPublishRequestBody(config.publishMode);
  console.log(`[cws] Submitting item for publication (${publishBody.publishType})...`);
  const publishRes = await fetch(endpoints.publishUrl, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify(publishBody),
  });

  const publishJson = (await publishRes.json()) as PublishResponse;
  if (!publishRes.ok) {
    throw new Error(
      `Chrome Web Store publish failed (${publishRes.status}): ${publishJson.error?.message || JSON.stringify(publishJson)}`
    );
  }

  console.log(`[cws] Publish request accepted! Current state: ${publishJson.state ?? 'SUBMITTED'}`);
}

main().catch((err: unknown) => {
  const message = err instanceof Error ? err.message : String(err);
  console.error(`[cws] Error: ${message}`);
  process.exit(1);
});
