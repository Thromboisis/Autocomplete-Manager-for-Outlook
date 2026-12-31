/**
 * Pure helpers & validation for the Chrome Web Store API v2 uploader/publisher.
 */

export type CwsPublishMode = 'draft' | 'staged' | 'default';

export interface CwsConfig {
  publisherId: string;
  extensionId: string;
  clientId: string;
  clientSecret: string;
  refreshToken: string;
  publishMode: CwsPublishMode;
}

export interface CwsEndpoints {
  tokenUrl: string;
  uploadUrl: string;
  statusUrl: string;
  publishUrl: string;
}

const VALID_MODES = new Set<CwsPublishMode>(['draft', 'staged', 'default']);

export function parsePublishMode(raw: string | undefined): CwsPublishMode {
  const normalized = (raw ?? '').trim().toLowerCase() as CwsPublishMode;
  if (!normalized) {
    return 'draft';
  }
  if (!VALID_MODES.has(normalized)) {
    throw new Error(
      `Invalid CWS_PUBLISH_MODE "${raw}". Expected "draft", "staged", or "default".`
    );
  }
  return normalized;
}

export function resolveCwsConfig(
  env: Record<string, string | undefined>
): { config: CwsConfig | null; missing: string[] } {
  const required = [
    'CWS_PUBLISHER_ID',
    'CWS_EXTENSION_ID',
    'CWS_CLIENT_ID',
    'CWS_CLIENT_SECRET',
    'CWS_REFRESH_TOKEN',
  ] as const;

  const missing = required.filter((key) => !(env[key] && env[key]!.trim().length > 0));
  if (missing.length > 0) {
    return { config: null, missing: [...missing] };
  }

  return {
    missing: [],
    config: {
      publisherId: env.CWS_PUBLISHER_ID!.trim(),
      extensionId: env.CWS_EXTENSION_ID!.trim(),
      clientId: env.CWS_CLIENT_ID!.trim(),
      clientSecret: env.CWS_CLIENT_SECRET!.trim(),
      refreshToken: env.CWS_REFRESH_TOKEN!.trim(),
      publishMode: parsePublishMode(env.CWS_PUBLISH_MODE),
    },
  };
}

export function buildCwsEndpoints(publisherId: string, extensionId: string): CwsEndpoints {
  const pub = encodeURIComponent(publisherId.trim());
  const item = encodeURIComponent(extensionId.trim());
  const resource = `publishers/${pub}/items/${item}`;

  return {
    tokenUrl: 'https://oauth2.googleapis.com/token',
    uploadUrl: `https://chromewebstore.googleapis.com/upload/v2/${resource}:upload`,
    statusUrl: `https://chromewebstore.googleapis.com/v2/${resource}:fetchStatus`,
    publishUrl: `https://chromewebstore.googleapis.com/v2/${resource}:publish`,
  };
}

export function buildPublishRequestBody(
  mode: Exclude<CwsPublishMode, 'draft'>
): { publishType: 'DEFAULT_PUBLISH' | 'STAGED_PUBLISH' } {
  return {
    publishType: mode === 'staged' ? 'STAGED_PUBLISH' : 'DEFAULT_PUBLISH',
  };
}
