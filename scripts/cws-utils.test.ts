import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildCwsEndpoints,
  buildPublishRequestBody,
  parsePublishMode,
  resolveCwsConfig,
} from './cws-utils';

test('parsePublishMode defaults to draft and rejects unknown modes', () => {
  assert.equal(parsePublishMode(undefined), 'draft');
  assert.equal(parsePublishMode(''), 'draft');
  assert.equal(parsePublishMode('STAGED'), 'staged');
  assert.equal(parsePublishMode('default'), 'default');
  assert.throws(() => parsePublishMode('instant'), /Invalid CWS_PUBLISH_MODE/);
});

test('resolveCwsConfig reports missing secrets without throwing and trims valid values', () => {
  const partial = resolveCwsConfig({
    CWS_PUBLISHER_ID: 'pub-123',
    CWS_EXTENSION_ID: 'abcdefghijklmnopabcdefghijklmnop',
  });
  assert.equal(partial.config, null);
  assert.deepEqual(partial.missing, [
    'CWS_CLIENT_ID',
    'CWS_CLIENT_SECRET',
    'CWS_REFRESH_TOKEN',
  ]);

  const full = resolveCwsConfig({
    CWS_PUBLISHER_ID: ' pub-123 ',
    CWS_EXTENSION_ID: ' abcdefghijklmnopabcdefghijklmnop ',
    CWS_CLIENT_ID: ' client-id ',
    CWS_CLIENT_SECRET: ' secret ',
    CWS_REFRESH_TOKEN: ' refresh ',
    CWS_PUBLISH_MODE: 'staged',
  });
  assert.deepEqual(full.missing, []);
  assert.equal(full.config?.publisherId, 'pub-123');
  assert.equal(full.config?.extensionId, 'abcdefghijklmnopabcdefghijklmnop');
  assert.equal(full.config?.publishMode, 'staged');
});

test('buildCwsEndpoints constructs Chrome Web Store API v2 URLs and publish payloads', () => {
  const urls = buildCwsEndpoints('12345678-90ab-cdef', 'abcdefghijklmnopabcdefghijklmnop');
  assert.equal(
    urls.uploadUrl,
    'https://chromewebstore.googleapis.com/upload/v2/publishers/12345678-90ab-cdef/items/abcdefghijklmnopabcdefghijklmnop:upload'
  );
  assert.equal(
    urls.statusUrl,
    'https://chromewebstore.googleapis.com/v2/publishers/12345678-90ab-cdef/items/abcdefghijklmnopabcdefghijklmnop:fetchStatus'
  );
  assert.equal(
    urls.publishUrl,
    'https://chromewebstore.googleapis.com/v2/publishers/12345678-90ab-cdef/items/abcdefghijklmnopabcdefghijklmnop:publish'
  );
  assert.deepEqual(buildPublishRequestBody('default'), { publishType: 'DEFAULT_PUBLISH' });
  assert.deepEqual(buildPublishRequestBody('staged'), { publishType: 'STAGED_PUBLISH' });
});
