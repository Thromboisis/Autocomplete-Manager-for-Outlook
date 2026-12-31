import test from 'node:test';
import assert from 'node:assert/strict';
import {
  compareVersions,
  evaluateVersionRelease,
  isValidExtensionVersion,
} from './release-utils';

test('isValidExtensionVersion validates Chrome/Edge MV3 numeric versions', () => {
  assert.equal(isValidExtensionVersion('1.0.0'), true);
  assert.equal(isValidExtensionVersion('2.10.4.1'), true);
  assert.equal(isValidExtensionVersion('1.0.0-beta.1'), false);
  assert.equal(isValidExtensionVersion('01.0.0'), false);
  assert.equal(isValidExtensionVersion('1.0.70000'), false);
  assert.equal(isValidExtensionVersion('1'), false);
  assert.equal(isValidExtensionVersion(''), false);
});

test('compareVersions compares numeric segments accurately', () => {
  assert.equal(compareVersions('1.10.0', '1.2.0'), 1);
  assert.equal(compareVersions('1.0.0', '1.0.0'), 0);
  assert.equal(compareVersions('1.0.1', '1.1.0'), -1);
  assert.equal(compareVersions('1.0.0.1', '1.0.0'), 1);
});

test('evaluateVersionRelease triggers only for genuinely new untagged higher versions', () => {
  // Bump patch version -> should release
  const bumped = evaluateVersionRelease({
    currentVersion: '1.0.1',
    previousVersion: '1.0.0',
    existingTags: ['v1.0.0'],
  });
  assert.equal(bumped.shouldRelease, true);
  assert.equal(bumped.tag, 'v1.0.1');

  // Initial release (no previous version, no tags) -> should release
  const initial = evaluateVersionRelease({
    currentVersion: '1.0.0',
    previousVersion: null,
    existingTags: [],
  });
  assert.equal(initial.shouldRelease, true);
  assert.equal(initial.tag, 'v1.0.0');

  // Dependency-only change to package.json (same version) -> skip
  const unchanged = evaluateVersionRelease({
    currentVersion: '1.0.1',
    previousVersion: '1.0.1',
    existingTags: [],
  });
  assert.equal(unchanged.shouldRelease, false);

  // Tag already exists -> skip
  const alreadyTagged = evaluateVersionRelease({
    currentVersion: '1.0.1',
    previousVersion: '1.0.0',
    existingTags: ['v1.0.0', 'v1.0.1'],
  });
  assert.equal(alreadyTagged.shouldRelease, false);

  // Downgrade -> skip
  const downgrade = evaluateVersionRelease({
    currentVersion: '1.0.0',
    previousVersion: '1.1.0',
    existingTags: [],
  });
  assert.equal(downgrade.shouldRelease, false);

  // Invalid prerelease string -> skip
  const prerelease = evaluateVersionRelease({
    currentVersion: '1.2.0-rc.1',
    previousVersion: '1.1.0',
    existingTags: [],
  });
  assert.equal(prerelease.shouldRelease, false);
});
