export interface VersionCheckInput {
  currentVersion: string;
  previousVersion: string | null;
  existingTags: string[];
}

export interface VersionCheckResult {
  shouldRelease: boolean;
  version: string;
  tag: string | null;
  reason: string;
}

/**
 * Chrome & Edge Manifest V3 require 1 to 4 dot-separated integers (each 0..65535),
 * with no prerelease suffix (e.g. "1.0.0" or "1.2.3.4").
 */
export function isValidExtensionVersion(version: unknown): version is string {
  if (typeof version !== 'string') {
    return false;
  }
  const trimmed = version.trim();
  if (!/^\d+(?:\.\d+){1,3}$/.test(trimmed)) {
    return false;
  }
  const parts = trimmed.split('.');
  return parts.every((segment) => {
    // Disallow leading zeros like "01" (except plain "0")
    if (segment.length > 1 && segment.startsWith('0')) {
      return false;
    }
    const num = Number(segment);
    return Number.isInteger(num) && num >= 0 && num <= 65535;
  });
}

export function compareVersions(a: string, b: string): number {
  const partsA = a.split('.').map(Number);
  const partsB = b.split('.').map(Number);
  const maxLen = Math.max(partsA.length, partsB.length);

  for (let i = 0; i < maxLen; i += 1) {
    const valA = partsA[i] ?? 0;
    const valB = partsB[i] ?? 0;
    if (valA > valB) return 1;
    if (valA < valB) return -1;
  }
  return 0;
}

export function evaluateVersionRelease(input: VersionCheckInput): VersionCheckResult {
  const current = typeof input.currentVersion === 'string' ? input.currentVersion.trim() : '';

  if (!isValidExtensionVersion(current)) {
    return {
      shouldRelease: false,
      version: current,
      tag: null,
      reason: `Version "${current}" is not a valid Chrome/Edge Manifest V3 version (expected numeric X.Y.Z).`,
    };
  }

  const tag = `v${current}`;
  const tagSet = new Set(input.existingTags.map((t) => t.trim()));
  if (tagSet.has(tag)) {
    return {
      shouldRelease: false,
      version: current,
      tag,
      reason: `Tag ${tag} already exists. Skipping duplicate release.`,
    };
  }

  if (input.previousVersion !== null) {
    const previous = input.previousVersion.trim();
    if (previous === current) {
      return {
        shouldRelease: false,
        version: current,
        tag,
        reason: `package.json version (${current}) did not change from previous commit.`,
      };
    }

    if (isValidExtensionVersion(previous) && compareVersions(current, previous) <= 0) {
      return {
        shouldRelease: false,
        version: current,
        tag,
        reason: `package.json version (${current}) is not newer than previous version (${previous}).`,
      };
    }
  }

  return {
    shouldRelease: true,
    version: current,
    tag,
    reason:
      input.previousVersion !== null
        ? `New version detected: ${input.previousVersion} -> ${current} (${tag}).`
        : `Initial untagged version detected: ${current} (${tag}).`,
  };
}
