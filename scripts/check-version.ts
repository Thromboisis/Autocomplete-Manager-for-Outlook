import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { evaluateVersionRelease } from './release-utils';

const ZERO_SHA = /^0+$/;

function readCurrentVersion(): string {
  const pkgPath = path.resolve(process.cwd(), 'package.json');
  const parsed = JSON.parse(fs.readFileSync(pkgPath, 'utf8')) as { version?: string };
  return typeof parsed.version === 'string' ? parsed.version.trim() : '';
}

function readPreviousVersion(beforeRef: string | undefined): string | null {
  if (beforeRef && ZERO_SHA.test(beforeRef)) {
    // Brand-new repository or newly pushed branch: rely on existing Git tags only
    return null;
  }

  const candidateRef = beforeRef || 'HEAD~1';

  try {
    const raw = execFileSync('git', ['show', `${candidateRef}:package.json`], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    });
    const parsed = JSON.parse(raw) as { version?: string };
    return typeof parsed.version === 'string' ? parsed.version.trim() : null;
  } catch {
    return null;
  }
}

function listExistingTags(): string[] {
  try {
    const raw = execFileSync('git', ['tag', '--list'], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    });
    return raw
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter(Boolean);
  } catch {
    return [];
  }
}

function writeGitHubOutputs(outputs: Record<string, string>): void {
  const outputPath = process.env.GITHUB_OUTPUT;
  if (!outputPath) {
    return;
  }
  const lines = Object.entries(outputs).map(([key, value]) => `${key}=${value.replace(/\r?\n/g, ' ')}`);
  fs.appendFileSync(outputPath, `${lines.join('\n')}\n`, 'utf8');
}

function main(): void {
  const eventName = process.env.GITHUB_EVENT_NAME ?? 'local';
  const beforeSha = process.env.BEFORE_SHA;

  const currentVersion = readCurrentVersion();
  // On manual workflow_dispatch, compare only against existing tags (not HEAD~1)
  const previousVersion =
    eventName === 'workflow_dispatch' ? null : readPreviousVersion(beforeSha);
  const existingTags = listExistingTags();

  const result = evaluateVersionRelease({
    currentVersion,
    previousVersion,
    existingTags,
  });

  console.log(`[release-check] ${result.reason}`);
  console.log(`[release-check] should_release=${result.shouldRelease} version=${result.version} tag=${result.tag ?? ''}`);

  writeGitHubOutputs({
    should_release: String(result.shouldRelease),
    version: result.version,
    tag: result.tag ?? '',
    reason: result.reason,
  });
}

main();
