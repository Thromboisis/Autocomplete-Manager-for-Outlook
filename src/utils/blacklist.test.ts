import test from 'node:test';
import assert from 'node:assert/strict';
import {
  normalizeEmail,
  extractUniqueEmails,
  normalizeList,
  addEmailToList,
  removeEmailFromList,
  parseImportedBlacklistJson,
  inspectSuggestionHtml,
} from './blacklist';

test('normalizeEmail trims, lowercases, and rejects invalid inputs', () => {
  assert.equal(normalizeEmail('  John.Smith@Example.COM  '), 'john.smith@example.com');
  assert.equal(normalizeEmail('John Smith'), null);
  assert.equal(normalizeEmail('missing-tld@localhost'), null);
  assert.equal(normalizeEmail(''), null);
  assert.equal(normalizeEmail(null), null);
});

test('extractUniqueEmails extracts deduplicated case-insensitive addresses', () => {
  const result = extractUniqueEmails(
    'Contact JOHN.SMITH@contoso.com or john.smith@CONTOSO.com and jane@fabrikam.org'
  );
  assert.deepEqual(result, ['john.smith@contoso.com', 'jane@fabrikam.org']);
});

test('addEmailToList and removeEmailFromList handle duplicates and case-insensitivity', () => {
  const first = addEmailToList([], 'Old.Vendor@Legacy.org');
  assert.equal(first.added, true);
  assert.deepEqual(first.list, ['old.vendor@legacy.org']);

  const duplicate = addEmailToList(first.list, 'old.vendor@legacy.org');
  assert.equal(duplicate.added, false);
  assert.equal(duplicate.error, null);
  assert.deepEqual(duplicate.list, ['old.vendor@legacy.org']);

  const invalid = addEmailToList(first.list, 'Not An Email');
  assert.equal(invalid.added, false);
  assert.ok(invalid.error);

  const removed = removeEmailFromList(first.list, 'OLD.VENDOR@LEGACY.ORG');
  assert.deepEqual(removed, []);
});

test('parseImportedBlacklistJson supports object and array payloads while ignoring invalid entries', () => {
  const payload = JSON.stringify({
    version: 1,
    blacklist: ['alpha@example.com', 'ALPHA@EXAMPLE.COM', 'not-valid', 'beta@example.com'],
  });
  const res = parseImportedBlacklistJson(payload, ['alpha@example.com']);
  assert.equal(res.error, null);
  assert.equal(res.addedCount, 1);
  assert.equal(res.duplicateCount, 2);
  assert.equal(res.invalidCount, 1);
  assert.deepEqual(res.validEmails, ['alpha@example.com', 'beta@example.com']);

  const arrayPayload = JSON.stringify(['gamma@example.com']);
  const res2 = parseImportedBlacklistJson(arrayPayload, []);
  assert.equal(res2.error, null);
  assert.deepEqual(res2.validEmails, ['gamma@example.com']);

  const malformed = parseImportedBlacklistJson('{broken', []);
  assert.ok(malformed.error);
});

test('inspectSuggestionHtml extracts single email, skips name-only, and skips ambiguous multi-email rows', () => {
  const standardRow = `
    <div role="option" aria-label="John Smith john.smith@contoso.com">
      <span>John Smith</span>
      <span>john.smith@contoso.com</span>
    </div>
  `;
  const standard = inspectSuggestionHtml(standardRow);
  assert.equal(standard.status, 'extracted');
  assert.equal(standard.email, 'john.smith@contoso.com');

  const nameOnlyRow = `
    <div role="option" aria-label="John Smith, External Directory">
      <span>John Smith</span>
      <span>External Directory</span>
    </div>
  `;
  const nameOnly = inspectSuggestionHtml(nameOnlyRow);
  assert.equal(nameOnly.status, 'none');
  assert.equal(nameOnly.email, null);

  const ambiguousRow = `
    <div role="option" data-email="first@contoso.com">
      <span>Team Alias</span>
      <span>second@contoso.com</span>
    </div>
  `;
  const ambiguous = inspectSuggestionHtml(ambiguousRow);
  assert.equal(ambiguous.status, 'ambiguous');
  assert.equal(ambiguous.email, null);
  assert.equal(ambiguous.candidates.length, 2);
});

test('normalizeList deduplicates and sorts cleanly', () => {
  assert.deepEqual(
    normalizeList(['Zed@Example.com', 'alpha@example.com', 'invalid', 'zed@example.com']),
    ['alpha@example.com', 'zed@example.com']
  );
});
