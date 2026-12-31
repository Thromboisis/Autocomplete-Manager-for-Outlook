export const STRICT_EMAIL_REGEX =
  /^[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+$/i;

export const EXTRACT_EMAIL_REGEX =
  /[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)+/gi;

export interface OutlookAdapterConfig {
  includeCloudMicrosoft: boolean;
  recipientInputKeywords: string;
  excludedKeywords: string;
  listboxSelector: string;
  suggestionItemSelector: string;
  emailAttributeCandidates: string[];
  recentInteractionWindowMs: number;
}

export const DEFAULT_ADAPTER_CONFIG: OutlookAdapterConfig = {
  includeCloudMicrosoft: true,
  recipientInputKeywords: '\\b(to|cc|bcc|recipients?)\\b',
  excludedKeywords: '\\b(message body|email body|subject|search|mail list|folder)\\b',
  listboxSelector: '[role="listbox"]',
  suggestionItemSelector: '[role="option"]',
  emailAttributeCandidates: ['data-email', 'data-address', 'aria-label', 'title', 'alt'],
  recentInteractionWindowMs: 20000,
};

export interface ImportParseResult {
  validEmails: string[];
  addedCount: number;
  duplicateCount: number;
  invalidCount: number;
  error: string | null;
}

export interface HtmlExtractionResult {
  status: 'extracted' | 'none' | 'ambiguous';
  email: string | null;
  candidates: string[];
  sources: { source: string; email: string }[];
  reason: string;
}

export function normalizeEmail(value: unknown): string | null {
  if (typeof value !== 'string') {
    return null;
  }
  const trimmed = value.trim().toLowerCase();
  if (!trimmed || trimmed.length > 320) {
    return null;
  }
  return STRICT_EMAIL_REGEX.test(trimmed) ? trimmed : null;
}

export function extractUniqueEmails(text: unknown): string[] {
  if (typeof text !== 'string' || !text.includes('@')) {
    return [];
  }
  const matches = text.match(EXTRACT_EMAIL_REGEX);
  if (!matches) {
    return [];
  }
  const set = new Set<string>();
  for (const raw of matches) {
    const normalized = normalizeEmail(raw);
    if (normalized) {
      set.add(normalized);
    }
  }
  return Array.from(set);
}

export function normalizeList(items: unknown): string[] {
  const set = new Set<string>();
  if (Array.isArray(items)) {
    for (const item of items) {
      const normalized = normalizeEmail(item);
      if (normalized) {
        set.add(normalized);
      }
    }
  }
  return Array.from(set).sort();
}

export function addEmailToList(
  current: string[],
  rawEmail: string
): { list: string[]; added: boolean; email: string | null; error: string | null } {
  const normalized = normalizeEmail(rawEmail);
  if (!normalized) {
    return {
      list: current,
      added: false,
      email: null,
      error: 'Please enter a valid email address.',
    };
  }
  const existingSet = new Set(normalizeList(current));
  if (existingSet.has(normalized)) {
    return {
      list: Array.from(existingSet).sort(),
      added: false,
      email: normalized,
      error: null,
    };
  }
  existingSet.add(normalized);
  return {
    list: Array.from(existingSet).sort(),
    added: true,
    email: normalized,
    error: null,
  };
}

export function removeEmailFromList(current: string[], email: string): string[] {
  const normalized = normalizeEmail(email);
  if (!normalized) {
    return normalizeList(current);
  }
  return normalizeList(current).filter((item) => item !== normalized);
}

export function parseImportedBlacklistJson(
  jsonText: string,
  existingList: string[]
): ImportParseResult {
  let parsed: unknown;
  try {
    parsed = JSON.parse(jsonText);
  } catch (err) {
    return {
      validEmails: normalizeList(existingList),
      addedCount: 0,
      duplicateCount: 0,
      invalidCount: 0,
      error: `Invalid JSON syntax: ${err instanceof Error ? err.message : 'Unable to parse file'}`,
    };
  }

  let rawItems: unknown[] | null = null;
  if (Array.isArray(parsed)) {
    rawItems = parsed;
  } else if (
    parsed &&
    typeof parsed === 'object' &&
    Array.isArray((parsed as { blacklist?: unknown }).blacklist)
  ) {
    rawItems = (parsed as { blacklist: unknown[] }).blacklist;
  }

  if (!rawItems) {
    return {
      validEmails: normalizeList(existingList),
      addedCount: 0,
      duplicateCount: 0,
      invalidCount: 0,
      error: 'Expected a JSON array of emails or an object with a "blacklist" array.',
    };
  }

  const merged = new Set(normalizeList(existingList));
  let addedCount = 0;
  let duplicateCount = 0;
  let invalidCount = 0;

  for (const item of rawItems) {
    const normalized = normalizeEmail(item);
    if (!normalized) {
      invalidCount += 1;
      continue;
    }
    if (merged.has(normalized)) {
      duplicateCount += 1;
    } else {
      merged.add(normalized);
      addedCount += 1;
    }
  }

  return {
    validEmails: Array.from(merged).sort(),
    addedCount,
    duplicateCount,
    invalidCount,
    error: null,
  };
}

export function buildExportPayload(blacklist: string[]): string {
  return JSON.stringify(
    {
      name: 'Autocomplete Manager for Outlook Blacklist',
      version: 1,
      exportedAt: new Date().toISOString(),
      blacklist: normalizeList(blacklist),
    },
    null,
    2
  );
}

/**
 * Pure, regex-based HTML snippet analyzer mirroring content.js's extraction strategy.
 * Works identically in Node unit tests and in the browser DOM Inspector.
 */
export function inspectSuggestionHtml(
  htmlSnippet: string,
  attributeCandidates: string[] = DEFAULT_ADAPTER_CONFIG.emailAttributeCandidates
): HtmlExtractionResult {
  if (!htmlSnippet || !htmlSnippet.trim()) {
    return {
      status: 'none',
      email: null,
      candidates: [],
      sources: [],
      reason: 'Empty HTML snippet.',
    };
  }

  // Strip our own injected internal elements if present in a pasted snippet
  const sanitizedHtml = htmlSnippet.replace(
    /<([a-z0-9-]+)\b[^>]*\bdata-oam-internal\s*=\s*(?:"true"|'true'|true)[^>]*>[\s\S]*?<\/\1>/gi,
    ''
  );

  const uniqueEmails = new Set<string>();
  const sources: { source: string; email: string }[] = [];
  const seenSourceKey = new Set<string>();

  // 1. Inspect configured attributes
  for (const attr of attributeCandidates) {
    const escapedAttr = attr.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const attrRegex = new RegExp(
      `\\b${escapedAttr}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`,
      'gi'
    );
    let match: RegExpExecArray | null = attrRegex.exec(sanitizedHtml);
    while (match) {
      const value = match[1] ?? match[2] ?? match[3] ?? '';
      for (const email of extractUniqueEmails(value)) {
        uniqueEmails.add(email);
        const key = `attr:${attr}:${email}`;
        if (!seenSourceKey.has(key)) {
          seenSourceKey.add(key);
          sources.push({ source: `attribute [${attr}]`, email });
        }
      }
      match = attrRegex.exec(sanitizedHtml);
    }
  }

  // 2. Inspect visible text content (strip tags and decode minimal HTML entities)
  const textOnly = sanitizedHtml
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&amp;/gi, '&')
    .replace(/&quot;/gi, '"');

  for (const email of extractUniqueEmails(textOnly)) {
    uniqueEmails.add(email);
    const key = `text:${email}`;
    if (!seenSourceKey.has(key)) {
      seenSourceKey.add(key);
      sources.push({ source: 'visible text', email });
    }
  }

  const candidates = Array.from(uniqueEmails);

  if (candidates.length === 1) {
    return {
      status: 'extracted',
      email: candidates[0],
      candidates,
      sources,
      reason:
        'Single unique email reliably identified. Extension will show the × button and enforce blacklist filtering.',
    };
  }

  if (candidates.length > 1) {
    return {
      status: 'ambiguous',
      email: null,
      candidates,
      sources,
      reason:
        'Multiple distinct email addresses detected in one node. Extension skips this element to avoid hiding the wrong contact.',
    };
  }

  return {
    status: 'none',
    email: null,
    candidates: [],
    sources: [],
    reason:
      'No email address exposed in visible text or configured attributes. Extension leaves this row untouched and hides the × button.',
  };
}
