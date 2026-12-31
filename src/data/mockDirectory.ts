export interface MockDirectoryEntry {
  id: string;
  displayName: string;
  email: string | null; // null simulates Outlook entries that do not expose an email in DOM
  department: string;
  exposureMode: 'visible-text' | 'attribute-only' | 'name-only' | 'ambiguous-multi';
  secondaryEmail?: string;
  initials: string;
}

export const INITIAL_BLACKLIST: string[] = [
  'old.noreply@archived-vendor.example',
  'typos.hr@contoso-old.example',
];

export const MOCK_OUTLOOK_DIRECTORY: MockDirectoryEntry[] = [
  {
    id: 'john-active',
    displayName: 'John Smith',
    email: 'john.smith@contoso.com',
    department: 'Product Engineering',
    exposureMode: 'visible-text',
    initials: 'JS',
  },
  {
    id: 'john-legacy',
    displayName: 'John Smith',
    email: 'john.smith.old@legacy.org',
    department: 'Former Contractor (2023)',
    exposureMode: 'visible-text',
    initials: 'JS',
  },
  {
    id: 'john-hidden-email',
    displayName: 'John Smith',
    email: null,
    department: 'External Directory (no email exposed in DOM)',
    exposureMode: 'name-only',
    initials: 'JS',
  },
  {
    id: 'sarah-finance',
    displayName: 'Sarah Chen',
    email: 'sarah.chen@contoso.com',
    department: 'Finance Operations',
    exposureMode: 'visible-text',
    initials: 'SC',
  },
  {
    id: 'sarah-personal',
    displayName: 'Sarah Chen',
    email: 's.chen.personal@mail-archive.example',
    department: 'Recent External Recipient',
    exposureMode: 'attribute-only',
    initials: 'SC',
  },
  {
    id: 'david-legal',
    displayName: 'David Alvarez',
    email: 'd.alvarez@contoso.com',
    department: 'Legal & Compliance',
    exposureMode: 'visible-text',
    initials: 'DA',
  },
  {
    id: 'priya-ops',
    displayName: 'Priya Nair',
    email: 'priya.nair@contoso.com',
    department: 'IT Administration',
    exposureMode: 'visible-text',
    initials: 'PN',
  },
  {
    id: 'old-vendor',
    displayName: 'Vendor Billing (Archived)',
    email: 'old.noreply@archived-vendor.example',
    department: 'Previous Vendor Account',
    exposureMode: 'visible-text',
    initials: 'VB',
  },
  {
    id: 'hr-typo',
    displayName: 'HR Benefits Desk',
    email: 'typos.hr@contoso-old.example',
    department: 'Mistyped Autocomplete Entry',
    exposureMode: 'visible-text',
    initials: 'HR',
  },
  {
    id: 'hr-real',
    displayName: 'HR Benefits Desk',
    email: 'benefits@contoso.com',
    department: 'People & Benefits',
    exposureMode: 'visible-text',
    initials: 'HR',
  },
];

export interface HtmlInspectorPreset {
  id: string;
  label: string;
  description: string;
  html: string;
}

export const HTML_INSPECTOR_PRESETS: HtmlInspectorPreset[] = [
  {
    id: 'standard',
    label: 'Standard Outlook option',
    description: 'Visible display name + email address inside a [role="option"] row.',
    html: `<div role="option" aria-selected="false" class="ms-Suggestions-item">
  <div class="persona-primary">John Smith</div>
  <div class="persona-secondary">john.smith.old@legacy.org</div>
</div>`,
  },
  {
    id: 'aria-only',
    label: 'Attribute-exposed email',
    description: 'Visible text shows only display name, while aria-label contains the email.',
    html: `<div role="option" aria-label="Sarah Chen, s.chen.personal@mail-archive.example">
  <span class="persona-name">Sarah Chen</span>
  <span class="persona-meta">External</span>
</div>`,
  },
  {
    id: 'name-only',
    label: 'Name-only (no email)',
    description: 'Email is absent from DOM. Extension safely hides × and never guesses by name.',
    html: `<div role="option" aria-label="John Smith, External Directory">
  <span class="persona-name">John Smith</span>
  <span class="persona-meta">External Directory</span>
</div>`,
  },
  {
    id: 'ambiguous',
    label: 'Ambiguous multi-email',
    description: 'Container includes two distinct emails; extension skips to prevent wrong blocks.',
    html: `<div role="option" data-email="team-a@contoso.com">
  <span>Shared Inbox</span>
  <span>team-b@contoso.com</span>
</div>`,
  },
];
