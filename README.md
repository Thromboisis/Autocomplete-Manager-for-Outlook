# Autocomplete Manager for Outlook

A Manifest V3 browser extension for **Microsoft Edge** and **Google Chrome** that lets you hide and manage unwanted email addresses in Outlook on the web (`To`, `Cc`, and `Bcc`) recipient autocomplete suggestions.

Works with:
- `https://outlook.office.com/*`
- `https://outlook.office365.com/*`
- `https://outlook.cloud.microsoft/*`

---

## Features

- **Hide suggestions inline:** Displays a small `×` button beside each autocomplete suggestion whose email address is exposed in the dropdown. Clicking `×` adds the address to your local blacklist and immediately hides it without selecting the recipient.
- **Temporarily reveal hidden suggestions:** When one or more suggestions in an open dropdown are hidden, a **Show N hidden** bar appears at the bottom of the dropdown so you can temporarily view them, pick one for a one-off email, or click **Restore** to remove it from your blacklist.
- **Safe email-only matching:** Matches email addresses case-insensitively and never blacklists contacts based solely on a display name. Legitimate contacts who share a display name with a blocked address remain visible, and suggestions without an identifiable email address are left untouched.
- **Blacklist management popup:** Click the extension icon to view, search, manually add, remove, clear (with two-step confirmation), and import/export your blacklist as JSON.
- **Light & dark theme support:** Adapts cleanly to Outlook's light and dark themes.
- **Interactive workbench:** Includes a local Vite + React sandbox (`npm run dev`) to simulate Outlook autocomplete filtering, inspect pasted Outlook DOM snippets, customize `OUTLOOK_ADAPTER` selectors, and download an unpacked `.zip` bundle.

---

## Privacy & Permissions

- **Minimal permissions:** Requests only `storage` (`chrome.storage.local`) and content-script access on the three Outlook on the web host patterns listed above.
- **100% local:** No email addresses, contacts, or mailbox contents are ever sent to external servers.
- **No analytics, no OAuth, no Microsoft Graph:** Works strictly inside your browser without account permissions and never reads or modifies email message bodies.
- **Privacy policy:** See [`PRIVACY.md`](./PRIVACY.md) (includes ready-to-paste Chrome Web Store privacy & permission justifications).

---

## Installation

### Option 1: Download from GitHub Releases (recommended)

1. Open the **Releases** page on GitHub and download `autocomplete-manager-for-outlook-vX.Y.Z.zip`.
2. Extract the ZIP archive so you have the `autocomplete-manager-for-outlook` folder containing `manifest.json`.
3. Load the unpacked folder in your browser:
   - **Microsoft Edge:** Go to `edge://extensions/`, enable **Developer mode**, click **Load unpacked**, and select the extracted `autocomplete-manager-for-outlook` folder.
   - **Google Chrome:** Go to `chrome://extensions/`, enable **Developer mode**, click **Load unpacked**, and select the extracted `autocomplete-manager-for-outlook` folder.
4. Refresh any open Outlook on the web tab.

### Option 2: Load directly from the repository

You can also load the pre-generated `extension/` folder from this repository directly via **Load unpacked** in Edge or Chrome.

---

## Troubleshooting & Inspecting Outlook DOM Changes

Outlook on the web updates its Fluent UI markup periodically. All DOM heuristics are isolated in the `OUTLOOK_ADAPTER` object at the top of `extension/content.js` (generated from `src/extension/templates.ts`).

1. Open the extension popup and enable **Diagnostic logging**.
2. Refresh Outlook, press `F12` → **Console**, and filter for `[OAM Debug]`.
3. To inspect a dropdown that closes when DevTools gains focus, run this in the Console, then immediately click **To** and type:
   ```js
   setTimeout(() => { debugger; }, 5000);
   ```
   After 5 seconds, execution pauses with the dropdown frozen open so you can inspect the suggestion elements with `Ctrl+Shift+C`.
4. After editing `extension/content.js` or `extension/manifest.json`, click **Reload** on the extension card in `edge://extensions/` or `chrome://extensions/` and refresh Outlook.

---

## Development & Automated Releases

### Local commands

```bash
npm install
npm run dev              # Launch the interactive sandbox & DOM inspector on http://localhost:3000
npm test                 # Run unit tests (blacklist, ZIP builder, release version checks)
npm run lint             # TypeScript typecheck
npm run build:extension  # Sync extension/ and build release/autocomplete-manager-for-outlook-v<version>.zip + SHA256SUMS.txt
```

### Automated GitHub Releases

The workflow in `.github/workflows/release.yml` runs on pushes to `main`/`master` that modify `package.json` (or via manual **Actions → Release Extension → Run workflow**):

1. Compares `package.json`'s `version` against the previous commit and existing Git tags (`vX.Y.Z`).
2. Proceeds **only** when a genuinely new, higher, untagged Manifest V3 numeric version (e.g., `1.5.0`) is detected—ignoring dependency-only edits, downgrades, or duplicate versions.
3. Runs `npm run lint`, `npm test`, `npm run build`, and `npm run build:extension`.
4. Publishes a GitHub Release tagged `v<version>` with three artifacts attached:
   - `autocomplete-manager-for-outlook-v<version>.zip` — nested folder archive for manual **Load unpacked** installs
   - `autocomplete-manager-for-outlook-v<version>-chrome-web-store.zip` — root-`manifest.json` archive ready for direct upload to the Chrome Web Store Developer Dashboard
   - `SHA256SUMS.txt` — SHA-256 checksums for both archives

To publish a new release, bump `"version"` in `package.json` and push to `main`.

### Optional: Auto-Publish to the Chrome Web Store

After completing your first manual upload in the Chrome Web Store Developer Dashboard, you can enable `.github/workflows/publish-chrome-web-store.yml` (built on the Chrome Web Store API v2) by adding five repository secrets under **Settings → Secrets and variables → Actions → Secrets**:

| Secret | Where to find it |
| --- | --- |
| `CWS_PUBLISHER_ID` | Chrome Web Store Developer Dashboard → **Account** page |
| `CWS_EXTENSION_ID` | The 32-character item ID in your extension's Dashboard URL |
| `CWS_CLIENT_ID` | Google Cloud Console OAuth 2.0 Client ID (with Chrome Web Store API enabled) |
| `CWS_CLIENT_SECRET` | Matching OAuth 2.0 Client Secret |
| `CWS_REFRESH_TOKEN` | OAuth refresh token authorized for scope `https://www.googleapis.com/auth/chromewebstore` |

- **Manual runs:** Go to **Actions → Publish to Chrome Web Store → Run workflow** and choose `draft` (upload only), `staged` (submit for review and hold after approval), or `default` (submit for review and publish automatically once approved).
- **Automatic runs on GitHub Releases:** When a GitHub Release is published, the workflow automatically uploads a `draft` (or uses the optional repository variable `CWS_AUTO_PUBLISH_MODE` set to `draft`, `staged`, or `default`). If secrets are not set yet, it safely skips without failing.

---

## Project Structure

```text
├── .github/workflows/
│   ├── release.yml                 # Automated version-gated GitHub Release workflow
│   └── publish-chrome-web-store.yml# Optional Chrome Web Store API v2 upload/publish workflow
├── PRIVACY.md                      # Privacy policy & Chrome Web Store submission reference
├── store-assets/                   # 1280x800 screenshots, 440x280 promo tile & listing copy
├── extension/                      # Ready-to-load unpacked Manifest V3 extension files
│   ├── icons/                      # 16, 32, 48, and 128 px PNG icons
│   ├── manifest.json
│   ├── shared.js
│   ├── content.js
│   ├── content.css
│   ├── popup.html
│   ├── popup.css
│   └── popup.js
├── scripts/                        # Version check, release ZIP builder & CWS API v2 publisher
└── src/                            # Interactive web sandbox, DOM inspector & source templates
```
