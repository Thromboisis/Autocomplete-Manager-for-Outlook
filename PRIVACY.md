# Privacy Policy — Autocomplete Manager for Outlook

*Last updated: 2026*

Autocomplete Manager for Outlook is a browser extension for Microsoft Edge and Google Chrome that lets you hide and manage unwanted email addresses in Outlook on the web (`To`, `Cc`, and `Bcc`) recipient autocomplete suggestions.

## Data Collection & Storage

- **No data is collected, transmitted, shared, or sold.** The extension does not communicate with any external server, analytics provider, or third-party service.
- **Strictly local storage:** The only data saved by the extension is your personal blacklist of hidden email addresses and your optional diagnostic-logging toggle. Both are stored locally inside your browser using `chrome.storage.local` and never leave your device.
- **No access to email bodies or account credentials:** The extension does not use Microsoft Graph, OAuth, or mail APIs, and it never reads, modifies, or transmits email message contents, attachments, or sign-in credentials.
- **Scoped strictly to Outlook on the web:** The content script runs only on `https://outlook.office.com/*`, `https://outlook.office365.com/*`, and `https://outlook.cloud.microsoft/*` to inspect recipient autocomplete suggestion menus and hide addresses that match your local blacklist.
- **Manual export/import:** You may optionally export your local blacklist to a JSON file on your computer or import a JSON file you select. File operations happen entirely locally in your browser.

## Contact

If you have questions about this privacy policy, please open an issue in this GitHub repository.

---

## Chrome Web Store Submission Reference

Use the text below when filling out the **Privacy Practices** tab in the Chrome Web Store Developer Dashboard:

- **Single purpose description:**
  > Lets users locally hide and manage unwanted email addresses in Microsoft Outlook on the web recipient autocomplete suggestions (`To`, `Cc`, `Bcc`).
- **`storage` permission justification:**
  > Required to persist the user's locally managed list of hidden email addresses and optional diagnostic logging preference in `chrome.storage.local`.
- **Host permissions justification (`outlook.office.com`, `outlook.office365.com`, `outlook.cloud.microsoft`):**
  > Required so the content script can detect Outlook on the web recipient autocomplete dropdowns, hide suggestions matching the user's local blacklist, render the inline hide (`×`) button, and provide the temporary "Show hidden" toggle inside open dropdowns.
- **Remote code:**
  > No — all JavaScript, HTML, CSS, and icon assets are bundled directly inside the extension package.
- **Data usage certification:**
  > Does not collect or transmit any user data.
- **Optional trademark disclaimer (for Store Listing description):**
  > *Autocomplete Manager for Outlook is an independent utility and is not affiliated with, endorsed by, or sponsored by Microsoft Corporation.*
