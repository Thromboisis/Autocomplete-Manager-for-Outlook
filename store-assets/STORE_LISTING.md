# Chrome Web Store Listing Copy — Autocomplete Manager for Outlook

Use the copy and assets in this folder when submitting in the Chrome Web Store Developer Dashboard.

---

## Summary (117 / 132 characters max)

Locally hide and manage unwanted email addresses in Outlook on the web recipient autocomplete suggestions.

---

## Detailed Description

Tired of old, misspelled, or outdated email addresses cluttering your Outlook on the web recipient suggestions?

**Autocomplete Manager for Outlook** restores the ability to hide unwanted email addresses from your `To`, `Cc`, and `Bcc` autocomplete dropdowns—strictly inside your browser, with zero external servers or account permissions.

### Key Features

• **Hide suggestions in one click:** Adds a subtle `×` button beside each Outlook autocomplete suggestion whose email address is visible. Click `×` to hide that address immediately without accidentally selecting it.
• **Show hidden & restore anytime:** Whenever one or more suggestions in an open dropdown are hidden, a **Show N hidden** bar appears at the bottom of the menu so you can temporarily view them, pick one for a one-off email, or click **Restore** to remove it from your blacklist.
• **Safe, email-only matching:** Matches email addresses case-insensitively and never blocks contacts by display name alone. If two people share a display name, hiding an outdated address leaves the active one untouched.
• **Manage your blacklist from the toolbar:** Click the extension icon to search, manually add, remove, clear (with two-step confirmation), or import and export your list as JSON.
• **Light & dark theme support:** Adapts automatically to Outlook on the web's light and dark themes.
• **Works across Outlook on the web domains:** Supports `outlook.office.com`, `outlook.office365.com`, and `outlook.cloud.microsoft`.

### Built for Privacy

• **100% local:** Your blacklist is stored exclusively in your browser (`chrome.storage.local`) and never leaves your device.
• **Minimal permissions:** Requests only `storage` and content-script access on the three Outlook on the web domains above.
• **Zero tracking or mailbox access:** No analytics, no external network calls, no Microsoft Graph/OAuth sign-in, and never reads or modifies email message bodies.

*Disclaimer: Autocomplete Manager for Outlook is an independent utility and is not affiliated with, endorsed by, or sponsored by Microsoft Corporation.*

---

## Store Assets in `store-assets/` (all 24-bit RGB PNG, no alpha)

- `screenshot-1-inline-hide.png` (`1280×800`) — Inline `×` hide button + `Show 1 hidden` bar + Extension Popup (Light theme)
- `screenshot-2-show-hidden.png` (`1280×800`) — Temporarily revealing hidden suggestions with **Restore** button (Light theme)
- `screenshot-3-dark-theme.png` (`1280×800`) — Dark theme support + email-only matching for shared display names
- `promo-tile-small-440x280.png` (`440×280`) — Small promotional tile
- Store Icon (`128×128`): upload `extension/icons/icon-128.png`
