# Enhanced Outlook UI — Agent Guide

## Project purpose

This is a deliberately small, unpacked Manifest V3 Chrome extension for Microsoft 365 Outlook Web on macOS/Chrome.

The original problem was Outlook Web intercepting a Mac trackpad pinch and applying an aggressive, awkward email-content zoom. Several custom CSS-transform prototypes were attempted, but they could not consistently keep Outlook's separately rendered subject, message card, sender header, and email HTML in sync. The current implementation intentionally avoids all custom zoom transforms.

The extension now restores the interaction the user actually wants: pinching in Outlook should work like pinching on an ordinary Chrome webpage (for example, Google). Chrome performs its normal native page zoom; Outlook does not hijack the pinch for its own internal email zoom.

## Current behavior

1. **Native pinch zoom in Outlook**
   - In macOS Chrome, trackpad pinch reaches a webpage as a `wheel` event with `ctrlKey: true`.
   - `content.js` listens at capture phase from `document_start`.
   - For a pinch event, it calls `stopImmediatePropagation()` but deliberately does **not** call `preventDefault()`.
   - This stops Outlook's JavaScript handler from receiving the gesture while allowing Chrome's default browser-page zoom to occur.
   - Native Chrome zoom affects the whole Outlook tab: subject, sender, message frame, message content, and surrounding Outlook UI. This is intentional and is the behavior the user approved.
   - Scroll with Command or Control held, in any combination with other modifiers, is blocked separately (`blockCtrlScroll`). Without Command, a physical Control is told apart from a pinch by a Control keydown or mouse event, Shift or Option, or sideways movement. It is cancelled with `preventDefault()`, then Chrome zoom is reset (via `src/background.js`). The popup also has a manual reset button.
   - A visual-viewport pinch zoom cannot be reset from an extension; pinch back out or reload.

2. **Normal horizontal scrolling**
   - Do not intercept ordinary non-pinch `wheel` events. When native page zoom makes Outlook wider than its viewport, two-finger horizontal scrolling must remain available to pan around the page.

3. **Archive button size**
   - `outlook.css` makes accessible Archive buttons wider. `content.js` adds one real label element to icon-only Archive controls; controls that already have visible text retain Outlook's label without duplication. A real element is required because Outlook can clip CSS pseudo-elements inside its toolbar.
   - Outlook's Ribbon Archive button includes an invisible `.acui-hidden-content` description. Do not count it as a visible label; only direct visible label elements prevent injection. Target the Ribbon button's stable automation/`label` attributes first, with accessible-name fallbacks.
   - A lightweight mutation observer handles toolbar controls Outlook adds/replaces in its single-page app.

4. **Mail size controls**
   - `−`, `+` and Reset appear top-right with an open email. `=` and `-` do the same (numeric keypad too).
   - They scale only the mail: CSS `zoom` on the children of `#ReadingPaneContainerId`, or on every message body when there is no reading pane. Outlook's navigation and toolbars must not change, so do not use Chrome page zoom for this (the user rejected it).
   - Mail only: nothing is scaled, shown or bound unless the path starts with `/mail`, and never inside a dialog. The controls hide while a modal dialog is open. Calendar reuses `role="document"`, so selectors alone are not enough.
   - Scale every message, never just the first `[role="document"]`: in a thread that one is often scrolled out of view, so only the percentage appears to change.
   - The size is saved as `mailScale`. Reset also returns Chrome's page zoom to default through `src/background.js`.
   - Shortcuts apply only while an email is open, without modifier keys, and never in inputs or editors.

5. **Calendar midnight scrolling**
   - The opt-in `calendarWrap` checkbox extends the native timed scroller in Day, Week, and Work Week. The original grid retains its fixed height and percent-based layout.
   - Next-day columns match Outlook’s `data-column-date` values and reuse Outlook’s own timed event cards for activation. The cutoff is saved as `calendarWrapEndHour`, defaulting to 3. An offscreen same-origin Outlook calendar loads the adjacent date outside the visible range. Clicking a continuation card must never scroll or navigate the visible calendar. It places the native event, unseen, over the clicked card and activates it, so Outlook opens its own event card there. For a date outside the visible range, the event opens inside the preloaded calendar, which is shown transparently over the page until everything it opened has closed.
   - Keep ordinary wheel events on Chrome’s native scroll path. Calendar rendering responds to date, event, and geometry changes.

6. **Popup**
   - The popup has a master persistent on/off switch plus independent saved toggles for native pinch zoom, Command/Control scroll blocking, the wider Archive button, mail size controls, and calendar midnight scrolling.
   - State is stored in `chrome.storage.sync` as `{ enabled, nativePinch, blockCtrlScroll, archiveButton, emailSizeControls, calendarWrap }`. Calendar midnight scrolling defaults to `false`.
   - When disabled, the content script leaves Outlook's normal pinch behavior intact and removes the Archive styling. Individual feature toggles affect only their named behavior.

## Project layout

| Path | Responsibility |
| --- | --- |
| `manifest.json` | MV3 manifest, Outlook-only host matches, content stylesheet/script, popup registration. |
| `src/assets/` | Extension artwork: grayscale envelope and sparkle `icon.svg` source plus PNG sizes Chrome loads in the toolbar and Extensions page. |
| `src/content/content.js` | Native-pinch pass-through, Archive-label detection, and mail size controls. |
| `src/content/calendar-wrap.js` | Timed-calendar continuation and adjacent-date preview. |
| `src/styles/outlook.css` | Small Outlook visual customizations: Archive command and mail size controls. |
| `src/popup/` | Popup HTML, CSS, and JavaScript for the enabled-state controls. |
| `README.md` | User-facing installation, testing, feature-request, and constraint documentation. Update it with user-visible behavior changes. |
| `AGENTS.md` | This implementation and maintenance guide for future agent sessions. |

## Scope and permissions

- Match only `https://outlook.office.com/*` and `https://outlook.cloud.microsoft/*`.
- The only extension permission is `storage`.
- Content scripts use `all_frames: true` and `match_about_blank: true` so same-origin Outlook message frames are covered.
- Do **not** add `<all_urls>`, broad host permissions, or `tabs`/`scripting` permissions without a concrete feature that needs them and explicit user approval.
- The extension cannot intercept a cross-origin iframe without requesting access to that iframe's domain. Do not broaden permissions merely as a speculative workaround.

## Important implementation constraints

### Keep Chrome native zoom native

Do not reintroduce CSS `transform`, `zoom`, wrappers, cloned nodes, or manual scroll-position math to simulate pinch zoom unless the user explicitly changes the product direction. Those approaches were rejected because Outlook renders portions of an opened email in distinct containers, causing content to drift separately from its frame and header.

For the current desired behavior, do not call `preventDefault()` in the `ctrlKey` pinch branch. `preventDefault()` cancels Chrome's browser zoom. Stopping propagation alone is the key technique.

### Preserve normal gestures

- Never cancel ordinary non-pinch `wheel` events. This includes horizontal scrolling needed to pan a zoomed-in page.
- Do not cancel pinch events with `preventDefault()`. Only Command or physical Control scroll is cancelled.

### Outlook is a single-page app

Outlook commonly replaces toolbar/message DOM nodes without a full navigation. Prefer CSS attribute selectors and event delegation/capture listeners over querying once at startup, hard-coded class names, or attaching listeners to a particular button.

Accessibility attributes such as `aria-label` and `role` are intentionally preferred as relatively stable selectors. They may still vary by language: the Archive CSS currently expects English `Archive`. If localization becomes a requirement, discuss the desired locales before expanding selector coverage.

## Development workflow

1. Edit the feature files under `src/`; keep the extension dependency-free and plain HTML/CSS/JavaScript. Keep `manifest.json`, `README.md`, and this guide at the project root.
2. Validate without mutation:

   ```sh
   node --check src/content/calendar-wrap.js
   node --check src/content/content.js
   node --check src/popup/popup.js
   node -e "JSON.parse(require('fs').readFileSync('manifest.json', 'utf8')); console.log('Manifest valid')"
   ```

   The icon source is `src/assets/icon.svg`. When editing it, regenerate the four PNG files (transparent background) before reloading the extension.

3. In Chrome, open `chrome://extensions`, enable Developer mode, and click the reload icon for this unpacked extension.
4. Reload the Outlook tab after any `src/content/content.js` or `src/styles/outlook.css` change. Existing content scripts/styles may otherwise remain from the prior version.
5. Test with a real opened email, ideally both a simple text email and a formatted HTML email.

## Manual acceptance checklist

- Pinch anywhere in Outlook: Chrome's native page zoom occurs; Outlook does not apply its aggressive message-only zoom.
- Two-finger vertical scrolling in an email and in the message list still works normally.
- When zoomed in, horizontal trackpad scrolling can pan around the email normally.
- The popup switch disables all extension interception after the Outlook tab is reloaded.
- The Archive command is visibly wider and has exactly one label in English Outlook Web.
- In an open email, the `−`/`+`/Reset controls and `=`/`-` shortcuts resize the mail and leave Outlook's navigation and toolbars alone.
- With **Scroll past midnight in Calendar** enabled, check that the time axis and next-day events stay aligned while scrolling through 11 PM, midnight, and 1 AM. Check the final column across a week boundary, then switch the setting off and confirm the calendar ends at midnight. Check the default 3 AM cutoff, a custom cutoff, and opening cards both within the visible dates and across a week boundary. The calendar must not move when a card opens or closes, including after **View event**.
- Other toolbar buttons remain unaffected.

## Known limitations

- The extension cannot independently set native Chrome pinch sensitivity or Chrome's zoom range. Those are browser-controlled. The former custom sensitivity slider was deliberately removed when the product direction changed to native zoom.
- Native page zoom affects all of Outlook, not only the message body. This is intentional and matches the user's approved "like browsing Google" behavior.
- The Archive button selector is English-specific and depends on Outlook retaining an accessible `aria-label` beginning with `Archive`.
- There is no automated browser test setup. Validate syntax/manifest statically and perform the manual acceptance checklist in Chrome.

## Documentation and issue intake

Keep `README.md` aligned with actual behavior. It directs users to https://github.com/Jdka1/Better-Outlook/issues for feature requests and bugs.

The remote repository was observed to be empty when this project was started; do not assume local Git history or a configured remote exists. Check repository state before any Git operation and do not create commits, push, or alter remote configuration unless the user explicitly asks.
