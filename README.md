# Enhanced Outlook UI

Made since Stanford uses Microsoft/Outlook for all student emails.

## Changes this extension makes

1. Restores Chrome’s normal page pinch zoom in Outlook.
2. Keeps normal sideways scrolling available when the page is zoomed in.
3. Makes the Archive button wider and ensures icon-only versions have one clear label, including when Outlook finishes building the Ribbon after a reload.
4. Adds `−`/`+`/Reset controls and `-`/`=` keyboard shortcuts that resize only the open mail (the reading pane), from 50% to 300% in 5% steps. Outlook's menus, folders and toolbars stay the same size. The controls and shortcuts work in Mail only: Calendar, event windows and other dialogs are never resized.
5. Blocks scrolling (mouse wheel or trackpad) with Command or Control held, alone or with any other keys, from resizing Outlook, and resets to 100% if you try. Pinch zoom still works.
6. Adds a **Reset zoom to 100%** button in the popup.
7. Adds saved popup toggles for every feature and the extension as a whole.
8. Adds **Scroll past midnight in Calendar**. Turn it on in the extension popup to see the following date’s timed events beneath each column in Day, Week, and Work Week. The grid extends to 3:00 AM by default. Set a different hour with **Extend calendar until**. Click a card to open its original Outlook event. If the event is outside the visible date range, Outlook moves to its date first. The preview uses the current Outlook session to load dates outside the visible range. If Outlook can’t load a date in the background, that column says events are unavailable.

The extension runs only on `outlook.office.com` and `outlook.cloud.microsoft`. It requests only extension storage for saving the on/off setting; it does not send email data anywhere.

The toolbar icon is a window with two adjustment sliders in a light gray circle.

## Install locally in Chrome

1. Download or clone this repository to a folder on your Mac.
2. Open Chrome and visit `chrome://extensions`.
3. Enable **Developer mode** in the top-right corner.
4. Click **Load unpacked**.
5. Select this repository's top-level folder (the folder containing `manifest.json`).
6. Open or reload Microsoft 365 Outlook Web (`outlook.office.com` or `outlook.cloud.microsoft`).
7. Pinch anywhere in Outlook to use Chrome's normal page zoom. Click the extension icon to toggle the features on or off.

With an email open, press `=` to make the mail larger or `-` to make it smaller. Numeric keypad `+`/`−` work too. These shortcuts are inactive while typing in search or composing an email.

After changing any extension files, return to `chrome://extensions`, click the extension's reload icon, and refresh the Outlook tab.

## Feature requests

Please share feature requests and bugs in the [GitHub Issues](https://github.com/Jdka1/Better-Outlook/issues) section.
