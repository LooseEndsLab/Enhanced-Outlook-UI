// On macOS Chrome reports a trackpad pinch as a ctrl+wheel event. Outlook
// handles that event itself and changes only its message content. Stop the
// event before Outlook receives it, but do not call preventDefault(): Chrome
// can then perform its normal, smooth browser-page pinch zoom.
const DEFAULTS = {
  enabled: true,
  nativePinch: true,
  blockCtrlScroll: true,
  archiveButton: true,
  emailSizeControls: true,
  calendarWrap: false,
  calendarWrapEndHour: 3,
  mailScale: 1
};
let settings = { ...DEFAULTS };
let archiveLabelUpdateQueued = false;
let zoomControlsQueued = false;
let zoomControls;
const ARCHIVE_LABEL_CLASS = 'enhanced-outlook-archive-label';
const SCALE_MIN = 0.5;
const SCALE_MAX = 3;
const MAIL_ATTRIBUTE = 'data-enhanced-outlook-mail';
// The reading pane in Outlook on the web. Its children are scaled, not the
// pane itself, so the pane keeps its place in the page.
const READING_PANE_SELECTOR = '#ReadingPaneContainerId';
// Fallback for mail views without that pane, such as a message in its own window.
const MESSAGE_BODY_SELECTOR = [
  '[role="document"]',
  '[aria-label="Message body"]',
  '[id^="UniqueMessageBody"]'
].join(',');
// Mail sizing exists on mail pages only. Calendar, people and the rest use the
// same roles (role="document", "Message body"), so the address decides first.
const MAIL_PATH = /^\/mail(\/|$)/;
const DIALOG_SELECTOR = '[role="dialog"], [role="alertdialog"]';

const ARCHIVE_CONTROL_SELECTOR = [
  '[data-automation-type="RibbonButton"][label="Archive"]',
  '[dataautomationtype="RibbonButton"][label="Archive"]',
  'button[aria-label^="Archive"]',
  '[role="button"][aria-label^="Archive"]',
  'button[title^="Archive"]',
  '[role="button"][title^="Archive"]',
  'button:has([aria-label^="Archive"])',
  '[role="button"]:has([aria-label^="Archive"])',
  'button:has([data-icon-name="Archive"])',
  '[role="button"]:has([data-icon-name="Archive"])'
].join(',');

chrome.storage.sync.get(DEFAULTS, (stored) => {
  settings = stored;
  applyVisualSettings();
});

chrome.storage.onChanged.addListener((changes, area) => {
  if (area !== 'sync') return;
  for (const key of Object.keys(DEFAULTS)) {
    if (changes[key]) settings[key] = changes[key].newValue;
  }
  applyVisualSettings();
});

// Outlook replaces toolbar controls as its single-page UI changes, and can set
// their identifying attributes after inserting them. Add a real text node only
// to icon-only Archive controls. A CSS pseudo-element can be clipped by
// Outlook's toolbar internals, while a real node participates in the control's
// normal layout.
const outlookDomObserver = new MutationObserver((mutations) => {
  let archiveMayHaveChanged = false;
  let emailContentMayHaveChanged = false;

  for (const mutation of mutations) {
    if (mutation.type === 'childList') {
      archiveMayHaveChanged = true;
      emailContentMayHaveChanged = true;
      continue;
    }

    const target = mutation.target;
    if (isArchiveControlOrChild(target)) archiveMayHaveChanged = true;
    if (
      mutation.attributeName === 'role' &&
      target instanceof Element &&
      target.matches('[role="document"]')
    ) {
      emailContentMayHaveChanged = true;
    }
  }

  if (archiveMayHaveChanged) queueArchiveLabelUpdate();
  if (emailContentMayHaveChanged) queueZoomControlsUpdate();
});

function startOutlookDomObserver() {
  // At document_start Chrome can inject into an Outlook frame before its root
  // element exists. Do not let that timing prevent the wheel listener below
  // from being registered.
  if (!document.documentElement) {
    document.addEventListener('DOMContentLoaded', startOutlookDomObserver, { once: true });
    return;
  }

  outlookDomObserver.observe(document.documentElement, {
    attributes: true,
    attributeFilter: [
      'aria-label',
      'data-automation-type',
      'dataautomationtype',
      'data-icon-name',
      'label',
      'role',
      'title'
    ],
    childList: true,
    subtree: true
  });
}

function isArchiveControlOrChild(target) {
  return target instanceof Element && Boolean(
    target.matches(ARCHIVE_CONTROL_SELECTOR) ||
    target.closest(ARCHIVE_CONTROL_SELECTOR)
  );
}

// A trackpad pinch and Control+scroll both arrive as ctrl+wheel. Only a real
// Control key is seen by keydown and mouse events, and a pinch never moves
// sideways, which is how the two are told apart.
let controlHeld = false;
let lastBlockedReset = 0;

function watchControlKey(target) {
  target.addEventListener('keydown', (event) => { if (event.key === 'Control') controlHeld = true; }, true);
  target.addEventListener('keyup', (event) => { if (event.key === 'Control') controlHeld = false; }, true);
  target.addEventListener('mousemove', (event) => { controlHeld = event.ctrlKey; }, { capture: true, passive: true });
  target.addEventListener('blur', (event) => { if (event.target === target) controlHeld = false; }, true);
}

watchControlKey(window);
// Email frames also need to know when Control was pressed in the main page.
try { if (window.top !== window) watchControlKey(window.top); } catch { /* cross-origin parent */ }

// Only the mail is scaled by the − and + controls. The value is saved, and the
// storage listener above applies it.
function setMailScale(scale) {
  settings.mailScale = Math.min(SCALE_MAX, Math.max(SCALE_MIN, Math.round(scale * 20) / 20));
  chrome.storage.sync.set({ mailScale: settings.mailScale });
  queueZoomControlsUpdate();
}

function changeMailScale(direction) {
  setMailScale(settings.mailScale + (direction === 'in' ? 0.05 : -0.05));
}

// Back to 100%: the mail size, plus Chrome's page zoom in case that moved too.
function resetView() {
  setMailScale(1);
  chrome.runtime.sendMessage({ type: 'reset-zoom' });
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type !== 'reset-view') return;
  resetView();
  if (window.top === window) sendResponse({ ok: true });
});

// On window, so that it runs before any of Outlook's own wheel handlers.
window.addEventListener('wheel', (event) => {
  if (!settings.enabled) return;

  // Scrolling with Command or Control held is blocked, whatever else is held
  // with it. A pinch is ctrl+wheel with no real key down and no sideways move.
  const modifiedScroll = event.metaKey || (event.ctrlKey &&
    (controlHeld || event.shiftKey || event.altKey || event.deltaX !== 0));
  if (settings.blockCtrlScroll && modifiedScroll) {
    event.preventDefault();
    event.stopImmediatePropagation();
    // One reset per burst of scrolling.
    if (event.timeStamp - lastBlockedReset > 500 || !lastBlockedReset) resetView();
    lastBlockedReset = event.timeStamp;
    return;
  }

  if (!settings.nativePinch || !event.ctrlKey || event.metaKey) return;

  // This prevents Outlook's event handler from turning the pinch into its own
  // text/content zoom. It intentionally does *not* cancel the event's default
  // action, so Chrome performs the same zoom it uses on ordinary webpages.
  event.stopImmediatePropagation();
}, { capture: true, passive: false });

document.addEventListener('keydown', (event) => {
  if (
    !settings.enabled ||
    !settings.emailSizeControls ||
    !findEmailContent() ||
    event.ctrlKey ||
    event.metaKey ||
    event.altKey ||
    isEditableTarget(event.target)
  ) return;

  const direction = getZoomDirection(event);
  if (!direction) return;

  event.preventDefault();
  changeMailScale(direction);
}, { capture: true });

startOutlookDomObserver();

// Switching between Mail and Calendar changes the address without a page load.
window.navigation?.addEventListener('currententrychange', queueZoomControlsUpdate);
window.addEventListener('popstate', queueZoomControlsUpdate);

function applyVisualSettings() {
  if (!document.documentElement) {
    document.addEventListener('DOMContentLoaded', applyVisualSettings, { once: true });
    return;
  }

  document.documentElement.dataset.enhancedOutlookArchiveButton = String(
    settings.enabled && settings.archiveButton
  );
  queueArchiveLabelUpdate();
  queueZoomControlsUpdate();
  setCalendarWrapEnabled(settings.enabled && settings.calendarWrap, settings.calendarWrapEndHour);
}

function queueArchiveLabelUpdate() {
  if (archiveLabelUpdateQueued) return;
  archiveLabelUpdateQueued = true;
  requestAnimationFrame(() => {
    archiveLabelUpdateQueued = false;
    const showArchiveLabel = settings.enabled && settings.archiveButton;
    for (const control of document.querySelectorAll(ARCHIVE_CONTROL_SELECTOR)) {
      const injectedLabel = control.querySelector(`.${ARCHIVE_LABEL_CLASS}`);
      const visibleLabel = control.querySelector(
        ':scope > :not(.fui-Button__icon):not(.acui-hidden-content):not([aria-hidden="true"]):not(.enhanced-outlook-archive-label)'
      );
      const nativeText = visibleLabel?.textContent.trim() || '';

      if (showArchiveLabel && !nativeText && !injectedLabel) {
        const label = document.createElement('span');
        label.className = ARCHIVE_LABEL_CLASS;
        label.textContent = 'Archive';
        label.setAttribute('aria-hidden', 'true');
        control.append(label);
      } else if ((!showArchiveLabel || nativeText) && injectedLabel) {
        injectedLabel.remove();
      }
    }
  });
}

function queueZoomControlsUpdate() {
  if (zoomControlsQueued || window.top !== window) return;
  zoomControlsQueued = true;
  requestAnimationFrame(() => {
    zoomControlsQueued = false;
    const on = settings.enabled && settings.emailSizeControls;
    applyMailScale(on ? settings.mailScale : 1);
    if (on && findEmailContent()) ensureZoomControls();
    else removeZoomControls();
  });
}

function findEmailContent() {
  // Inside a mail frame, the top page's address says which part of Outlook this is.
  if (window.top !== window) {
    try { return MAIL_PATH.test(window.top.location.pathname) ? document.body : null; } catch { return null; }
  }
  // A dialog over the mail (new event, event details) takes the controls away.
  if ([...document.querySelectorAll('[aria-modal="true"]')].some(isShown)) return null;
  return findMailParts()[0] || null;
}

function isShown(element) {
  return element.getClientRects().length > 0 && getComputedStyle(element).visibility !== 'hidden';
}

// Every part of the open mail: the whole reading pane when there is one,
// otherwise each message body (not just the first one in a thread). Nothing
// outside Mail, inside a dialog, or in an editor outside the reading pane.
function findMailParts() {
  if (!MAIL_PATH.test(window.location.pathname)) return [];
  const pane = document.querySelector(READING_PANE_SELECTOR);
  if (pane) return pane.closest(DIALOG_SELECTOR) ? [] : [...pane.children];
  return [...document.querySelectorAll(MESSAGE_BODY_SELECTOR)].filter(
    (body) => !body.closest(DIALOG_SELECTOR) && !body.isContentEditable &&
      !body.parentElement?.closest(MESSAGE_BODY_SELECTOR)
  );
}

function applyMailScale(scale) {
  const parts = scale === 1 ? [] : findMailParts();
  for (const element of document.querySelectorAll(`[${MAIL_ATTRIBUTE}]`)) {
    if (!parts.includes(element)) element.removeAttribute(MAIL_ATTRIBUTE);
  }
  document.documentElement.style.setProperty('--enhanced-outlook-mail-scale', scale);
  for (const element of parts) {
    if (!element.hasAttribute(MAIL_ATTRIBUTE)) element.setAttribute(MAIL_ATTRIBUTE, '');
  }
}

function ensureZoomControls() {
  if (!zoomControls) {
    zoomControls = document.createElement('div');
    zoomControls.className = 'enhanced-outlook-zoom-controls';
    zoomControls.setAttribute('aria-label', 'Mail size controls');
    zoomControls.innerHTML = [
      '<button type="button" data-zoom="out" aria-label="Smaller mail">−</button>',
      '<span aria-live="polite"></span>',
      '<button type="button" data-zoom="in" aria-label="Larger mail">+</button>',
      '<button type="button" data-zoom="reset" title="Reset to 100%">Reset</button>'
    ].join('');
    zoomControls.addEventListener('click', (event) => {
      const action = event.target.closest('button')?.dataset.zoom;
      if (action === 'reset') resetView();
      else if (action) changeMailScale(action);
    });
    document.body.append(zoomControls);
  }
  updateZoomControls();
}

// Only touch the DOM when something differs, or the observer would loop.
function updateZoomControls() {
  const label = zoomControls.querySelector('span');
  const text = `${Math.round(settings.mailScale * 100)}%`;
  if (label.textContent !== text) label.textContent = text;
  zoomControls.querySelector('[data-zoom="out"]').disabled = settings.mailScale <= SCALE_MIN;
  zoomControls.querySelector('[data-zoom="in"]').disabled = settings.mailScale >= SCALE_MAX;
}

function removeZoomControls() {
  zoomControls?.remove();
  zoomControls = undefined;
}

function getZoomDirection(event) {
  if (event.key === '=' || event.code === 'NumpadAdd') return 'in';
  if (event.key === '-' || event.code === 'NumpadSubtract') return 'out';
  return undefined;
}

function isEditableTarget(target) {
  return target instanceof Element && Boolean(target.closest(
    'input, textarea, select, [contenteditable="true"], [contenteditable="plaintext-only"]'
  ));
}
