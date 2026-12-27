// On macOS Chrome reports a trackpad pinch as a ctrl+wheel event. Outlook
// handles that event itself and changes only its message content. Stop the
// event before Outlook receives it, but do not call preventDefault(): Chrome
// can then perform its normal, smooth browser-page pinch zoom.
const DEFAULTS = {
  enabled: true,
  nativePinch: true,
  blockCtrlScroll: true,
  archiveButton: true,
  emailSizeControls: true
};
let settings = { ...DEFAULTS };
let archiveLabelUpdateQueued = false;
let zoomControlsQueued = false;
let pageZoom = 1;
let zoomControls;
const ARCHIVE_LABEL_CLASS = 'enhanced-outlook-archive-label';
const ZOOM_MIN = 0.8;
const ZOOM_MAX = 1.6;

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

// The background worker owns Chrome's page zoom and replies with the result.
function requestZoom(action) {
  chrome.runtime.sendMessage({ type: 'zoom', action }, (response) => {
    if (!chrome.runtime.lastError && response) showZoom(response.zoom);
  });
}

function showZoom(zoom) {
  pageZoom = zoom;
  queueZoomControlsUpdate();
}

function resetView() {
  requestZoom('reset');
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type === 'zoom-changed') showZoom(message.zoom);
  if (message?.type !== 'reset-view') return;
  resetView();
  if (window.top === window) sendResponse({ ok: true });
});

document.addEventListener('wheel', (event) => {
  if (!settings.enabled) return;

  if (settings.blockCtrlScroll && event.ctrlKey && !event.metaKey && (controlHeld || event.deltaX !== 0)) {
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
  requestZoom(direction);
}, { capture: true });

startOutlookDomObserver();
if (window.top === window) requestZoom('get');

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
    // Shown with an open email, and whenever zoomed so there is always a way back.
    const show = settings.enabled && settings.emailSizeControls &&
      (findEmailContent() || Math.abs(pageZoom - 1) > 0.001);
    if (show) ensureZoomControls();
    else removeZoomControls();
  });
}

function findEmailContent() {
  if (window.top !== window) return document.body;
  return document.querySelector('[role="document"]');
}

function ensureZoomControls() {
  if (!zoomControls) {
    zoomControls = document.createElement('div');
    zoomControls.className = 'enhanced-outlook-zoom-controls';
    zoomControls.setAttribute('aria-label', 'Zoom controls');
    zoomControls.innerHTML = [
      '<button type="button" data-zoom="out" aria-label="Zoom out">−</button>',
      '<span aria-live="polite"></span>',
      '<button type="button" data-zoom="in" aria-label="Zoom in">+</button>',
      '<button type="button" data-zoom="reset" title="Reset zoom to 100%">Reset</button>'
    ].join('');
    zoomControls.addEventListener('click', (event) => {
      const action = event.target.closest('button')?.dataset.zoom;
      if (action) requestZoom(action);
    });
    document.body.append(zoomControls);
  }
  updateZoomControls();
}

// Only touch the DOM when something differs, or the observer would loop.
function updateZoomControls() {
  const label = zoomControls.querySelector('span');
  const text = `${Math.round(pageZoom * 100)}%`;
  if (label.textContent !== text) label.textContent = text;
  zoomControls.querySelector('[data-zoom="out"]').disabled = pageZoom <= ZOOM_MIN + 0.001;
  zoomControls.querySelector('[data-zoom="in"]').disabled = pageZoom >= ZOOM_MAX - 0.001;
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
