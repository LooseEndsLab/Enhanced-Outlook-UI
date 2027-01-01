const defaults = {
  enabled: true,
  nativePinch: true,
  blockCtrlScroll: true,
  archiveButton: true,
  emailSizeControls: true,
  calendarWrap: false
};
const enabled = document.querySelector('#enabled');
const features = document.querySelector('#features');
const nativePinch = document.querySelector('#native-pinch');
const archiveButton = document.querySelector('#archive-button');
const emailSizeControls = document.querySelector('#email-size-controls');

const calendarWrap = document.querySelector('#calendar-wrap');
const blockCtrlScroll = document.querySelector('#block-ctrl-scroll');
const resetZoom = document.querySelector('#reset-zoom');
const hint = document.querySelector('#hint');

function setFeatureAvailability(isEnabled) {
  features.disabled = !isEnabled;
}

chrome.storage.sync.get(defaults, (settings) => {
  enabled.checked = settings.enabled;
  nativePinch.checked = settings.nativePinch;
  blockCtrlScroll.checked = settings.blockCtrlScroll;
  archiveButton.checked = settings.archiveButton;
  emailSizeControls.checked = settings.emailSizeControls;
  calendarWrap.checked = settings.calendarWrap;
  setFeatureAvailability(settings.enabled);
});

enabled.addEventListener('change', () => {
  chrome.storage.sync.set({ enabled: enabled.checked });
  setFeatureAvailability(enabled.checked);
});

nativePinch.addEventListener('change', () => {
  chrome.storage.sync.set({ nativePinch: nativePinch.checked });
});

archiveButton.addEventListener('change', () => {
  chrome.storage.sync.set({ archiveButton: archiveButton.checked });
});

emailSizeControls.addEventListener('change', () => {
  chrome.storage.sync.set({ emailSizeControls: emailSizeControls.checked });
});

blockCtrlScroll.addEventListener('change', () => {
  chrome.storage.sync.set({ blockCtrlScroll: blockCtrlScroll.checked });
});

calendarWrap.addEventListener('change', () => {
  chrome.storage.sync.set({ calendarWrap: calendarWrap.checked });
});

// Works even with the extension switched off. Only Outlook tabs answer.
resetZoom.addEventListener('click', () => {
  chrome.tabs.query({ active: true, currentWindow: true }, ([tab]) => {
    chrome.tabs.sendMessage(tab.id, { type: 'reset-view' }, (response) => {
      hint.textContent = !chrome.runtime.lastError && response?.ok
        ? 'Zoom reset.'
        : 'Open an Outlook tab (and refresh it once) first.';
    });
  });
});
