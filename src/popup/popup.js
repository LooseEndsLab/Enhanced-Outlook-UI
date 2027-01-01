const defaults = {
  enabled: true,
  nativePinch: true,
  blockCtrlScroll: true,
  archiveButton: true,
  emailSizeControls: true,
  calendarWrap: false,
  calendarWrapEndHour: 3
};
const enabled = document.querySelector('#enabled');
const features = document.querySelector('#features');
const nativePinch = document.querySelector('#native-pinch');
const archiveButton = document.querySelector('#archive-button');
const emailSizeControls = document.querySelector('#email-size-controls');

const calendarWrap = document.querySelector('#calendar-wrap');
const calendarWrapEndHour = document.querySelector('#calendar-wrap-end-hour');
const hourFormatter = new Intl.DateTimeFormat(undefined, { hour: 'numeric', minute: '2-digit', timeZone: 'UTC' });
for (let hour = 1; hour <= 24; hour++) {
  const label = hour === 24 ? 'End of next day' : hourFormatter.format(Date.UTC(2026, 0, 1, hour));
  calendarWrapEndHour.add(new Option(label, hour));
}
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
  calendarWrapEndHour.value = settings.calendarWrapEndHour;
  calendarWrapEndHour.disabled = !settings.calendarWrap;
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
  calendarWrapEndHour.disabled = !calendarWrap.checked;
});

calendarWrapEndHour.addEventListener('change', () => {
  chrome.storage.sync.set({ calendarWrapEndHour: Number(calendarWrapEndHour.value) });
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
