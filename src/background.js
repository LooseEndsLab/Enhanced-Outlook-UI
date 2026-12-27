// Content scripts cannot change Chrome's page zoom, so they ask here.
const MIN = 0.8;
const MAX = 1.6;

async function zoom(tabId, action) {
  if (action === 'reset') {
    await chrome.tabs.setZoom(tabId, 0); // Chrome's default, normally 100%
  } else if (action === 'in' || action === 'out') {
    const now = await chrome.tabs.getZoom(tabId);
    const step = Math.round(now * 10) / 10 + (action === 'in' ? 0.1 : -0.1);
    // Never move the wrong way if Chrome is already past our range.
    const next = action === 'in' ? Math.max(now, Math.min(MAX, step)) : Math.min(now, Math.max(MIN, step));
    await chrome.tabs.setZoom(tabId, next);
  }
  return { zoom: await chrome.tabs.getZoom(tabId) };
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type !== 'zoom' || !sender.tab) return;
  zoom(sender.tab.id, message.action).then(sendResponse);
  return true;
});

// Keeps the on-page percentage right after Cmd +/- or a reset.
chrome.tabs.onZoomChange.addListener(({ tabId, newZoomFactor }) => {
  chrome.tabs.sendMessage(tabId, { type: 'zoom-changed', zoom: newZoomFactor }).catch(() => {});
});
