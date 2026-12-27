// Content scripts cannot change Chrome's page zoom, so reset requests come here.
chrome.runtime.onMessage.addListener((message, sender) => {
  if (message?.type !== 'reset-zoom' || !sender.tab) return;
  chrome.tabs.setZoom(sender.tab.id, 0); // Chrome's default, normally 100%
});
