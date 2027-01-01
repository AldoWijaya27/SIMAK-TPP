const API_PREFIX = "https://kinerja.bkn.go.id/api/";

chrome.webRequest.onBeforeSendHeaders.addListener(
  (details) => {
    if (!details.url || !details.url.startsWith(API_PREFIX)) {
      return;
    }
    const headers = details.requestHeaders || [];
    for (const h of headers) {
      if (h.name && h.name.toLowerCase() === "authorization" && h.value) {
        const val = h.value.trim();
        if (val.startsWith("Bearer ")) {
          chrome.storage.local.set({
            lastToken: val,
            lastCapturedAt: new Date().toISOString()
          });
          break;
        }
      }
    }
  },
  { urls: ["https://kinerja.bkn.go.id/api/*"] },
  ["requestHeaders", "extraHeaders"]
);
