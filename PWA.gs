/*** ============ PWA SUPPORT ============ ***/

function serveManifest_() {
  const manifest = {
    name: 'EMS',
    short_name: 'EMS',
    description: 'Employee Management System',
    start_url: '?',
    scope: '.',
    display: 'standalone',
    orientation: 'portrait',
    background_color: '#f6f8fb',
    theme_color: '#0b57d0',
    icons: [
      { src: '?icon=192', sizes: '192x192', type: 'image/svg+xml', purpose: 'any maskable' },
      { src: '?icon=512', sizes: '512x512', type: 'image/svg+xml', purpose: 'any maskable' }
    ]
  };
  return ContentService
    .createTextOutput(JSON.stringify(manifest))
    .setMimeType(ContentService.MimeType.JSON);
}

function serveServiceWorker_() {
  // Self-unregistering service worker
  const sw = "self.addEventListener('install',e=>{self.skipWaiting();});" +
    "self.addEventListener('activate',e=>{" +
    "e.waitUntil(caches.keys().then(keys=>Promise.all(keys.map(k=>caches.delete(k)))).then(()=>self.registration.unregister()));" +
    "});";
  return ContentService.createTextOutput(sw).setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function serveOffline_() {
  const html = '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>EMS — Offline</title><style>body{font-family:system-ui,sans-serif;background:#f5f6fa;margin:0;display:flex;align-items:center;justify-content:center;min-height:100vh;padding:20px;text-align:center}.box{background:white;padding:40px 30px;border-radius:12px;box-shadow:0 2px 8px rgba(0,0,0,.08);max-width:340px}h1{color:#1a73e8;margin:0 0 12px;font-size:22px}p{color:#666;font-size:14px;line-height:1.5}button{background:#1a73e8;color:white;border:none;padding:12px 24px;border-radius:6px;font-size:15px;margin-top:16px;cursor:pointer;font-weight:500}</style></head><body><div class="box"><h1>📡 You are offline</h1><p>EMS needs an internet connection. Check your network and try again.</p><button onclick="location.reload()">Retry</button></div></body></html>';
  return HtmlService.createHtmlOutput(html);
}

function serveIcon_(size) {
  const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="' + size + '" height="' + size + '" viewBox="0 0 512 512">' +
    '<rect width="512" height="512" rx="80" fill="#0b57d0"/>' +
    '<text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" ' +
    'font-family="system-ui,sans-serif" font-size="180" font-weight="700" fill="white">EMS</text>' +
    '</svg>';
  return ContentService.createTextOutput(svg).setMimeType(ContentService.MimeType.XML);
}