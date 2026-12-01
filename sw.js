// 每次改版請把版本號 +1，舊快取會在 activate 時清掉
const CACHE = 'fittrack-v2'
const ASSETS = ['/fittrack/', '/fittrack/index.html', '/fittrack/manifest.json', '/fittrack/icon-192.png', '/fittrack/icon-512.png']

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASSETS)))
  self.skipWaiting()
})

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys =>
    Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))
  ))
  self.clients.claim()
})

self.addEventListener('fetch', e => {
  const req = e.request
  // 只處理同網域的 GET；Google Sheets（Apps Script）等外部請求一律直連，不快取
  if (req.method !== 'GET') return
  const url = new URL(req.url)
  if (url.origin !== self.location.origin) return

  // 頁面本身：網路優先（改版後手機會拿到新版），離線才用快取
  if (req.mode === 'navigate' || url.pathname.endsWith('.html') || url.pathname.endsWith('/')) {
    e.respondWith(
      fetch(req).then(res => {
        const clone = res.clone()
        caches.open(CACHE).then(c => c.put(req, clone))
        return res
      }).catch(() => caches.match(req))
    )
    return
  }

  // 圖示、manifest 等靜態檔：快取優先
  e.respondWith(
    caches.match(req).then(cached => cached || fetch(req).then(res => {
      const clone = res.clone()
      caches.open(CACHE).then(c => c.put(req, clone))
      return res
    }))
  )
})
