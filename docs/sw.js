/* Service worker: รับ Web Push แล้วแสดงแจ้งเตือน + แตะแล้วเปิด/โฟกัสหน้าพนักงาน */
self.addEventListener('install', function () { self.skipWaiting(); });
self.addEventListener('activate', function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener('push', function (e) {
  var d = {}; try { d = e.data ? e.data.json() : {}; } catch (x) { d = { title: 'Jaymart', body: e.data ? e.data.text() : '' }; }
  e.waitUntil(self.registration.showNotification(d.title || 'Jaymart', {
    body: d.body || '', tag: d.tag || undefined, renotify: !!d.tag, icon: 'icons/staff-192.png', badge: 'icons/staff-48.png',
    data: { url: d.url || './#staff' }, lang: 'th'
  }));
});
self.addEventListener('notificationclick', function (e) {
  e.notification.close();
  var url = (e.notification.data && e.notification.data.url) || './#staff';
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (cs) {
    for (var i = 0; i < cs.length; i++) { if (cs[i].url.indexOf(self.registration.scope) === 0 && 'focus' in cs[i]) { return cs[i].focus(); } }
    return self.clients.openWindow(url);
  }));
});
