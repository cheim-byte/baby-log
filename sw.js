// Shows feed reminders sent by the family's own Google script. The message
// carries no baby details, so nothing private crosses the notification service.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('push', e => e.waitUntil((async () => {
  const c = await caches.open('babylog-test');
  const test = await c.match('test');
  if (test) await c.delete('test');
  await self.registration.showNotification(test ? 'Notifications are working' : 'Time for the next feeding', {
    body: test ? 'Feed reminders will look like this.' : 'Tap to open Baby log.',
    icon: 'icon.png', tag: 'feed', renotify: true
  });
})()));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil((async () => {
    const all = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    return all.length ? all[0].focus() : self.clients.openWindow('./');
  })());
});
