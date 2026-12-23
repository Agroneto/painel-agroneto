// Avisos do sistema de pedidos (Web Push), mesmo com o sistema fechado.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', ev => ev.waitUntil(self.clients.claim()));
self.addEventListener('push', ev => {
  let m = {};
  try { m = ev.data ? ev.data.json() : {}; } catch (e) { m = { t: 'Pedidos e recebimento', b: ev.data ? ev.data.text() : '' }; }
  ev.waitUntil((async () => {
    const cs = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    const ativo = cs.find(c => c.focused && c.visibilityState === 'visible');
    if (ativo) { ativo.postMessage({ aviso: m }); return; }
    await self.registration.showNotification(m.t || 'Pedidos e recebimento', { body: m.b || '', tag: m.tag || undefined, data: { u: m.u || '' }, icon: '../icon-192.png', badge: '../icon-192.png', renotify: !!m.tag });
  })());
});
self.addEventListener('notificationclick', ev => {
  ev.notification.close();
  const u = (ev.notification.data && ev.notification.data.u) || '';
  ev.waitUntil((async () => {
    const cs = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    const c = cs.find(x => new URL(x.url).pathname.startsWith(new URL(self.registration.scope).pathname));
    if (c) { await c.focus(); c.postMessage({ abre: u }); return; }
    await self.clients.openWindow('./' + (u ? '?abre=' + encodeURIComponent(u) : ''));
  })());
});
