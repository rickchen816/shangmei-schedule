// 尚美線上排班：收到通知時，問雲端還有幾筆申請沒處理，更新圖示上的數字
self.window = self; try { importScripts('config.js'); } catch (e) {}
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
async function tok() { try { const r = await (await caches.open('sm')).match('tok'); return r ? await r.text() : ''; } catch (e) { return ''; } }
async function ask() {
  const t = await tok(); if (!t || !self.SM_API) return null;
  const ac = new AbortController(), tm = setTimeout(() => ac.abort(), 20000);
  try { const h = await fetch(self.SM_API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'badge', token: t }), signal: ac.signal }); const x = await h.json(); return x.ok ? x : null; }
  catch (e) { return null; } finally { clearTimeout(tm); }
}
self.addEventListener('push', e => e.waitUntil((async () => {
  const x = await ask();
  let body = '有新的請假申請，請打開 App 查看';
  if (x) body = x.n ? x.last + (x.n > 1 ? `（共 ${x.n} 筆待處理）` : '') : '申請都處理完了';
  if (x && self.navigator.setAppBadge) { try { x.n ? await self.navigator.setAppBadge(x.n) : await self.navigator.clearAppBadge(); } catch (e) {} }
  await self.registration.showNotification('尚美線上排班', { body, tag: 'reqs', renotify: true, icon: 'icons/icon-192.png', badge: 'icons/icon-192.png' });
})()));
self.addEventListener('notificationclick', e => {
  e.notification.close();
  e.waitUntil((async () => {
    const L = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    for (const c of L) { c.postMessage({ tab: 'req' }); if ('focus' in c) return c.focus(); }
    return self.clients.openWindow('./?tab=req');
  })());
});
