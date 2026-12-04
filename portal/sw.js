// 여주3FC 포털 — 폰 알림 수신 (Firebase Cloud Messaging) + 앱 아이콘 숫자
// Firebase SDK 사본 (같은 주소) — 아이폰이 외부 주소(gstatic)를 막는 경우 대비
importScripts("firebase-app-compat.js", "firebase-messaging-compat.js");
firebase.initializeApp({
  apiKey: "AIzaSyDsDnZ10cLhQg2xqjwUVynGtXdihanJj2o",
  authDomain: "yeoju3fc-portal.firebaseapp.com",
  projectId: "yeoju3fc-portal",
  storageBucket: "yeoju3fc-portal.firebasestorage.app",
  messagingSenderId: "241268466203",
  appId: "1:241268466203:web:258c0a568cca1dce100ebe"
});
const messaging = firebase.messaging();

// 앱 아이콘 숫자: 알림 올 때마다 +1, 앱을 열면 0 (앱 페이지가 지움)
async function bumpBadge() {
  let n = 0;
  try {
    const c = await caches.open("y3-badge");
    const r = await c.match("n");
    n = (r ? parseInt(await r.text(), 10) || 0 : 0) + 1;
    await c.put("n", new Response(String(n)));
  } catch (e) { n = 1; }
  try { if (self.navigator && self.navigator.setAppBadge) await self.navigator.setAppBadge(n); } catch (e) {}
  return n;
}

messaging.onBackgroundMessage(async payload => {
  const d = (payload && payload.data) || {};
  await bumpBadge();
  return self.registration.showNotification(d.title || "여주3FC 포털", {
    body: d.body || "",
    icon: "apple-touch-icon.png",
    badge: "app-icon-192.png",
    data: { view: d.view || "" }
  });
});

// 알림 누르면 앱(포털) 열기
self.addEventListener("notificationclick", e => {
  e.notification.close();
  const view = (e.notification.data && e.notification.data.view) || "";
  const url = self.registration.scope + "?open=1" + (view ? "&view=" + encodeURIComponent(view) : "");
  e.waitUntil((async () => {
    const list = await clients.matchAll({ type: "window", includeUncontrolled: true });
    for (const c of list) { try { await c.navigate(url); return c.focus(); } catch (x) {} }
    return clients.openWindow(url);
  })());
});

self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", e => e.waitUntil(clients.claim()));
