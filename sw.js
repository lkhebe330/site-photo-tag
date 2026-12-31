const C='photo-tag-v3';
self.addEventListener('install',e=>{e.waitUntil(caches.open(C).then(c=>c.addAll(['./','./index.html','./stamp.js','./manifest.webmanifest','./icon.svg'])));self.skipWaiting()});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==C).map(k=>caches.delete(k)))));self.clients.claim()});
/* 先抓新版；工地訊號弱、3 秒沒回應就先用手機裡的版本 */
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET'||!e.request.url.startsWith(self.registration.scope))return;
  const net=fetch(e.request).then(r=>{if(r.ok){const cp=r.clone();caches.open(C).then(c=>c.put(e.request,cp))}return r});
  const old=()=>caches.match(e.request,{ignoreSearch:true});
  const slow=new Promise(r=>setTimeout(r,3000)).then(old).then(r=>r||net);
  e.respondWith(Promise.race([net,slow]).catch(()=>old().then(r=>r||Response.error())));
});
