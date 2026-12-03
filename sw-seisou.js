// 定期清掃報告書作成アプリ：いつも最新の画面を取りに行く（つながらないときだけ前の画面）
var C="seisou-v1";
self.addEventListener("install",function(){self.skipWaiting()});
self.addEventListener("activate",function(e){e.waitUntil(self.clients.claim())});
self.addEventListener("fetch",function(e){
  var u=new URL(e.request.url);
  if(e.request.method!=="GET"||u.origin!==location.origin||!/\/(seisou\.html|seisou\.webmanifest)?$/.test(u.pathname)&&!/seisou\.html$/.test(u.pathname))return;
  if(!/seisou\.html$/.test(u.pathname))return;
  e.respondWith(fetch(e.request,{cache:"no-store"}).then(function(r){var c=r.clone();caches.open(C).then(function(x){x.put(e.request,c)});return r}).catch(function(){return caches.match(e.request)}));
});
