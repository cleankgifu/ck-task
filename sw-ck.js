// CKタスク：ホーム画面に追加できるようにするための最小の仕組み（画面はいつも最新を取りに行く）
self.addEventListener("install",function(){self.skipWaiting()});
self.addEventListener("activate",function(e){e.waitUntil(self.clients.claim())});
self.addEventListener("fetch",function(){});
