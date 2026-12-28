const CACHE='ethan-office-v64-excel-modules-and-cloud-auth';
const CORE=['./','./index.html','./manifest.webmanifest','./assets/style.css','./assets/app.js','./assets/app.js?v=7','./assets/word-docx.js?v=2','./assets/word-professional.js?v=1','./assets/excel-professional.js','./assets/excel-keyboard.js?v=12','./assets/excel-professional.js?v=23','./assets/excel-keyboard.js?v=12','./assets/excel-advanced-sql.js?v=24','./assets/ethan-forms.js?v=1','./assets/ethan-ai.js?v=5','./assets/ethan-cloud.js?v=9','./assets/ethan-cloud-files.js?v=3','./assets/icon-96.png','./assets/icon-192.png','./assets/icon-512.png','./assets/ethan-office-logo-white.svg','./document-utility.html','./assets/ethan-documents-logo.png'];
self.addEventListener('install',e=>{self.skipWaiting();e.waitUntil(caches.open(CACHE).then(c=>c.addAll(CORE)))});
self.addEventListener('activate',e=>e.waitUntil(Promise.all([self.clients.claim(),caches.keys().then(keys=>Promise.all(keys.filter(k=>k!==CACHE).map(k=>caches.delete(k))))])));
self.addEventListener('fetch',e=>{
 if(e.request.method!=='GET')return;
 const url=new URL(e.request.url);
 // Never cache authenticated API responses or private user workspace data.
 if(url.origin===self.location.origin && url.pathname.startsWith('/api/'))return;
 if(e.request.mode==='navigate'){
  const fallback=url.pathname.endsWith('/document-utility.html')||url.pathname.endsWith('document-utility.html')?'./document-utility.html':'./index.html';
  e.respondWith(fetch(e.request).then(r=>{const copy=r.clone();caches.open(CACHE).then(c=>c.put(fallback,copy));return r}).catch(()=>caches.match(fallback)));return;
 }
 if(url.origin===self.location.origin)e.respondWith(caches.match(e.request).then(cached=>cached||fetch(e.request).then(r=>{const copy=r.clone();caches.open(CACHE).then(c=>c.put(e.request,copy));return r})));
});
