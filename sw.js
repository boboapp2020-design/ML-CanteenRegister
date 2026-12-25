const CACHE='canteen-v108';
const ASSETS=['./','index.html','game.html','chef.png','icons.js','icons.webp','manifest.json','icon-192.png','icon-512.png'];
/* ดึงแบบข้าม HTTP cache ของเบราว์เซอร์เสมอ กันไฟล์เก่าค้าง ผู้ใช้ไม่ต้องล้างแคชเอง */
function fresh(url){return new Request(url,{cache:'reload'});}
/* Cloudflare ส่ง game.html ต่อไปที่ /game คำตอบที่ถูกส่งต่อใช้เปิดหน้าไม่ได้ ต้องห่อใหม่ก่อน */
const plain=r=>r.redirected?r.blob().then(b=>new Response(b,{status:r.status,statusText:r.statusText,headers:{'content-type':r.headers.get('content-type')||'text/html; charset=utf-8'}})):Promise.resolve(r);
self.addEventListener('install',e=>{e.waitUntil(
  caches.open(CACHE).then(c=>Promise.all(ASSETS.map(u=>fetch(fresh(u)).then(r=>r.ok?plain(r).then(x=>c.put(u,x)):null).catch(()=>null))))
    .then(()=>self.skipWaiting()));});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()));});
self.addEventListener('message',e=>{if(e.data==='SKIP_WAITING')self.skipWaiting();});
/* แจ้งเตือนเด้ง แม้ปิดแอปอยู่ */
self.addEventListener('push',e=>{let d={};try{d=e.data.json();}catch(x){}
  e.waitUntil(self.registration.showNotification(d.t||'โรงครัวมิตรลาว',{body:d.b||'',icon:'icon-192.png',badge:'icon-192.png',tag:d.tag||'canteen',renotify:true,vibrate:[200,80,200]}));});
self.addEventListener('notificationclick',e=>{e.notification.close();const home=self.registration.scope;
  e.waitUntil(self.clients.matchAll({type:'window'}).then(l=>{const c=l.find(x=>x.url.startsWith(home));return c?c.focus():self.clients.openWindow(home);}));});
self.addEventListener('fetch',e=>{
  if(e.request.method!=='GET')return;
  const u=new URL(e.request.url);
  if(u.origin!==self.location.origin)return;
  const isPage=e.request.mode==='navigate'||u.pathname.endsWith('/index.html')||u.pathname.endsWith('/');
  /* สวนไฟล์ใหญ่ (1.9 MB) โหลดครั้งเดียวต่อรุ่น ครั้งต่อไปเปิดจากเครื่องทันที */
  if(/\/garden(\.html)?$/.test(u.pathname)){
    e.respondWith(caches.open(CACHE).then(c=>c.match('garden.html').then(r=>r||fetch(fresh('garden.html')).then(plain).then(res=>{if(res.ok)c.put('garden.html',res.clone());return res;}))));
    return;
  }
  if(isPage){
    const page=/\/game(\.html)?$/.test(u.pathname)?'game.html':'index.html'; /* เก็บแคชแยกหน้า ไม่ให้หน้าเกมไปทับหน้าแอป */
    e.respondWith(fetch(fresh(e.request.url)).then(plain).then(res=>{const cp=res.clone();caches.open(CACHE).then(c=>c.put(page,cp));return res;}).catch(()=>caches.match(page).then(r=>r||caches.match(e.request))));
    return;
  }
  e.respondWith(caches.match(e.request).then(r=>r||fetch(e.request).then(res=>{const cp=res.clone();caches.open(CACHE).then(c=>c.put(e.request,cp));return res;}).catch(()=>caches.match('index.html'))));
});
