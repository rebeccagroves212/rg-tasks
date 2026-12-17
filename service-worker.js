const CACHE_NAME = 'tasks-app-2026.12.17.1';
const ASSETS = ['./','./index.html','./config.2026.12.17.1.js','./app.2026.12.17.1.js','./config.2026.12.16.1.js','./app.2026.12.16.1.js','./release-2026.12.01.2.html','./config.2026.12.15.7.js','./config.2026.12.15.6.js','./config.2026.12.15.5.js','./config.2026.12.15.4.js','./config.2026.12.15.3.js','./config.2026.12.15.2.js','./config.2026.12.15.1.js','./config.2026.12.11.4.js','./config.2026.12.11.3.js','./config.2026.12.11.2.js','./config.2026.12.11.1.js','./config.2026.12.01.2.js','./app.2026.12.15.7.js','./app.2026.12.15.6.js','./app.2026.12.15.5.js','./app.2026.12.15.4.js','./app.2026.12.15.3.js','./app.2026.12.15.2.js','./app.2026.12.15.1.js','./app.2026.12.11.4.js','./app.2026.12.11.3.js','./app.2026.12.11.2.js','./app.2026.12.11.1.js','./app.2026.12.01.2.js','./config.js','./app.js','./manifest.json','./icon.jpg','./icon-192.png','./icon-512.png'];
const scope = self.registration.scope;
const allowed = new Set(ASSETS.map(path => new URL(path,scope).pathname));
self.addEventListener('install',event=>{
  event.waitUntil(caches.open(CACHE_NAME).then(cache=>cache.addAll(ASSETS.map(path=>new Request(new URL(path,scope),{cache:'reload'})))).then(()=>self.skipWaiting()));
});
self.addEventListener('activate',event=>{
  event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(key=>key.startsWith('tasks-app-')&&key!==CACHE_NAME).map(key=>caches.delete(key)))).then(()=>self.clients.claim()));
});
self.addEventListener('fetch',event=>{
  const request=event.request,url=new URL(request.url);
  if(request.method!=='GET'||url.origin!==self.location.origin||!url.href.startsWith(scope)||!allowed.has(url.pathname))return;
  event.respondWith((async()=>{
    const cache=await caches.open(CACHE_NAME);
    try{
      const response=await fetch(request,{cache:'no-cache'});
      if(response.ok){await cache.put(request,response.clone());return response;}
      return (await cache.match(request,{ignoreSearch:true}))||response;
    }catch(error){
      const cached=await cache.match(request,{ignoreSearch:true});
      if(cached)return cached;
      if(request.mode==='navigate'){const home=await cache.match(new URL('./index.html',scope));if(home)return home;}
      throw error;
    }
  })());
});
