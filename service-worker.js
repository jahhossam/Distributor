const CACHE_NAME='distributor-shell-v1';
const APP_SHELL=['./','./index.html','./manifest.json','./icon.svg','./config.js','./app.js'];
self.addEventListener('install',event=>{
  event.waitUntil(caches.open(CACHE_NAME).then(cache=>cache.addAll(APP_SHELL)).then(()=>self.skipWaiting()));
});
self.addEventListener('activate',event=>{
  event.waitUntil(caches.keys().then(keys=>Promise.all(keys.filter(key=>key.startsWith('distributor-shell-')&&key!==CACHE_NAME).map(key=>caches.delete(key)))).then(()=>self.clients.claim()));
});
self.addEventListener('fetch',event=>{
  const request=event.request;
  if(request.method!=='GET')return;
  const url=new URL(request.url);
  if(request.destination==='script'&&['cdn.jsdelivr.net','unpkg.com'].includes(url.hostname)){
    event.respondWith(caches.open(CACHE_NAME).then(async cache=>{
      const cached=await cache.match(request);
      try{
        const response=await fetch(request);
        if(response&&(response.ok||response.type==='opaque'))await cache.put(request,response.clone());
        return response;
      }catch(error){
        if(cached)return cached;
        throw error;
      }
    }));
    return;
  }
  if(url.origin!==self.location.origin)return;
  if(request.mode==='navigate'){
    event.respondWith(fetch(request).then(response=>{
      const copy=response.clone();
      caches.open(CACHE_NAME).then(cache=>cache.put('./index.html',copy));
      return response;
    }).catch(()=>caches.match('./index.html').then(response=>response||caches.match('./'))));
    return;
  }
  if(APP_SHELL.some(path=>new URL(path,self.registration.scope).href===url.href)){
    event.respondWith(caches.match(request).then(cached=>{
      const fresh=fetch(request).then(response=>{
        if(response&&response.ok)caches.open(CACHE_NAME).then(cache=>cache.put(request,response.clone()));
        return response;
      }).catch(()=>cached);
      return cached||fresh;
    }));
  }
});