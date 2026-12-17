const cfg=PUSH_CONFIG;
const el=id=>document.getElementById(id);
let messaging, sdk, registration, session, busy=false, active=false;
const idKey='vnexus.push.device.v2';
const ios=/iPad|iPhone|iPod/.test(navigator.userAgent)||(navigator.platform==='MacIntel'&&navigator.maxTouchPoints>1);
const standalone=()=>window.matchMedia('(display-mode: standalone)').matches||navigator.standalone===true;
const device=()=>{
  let id=localStorage.getItem(idKey);
  if(!id){id=crypto.randomUUID();localStorage.setItem(idKey,id);}
  return id;
};
function status(s) {el('pushStatus').textContent=s;}
function paint(){
 el('pushToggle').disabled=busy||!session;
 el('pushToggle').textContent=active?'Tắt thông báo nền':'Bật thông báo nền';
 el('pushToggle').setAttribute('aria-pressed',String(active));
 el('pushTest').disabled=busy||!session||!active;
}
async function request(action,extra={}){
 if(!session?.getToken())throw Error('Kết nối Google Sheets trước.');
 const response=await fetch(cfg.endpoint,{method:'POST',credentials:'omit',redirect:'follow',cache:'no-store',headers:{'Content-Type':'text/plain;charset=UTF-8'},
 body:JSON.stringify({action,device:device(),access:session.getToken(),...extra})});
 if(!response.ok)throw Error('Máy chủ thông báo không phản hồi.');
 const data=await response.json();
 if(!data.ok)throw Error(data.error||'Yêu cầu thất bại.');
 return data;
}
async function initFCM(){
 if(messaging)return;
 if(ios&&!standalone())throw Error('Trên iPhone: Safari → Chia sẻ → Thêm vào màn hình chính. Mở VNEXUS từ biểu tượng mới.');
 if(!('Notification'in window)||!('serviceWorker'in navigator)||!('PushManager'in window))throw Error('Trình duyệt này chưa hỗ trợ thông báo nền.');
 const [app, msg]=await Promise.all([
 import('https://www.gstatic.com/firebasejs/12.6.0/firebase-app.js'),
 import('https://www.gstatic.com/firebasejs/12.6.0/firebase-messaging.js')]);
 if(!await msg.isSupported())throw Error('Trình duyệt chưa hỗ trợ Firebase Web Push.');
 registration=await navigator.serviceWorker.register('./firebase-messaging-sw.js',{scope:'./'});
 await navigator.serviceWorker.ready;
 messaging=msg.getMessaging(app.initializeApp(cfg.firebase,'vnexus-push'));
 sdk=msg;
 msg.onMessage(messaging,p=>{
   if(p.data?.kind==='test') registration.showNotification('VNEXUS',{body:'Thông báo thử VNEXUS — thiết bị đã kết nối.',icon:'./icon-192.png',tag:'vnexus-test'});
   else session?.refresh();
 });
}
async function register(){
 await initFCM();
 const token=await sdk.getToken(messaging,{vapidKey:cfg.vapid,serviceWorkerRegistration:registration});
 if(!token)throw Error('Chưa lấy được token thiết bị.');
 await request('register',{token});active=true;status('Đã bật thông báo nền cho thiết bị này.');
}
async function action(fn){
 if(busy)return;busy=true;paint();
 try{await fn();}catch(e){status(e.message||'Không kết nối được thông báo.');}
 finally{busy=false;paint();}
}
export function mountPush(getToken,refresh){
 session={getToken,refresh};
 el('pushPanel').hidden=false;
 if(ios&&!standalone())status('iPhone: thêm VNEXUS vào màn hình chính để bật thông báo nền.');
 el('pushToggle').onclick=()=>{
   if(ios&&!standalone()){status('Mở bằng Safari → Chia sẻ → Thêm vào màn hình chính, sau đó mở biểu tượng VNEXUS.');return;}
   if(!active){
    if(!('Notification'in window)){status('Trình duyệt không hỗ trợ thông báo.');return;}
    // iOS requires the permission request to originate directly from a user gesture.
    const permission=Notification.requestPermission();
    action(async()=>{if(await permission!=='granted')throw Error('Cần cấp quyền thông báo trong cài đặt thiết bị.');await register();});
   }else action(async()=>{await request('remove');active=false;if(messaging)await sdk.deleteToken(messaging).catch(()=>{});status('Đã tắt thông báo nền trên thiết bị này.');});
 };
 el('pushTest').onclick=()=>action(async()=>{await request('test');status('Đã gửi thông báo thử. Kiểm tra thông báo của thiết bị.');});
 action(async()=>{
   if(ios&&!standalone())return;
   const result=await request('status');active=result.active;
   if(active&&Notification.permission==='granted')await register();
   else if(active){await request('remove');active=false;status('Quyền thông báo đã bị tắt.');}
   else status('Chưa bật thông báo nền.');
 });
 // Existing foreground audio and polling remain independent.
}
