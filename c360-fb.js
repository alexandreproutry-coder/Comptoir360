/* Comptoir 360 : liaison avec Firebase (connexion + base de données).
   Ce fichier remplace, hors de Claude, ce que "window.claude" apportait à l'application. */
(function(){
'use strict';
var CFG={
 apiKey:"AIzaSyCEARoQtJa4L3-y8Qiek6KeIM-3qK6zwFc",
 authDomain:"comptoir-34082.firebaseapp.com",
 projectId:"comptoir-34082",
 storageBucket:"comptoir-34082.firebasestorage.app",
 messagingSenderId:"976456202194",
 appId:"1:976456202194:web:65cc87fcf96fc7494c3a0b"
};
var MAXF=650*1024;

/* ---------- Firestore refuse les tableaux dans les tableaux : on les enveloppe ---------- */
function isPlain(v){return v&&typeof v==='object'&&Object.getPrototypeOf(v)===Object.prototype}
function enc(v){
 if(Array.isArray(v))return v.map(function(x){return Array.isArray(x)?{na_:enc(x)}:enc(x)});
 if(isPlain(v)){var o={};Object.keys(v).forEach(function(k){o[k]=enc(v[k])});return o}
 return v}
function dec(v){
 if(Array.isArray(v))return v.map(dec);
 if(isPlain(v)){var k=Object.keys(v);if(k.length===1&&k[0]==='na_'&&Array.isArray(v.na_))return dec(v.na_);var o={};k.forEach(function(x){o[x]=dec(v[x])});return o}
 return v}

/* ---------- enveloppes : même interface que la base de Claude ---------- */
function wsnap(sn){return{id:sn.id,exists:sn.exists,ref:sn.ref,data:function(){var d=sn.data();return d===undefined?undefined:dec(d)}}}
function wqs(qs){var docs=qs.docs.map(wsnap);return{docs:docs,size:qs.size,empty:qs.empty,forEach:function(f){docs.forEach(f)}}}
function wq(q){return{
 get:function(){return q.get().then(wqs)},
 onSnapshot:function(a,b){return q.onSnapshot(function(s){a(wqs(s))},b)},
 orderBy:function(f,d){return wq(q.orderBy(f,d))},
 where:function(f,o,v){return wq(q.where(f,o,v))},
 limit:function(n){return wq(q.limit(n))}}}
function wdoc(r){return{id:r.id,path:r.path,
 set:function(d,o){return r.set(enc(d),o)},
 update:function(d){return r.update(enc(d))},
 delete:function(){return r.delete()},
 get:function(){return r.get().then(wsnap)},
 onSnapshot:function(a,b){return r.onSnapshot(function(s){a(wsnap(s))},b)},
 collection:function(n){return wcol(r.collection(n))}}}
/* Une seule écoute Firestore par collection, partagée par tous les écrans.
   Sans cela, chaque écran relit toute la collection : on dépasserait vite les 50 000 lectures gratuites par jour. */
var HUB={};
function hubSub(c,a,b){
 var key=c.path||c.id,h=HUB[key];
 if(!h)h=HUB[key]={ls:[],un:null,last:null,kill:null,seq:0};
 clearTimeout(h.kill);
 var me={a:a,b:b,on:true};h.ls.push(me);
 if(!h.un){h.un=c.onSnapshot(function(s){var w=wqs(s);h.last=w;h.ls.slice().forEach(function(l){if(l.on)l.a(w)})},function(e){h.ls.slice().forEach(function(l){if(l.on&&l.b)l.b(e)});try{if(h.un)h.un()}catch(x){}h.un=null;h.last=null})}
 else if(h.last){var w0=h.last;setTimeout(function(){if(me.on)a(w0)},0)}
 return function(){me.on=false;h.ls=h.ls.filter(function(x){return x!==me});
  if(!h.ls.length){clearTimeout(h.kill);h.kill=setTimeout(function(){if(!h.ls.length&&h.un){try{h.un()}catch(x){}h.un=null;h.last=null}},120000)}}}
function wcol(c){var q=wq(c);q.id=c.id;
 q.onSnapshot=function(a,b){return hubSub(c,a,b)};
 q.doc=function(id){return wdoc(id===undefined?c.doc():c.doc(id))};
 q.add=function(d){return c.add(enc(d)).then(wdoc)};
 return q}
function wdb(d){return{collection:function(n){return wcol(d.collection(n))},doc:function(p){return wdoc(d.doc(p))}}}


/* ---------- envoi de mails par Outlook (Microsoft Graph) ---------- */
var MS={clientId:"458d8d26-b4f7-43c2-a8a3-88bacca3c55b",tenant:"fb90594d-2796-4033-8718-d037935a5e69",
 lib:"https://cdn.jsdelivr.net/npm/@azure/msal-browser@3.28.1/lib/msal-browser.min.js",scopes:["Mail.Send"]};
var msalApp=null,msalP=null;
function msalLoad(){
 if(window.msal)return Promise.resolve();
 if(msalP)return msalP;
 msalP=new Promise(function(res,rej){var s=document.createElement('script');s.src=MS.lib;s.onload=function(){res()};s.onerror=function(){msalP=null;rej(new Error('lib'))};document.head.appendChild(s)});
 return msalP}
function msalGet(){
 return msalLoad().then(function(){
  if(msalApp)return msalApp;
  var base=location.origin+location.pathname.replace(/[^\/]*$/,'');
  var a=new window.msal.PublicClientApplication({auth:{clientId:MS.clientId,authority:'https://login.microsoftonline.com/'+MS.tenant,redirectUri:base},cache:{cacheLocation:'localStorage'}});
  return a.initialize().then(function(){msalApp=a;return a})})}
function msalToken(scopes){
 return msalGet().then(function(a){
  var me=(auth&&auth.currentUser&&auth.currentUser.email)||'';
  var acc=a.getAllAccounts();var ac=acc.filter(function(x){return me&&x.username&&x.username.toLowerCase()===me.toLowerCase()})[0]||acc[0];
  var req={scopes:scopes||MS.scopes};
  if(ac){req.account=ac;return a.acquireTokenSilent(req).catch(function(){return a.acquireTokenPopup(req)})}
  req.loginHint=me||undefined;return a.loginPopup(req).then(function(r){return r})})
 .then(function(r){return r.accessToken})}
function addrs(v){return String(v||'').split(/[;,]/).map(function(x){return x.trim()}).filter(Boolean).map(function(x){return{emailAddress:{address:x}}})}
function mailSend(o){
 var to=addrs(o.to);if(!to.length)return Promise.reject({code:'no_to',message:'Pas d’adresse e-mail pour ce destinataire.'});
 return msalToken().then(function(tk){
  var msg={subject:String(o.subject||''),body:{contentType:'Text',content:String(o.body||'')},toRecipients:to};
  var cc=addrs(o.cc);if(cc.length)msg.ccRecipients=cc;
  if(o.attachments&&o.attachments.length)msg.attachments=o.attachments.map(function(a){return{'@odata.type':'#microsoft.graph.fileAttachment',name:a.name,contentType:a.type||'application/octet-stream',contentBytes:a.b64}});
  return fetch('https://graph.microsoft.com/v1.0/me/sendMail',{method:'POST',headers:{'Authorization':'Bearer '+tk,'Content-Type':'application/json'},body:JSON.stringify({message:msg,saveToSentItems:true})})
  .then(function(r){if(r.status===202||r.ok)return true;return r.text().then(function(x){var m='';try{m=JSON.parse(x).error.message}catch(e){}var e=new Error(m||('Erreur '+r.status));e.status=r.status;throw e})})},
 function(e){throw e})}
function mailList(o){
 o=o||{};var box=String(o.box||'').trim();
 return msalToken(box?['Mail.Read','Mail.Read.Shared']:['Mail.Read']).then(function(tk){
  var u='https://graph.microsoft.com/v1.0/'+(box?'users/'+encodeURIComponent(box):'me')+'/mailFolders/inbox/messages?$top='+(o.top||50)+'&$orderby=receivedDateTime%20desc&$select=id,subject,from,receivedDateTime,hasAttachments,bodyPreview,webLink'+(o.since?'&$filter=receivedDateTime%20ge%20'+encodeURIComponent(o.since):'');
  return fetch(u,{headers:{'Authorization':'Bearer '+tk}}).then(function(r){
   if(r.ok)return r.json().then(function(j){return j.value||[]});
   return r.text().then(function(x){var m='';try{m=JSON.parse(x).error.message}catch(e){}var e=new Error(m||('Erreur '+r.status));e.status=r.status;throw e})})})}
function mailErr(e,rd){
 var c=(e&&(e.errorCode||e.code))||'',m=String(e&&e.message||'');
 if(c==='no_to')return m;
 if(c==='lib'||/^lib$/.test(m))return 'Impossible de charger la connexion Microsoft. Vérifiez la connexion internet.';
 if(c==='popup_window_error'||c==='empty_window_error')return 'Autorisez les fenêtres surgissantes pour ce site, puis recommencez.';
 if(c==='user_cancelled'||c==='interaction_in_progress')return 'Connexion Microsoft annulée.';
 if(e&&e.status===403||/consent|AADSTS65001|AADSTS90094|admin/i.test(m+c))return 'Microsoft demande une autorisation : contactez Alexandre (consentement de l’application à accorder).';
 if(rd&&e&&(e.status===404||/MailboxNotEnabled|ErrorAccessDenied|ErrorItemNotFound/i.test(m+c)))return 'Boîte introuvable ou accès non accordé à votre compte : vérifiez l’adresse et vos droits sur cette boîte.';
 if(e&&e.status===401)return 'Connexion Microsoft expirée : recommencez.';
 return (rd?'Lecture des mails impossible : ':'Le mail n’est pas parti : ')+(m||c||'erreur inconnue')}

/* ---------- connexion ---------- */
var app,auth,fs,raw,ready,readyRes;
ready=new Promise(function(r){readyRes=r});
function banner(t){
 var b=document.getElementById('c360-bn');if(!b){b=document.createElement('div');b.id='c360-bn';b.setAttribute('role','status');
  b.style.cssText='position:fixed;left:50%;bottom:90px;transform:translateX(-50%);max-width:90%;background:#091c3d;color:#fff;padding:12px 16px;border-radius:12px;font:14px -apple-system,BlinkMacSystemFont,sans-serif;z-index:2147483000;box-shadow:0 4px 14px rgba(0,0,0,.3)';document.body.appendChild(b)}
 b.textContent=t;b.style.display='block';clearTimeout(banner.t);banner.t=setTimeout(function(){b.style.display='none'},4500)}

function loginUI(){
 var o=document.getElementById('c360-login');if(o)return o;
 o=document.createElement('div');o.id='c360-login';
 o.style.cssText='position:fixed;inset:0;z-index:2147483600;background:#091c3d;display:flex;flex-direction:column;gap:20px;align-items:center;justify-content:center;padding:16px;overflow:auto;font:16px -apple-system,BlinkMacSystemFont,sans-serif';
 o.innerHTML='<img src="logo.jpg" alt="Comptoir 360 by Vingt sur Vins" onerror="this.style.display=\'none\'" style="display:block;width:100%;max-width:340px;height:auto">'+'<form id="c360-lf" style="background:#fff;color:#111;border-radius:16px;padding:24px;width:100%;max-width:380px;box-sizing:border-box;display:grid;gap:12px">'+
  '<div style="font-size:18px;font-weight:800;color:#091c3d">Connexion</div>'+
  '<label style="font-size:14px;font-weight:600">Adresse e-mail<input id="c360-em" type="email" autocomplete="username" required style="display:block;width:100%;box-sizing:border-box;margin-top:4px;padding:12px;font:inherit;border:1px solid #bbb;border-radius:10px"></label>'+
  '<label style="font-size:14px;font-weight:600">Mot de passe<input id="c360-pw" type="password" autocomplete="current-password" required style="display:block;width:100%;box-sizing:border-box;margin-top:4px;padding:12px;font:inherit;border:1px solid #bbb;border-radius:10px"></label>'+
  '<div id="c360-er" role="alert" style="color:#b3261e;font-size:14px;min-height:18px"></div>'+
  '<button id="c360-go" type="submit" style="padding:14px;font:inherit;font-weight:700;color:#fff;background:#091c3d;border:0;border-radius:10px;cursor:pointer">Se connecter</button>'+
  '<button id="c360-fg" type="button" style="padding:8px;font:inherit;font-size:14px;color:#091c3d;background:none;border:0;cursor:pointer;text-decoration:underline">Mot de passe oublié ?</button>'+
  '</form>';
 document.body.appendChild(o);
 var er=o.querySelector('#c360-er'),em=o.querySelector('#c360-em'),pw=o.querySelector('#c360-pw'),go=o.querySelector('#c360-go');
 function msg(e){var c=e&&e.code||'';
  if(/invalid-credential|wrong-password|user-not-found|invalid-login/.test(c))return 'Adresse ou mot de passe incorrect.';
  if(/invalid-email/.test(c))return 'Adresse e-mail invalide.';
  if(/too-many-requests/.test(c))return 'Trop d’essais. Patientez quelques minutes ou réinitialisez le mot de passe.';
  if(/network/.test(c))return 'Pas de connexion internet.';
  if(/user-disabled/.test(c))return 'Ce compte est désactivé.';
  if(/api-key|operation-not-allowed|configuration/.test(c))return 'Connexion non configurée côté Firebase ('+c+').';
  return 'Connexion impossible ('+(c||'erreur')+').'}
 o.querySelector('#c360-lf').addEventListener('submit',function(ev){ev.preventDefault();er.textContent='';go.disabled=true;go.textContent='Connexion…';
  auth.signInWithEmailAndPassword(em.value.trim(),pw.value).then(function(){pw.value=''},function(e){er.textContent=msg(e)}).then(function(){go.disabled=false;go.textContent='Se connecter'})});
 o.querySelector('#c360-fg').addEventListener('click',function(){
  if(!em.value.trim()){er.textContent='Saisissez d’abord votre adresse e-mail ci-dessus.';return}
  auth.sendPasswordResetEmail(em.value.trim()).then(function(){er.style.color='#1f7a3d';er.textContent='Un e-mail de réinitialisation vient d’être envoyé.'},function(e){er.style.color='#b3261e';er.textContent=msg(e)})});
 return o}
function showLogin(){var o=loginUI();o.style.display='flex'}
function hideLogin(){var o=document.getElementById('c360-login');if(o)o.style.display='none'}

function init(){
 if(!window.firebase||!firebase.initializeApp){
  document.addEventListener('DOMContentLoaded',function(){document.body.innerHTML='<div style="padding:24px;font:16px sans-serif">Impossible de charger Firebase. Vérifiez votre connexion internet puis rechargez la page.</div>'});return}
 app=firebase.initializeApp(CFG);auth=firebase.auth();raw=firebase.firestore();
 try{raw.settings({ignoreUndefinedProperties:true,cacheSizeBytes:firebase.firestore.CACHE_SIZE_UNLIMITED})}catch(e){}
 try{raw.enablePersistence({synchronizeTabs:true}).catch(function(){})}catch(e){}
 function onUser(u){if(u){hideLogin();readyRes(u)}else showLogin()}
 function start(){auth.onAuthStateChanged(onUser)}
 if(document.body)start();else document.addEventListener('DOMContentLoaded',start);
 window.addEventListener('hashchange',function(){if(String(location.hash).toLowerCase()==='#deconnexion'){auth.signOut().then(function(){location.hash='';location.reload()})}});
}

/* ---------- ce que l'application attend de window.claude ---------- */
function b64blob(url){var i=url.indexOf(','),h=url.slice(5,i),m=h.split(';')[0]||'application/octet-stream',b=/;base64/.test(h)?atob(url.slice(i+1)):decodeURIComponent(url.slice(i+1)),u=new Uint8Array(b.length),k;for(k=0;k<b.length;k++)u[k]=b.charCodeAt(k);return new Blob([u],{type:m})}
document.addEventListener('click',function(ev){
 var a=ev.target&&ev.target.closest?ev.target.closest('a[href]'):null;if(!a)return;var h=a.getAttribute('href')||'';
 if(h==='#fichier-a-reimporter'){ev.preventDefault();banner('Ce fichier n’a pas été repris de l’ancienne version : réimportez-le depuis cette fiche.');return}
 if(h.indexOf('data:')===0){ev.preventDefault();try{var u=URL.createObjectURL(b64blob(h));window.open(u,'_blank');setTimeout(function(){URL.revokeObjectURL(u)},60000)}catch(e){banner('Ouverture du fichier impossible.')}}
},true);

window.claude={use:function(n){
 if(n==='db')return ready.then(function(){return wdb(raw)});
 if(n==='downloads')return Promise.resolve({save:function(o){return new Promise(function(res,rej){try{
   var u=URL.createObjectURL(o.data),a=document.createElement('a');a.href=u;a.download=o.filename||'fichier';a.style.display='none';document.body.appendChild(a);a.click();
   setTimeout(function(){document.body.removeChild(a);URL.revokeObjectURL(u)},1500);res()}catch(e){rej(e)}})}});
 if(n==='assets')return Promise.resolve({upload:function(f){return new Promise(function(res,rej){
   if(f.size>MAXF){rej({code:'too_large',message:'Fichier trop lourd : 650 Ko maximum.'});return}
   var r=new FileReader();r.onload=function(){res({id:'f'+Date.now().toString(36),url:String(r.result),sizeBytes:f.size,contentType:f.type})};r.onerror=function(){rej({code:'read',message:'Lecture impossible.'})};r.readAsDataURL(f)})}});
 return Promise.resolve(null)}};

window.C360={mail:{send:mailSend,list:mailList,err:mailErr},enc:enc,dec:dec,ready:ready,raw:function(){return raw},auth:function(){return auth},maxFile:MAXF};
init();
})();
