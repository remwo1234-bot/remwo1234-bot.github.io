// Private presentation. The content file is locked; it opens only with the QR code and the PIN together.
{
const $=i=>document.getElementById(i),key=(/[#&]k=([\w-]{16,40})/.exec(location.hash)||[])[1],HOURS=12;
let lang='en';try{lang=localStorage.getItem('walk-lang')==='mr'?'mr':'en'}catch(e){}
const X={en:['Private presentation','Enter the PIN given by our representative.','6-digit PIN','Open','Opening…','This PIN is not correct. Please check and try again.','Please scan the QR code to open this presentation.','This presentation is closed. Please contact REMWO.','Could not load. Check the internet and try again.','Please open this page in an up-to-date browser.'],mr:['खाजगी presentation','आमच्या प्रतिनिधीने दिलेला PIN टाका.','6 अंकी PIN','उघडा','उघडत आहे…','हा PIN बरोबर नाही. तपासून पुन्हा टाका.','हे presentation उघडण्यासाठी QR code scan करा.','हे presentation बंद केले आहे. REMWO शी संपर्क करा.','उघडले नाही. Internet तपासून पुन्हा प्रयत्न करा.','हे पान नवीन browser मध्ये उघडा.']};
let m=0,file;const words=()=>{const t=X[lang];document.documentElement.lang=lang;$('h').textContent=t[0];$('p').textContent=key?t[1]:t[6];$('l').textContent=t[2];$('ok').textContent=t[3];$('lg').textContent=lang==='en'?'अ':'A';$('lg').setAttribute('aria-label',lang==='en'?'मराठी':'English');$('f').hidden=!key;$('f').style.display=key?'':'none';$('msg').textContent=m?t[m]:'';$('msg').className=m===4?'w':''};
const say=n=>{m=n;words()};$('lg').onclick=()=>{lang=lang==='en'?'mr':'en';try{localStorage.setItem('walk-lang',lang)}catch(e){}words()};words();
const hex=b=>[...new Uint8Array(b)].map(v=>v.toString(16).padStart(2,'0')).join(''),un=s=>new Uint8Array(s.match(/../g).map(v=>parseInt(v,16)));
const get=()=>file??=fetch('view.bin',{cache:'no-cache'}).then(async r=>{if(r.status===404)throw 7;if(!r.ok)throw 8;const b=await r.arrayBuffer();return{b,n:new DataView(b).getUint32(4,true),salt:b.slice(8,24),iv:b.slice(24,36),d:new Uint8Array(b,36)}}).catch(e=>{file=null;throw e===7?7:8});
async function open_(raw,F){const k=await crypto.subtle.importKey('raw',raw,'AES-GCM',false,['decrypt']);const p=await crypto.subtle.decrypt({name:'AES-GCM',iv:F.iv},k,F.d);
 try{localStorage.setItem('walk-pass',JSON.stringify({s:hex(F.salt),k:hex(raw),q:key,t:Date.now()}))}catch(e){}
 const n=new DataView(p).getUint32(0,true),T=new TextDecoder,H=JSON.parse(T.decode(new Uint8Array(p,4,n)));let o=4+n,html,walk,img={};for(const[k2,l]of H){const b=new Uint8Array(p,o,l);o+=l;if(k2==='html')html=T.decode(b);else if(k2==='walk')walk=JSON.parse(T.decode(b));else img[k2]=URL.createObjectURL(new Blob([b],{type:'image/webp'}))}
 walk.img=img;window.WALK=walk;document.open();document.write(html);document.close()}
const derive=async(pin,F)=>{const b=await crypto.subtle.importKey('raw',new TextEncoder().encode(key+':'+pin),'PBKDF2',false,['deriveBits']);return crypto.subtle.deriveBits({name:'PBKDF2',hash:'SHA-256',salt:F.salt,iterations:F.n},b,256)};
$('f').onsubmit=async e=>{e.preventDefault();const pin=$('pin').value.replace(/[०-९]/g,c=>c.charCodeAt(0)-2406).replace(/\D/g,'');if(pin.length!==6)return say(5);$('ok').disabled=true;say(4);try{const F=await get();await open_(await derive(pin,F),F)}catch(x){say(typeof x==='number'?x:5);$('ok').disabled=false;$('pin').select()}};
if(key&&!(window.crypto&&crypto.subtle))say(9);
else if(key)(async()=>{let o;try{o=JSON.parse(localStorage.getItem('walk-pass')||'null')}catch(e){}const ok=o&&o.q===key&&Date.now()-o.t<HOURS*36e5;if(ok)say(4);
 try{const F=await get();if(ok&&o.s===hex(F.salt)){const t=o.t;await open_(un(o.k).buffer,F);try{localStorage.setItem('walk-pass',JSON.stringify({...o,t}))}catch(e){}return}}catch(e){if(typeof e==='number'){say(e);return}}say(0);$('pin').focus()})();
}
