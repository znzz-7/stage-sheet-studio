(function (){
  'use strict';
  const format='stage-aes-gcm-v1';
  function b64(a){let s='';for(let i=0;i<a.length;i+=8192)s+=String.fromCharCode(...a.subarray(i,i+8192));return btoa(s).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'')}
  function unb64(s){if(typeof s!=='string'||!/^[A-Za-z0-9_-]+$/.test(s))throw Error('暗号化データの形式が不正です');return Uint8Array.from(atob(s.replace(/-/g,'+').replace(/_/g,'/').padEnd(Math.ceil(s.length/4)*4,'=')),c=>c.charCodeAt(0))}
  function secure(){if(!window.isSecureContext||!crypto.subtle)throw Error('HTTPSの安全なページで開いてください')}
  const aad=id=>new TextEncoder().encode(format+':'+id);
  async function importKey(code){secure();let bytes=unb64(code.trim());if(bytes.length!==32)throw Error('共有鍵の形式を確認してください（43文字）');try{return await crypto.subtle.importKey('raw',bytes,{name:'AES-GCM'},false,['encrypt','decrypt'])}finally{bytes.fill(0)}}
  function generate(){secure();return b64(crypto.getRandomValues(new Uint8Array(32)))}
  async function encrypt(key,id,data){secure();const iv=crypto.getRandomValues(new Uint8Array(12));const bytes=new TextEncoder().encode(JSON.stringify(data));let c;try{c=await crypto.subtle.encrypt({name:'AES-GCM',iv,additionalData:aad(id),tagLength:128},key,bytes)}finally{bytes.fill(0)}return {format,iv:b64(iv),ciphertext:b64(new Uint8Array(c))}}
  async function decrypt(key,id,p){secure();if(!p||p.format!==format)throw Error('未対応のデータ形式です');let bytes;try{bytes=new Uint8Array(await crypto.subtle.decrypt({name:'AES-GCM',iv:unb64(p.iv),additionalData:aad(id),tagLength:128},key,unb64(p.ciphertext)));return JSON.parse(new TextDecoder().decode(bytes))}catch{throw Error('復号できません。共有鍵が正しいか確認してください。')}finally{if(bytes)bytes.fill(0)}}
  window.StageCrypto=Object.freeze({generate,importKey,encrypt,decrypt});
})();
