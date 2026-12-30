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
  // The browser stores only a password-wrapped copy of the random project key.
  // It never stores the sign-in password or an unencrypted shared key.
  const deviceFormat='stage-device-pbkdf2-aes-gcm-v1', rounds=600000;
  function deviceAad(scope){return new TextEncoder().encode(deviceFormat+':'+scope)}
  async function prepareDevice(password,scope){
    secure();
    let saved=null;
    try{
      const raw=localStorage.getItem(scope);
      if(raw){
        const parsed=JSON.parse(raw);
        if(parsed.format===deviceFormat && unb64(parsed.salt).length===16 &&
          unb64(parsed.iv).length===12 && unb64(parsed.ciphertext).length===48) saved=parsed;
      }
    }catch{}
    // Probe storage using an independent transient item, never a key.
    const probe=scope+':probe';
    localStorage.setItem(probe,'1');
    localStorage.removeItem(probe);
    const salt=saved?unb64(saved.salt):crypto.getRandomValues(new Uint8Array(16));
    const pw=new TextEncoder().encode(password);
    try{
      const base=await crypto.subtle.importKey('raw',pw,'PBKDF2',false,['deriveKey']);
      const wrappingKey=await crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:rounds,hash:'SHA-256'},base,{name:'AES-GCM',length:256},false,['encrypt','decrypt']);
      return {scope,saved,salt,wrappingKey};
    }finally{pw.fill(0)}
  }
  async function openDevice(ctx){
    if(!ctx?.saved)return null;
    let raw;
    try{
      raw=new Uint8Array(await crypto.subtle.decrypt({name:'AES-GCM',iv:unb64(ctx.saved.iv),additionalData:deviceAad(ctx.scope),tagLength:128},ctx.wrappingKey,unb64(ctx.saved.ciphertext)));
      if(raw.length!==32)throw Error('保存した共有鍵の形式が不正です');
      return await crypto.subtle.importKey('raw',raw,'AES-GCM',false,['encrypt','decrypt']);
    }finally{if(raw)raw.fill(0)}
  }
  async function rememberDevice(ctx,code){
    if(!ctx)throw Error('このブラウザでは端末への保存を利用できません');
    const raw=unb64(code.trim());
    try{
      if(raw.length!==32)throw Error('共有鍵の形式を確認してください');
      const iv=crypto.getRandomValues(new Uint8Array(12));
      const ciphertext=new Uint8Array(await crypto.subtle.encrypt({name:'AES-GCM',iv,additionalData:deviceAad(ctx.scope),tagLength:128},ctx.wrappingKey,raw));
      const record={format:deviceFormat,salt:b64(ctx.salt),iv:b64(iv),ciphertext:b64(ciphertext)};
      localStorage.setItem(ctx.scope,JSON.stringify(record));
      ctx.saved=record;
    }finally{raw.fill(0)}
  }
  function forgetDevice(scope){
    localStorage.removeItem(scope);
    if(localStorage.getItem(scope)!==null)throw Error('端末に保存した共有鍵を削除できませんでした');
  }
  window.StageCrypto=Object.freeze({generate,importKey,encrypt,decrypt,prepareDevice,openDevice,rememberDevice,forgetDevice});
})();
