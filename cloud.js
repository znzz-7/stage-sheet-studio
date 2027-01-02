(function(){
'use strict';
const el=id=>document.getElementById(id), shell=()=>el('cloudShell');
const config=window.STAGE_CONFIG||{};
const cfgOk=/^https:\/\/[a-z0-9-]+\.supabase\.co\/?$/.test(config.url||'') && /^(sb_publishable_|eyJ)/.test(config.publishableKey||'');
let client=null, loginIdentifierMemory='', label='', key=null, device=null, deviceScope='', hasDeviceKey=false, blank=null, viewData=null, viewSelection='', viewCenter=true, screen='login', projects=[], project=null, token=null, baseline='', status='', busy=false, lastSave=0, lastRenew=0, historyOpen=false, revisions=[], localDemo=false, pollingCards=false;
const safe=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const time=v=>v?new Date(v).toLocaleString('ja-JP'):'—';
const relative=v=>{const t=Date.parse(v);if(!Number.isFinite(t))return '不明';const seconds=Math.max(0,Math.floor((Date.now()-t)/1000));return seconds<60?'1分未満前':seconds<3600?Math.floor(seconds/60)+'分前':seconds<86400?Math.floor(seconds/3600)+'時間前':Math.floor(seconds/86400)+'日前'};
const ago=v=>'<span data-ago="'+safe(v||'')+'">'+safe(relative(v))+'</span>';
const locked=p=>!!(p?.lock_until||p?.lock_label);
const ownLock=p=>locked(p)&&p.lock_is_mine===true;
const savedInfo=p=>'<p class="cloud-muted">最終保存：<strong>'+safe(p.updated_label||'不明')+'</strong> · '+ago(p.updated_at)+'<br>v'+safe(p.version)+' · '+safe(time(p.updated_at))+'</p>';
const lockInfo=p=>locked(p)?'<p class="cloud-alert"><strong>編集中：'+safe(p.lock_label||'担当者')+(ownLock(p)?'（自分のアカウント）':'')+'</strong>'+(p.lock_last_seen?'<br>最終通信：'+ago(p.lock_last_seen)+'<br><span class="cloud-muted">最後の通信が止まると5分で自動解除</span>':'')+'</p>':'<p class="cloud-status">編集可能</p>';
const editButton=p=>ownLock(p)?'<button class="cloud-primary" title="同じアカウントの別タブ・端末の編集権を確認して引き継ぎます。" data-takeover="'+safe(p.id)+'">編集権を引き継ぐ</button>':'<button class="cloud-primary" title="編集権を取得して配置の編集を開始します。" data-edit="'+safe(p.id)+'" '+(locked(p)?'disabled':'')+'>編集を開始</button>';
const projectCards=()=>projects.map(p=>'<article class="cloud-project"><h3>'+safe(p.title)+'</h3>'+savedInfo(p)+lockInfo(p)+'<div class="cloud-row"><button title="編集権を取得せずに、保存済みの配置を閲覧します。" data-view="'+safe(p.id)+'">開く（閲覧）</button>'+editButton(p)+'</div></article>').join('')||'<p class="cloud-muted">共有プロジェクトはまだありません。</p>';
const snapshot=()=>window.StageProject.snapshot();
const dirty=()=>!!project && screen==='edit' && JSON.stringify(snapshot())!==baseline;
const msg=e=>{const raw=e?.message||String(e);const map={STAGE_ACCESS_DENIED:'このアカウントには担当者の利用権限がありません。',STAGE_LOCKED:'別の端末が編集中です。編集終了後に再度開いてください。',STAGE_LOCK_LOST:'編集権を失いました。上書きせず、必要ならJSONに退避してください。',STAGE_TAKEOVER_CHANGED:'保存内容または編集権の状態が変わりました。最新の情報を確認して、もう一度お試しください。',STAGE_VERSION_CONFLICT:'他の更新があります。上書きせず、必要ならJSONに退避してください。',STAGE_INVALID_PAYLOAD:'保存データが大きすぎるか、形式が不正です。',STAGE_NOT_FOUND:'プロジェクトが見つかりません。'}; return Object.keys(map).find(k=>raw.includes(k))?map[Object.keys(map).find(k=>raw.includes(k))]:raw}
async function rpc(name,args={}){if(!client)throw Error('接続設定が必要です');const {data,error}=await client.rpc(name,args);if(error)throw Error(error.message||'通信に失敗しました');return data}
function alertStatus(text){status=text;const n=el('cloudStatus');if(n)n.textContent=text;else render()}
function protectLost(e){screen='lost';status=msg(e);historyOpen=false;render()}
function lockFailure(e){return /STAGE_LOCK_LOST|STAGE_VERSION_CONFLICT|STAGE_ACCESS_DENIED|JWT expired|not authenticated/i.test(e?.message||'')}
function setStage(){const open=['edit','lost','demo'].includes(screen), editable=['edit','demo'].includes(screen);el('stageWorkspace').hidden=!open;el('stageWorkspace').inert=!editable;el('stageActions').hidden=!editable;el('stageActions').inert=!editable;
  if(!editable){['xlsxModal','memberLoadProtectModal','memberBuilderModal','songVoiceModal'].forEach(id=>{const x=el(id);if(x){x.style.display='none';x.inert=true}})}else{['xlsxModal','memberLoadProtectModal','memberBuilderModal','songVoiceModal'].forEach(id=>{if(el(id))el(id).inert=false})}
  el('savePattern').textContent=screen==='demo'?'JSONに保存':'共有保存';
  el('savePattern').title=screen==='demo'?'作業内容をJSONファイルとして端末に保存します。':'編集中の配置、メンバー情報、追加済みのシートを共有プロジェクトに保存します。';
}
function render(){
 window.StageViewer.clear();
 setStage();
 let h='';
 if(screen==='login'){
   h='<section class="cloud-panel cloud-limited"><h2>共有プロジェクト</h2><p class="cloud-muted">担当者専用 · 個別ログイン</p>';
   if(!cfgOk)h+='<p class="cloud-alert">接続先はまだ未設定です。専用Supabaseプロジェクトの作成と設定を先に行ってください。</p>';
   h+='<form id="loginForm"><label for="loginEmail">ログインID</label><input id="loginEmail" type="text" autocapitalize="none" spellcheck="false" autocomplete="username" placeholder="例：soprano01" value="'+safe(loginIdentifierMemory)+'" required '+(!cfgOk?'disabled':'')+'><p class="cloud-muted">管理者から受け取ったIDを入力してください。以前はメールアドレスでログインしていた方も、そのまま利用できます。</p><label for="loginPassword">パスワード</label><input id="loginPassword" type="password" autocomplete="current-password" required '+(!cfgOk?'disabled':'')+'><p><button class="cloud-primary" '+(!cfgOk?'disabled':'')+' title="登録済み担当者アカウントでログインします。">ログイン</button></p></form><p><button id="changePasswordBtn" title="管理者から受け取った初期パスワード、または現在のパスワードを変更します。" '+(!cfgOk?'disabled':'')+'>初回設定・パスワード変更</button></p><p class="cloud-muted">初めての方は初期パスワードを変更してください。パスワードを忘れた場合は管理者へご連絡ください。</p><p><button id="demoBtn" title="共有データに接続せず、架空の名簿で配置操作を試せます。">架空データでローカル操作を試す</button></p><p class="cloud-muted">試作版。動作確認が完了するまでは実名名簿を読み込まないでください。</p><p id="cloudStatus" role="status" class="cloud-status">'+safe(status)+'</p></section>';
 }else if(screen==='password'){
   h='<section class="cloud-panel cloud-limited"><h2>パスワード変更</h2><p>管理者から受け取った初期パスワード、または現在のパスワードを、自分だけが知っている新しいパスワードに変更します。</p><form id="passwordChangeForm"><label for="changeEmail">ログインID</label><input id="changeEmail" type="text" autocapitalize="none" spellcheck="false" autocomplete="username" placeholder="例：soprano01" value="'+safe(loginIdentifierMemory)+'" required><p class="cloud-muted">以前のメールアドレスでも利用できます。</p><label for="currentPassword">現在のパスワード（初期パスワード）</label><input id="currentPassword" type="password" autocomplete="current-password" required><label for="newPassword">新しいパスワード（12文字以上）</label><input id="newPassword" type="password" autocomplete="new-password" minlength="12" required><label for="confirmPassword">新しいパスワード（確認）</label><input id="confirmPassword" type="password" autocomplete="new-password" minlength="12" required><label><input type="checkbox" id="showPasswords"> パスワードを表示</label><p class="cloud-muted">他のサービスや担当者と共通のパスワードは避けてください。変更する前に、別のタブや端末でも編集を保存して終了してください。変更後は新しいパスワードで再ログインし、同じ共有鍵を入力します。</p><p class="cloud-row"><button class="cloud-primary" type="submit" title="現在のパスワードを確認して新しいパスワードに変更します。">変更する</button><button id="backLogin" type="button">ログインへ戻る</button></p></form><p id="cloudStatus" role="status" class="cloud-status">'+safe(status)+'</p></section>';
 }else if(screen==='unlock'){
   h='<section class="cloud-panel cloud-limited"><div class="cloud-row cloud-row-between"><h2>共有鍵の入力</h2><div class="cloud-row"><button id="changePasswordBtn" title="ログイン用のパスワードを変更します。">パスワード変更</button><button id="logout" title="ログイン中のアカウントからログアウトします。">ログアウト</button></div></div><p>ログイン中：'+safe(label)+'</p><p>共有プロジェクトの暗号化・復号には、担当者間で別途共有する専用鍵が必要です。</p><form id="keyForm"><label for="keyInput">共有鍵（43文字）</label><input class="cloud-key" id="keyInput" type="password" autocomplete="off" autocapitalize="none" spellcheck="false" required><div class="cloud-row"><label><input type="checkbox" id="showKey"> 表示</label><button type="button" id="copyKey" title="入力欄の共有鍵をクリップボードにコピーします。">共有鍵をコピー</button></div><label><input type="checkbox" id="rememberKey" '+(device?'':'disabled')+'> この端末で共有鍵を覚える（次回から入力不要）</label><p class="cloud-muted">自分専用の端末でのみ選択してください。共有鍵はログイン用パスワードで暗号化して、このブラウザ内に保存します。共有PCでは選ばないでください。推測されにくいパスワードを使用してください。'+(!device?' このブラウザでは保存できないため、毎回入力してください。':'')+'</p><p><button class="cloud-primary" title="共有鍵でプロジェクトを開き、一覧に進みます。">共有プロジェクトを開く</button></p></form>';
   if(!projects.length)h+='<button id="makeKey" title="初回セットアップ用の新しい共有鍵を生成します。既存の鍵を失くした際の復旧には使えません。">初回のみ：新しい共有鍵を生成</button><p class="cloud-muted">生成した鍵は安全な場所に保管し、担当者へ安全な別経路で共有してください。失うと復号できません。</p>';
   if(hasDeviceKey)h+='<p><button id="forgetKey" title="このブラウザに保存した共有鍵を削除します。次回は共有鍵の入力が必要です。">この端末の保存鍵を削除</button></p>';
   h+='<p id="cloudStatus" role="status" class="cloud-status">'+safe(status)+'</p></section>';
 }else if(screen==='list'){
   h='<section class="cloud-panel"><div class="cloud-row cloud-row-between"><div><h2>共有プロジェクト</h2><p class="cloud-muted">ログイン中：'+safe(label)+' · '+(hasDeviceKey?'この端末に共有鍵を暗号化保存済み':'共有鍵は端末に保存していません')+'</p></div><div class="cloud-row"><button id="refresh" title="共有プロジェクト一覧と編集中の情報を更新します。">更新</button>'+(hasDeviceKey?'<button id="forgetKey" title="このブラウザに保存した共有鍵を削除します。次回は共有鍵の入力が必要です。">この端末の保存鍵を削除</button>':'')+'<button id="changePasswordBtn" title="ログイン用のパスワードを変更します。">パスワード変更</button><button id="logout" title="ログイン中のアカウントからログアウトします。">ログアウト</button></div></div><div id="cloudProjectCards" class="cloud-list">';
   h+=projectCards();
   h+='</div><form id="createForm"><label for="projectTitle">新規プロジェクト名</label><input id="projectTitle" maxlength="120" required placeholder="例：春のコンサート"><p class="cloud-muted">プロジェクト名は暗号化対象外です。個人名を含めないでください。</p><button class="cloud-primary" title="入力したプロジェクト名で新しい共有プロジェクトを作成します。">新規作成</button></form><p id="cloudStatus" role="status" class="cloud-status">'+safe(status)+'</p></section>';
 }else if(screen==='demo'){
   h='<section class="cloud-panel cloud-banner"><div class="cloud-row cloud-row-between"><div><h3>ローカル試用モード</h3><p class="cloud-muted">共有保存・同期は行いません。架空の名簿のみで試してください。</p></div><button id="leaveDemo" title="試用モードを終了してログイン画面へ戻ります。">ログインへ戻る</button></div></section>';
 }else{
   const edit=screen==='edit', lost=screen==='lost';
   h='<section class="cloud-panel cloud-banner"><div class="cloud-row cloud-row-between"><div><h3>'+safe(project?.title||'共有プロジェクト')+' <span class="cloud-muted">v'+safe(project?.version||'')+'</span></h3><p class="cloud-muted">'+(edit?'編集中：'+safe(label):lost?'編集権を確認できません・保存停止':'閲覧専用'+(project?.lock_label?'（'+safe(project.lock_label)+' が編集中）':''))+'</p>'+(!lost?savedInfo(project):'')+(screen==='view'?lockInfo(project):'')+'</div><div class="cloud-row">';
   if(edit)h+='<button id="saveNow" class="cloud-primary" title="現在の編集内容を共有プロジェクトに保存します。">今すぐ共有保存</button><button id="finishEdit" title="編集内容を共有保存し、編集権を解除します。">保存して編集終了</button>';
   else if(!lost){
     h+=ownLock(project)?'<button id="takeoverHere" class="cloud-primary" title="同じアカウントの別タブ・端末が保持する編集権を、確認のうえで引き継ぎます。">編集権を引き継ぐ</button>':'<button id="startEdit" class="cloud-primary" '+(locked(project)?'disabled':'')+' title="編集権を取得して、このプロジェクトの配置編集を開始します。">編集を開始</button>';
     h+='<button id="refreshView" title="共有プロジェクトの最新保存内容を読み込み直します。">表示を更新</button>';
   }
   if(edit||lost)h+='<button id="backupJson" title="現在の作業内容を復元用JSONとして端末に退避します。実名が入るため、安全な場所に保存してください。">JSONに退避</button>';
   if(!lost)h+='<button id="history" title="共有プロジェクトの過去の保存履歴を表示します。">保存履歴</button>';

   h+='<button id="backList" title="プロジェクト一覧に戻ります。編集中の場合は保存して編集権を解除します。">'+(edit?'保存して一覧へ':lost?'退避後に一覧へ':'一覧へ戻る')+'</button></div></div><p id="cloudStatus" role="status" class="'+(lost?'cloud-alert':'cloud-status')+'">'+safe(status|| (edit?'自動保存は変更があるときに約1分ごとに行います。':'配置の内容は暗号化されて保存されています。'))+'</p>';
   if(historyOpen){h+='<div class="cloud-history"><h3>保存履歴（最大60件）</h3>'+revisions.map(r=>'<div class="cloud-row cloud-row-between cloud-revision"><span>v'+safe(r.version)+'　'+safe(time(r.saved_at))+'　'+safe(r.saved_label)+'</span>'+(edit&&r.version!==project.version?'<button title="選択した保存履歴の版から配置を復元します。" data-restore="'+safe(r.version)+'">この版から復元</button>':'')+'</div>').join('')+'</div>'}
   h+='</section>';
 }
 if(screen==='view'&&viewData){
   h+='<section class="cloud-panel cloud-viewer" id="stageViewer"><div class="cloud-row cloud-row-between viewer-heading"><h2>配置図</h2><span class="viewer-readonly">閲覧専用</span></div><p class="viewer-project-title">'+safe(project.title)+' · v'+safe(project.version)+'</p>';
   if(viewData.patterns?.length)h+='<label for="viewPattern">表示する配置</label><select id="viewPattern"><option value="">保存時の配置</option>'+viewData.patterns.map((p,i)=>'<option value="'+i+'" '+(viewSelection===String(i)?'selected':'')+'>'+safe(p.name)+'</option>').join('')+'</select>';
   h+='<label class="viewer-center"><input type="checkbox" id="viewCenter" '+(viewCenter?'checked':'')+'> センターを表示・出力</label><div class="viewer-share cloud-row"><button id="sharePng" class="cloud-primary" disabled>画像を共有</button><button id="sharePdf" class="cloud-primary" disabled>PDFを共有</button><button id="savePng" disabled>画像を保存</button><button id="savePdf" disabled>PDFを保存</button></div><p class="cloud-muted">LINEなどの共有先を選べます。氏名などを含む場合は共有先を確認してください。</p><p id="viewerStatus" role="status" class="cloud-status">配置図を準備中…</p><div class="viewer-zoom cloud-row"><button id="viewFit" type="button">全体表示</button><button id="viewMinus" type="button" aria-label="縮小">−</button><button id="viewPlus" type="button" aria-label="拡大">＋</button><span id="viewZoomHint" class="cloud-muted"></span></div><div id="viewerScroll" tabindex="0" aria-label="配置図（拡大時はスクロール）"><canvas id="viewCanvas" role="img" aria-label="保存済みステージ配置図"></canvas><p id="viewerEmpty" hidden></p></div></section>';
 }
 shell().classList.toggle('cloud-view-mode',screen==='view'&&!!viewData);
 shell().innerHTML=h;
 bind();
 if(el('stageViewer'))window.StageViewer.mount({...window.StageProject.viewSheet(),showCenter:viewCenter},{title:project.title,version:project.version,updated:time(project.updated_at),by:project.updated_label||'不明'},()=>!busy&&screen==='view');
}
function bind(){
 const on=(id,fn)=>{if(el(id))el(id).addEventListener('click',()=>run(fn))};
 const form=(id,fn)=>{if(el(id))el(id).addEventListener('submit',e=>{e.preventDefault();run(fn)})};
 form('loginForm',login);form('keyForm',unlock);form('createForm',create);form('passwordChangeForm',changePassword);
 on('changePasswordBtn',openPasswordChange);on('backLogin',()=>{loginIdentifierMemory=el('changeEmail').value.trim();screen='login';status='';render()});
 if(el('showPasswords'))el('showPasswords').addEventListener('change',e=>{for(const id of ['currentPassword','newPassword','confirmPassword'])el(id).type=e.target.checked?'text':'password'});
 on('demoBtn',()=>{window.StageProject.restore(blank);screen='demo';localDemo=true;status='';render()});
 on('leaveDemo',()=>{if(confirm('試用中のデータを消して戻りますか？')){window.StageProject.restore(blank);localDemo=false;screen='login';status='';render()}});
 on('makeKey',()=>{const v=el('keyInput');v.value=window.StageCrypto.generate();v.type='text';el('showKey').checked=true;v.select();alertStatus('鍵を必ずコピーして安全な場所に保管してください。')});
 on('copyKey',async()=>{const v=el('keyInput');if(!v.value)throw Error('共有鍵を入力または生成してください');try{await navigator.clipboard.writeText(v.value.trim());alertStatus('共有鍵をコピーしました。安全な場所に保管してください。')}catch{v.type='text';el('showKey').checked=true;v.focus();v.select();alertStatus('文字を選択しました。コピーしてください。')}});
 on('forgetKey',forgetSavedKey);
 if(el('showKey'))el('showKey').addEventListener('change',e=>el('keyInput').type=e.target.checked?'text':'password');
 if(el('viewPattern'))el('viewPattern').addEventListener('change',e=>{
   if(busy||screen!=='view'){e.target.value=viewSelection;return}
   const v=e.target.value,p=v===''?null:viewData.patterns[+v];
   if(v!==''&&!p){e.target.value=viewSelection;return}
   const data=p?{...viewData,...p,patterns:viewData.patterns,currentPattern:+v,columnCounts:p.grid.map(r=>r.length),columnCount:p.grid.length}:viewData;
   try{window.StageProject.restore(data);viewSelection=v;render()}catch(err){e.target.value=viewSelection;alertStatus(msg(err))}
 });
 if(el('viewCenter'))el('viewCenter').addEventListener('change',e=>{if(busy||screen!=='view'){e.target.checked=viewCenter;return}viewCenter=e.target.checked;render()});
 on('logout',logout); on('refresh',showList); on('saveNow',()=>save(true)); on('finishEdit',finish); on('backList',()=>screen==='edit'?finish():screen==='lost'?leaveLost():showList());on('startEdit',()=>openProject(project.id,true));on('takeoverHere',()=>takeoverProject(project.id));on('refreshView',()=>openProject(project.id,false));on('history',loadHistory);on('backupJson',exportJSON);
 bindCards();
 shell().querySelectorAll('[data-restore]').forEach(b=>b.addEventListener('click',()=>run(()=>restoreVersion(+b.dataset.restore))));
}
function bindCards(){
 shell().querySelectorAll('[data-view]').forEach(b=>b.addEventListener('click',()=>run(()=>openProject(b.dataset.view,false))));
 shell().querySelectorAll('[data-edit]').forEach(b=>b.addEventListener('click',()=>run(()=>openProject(b.dataset.edit,true))));
 shell().querySelectorAll('[data-takeover]').forEach(b=>b.addEventListener('click',()=>run(()=>takeoverProject(b.dataset.takeover))));
}
async function refreshCards(quiet=false){
 if(screen!=='list'||!el('cloudProjectCards'))return;
 const current=await rpc('stage_list');
 if(screen!=='list'||!el('cloudProjectCards')||quiet&&(busy||document.hidden||el('cloudProjectCards').contains(document.activeElement)))return;
 projects=current;el('cloudProjectCards').innerHTML=projectCards();bindCards();
}
async function updateAfterTakeoverFailure(id){
 // Refresh metadata without discarding a viewer's selected pattern or typed project title.
 if(screen==='list')await refreshCards();
 else if(screen==='view'&&project?.id===id){
   const fresh=await rpc('stage_get',{p_id:id});
   // The stored layout can also have changed; reload it with the latest version.
   await applyProject(id,false,null,fresh,'最新の保存内容を表示しています。');
 }
}
async function run(fn){if(busy)return;busy=true;const controls=[...shell().querySelectorAll('button:not(:disabled)')];controls.forEach(b=>b.disabled=true);try{await fn()}catch(e){if(screen==='edit'&&lockFailure(e))protectLost(e);else alertStatus(msg(e))}finally{busy=false;controls.forEach(b=>{if(b.isConnected)b.disabled=false})}}
function scopeForUser(id){
 const path=location.pathname.replace(/index\.html$/,'').replace(/\/$/,'');
 return 'stage-device-v1:'+config.url.replace(/\/$/,'')+'|'+path+'|'+id;
}
// New IDs map to a reserved, non-deliverable domain. Existing email logins
// continue to use their original address and UID (no account migration).
const LOGIN_DOMAIN='stage-sheet.example';
function resolveLoginEmail(identifier){
 const value=String(identifier||'').trim();
 if(value.includes('@')){
   if(!/^[^\s@]+@[^\s@]+$/.test(value))throw Error('登録したメールアドレスを確認してください。');
   return value;
 }
 const id=value.toLowerCase();
 if(!/^[a-z0-9][a-z0-9_-]{2,31}$/.test(id))throw Error('ログインIDは半角英数字で始まる3～32文字（英数字・ハイフン・アンダーバー）で入力してください。');
 return id+'@'+LOGIN_DOMAIN;
}
async function login(){
 if(!cfgOk)throw Error('接続情報が未設定です');
 const identifier=el('loginEmail').value.trim();
 loginIdentifierMemory=identifier;
 const email=resolveLoginEmail(identifier),password=el('loginPassword').value;
 el('loginPassword').value='';
 if(!client)client=window.supabase.createClient(config.url,config.publishableKey,{auth:{persistSession:false,detectSessionInUrl:false,autoRefreshToken:true}});
 const {data,error}=await client.auth.signInWithPassword({email,password});if(error)throw Error('ログインIDまたはパスワードを確認してください。');
 try{label=await rpc('stage_me');projects=await rpc('stage_list')}catch(e){await client.auth.signOut({scope:'local'});throw e}
 device=null;deviceScope='';hasDeviceKey=false;
 const id=data?.user?.id;
 if(id){
   deviceScope=scopeForUser(id);
   try{device=await window.StageCrypto.prepareDevice(password,deviceScope);hasDeviceKey=!!localStorage.getItem(deviceScope)}catch{}
 }
 if(device?.saved){
   try{
     const k=await window.StageCrypto.openDevice(device);
     await verifyKey(k);
     key=k;await showList('保存した共有鍵で開きました。');device=null;return;
   }catch{
     key=null;
     status='保存した共有鍵を確認できませんでした。パスワード変更などの場合は、共有鍵を再入力してください。';
   }
 }else status=hasDeviceKey?'以前の保存鍵を読み込めませんでした。共有鍵を再入力してください。':'';
 screen='unlock';render();
}
async function openPasswordChange(){
 if(!cfgOk||!['login','unlock','list'].includes(screen))return;
 const identifier=screen==='login'?el('loginEmail').value.trim():loginIdentifierMemory;
 // Never carry a decrypted project or an existing session into the change flow.
 if(client)await logout();
 loginIdentifierMemory=identifier;screen='password';status='';render();
}
async function changePassword(){
 if(!cfgOk||screen!=='password')return;
 const identifier=el('changeEmail').value.trim();
 loginIdentifierMemory=identifier;
 const email=resolveLoginEmail(identifier),current=el('currentPassword').value,next=el('newPassword').value,again=el('confirmPassword').value;
 if(Array.from(next).length<12)throw Error('新しいパスワードは12文字以上にしてください。');
 if(new TextEncoder().encode(next).length>72)throw Error('新しいパスワードが長すぎます。72バイト以内にしてください。');
 if(next!==again)throw Error('新しいパスワードと確認欄が一致していません。');
 if(next===current)throw Error('現在とは異なるパスワードを設定してください。');
 for(const id of ['currentPassword','newPassword','confirmPassword']){el(id).value='';el(id).type='password'}el('showPasswords').checked=false;
 alertStatus('本人確認と変更を行っています…');
 const changeClient=window.supabase.createClient(config.url,config.publishableKey,{auth:{persistSession:false,detectSessionInUrl:false,autoRefreshToken:false}});
 let signedIn=false,changed=false,notice='';
 try{
   const {data,error}=await changeClient.auth.signInWithPassword({email,password:current});
   if(error||!data?.user?.id)throw Error('ログインIDまたは現在のパスワードを確認してください。');
   signedIn=true;
   // A separately signed-in session verifies the account's allowlist and existing leases.
   const me=await changeClient.rpc('stage_me',{});
   if(me.error)throw Error('このアカウントの利用権限を確認できませんでした。管理者へご連絡ください。');
   const list=await changeClient.rpc('stage_list',{});
   if(list.error||!Array.isArray(list.data))throw Error('編集中のプロジェクトを確認できませんでした。通信を確認して再試行してください。');
   if(list.data.some(ownLock))throw Error('同じアカウントで編集中のプロジェクトがあります。保存して編集終了してから変更してください。閉じてしまった場合は最後の通信から5分ほどお待ちください。');
   let result;
   try{result=await changeClient.auth.updateUser({password:next,current_password:current})}
   catch{throw Error('変更結果を確認できませんでした。新しいパスワードでログインできるか確認してください。')}
   if(result.error){
     if(result.error.status>=500||!result.error.status)throw Error('変更結果を確認できませんでした。新しいパスワードでログインできるか確認してください。');
     throw Error('パスワードを変更できませんでした。現在のパスワードと新しいパスワードを確認して再試行してください。');
   }
   changed=true;
   try{window.StageCrypto.forgetDevice(scopeForUser(data.user.id))}
   catch{notice+=' このブラウザ内の以前の保存鍵を削除できませんでした。次回ログイン後に保存鍵を削除してください。'}
 }finally{
   if(signedIn){
     try{
       // Global logout revokes refresh tokens, not already-issued access tokens.
       const out=await changeClient.auth.signOut({scope:changed?'global':'local'});
       if(out?.error)throw out.error;
     }catch{
       if(changed)notice+=' 他の端末のセッションを終了できたか確認できませんでした。他の端末でもログアウトしてください。';
       try{await changeClient.auth.signOut({scope:'local'})}catch{}
     }
   }
   try{await changeClient.auth.stopAutoRefresh?.()}catch{}
 }
 if(changed){
   screen='login';status='パスワードを変更しました。新しいパスワードでログインしてください。共有鍵は変更していませんが、再入力が必要です。'+notice;render();
 }
}
async function verifyKey(k){
 if(projects.length){const first=await rpc('stage_get',{p_id:projects[0].id});await window.StageCrypto.decrypt(k,first.id,first.payload)}
}
async function unlock(){
 const code=el('keyInput').value.trim(), remember=el('rememberKey').checked;
 const k=await window.StageCrypto.importKey(code);
 // Refresh before validating in case a first project was created by another user.
 projects=await rpc('stage_list');
 if(projects.length)await verifyKey(k);
 else if(!confirm('共有鍵は安全な場所に保管済みですか？ 鍵を失うと共有データは復元できなくなります。'))return;
 key=k;el('keyInput').value='';
 let note='';
 if(remember){
   try{await window.StageCrypto.rememberDevice(device,code);hasDeviceKey=true;note='この端末に共有鍵を暗号化して保存しました。'}
   catch{note='共有鍵の端末保存に失敗しました。今回は開けますが、次回は再入力してください。'}
 }else if(hasDeviceKey){
   try{window.StageCrypto.forgetDevice(deviceScope);hasDeviceKey=false;note='この端末の以前の保存鍵を削除しました。'}
   catch{note='以前の保存鍵の削除に失敗しました。ブラウザのサイトデータを消去してください。'}
 }
 device=null;await showList(note);
}
async function forgetSavedKey(){
 if(!deviceScope||!confirm('この端末に保存した共有鍵を削除しますか？ 次回は共有鍵の入力が必要になります。クラウドのデータは削除されません。'))return;
 window.StageCrypto.forgetDevice(deviceScope);hasDeviceKey=false;
 if(device)device.saved=null;
 status='この端末の保存鍵を削除しました。';render();
}
async function showList(note=''){
 projects=await rpc('stage_list');window.StageProject.restore(blank);project=null;token=null;baseline='';viewData=null;screen='list';historyOpen=false;status=typeof note==='string'?note:'';render();
}
async function create(){
 const title=el('projectTitle').value.trim();if(!title)throw Error('プロジェクト名を入力してください');
 const id=crypto.randomUUID(),payload=await window.StageCrypto.encrypt(key,id,blank);
 await rpc('stage_create',{p_id:id,p_title:title,p_payload:payload});await openProject(id,true);
}
async function openProject(id,edit,expected=null){
 const nextToken=edit?crypto.randomUUID():null;let next;
 if(edit&&expected)next=await rpc('stage_takeover',{p_id:id,p_token:nextToken,p_expected_version:expected.version,p_expected_lock_until:expected.lock_until});
 else if(edit)next=await rpc('stage_acquire',{p_id:id,p_token:nextToken});else next=await rpc('stage_get',{p_id:id});
 await applyProject(id,edit,nextToken,next,expected?'編集権を引き継ぎました。最新の保存版を開いています。':edit?'編集権を取得しました。':'閲覧専用');
}
async function applyProject(id,edit,nextToken,next,note){
 try{
   const data=await window.StageCrypto.decrypt(key,id,next.payload);
   window.StageProject.restore(data);viewData=edit?null:data;viewSelection='';viewCenter=true;
 }catch(e){if(edit)try{await rpc('stage_release',{p_id:id,p_token:nextToken})}catch{}throw e}
 project=next;delete project.payload;token=nextToken;baseline=JSON.stringify(snapshot());screen=edit?'edit':'view';status=note;historyOpen=false;lastSave=Date.now();lastRenew=Date.now();render();
}
async function takeoverProject(id){
 const latest=await rpc('stage_get',{p_id:id});
 if(!locked(latest)){await openProject(id,true);return}
 if(!ownLock(latest)){
   await updateAfterTakeoverFailure(id);
   throw Error('STAGE_LOCKED');
 }
 // Check that the latest data can actually be decrypted before replacing the lease.
 await window.StageCrypto.decrypt(key,id,latest.payload);
 const details='現在の編集担当：'+(latest.lock_label||'担当者')+'（自分のアカウント）\n最終保存：'+(latest.updated_label||'不明')+' · '+relative(latest.updated_at)+'（'+time(latest.updated_at)+'）\n最終通信：'+relative(latest.lock_last_seen)+'\n\n以前のタブに未保存の変更がある場合、新しいタブには引き継がれません。新しいタブでは最新の保存版を開き、以前のタブからの保存を停止します。\n\n編集権を引き継ぎますか？';
 if(!confirm(details))return;
 try{await openProject(id,true,latest)}
 catch(e){
   if(/STAGE_TAKEOVER_CHANGED|STAGE_LOCKED/.test(e?.message||''))try{await updateAfterTakeoverFailure(id)}catch{}
   throw e;
 }
}
async function save(manual){
 if(screen!=='edit'||!project||!token)throw Error('編集権がありません');
 if(manual&&document.activeElement instanceof HTMLElement&&!shell().contains(document.activeElement))document.activeElement.blur();
 const data=snapshot(),json=JSON.stringify(data);
 if(json===baseline){if(manual)alertStatus('変更はありません。保存済みです。');lastSave=Date.now();return}
 const id=project.id,version=project.version,t=token;
 alertStatus('暗号化して保存中…');
 const encrypted=await window.StageCrypto.encrypt(key,id,data);
 const saved=await rpc('stage_save',{p_id:id,p_token:t,p_version:version,p_payload:encrypted});
 project={...project,...saved};baseline=json;lastRenew=lastSave=Date.now();status='共有保存済み · '+time(saved.updated_at);render();
}
async function finish(){
 await save(true);
 // Editing may continue during async save; never discard changes made in flight.
 if(dirty())throw Error('保存中に新しい変更がありました。もう一度「保存して編集終了」を押してください。');
 el('stageWorkspace').inert=true;el('stageActions').inert=true;
 try{const released=await rpc('stage_release',{p_id:project.id,p_token:token});if(!released)throw Error('STAGE_LOCK_LOST')}catch(e){setStage();throw e}
 screen='view';token=null;viewData=snapshot();viewSelection='';project={...project,lock_until:null,lock_label:null,lock_is_mine:false};setStage();status='保存して編集終了しました。';render();await showList();
}
function exportJSON(){if(confirm('JSONは暗号化されていない個人情報を含む場合があります。安全な保存先を選んでください。'))window.StageProject.exportJSON()}
async function leaveLost(){if(confirm('この端末の未保存変更は破棄されます。先に必要なら「JSONに退避」を押してください。一覧へ戻りますか？'))await showList()}
async function loadHistory(){historyOpen=!historyOpen;if(historyOpen)revisions=await rpc('stage_history',{p_id:project.id});render()}
async function restoreVersion(v){if(screen!=='edit')return;if(!confirm('v'+v+' を現在の配置として復元し、新しい版として保存しますか？ 現在の未保存編集は失われます。'))return;const p=await rpc('stage_revision',{p_id:project.id,p_version:v});const data=await window.StageCrypto.decrypt(key,project.id,p);window.StageProject.restore(data);await save(true);revisions=await rpc('stage_history',{p_id:project.id});render()}
async function logout(){
 const previous=client;client=null;window.StageProject.restore(blank);key=null;device=null;deviceScope='';hasDeviceKey=false;label='';loginIdentifierMemory='';viewData=null;project=null;token=null;projects=[];baseline='';historyOpen=false;revisions=[];screen='login';status='';render();
 if(previous){
   try{await previous.auth.signOut({scope:'local'})}catch{}
   try{await previous.auth.stopAutoRefresh?.()}catch{}
 }
}
function focused(){return document.activeElement?.matches('input,textarea,select,[contenteditable]')||['xlsxModal','memberBuilderModal','songVoiceModal','memberLoadProtectModal'].some(id=>el(id)?.style.display==='flex')}
setInterval(()=>{if(screen!=='edit'||busy)return;if(Date.now()-lastRenew>40000){run(async()=>{try{const until=await rpc('stage_renew',{p_id:project.id,p_token:token});project.lock_until=until;lastRenew=Date.now()}catch(e){protectLost(e)}});return}if(Date.now()-lastSave>60000&&!focused()&&dirty())run(async()=>{try{await save(false)}catch(e){if(lockFailure(e))throw e;lastSave=Date.now();alertStatus('自動保存に失敗しました。通信を確認して保存してください。 '+msg(e))}})},3000);
setInterval(()=>{if(screen!=='list'&&screen!=='view'&&screen!=='edit')return;for(const span of shell().querySelectorAll('[data-ago]'))span.textContent=relative(span.dataset.ago)},10000);
setInterval(()=>{
 if(screen!=='list'||busy||pollingCards||document.hidden||!projects.some(locked))return;
 // Don't refresh a card while it has keyboard focus; manual update is always available.
 if(el('cloudProjectCards')?.contains(document.activeElement))return;
 pollingCards=true;refreshCards(true).catch(()=>{}).finally(()=>{pollingCards=false});
},15000);
window.addEventListener('beforeunload',e=>{if(screen==='edit'&&dirty()||screen==='lost'){e.preventDefault();e.returnValue=''}});
window.StageCloud=Object.freeze({canEdit:()=>screen==='edit'||screen==='demo',saveFromToolbar:()=>screen==='demo'?exportJSON():run(()=>save(true)),exportFromToolbar:exportJSON});
function boot(){blank=snapshot();render()}
if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',boot);else boot();
})();
