/* Private, client-side rendering and sharing of the currently viewed saved layout. */
(function(){
'use strict';
let generation=0, observer=null, activeCanvas=null;
const $=id=>document.getElementById(id);
const font=(size,weight=400)=>weight+' '+size+'px "Hiragino Sans","Noto Sans CJK JP","Yu Gothic",Meiryo,sans-serif';
const color=c=>/^#[0-9a-f]{6}$/i.test(c)?c:'#ffffff';
function lines(ctx,value,width){
 const out=[];for(const paragraph of String(value??'').split(/\r?\n/)){
   let line='';for(const ch of Array.from(paragraph)){if(line&&ctx.measureText(line+ch).width>width){out.push(line);line=ch}else line+=ch}out.push(line);
 }return out;
}
function textLines(ctx,list,x,y,step){for(const line of list){ctx.fillText(line,x,y);y+=step}}
function pattern(ctx,type,x,y,w,h){
 if(!['vertical','check','diagonal'].includes(type))return;
 ctx.save();ctx.beginPath();ctx.rect(x,y,w,h);ctx.clip();
 ctx.strokeStyle='rgba(255,255,255,0.55)';ctx.lineWidth=3;ctx.beginPath();
 if(type==='vertical'||type==='check')for(let i=x+5;i<x+w;i+=12){ctx.moveTo(i,y);ctx.lineTo(i,y+h)}
 if(type==='check')for(let i=y+5;i<y+h;i+=12){ctx.moveTo(x,i);ctx.lineTo(x+w,i)}
 if(type==='diagonal')for(let i=-h;i<w;i+=12){ctx.moveTo(x+i,y+h);ctx.lineTo(x+i+h,y)}
 ctx.stroke();ctx.restore();
}
function ink(c){const r=parseInt(c.slice(1,3),16),g=parseInt(c.slice(3,5),16),b=parseInt(c.slice(5,7),16);return r*.299+g*.587+b*.114<115?'#ffffff':'#20282a'}
function draw(canvas,sheet,meta){
 const rows=sheet.grid;if(!rows?.some(r=>r.length))return null;
 const ctx=canvas.getContext('2d'),cellW=118,gap=6,pad=24,labelW=60;
 if(!ctx)throw Error('配置図を生成できません。');
 const max=Math.max(...rows.map(r=>r.length)),gridW=max*(cellW+gap)-gap;
 const width=Math.max(420,pad*2+labelW+gridW);
 const guardWidth=width-pad*2;
 ctx.font=font(20,600);const title=lines(ctx,meta.title,guardWidth);
 ctx.font=font(28,700);const names=lines(ctx,sheet.name,guardWidth);
 ctx.font=font(15);const details=lines(ctx,'保存版 v'+meta.version+' ｜ 最終保存：'+meta.updated+' ｜ '+meta.by,guardWidth);
 const headerH=pad+title.length*24+8+names.length*34+8+details.length*21+18;
 const display=rows.map(row=>{
   let h=68;
   const cells=row.map(c=>{
     ctx.font=font(13,600);const part=lines(ctx,[c.part,c.voice].filter(Boolean).join(' / '),cellW-14).filter(Boolean);
     ctx.font=font(20,700);const name=lines(ctx,c.name,cellW-14).filter(Boolean);
     const contentH=part.length*17+name.length*24+(part.length&&name.length?3:0);
     h=Math.max(h,contentH+14);
     return {part,name,contentH,color:color(c.color),pattern:c.pattern,center:c.center};
   });
   return {cells,h};
 });
 const height=headerH+display.reduce((s,r)=>s+r.h+gap,0)+56+pad;
 // Keep below common mobile canvas limits (4096 on each side; <= 12MP).
 const scale=Math.min(2,4096/width,4096/height,Math.sqrt(12000000/(width*height)));
 if(scale<0.55)throw Error('配置図が大きすぎます。PCの編集画面から出力してください。');
 canvas.width=Math.floor(width*scale);canvas.height=Math.floor(height*scale);
 ctx.setTransform(canvas.width/width,0,0,canvas.height/height,0,0);
 ctx.fillStyle='#ffffff';ctx.fillRect(0,0,width,height);ctx.textBaseline='top';
 let y=pad;
 ctx.fillStyle='#344649';ctx.font=font(20,600);textLines(ctx,title,pad,y,24);y+=title.length*24+8;
 ctx.fillStyle='#172f31';ctx.font=font(28,700);textLines(ctx,names,pad,y,34);y+=names.length*34+8;
 ctx.fillStyle='#526365';ctx.font=font(15);textLines(ctx,details,pad,y,21);
 ctx.fillStyle='#d6e1df';ctx.fillRect(pad,headerH-10,width-2*pad,1);
 const left=(width-gridW-labelW)/2+labelW;
 y=headerH;
 for(let ri=rows.length-1;ri>=0;ri--){
   const {cells,h}=display[ri];
   const missing=max-cells.length,indent=sheet.seatAlignment==='center'?missing*(cellW+gap)/2:sheet.seatAlignment==='right'?missing*(cellW+gap):0;
   ctx.fillStyle='#53676a';ctx.font=font(15,600);ctx.textAlign='center';
   ctx.fillText(ri===0&&sheet.flatFirst?'ベタ':(ri+(sheet.flatFirst?0:1))+'段目',left-labelW/2,y+(h-18)/2);
   ctx.textAlign='center';
   cells.forEach((cell,i)=>{
     const x=left+indent+i*(cellW+gap);
     ctx.fillStyle=cell.color;ctx.fillRect(x,y,cellW,h);
     pattern(ctx,cell.pattern,x,y,cellW,h);
     ctx.strokeStyle='#b4c0bf';ctx.lineWidth=1;ctx.strokeRect(x+.5,y+.5,cellW-1,h-1);
     ctx.fillStyle=ink(cell.color);
     if(ctx.fillStyle!=='#20282a'&&cell.pattern!=='solid'){ctx.fillStyle='rgba(0,0,0,0.35)';ctx.fillRect(x+3,y+3,cellW-6,h-6);ctx.fillStyle='#ffffff'}
     let ty=y+(h-cell.contentH)/2;
     ctx.font=font(13,600);textLines(ctx,cell.part,x+cellW/2,ty,17);
     ty+=cell.part.length*17+(cell.part.length&&cell.name.length?3:0);
     ctx.font=font(20,700);textLines(ctx,cell.name,x+cellW/2,ty,24);
   });
   if(sheet.showCenter){
     ctx.strokeStyle='#e00000';ctx.lineWidth=3;
     cells.forEach((cell,i)=>{
       const x=left+indent+i*(cellW+gap);
       if(cell.center==='person'){ctx.strokeRect(x+1.5,y+1.5,cellW-3,h-3)}
       else if(cell.center==='right'||cell.center==='left'){
         // Both adjacent seats use a single bold line in their shared gap.
         const line=cell.center==='right'?x+cellW+(i<cells.length-1?gap/2:0):x-(i>0?gap/2:0);
         ctx.beginPath();ctx.moveTo(line,y);ctx.lineTo(line,y+h);ctx.stroke();
       }
     });
   }
   y+=h+gap;
 }
 ctx.fillStyle='#e8efed';ctx.fillRect(left,y+12,gridW,32);
 ctx.fillStyle='#345657';ctx.font=font(16,600);ctx.textAlign='center';ctx.fillText('↓ 客 席 ↓',left+gridW/2,y+19);
 ctx.textAlign='left';
 return {width,height};
}
function clear(){
 generation++;if(observer){observer.disconnect();observer=null}
 if(activeCanvas){activeCanvas.width=1;activeCanvas.height=1;activeCanvas=null}
}
function fileName(meta,sheet,extension){
 return ([meta.title,sheet.name,'v'+meta.version].join('_').replace(/[\\/:*?"<>|\x00-\x1f]/g,'_').slice(0,100)||'stage')+'.'+extension;
}
function supports(file){try{return !!(navigator.share&&navigator.canShare&&navigator.canShare({files:[file]}))}catch{return false}}
function mount(sheet,meta,isAllowed){
 const g=generation,canvas=$('viewCanvas'),scroll=$('viewerScroll'),note=$('viewerStatus');
 activeCanvas=canvas;
 const active=()=>g===generation&&canvas.isConnected, status=t=>{if(active())note.textContent=t};
 let size;
 try{size=draw(canvas,sheet,meta)}catch(e){status(e.message||'配置図を生成できません。');}
 if(!size){
   canvas.hidden=true;$('viewerEmpty').hidden=false;$('viewerEmpty').textContent=sheet.grid?.some(r=>r.length)?'配置図を表示できません。':'保存済みのレイアウトがありません。';
   if(!sheet.grid?.some(r=>r.length))status('配置を作成・共有保存すると、ここから共有できます。');
   for(const id of ['viewFit','viewMinus','viewPlus'])$(id).disabled=true;
   return;
 }
 let factor=1;
 function zoom(){
   if(!active())return;
   const fit=Math.min(size.width,Math.max(1,scroll.clientWidth-2));
   const w=Math.round(fit*factor);
   canvas.style.width=w+'px';canvas.style.marginLeft=w>scroll.clientWidth?'0':'auto';
   $('viewZoomHint').textContent=factor===1?'全体表示':Math.round(factor*100)+'%';
   $('viewMinus').disabled=factor<=1;$('viewPlus').disabled=factor>=16;
 }
 $('viewFit').onclick=()=>{factor=1;scroll.scrollLeft=0;scroll.scrollTop=0;zoom()};
 $('viewMinus').onclick=()=>{factor=Math.max(1,factor/1.5);zoom()};
 $('viewPlus').onclick=()=>{factor=Math.min(16,factor*1.5);zoom()};
 if(window.ResizeObserver){observer=new ResizeObserver(zoom);observer.observe(scroll)}
 zoom();
 let files={},sharing=false;
 const types=[['png','sharePng','savePng'],['pdf','sharePdf','savePdf']];
 function update(){
   if(!active())return;
   for(const [kind,share,save] of types){
     const file=files[kind];
     $(share).disabled=!file||sharing;
     $(save).disabled=!file||sharing;
     $(share).hidden=!!file&&!supports(file);
   }
 }
 for(const [kind,share,save] of types){
   $(share).onclick=async()=>{
     const file=files[kind];if(!active()||!isAllowed()||!file||sharing)return;
     if(!supports(file)){status('この端末では直接共有できません。保存してLINEから送信してください。');$(share).hidden=true;return}
     sharing=true;update();
     try{
       // No await before this call: Safari requires a direct user gesture.
       await navigator.share({files:[file]});
       status('共有メニューの操作が終了しました。');
     }catch(e){
       status(e?.name==='AbortError'?'共有をキャンセルしました。':'直接共有できませんでした。ファイルを保存し、LINEから送信してください。');
     }finally{sharing=false;update()}
   };
   $(save).onclick=()=>{
     const file=files[kind];if(!active()||!isAllowed()||!file||sharing)return;
     const url=URL.createObjectURL(file),a=document.createElement('a');
     a.href=url;a.download=file.name;document.body.appendChild(a);a.click();a.remove();
     setTimeout(()=>URL.revokeObjectURL(url),60000);
     status('保存を開始しました。端末の共有・ダウンロード画面をご確認ください。');
   };
 }
 try{
   canvas.toBlob(blob=>{
     if(!active())return;
     if(!blob){status('画像を作成できませんでした。');return}
     try{files.png=new File([blob],fileName(meta,sheet,'png'),{type:'image/png'});update()}
     catch{status('画像を作成できませんでした。');return}
     // Prepare the PDF before the tap so native sharing retains user activation.
     setTimeout(()=>{
       if(!active())return;
       try{
         const pdf=new window.jspdf.jsPDF({orientation:size.width>=size.height?'landscape':'portrait',unit:'mm',format:'a3',compress:true});
         const pw=pdf.internal.pageSize.getWidth(),ph=pdf.internal.pageSize.getHeight();
         const fit=Math.min((pw-16)/size.width,(ph-16)/size.height),w=size.width*fit,h=size.height*fit;
         pdf.addImage(canvas,'PNG',(pw-w)/2,(ph-h)/2,w,h,undefined,'FAST');
         files.pdf=new File([pdf.output('blob')],fileName(meta,sheet,'pdf'),{type:'application/pdf'});
         status(supports(files.png)||supports(files.pdf)?'共有できます。LINEなどを選択してください。':'この端末ではファイルを保存してから共有してください。');
       }catch{status('PDFを作成できませんでした。画像を共有または保存してください。')}
       update();
     },0);
   },'image/png');
 }catch{status('画像を作成できませんでした。')}
}
window.StageViewer=Object.freeze({clear,mount});
})();
