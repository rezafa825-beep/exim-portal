/* Local batch PDF editor. */
(() => {
 const el=id=>document.getElementById(id), prefixes=["stuff","gate"];
 const days=["Minggu","Senin","Selasa","Rabu","Kamis","Jumat","Sabtu"];
 const t=new Intl.DateTimeFormat("en-CA",{timeZone:"Asia/Jakarta",year:"numeric",month:"2-digit",day:"2-digit"}).formatToParts(new Date()).reduce((a,p)=>(a[p.type]=p.value,a),{});
 const today=t.year+"-"+t.month+"-"+t.day;
 const dayOf=s=>s?days[new Date(s+"T12:00:00Z").getUTCDay()]||"":"";
 const dateText=s=>s?s.split("-").reverse().join("-"):"";
 const status=s=>{el("sppbStatus").textContent=s;};
 const type=el("sppbType");
 const templates={
  "27":{titles:["SELESAI STUFFING","GATE OUT"],pos:[58.82,49.41,33.61,9.5]},
  "261":{titles:["SELESAI STUFFING","GATE OUT"],pos:[56.17,49.41,33.61,9.5]},
  "40":{titles:["GATE IN","SELESAI BONGKAR"],pos:[58.82,64.13,33.61,9.5]},
  custom:{titles:["GATE IN","GATE OUT"],pos:[58.82,64.13,33.61,9.5]}
 };
 const updateType=()=>{
  const mode=el("sppbMode");
  el("sppbModeLabel").hidden=type.value!=="261";
  const tpl=type.value==="261"&&mode.value==="in"?{titles:["GATE IN","SELESAI BONGKAR"],pos:[56.17,86,33.61,9.5]}:templates[type.value];
  prefixes.forEach((p,i)=>{el(p+"Title").value=tpl.titles[i];el("sppbTitle"+(i?"Gate":"Stuff")).textContent=tpl.titles[i];});
  ["X","Y","W","H"].forEach((k,i)=>el("pos"+k).value=tpl.pos[i]);
 };
 type.addEventListener("change",updateType);el("sppbMode").addEventListener("change",updateType);updateType();
 prefixes.forEach(p=>{
  el(p+"Date").value=today;el(p+"Day").value=dayOf(today);
  el(p+"Date").addEventListener("change",()=>el(p+"Day").value=dayOf(el(p+"Date").value));
  el(p+"Blank").addEventListener("change",()=>{const b=el(p+"Blank").checked;el(p+"Day").disabled=b;el(p+"Date").disabled=b;});
  el(p+"Title").addEventListener("input",()=>el("sppbTitle"+(p==="gate"?"Gate":"Stuff")).textContent=el(p+"Title").value);
 });
 el("sppbFile").addEventListener("change",()=>{const n=el("sppbFile").files.length;el("sppbCount").textContent=n?n+" PDF dipilih.":"";
 status("");});

 // Preview the original page; the same normalized coordinates are used for export.
 const preview=el("sppbPreview"), overlay=el("sppbOverlay"), canvas=el("sppbCanvas");
 let previewDoc=null, renderTask=null, previewVersion=0, pageCount=0, previewPage=1;
 const keys=["X","Y","W","H"];
 const position=()=>keys.map(k=>Number(el("pos"+k).value));
 const setPosition=vals=>{keys.forEach((k,i)=>el("pos"+k).value=Math.round(vals[i]*100)/100);syncOverlay();};
 const syncOverlay=()=>{
  const [x,y,w,h]=position();
  Object.assign(overlay.style,{left:x+"%",top:y+"%",width:w+"%",height:h+"%"});
  el("previewLeftTitle").textContent=el("stuffTitle").value;
  el("previewRightTitle").textContent=el("gateTitle").value;
  prefixes.forEach((p,i)=>{ const blank=el(p+"Blank").checked; const values=[blank?"":el(p+"Day").value,blank?"":dateText(el(p+"Date").value),el(p+"Time").value]; ["Day","Date","Time"].forEach((k,j)=>{el("preview"+i+k).textContent=values[j];}); });
 };
 const renderPreview=async()=>{
  if(!previewDoc)return;
  const version=++previewVersion;
  if(renderTask){try{renderTask.cancel();}catch{}}
  const mode=el("sppbPages").value;
  previewPage=mode==="last"?pageCount:mode==="first"?1:Math.max(1,Math.min(pageCount,previewPage));
  el("previewPage").textContent=previewPage+" / "+pageCount;
  el("previewPrev").disabled=mode!=="all"||previewPage<=1;
  el("previewNext").disabled=mode!=="all"||previewPage>=pageCount;
  try{
   const page=await previewDoc.getPage(previewPage);if(version!==previewVersion)return;
   const base=page.getViewport({scale:1}), scale=Math.min(2,1000/base.width);
   const viewport=page.getViewport({scale});canvas.width=viewport.width;canvas.height=viewport.height;
   renderTask=page.render({canvasContext:canvas.getContext("2d"),viewport});
   await renderTask.promise;if(version!==previewVersion)return;
   preview.hidden=false;syncOverlay();
  }catch(e){if(e.name!=="RenderingCancelledException")status("Preview gagal: "+e.message);}
 };
 const loadPreview=async()=>{
  const f=el("sppbFile").files[0];const version=++previewVersion;
  if(renderTask){try{renderTask.cancel();}catch{}}
  if(previewDoc){try{await previewDoc.destroy();}catch{}previewDoc=null;}
  preview.hidden=true;
  if(!f)return;
  if(!window.pdfjsLib){status("Pustaka preview belum tersedia. Muat ulang halaman.");return;}
  try{
   window.pdfjsLib.GlobalWorkerOptions.workerSrc="https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js";
   const doc=await window.pdfjsLib.getDocument({data:await f.arrayBuffer()}).promise;
   if(version!==previewVersion){await doc.destroy();return;}
   previewDoc=doc;pageCount=doc.numPages;previewPage=1;await renderPreview();
  }catch(e){status("Preview gagal: "+e.message);}
 };
 el("sppbFile").addEventListener("change",loadPreview);
 el("sppbPages").addEventListener("change",renderPreview);
 el("previewPrev").addEventListener("click",()=>{previewPage--;renderPreview();});
 el("previewNext").addEventListener("click",()=>{previewPage++;renderPreview();});
 el("previewReset").addEventListener("click",()=>{updateType();syncOverlay();});
 keys.forEach(k=>el("pos"+k).addEventListener("input",syncOverlay));
 prefixes.forEach(p=>["Title","Day","Date","Time","Blank"].forEach(k=>{ el(p+k).addEventListener("input",syncOverlay);el(p+k).addEventListener("change",syncOverlay); }));
 type.addEventListener("change",syncOverlay);el("sppbMode").addEventListener("change",syncOverlay);
 let drag=null;
 overlay.addEventListener("pointerdown",e=>{
  if(e.button!==0)return;e.preventDefault();
  drag={id:e.pointerId,px:e.clientX,py:e.clientY,vals:position(),resize:e.target.id==="previewResize"};
  overlay.setPointerCapture(e.pointerId);
 });
 overlay.addEventListener("pointermove",e=>{
  if(!drag||e.pointerId!==drag.id)return;
  const rect=el("previewSheet").getBoundingClientRect(),dx=(e.clientX-drag.px)/rect.width*100,dy=(e.clientY-drag.py)/rect.height*100;
  let [x,y,w,h]=drag.vals;
  if(drag.resize){w=Math.max(8,Math.min(100-x,w+dx));h=Math.max(4,Math.min(100-y,h+dy));}
  else{x=Math.max(0,Math.min(100-w,x+dx));y=Math.max(0,Math.min(100-h,y+dy));}
  setPosition([x,y,w,h]);
 });
 const stopDrag=()=>{drag=null;};overlay.addEventListener("pointerup",stopDrag);overlay.addEventListener("pointercancel",stopDrag);overlay.addEventListener("lostpointercapture",stopDrag);
 syncOverlay();

 el("sppbGenerate").addEventListener("click",async()=>{
  const files=Array.from(el("sppbFile").files);if(!files.length)return status("Pilih PDF terlebih dahulu.");
  const vals=prefixes.map(p=>({title:el(p+"Title").value.trim(),day:el(p+"Blank").checked?"":el(p+"Day").value,date:el(p+"Blank").checked?"":dateText(el(p+"Date").value),time:el(p+"Time").value.trim()}));
  if(vals.some(v=>v.time&&!/^(?:(?:[01][0-9]|2[0-3]):[0-5][0-9]|24:00)$/.test(v.time)))return status("Format jam HH:mm tidak valid.");
  if(vals.some(v=>!v.title))return status("Judul kedua kolom wajib diisi.");
  const [x,y,w,h]=["X","Y","W","H"].map(k=>Number(el("pos"+k).value));
  if(![x,y,w,h].every(Number.isFinite)||x<0||y<0||w<=0||h<=0||x+w>100||y+h>100)return status("Posisi kotak harus berada di dalam halaman (0–100%).");
  if(!window.PDFLib)return status("Pustaka PDF belum tersedia. Muat ulang halaman.");
  if(files.length>1&&!window.JSZip)return status("Pustaka ZIP belum tersedia. Muat ulang halaman.");
  const btn=el("sppbGenerate");btn.disabled=true;
  const pageMode=el("sppbPages").value;
  try{
   const {PDFDocument,StandardFonts,rgb}=window.PDFLib;
   const zip=files.length>1?new window.JSZip():null;
   let single=null;
   for(let i=0;i<files.length;i++){
    const f=files[i];status("Memproses "+(i+1)+"/"+files.length+": "+f.name);
    const pdf=await PDFDocument.load(await f.arrayBuffer());
    const font=await pdf.embedFont(StandardFonts.Helvetica),bold=await pdf.embedFont(StandardFonts.HelveticaBold);
    const pages=pdf.getPages();const chosen=pageMode==="all"?pages:pageMode==="last"?[pages[pages.length-1]]:[pages[0]];
    for(const page of chosen){
     if(page.getRotation().angle!==0)throw Error("PDF berotasi belum didukung: "+f.name);
     const {width:pw,height:ph}=page.getSize(),left=pw*x/100,top=ph*y/100,bw=pw*w/100,bh=ph*h/100;
     const scale=Math.min(bw/200,bh/80),black=rgb(0,0,0),white=rgb(1,1,1);
     const line=(a,b,c,d)=>page.drawLine({start:{x:a,y:ph-b},end:{x:c,y:ph-d},thickness:0.9*scale,color:black});
     page.drawRectangle({x:left,y:ph-top-bh,width:bw,height:bh,color:white,borderColor:black,borderWidth:scale});
     line(left+bw/2,top,left+bw/2,top+bh);line(left,top+bh*17/80,left+bw,top+bh*17/80);
     const draw=(s,xx,yy,size,fnt)=>page.drawText(s,{x:xx,y:ph-yy,size,font:fnt,color:black});
     vals.forEach((v,j)=>{
      const cx=left+j*bw/2,half=bw/2;
      let fs=8*scale;while(bold.widthOfTextAtSize(v.title,fs)>half-6*scale&&fs>3*scale)fs-=0.25*scale;
      draw(v.title,cx+(half-bold.widthOfTextAtSize(v.title,fs))/2,top+bh*13/80,fs,bold);
      ["Hari","Tanggal","Jam"].forEach((label,k)=>{
       const yy=top+bh*(31+17*k)/80,sz=8*scale;
       draw(label,cx+half*.05,yy,sz,font);draw(":",cx+half*.39,yy,sz,font);
       const value=[v.day,v.date,v.time][k];if(value){let vs=sz;while(font.widthOfTextAtSize(value,vs)>half*.53&&vs>3*scale)vs-=.25*scale;draw(value,cx+half*.45,yy,vs,font);}
      });
     });
    }
    const bytes=await pdf.save(),name=f.name.replace(/\.pdf$/i,"")+"-edited.pdf";
    if(zip)zip.file(name,bytes);else single={blob:new Blob([bytes],{type:"application/pdf"}),name};
   }
   const out=zip?{blob:await zip.generateAsync({type:"blob"}),name:"dokumen-bc-edited.zip"}:single;
   const url=URL.createObjectURL(out.blob),a=document.createElement("a");a.href=url;a.download=out.name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);
   status("Selesai. Periksa posisi kotak pada setiap PDF sebelum digunakan.");
  }catch(e){status("Gagal: "+(e.message||e));}finally{btn.disabled=false;}
 });
})();
