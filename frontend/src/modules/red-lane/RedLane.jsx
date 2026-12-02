import React,{useEffect,useMemo,useState} from 'react';
import {createRoot} from 'react-dom/client';
import {Document,Packer,Paragraph,TextRun,ImageRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle,HeadingLevel} from 'docx';
import './redLane.css';

const DB_NAME='reza-red-lane-v1';
const STORE='documents';
const makeId=()=> 'red-'+Date.now().toString(36)+'-'+Math.random().toString(36).slice(2,8);
const today=()=>{const p=new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Jakarta',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(new Date());const v=t=>p.find(x=>x.type===t)?.value;return v('year')+'-'+v('month')+'-'+v('day')};
const emptyItem=()=>({id:makeId(),series:'',itemCode:'',qty:'',unit:'Pairs',packageQty:'',packageType:'BG',photos:[]});
const emptyDoc=()=>({id:makeId(),documentCode:'',registerNumber:'',documentDate:today(),items:[emptyItem()],updatedAt:new Date().toISOString()});
const openDB=()=>new Promise((resolve,reject)=>{const req=indexedDB.open(DB_NAME,1);req.onupgradeneeded=()=>{if(!req.result.objectStoreNames.contains(STORE))req.result.createObjectStore(STORE,{keyPath:'id'})};req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error)});
const saveDoc=async doc=>{const db=await openDB();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readwrite');tx.objectStore(STORE).put({...doc,updatedAt:new Date().toISOString()});tx.oncomplete=()=>{db.close();resolve()};tx.onerror=()=>{db.close();reject(tx.error)}})};
const listDocs=async()=>{const db=await openDB();return new Promise((resolve,reject)=>{const req=db.transaction(STORE).objectStore(STORE).getAll();req.onsuccess=()=>{db.close();resolve(req.result.sort((a,b)=>String(b.updatedAt).localeCompare(String(a.updatedAt))))};req.onerror=()=>{db.close();reject(req.error)}})};
const deleteDoc=async id=>{const db=await openDB();return new Promise((resolve,reject)=>{const tx=db.transaction(STORE,'readwrite');tx.objectStore(STORE).delete(id);tx.oncomplete=()=>{db.close();resolve()};tx.onerror=()=>{db.close();reject(tx.error)}})};
const formatDate=v=>{if(!v)return '—';const m=String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/);return m?m[3]+'-'+m[2]+'-'+m[1]:v};
const photoUrl=blob=>URL.createObjectURL(blob);
const fitImage=async blob=>{
 const bitmap=await createImageBitmap(blob);
 const sourceWidth=bitmap.width;
 const sourceHeight=bitmap.height;
 bitmap.close();
 let imageBlob=blob;
 if(!['image/jpeg','image/png'].includes(blob.type)){
  const image=await createImageBitmap(blob);
  const canvas=document.createElement('canvas');
  canvas.width=image.width;
  canvas.height=image.height;
  canvas.getContext('2d').drawImage(image,0,0);
  image.close();
  imageBlob=await new Promise((resolve,reject)=>canvas.toBlob(result=>result?resolve(result):reject(new Error('Gagal memproses foto.')),'image/png'));
 }
 const scale=Math.min(300/sourceWidth,220/sourceHeight,1);
 return {
  data:new Uint8Array(await imageBlob.arrayBuffer()),
  width:Math.max(1,Math.round(sourceWidth*scale)),
  height:Math.max(1,Math.round(sourceHeight*scale))
 };
};
const border={style:BorderStyle.SINGLE,size:1,color:'D9DEE7'};
const cellMargins={top:100,bottom:100,left:100,right:100};
const p=(text,options={})=>new Paragraph({children:[new TextRun({text:String(text??''),font:'Arial',size:options.size||22,bold:!!options.bold,color:options.color||'202938'})],spacing:{after:options.after??100},alignment:options.align});
async function exportWord(doc){
 const children=[
  new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:260},children:[new TextRun({text:'DOKUMENTASI BARANG KENA JALUR MERAH',bold:true,font:'Arial',size:28})]}),
  new Paragraph({border:{bottom:{style:BorderStyle.SINGLE,size:8,color:'26364A',space:8}},spacing:{after:260},children:[]}),
  p('JENIS KODE DOKUMEN : '+doc.documentCode,{bold:true,after:120}),
  p('NOMOR DAFTAR : '+doc.registerNumber,{bold:true,after:120}),
  p('TANGGAL DAFTAR : '+formatDate(doc.documentDate),{bold:true,after:260})
 ];
 for(let i=0;i<doc.items.length;i++){
  const item=doc.items[i];
  const qty=[item.qty,item.unit].filter(Boolean).join(' ');
  const packageText=[item.packageQty,item.packageType].filter(Boolean).join(' ');
  const detail=[String(item.series||i+1)+'. '+(item.itemCode||'—'),qty?'QTY '+qty:'',packageText?'kemasan '+packageText:''].filter(Boolean).join('   ');
  children.push(new Paragraph({keepNext:true,spacing:{before:220,after:140},children:[new TextRun({text:detail,bold:true,font:'Arial',size:23})]}));
  const photos=item.photos||[];
  if(!photos.length){children.push(p('Foto barang belum ditambahkan.',{color:'777777',after:180}));continue}
  for(let start=0;start<photos.length;start+=2){
   const pair=photos.slice(start,start+2);
   const cells=[];
   for(let j=0;j<2;j++){
    const photo=pair[j];
    if(photo){const fitted=await fitImage(photo.blob);cells.push(new TableCell({width:{size:50,type:WidthType.PERCENTAGE},margins:cellMargins,borders:{top:border,bottom:border,left:border,right:border},children:[new Paragraph({alignment:AlignmentType.CENTER,children:[new ImageRun({data:fitted.data,transformation:{width:fitted.width,height:fitted.height}})]})]}))}
    else cells.push(new TableCell({width:{size:50,type:WidthType.PERCENTAGE},margins:cellMargins,borders:{top:border,bottom:border,left:border,right:border},children:[new Paragraph({children:[]})]}));
   }
   children.push(new Table({width:{size:100,type:WidthType.PERCENTAGE},columnWidths:[4500,4500],rows:[new TableRow({children:cells})]}));
   children.push(new Paragraph({spacing:{after:80},children:[]}));
  }
 }
 const docxDocument=new Document({sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:900,right:900,bottom:900,left:900}}},children}]});
 const blob=await Packer.toBlob(docxDocument);
 const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='Dokumentasi_Jalur_Merah_'+(doc.registerNumber||'Dokumen')+'.docx';a.click();setTimeout(()=>URL.revokeObjectURL(url),1500);
}
function PhotoPreview({photo,onRemove}){const [src,setSrc]=useState('');useEffect(()=>{const url=URL.createObjectURL(photo.blob);setSrc(url);return()=>URL.revokeObjectURL(url)},[photo.blob]);return <div className="rl-photo"><img src={src} alt={photo.name}/><div><span title={photo.name}>{photo.name}</span><button onClick={onRemove} title="Hapus foto">×</button></div></div>}
function RedLane(){
 const [doc,setDoc]=useState(emptyDoc),[drafts,setDrafts]=useState([]),[tab,setTab]=useState('form'),[toast,setToast]=useState(''),[error,setError]=useState(''),[busy,setBusy]=useState(false);
 const refresh=async()=>setDrafts(await listDocs());
 useEffect(()=>{refresh().catch(e=>setError('Gagal membuka penyimpanan lokal: '+e.message))},[]);
 const setField=(key,value)=>setDoc(d=>({...d,[key]:value}));
 const updateItem=(id,key,value)=>setDoc(d=>({...d,items:d.items.map(x=>x.id===id?{...x,[key]:value}:x)}));
 const addPhotos=(id,files)=>{const incoming=[...files].filter(f=>/^image\/(jpeg|png|webp|gif)$/i.test(f.type));if(!incoming.length){setError('Pilih file gambar JPG, PNG, WEBP, atau GIF.');return}setDoc(d=>({...d,items:d.items.map(x=>x.id===id?{...x,photos:[...x.photos,...incoming.map(blob=>({id:makeId(),name:blob.name,blob}))]}:x)}));setError('')};
 const removePhoto=(itemId,photoId)=>setDoc(d=>({...d,items:d.items.map(x=>x.id===itemId?{...x,photos:x.photos.filter(y=>y.id!==photoId)}:x)}));
 const addItem=()=>setDoc(d=>({...d,items:[...d.items,emptyItem()]}));
 const removeItem=id=>{if(doc.items.length===1){setToast('Minimal harus ada satu barang.');return}setDoc(d=>({...d,items:d.items.filter(x=>x.id!==id)}))};
 const save=async()=>{if(!doc.documentCode.trim()||!doc.registerNumber.trim()||!doc.documentDate){setError('Lengkapi kode jenis dokumen, nomor daftar, dan tanggal daftar.');return}if(!doc.items.length||doc.items.some(x=>!x.series.trim()||!x.itemCode.trim()||!x.qty.trim()||!x.unit.trim()||!x.packageQty.trim()||!x.packageType.trim())){setError('Lengkapi seluruh data wajib pada setiap barang.');return}setBusy(true);try{await saveDoc(doc);await refresh();setToast('Draft berhasil disimpan di browser ini.');setError('')}catch(e){setError('Gagal menyimpan draft: '+e.message)}finally{setBusy(false)}};
 const load=d=>{setDoc({...d,items:d.items.map(x=>({...x,photos:x.photos||[]}))});setTab('form');setError('');setToast('Draft dibuka.')};
 const removeDraft=async id=>{if(!window.confirm('Hapus draft dokumentasi ini dari browser?'))return;await deleteDoc(id);await refresh();setToast('Draft dihapus.')};
 const exportFile=async()=>{if(!doc.documentCode.trim()||!doc.registerNumber.trim()||!doc.documentDate){setError('Lengkapi informasi dokumen terlebih dahulu.');return}if(doc.items.some(x=>!x.series.trim()||!x.itemCode.trim()||!x.qty.trim()||!x.unit.trim()||!x.packageQty.trim()||!x.packageType.trim())){setError('Lengkapi seluruh data wajib pada setiap barang.');return}if(doc.items.some(x=>!x.photos.length)){setError('Setiap barang harus memiliki minimal satu foto sebelum diekspor ke Word.');return}setBusy(true);try{await exportWord(doc);setToast('Dokumen Word berhasil dibuat.');setError('')}catch(e){setError('Export Word gagal: '+e.message)}finally{setBusy(false)}};
 const totalPhotos=useMemo(()=>doc.items.reduce((n,x)=>n+x.photos.length,0),[doc]);
 return <main className="rl-page">
  <header className="rl-heading"><div><small>REZA SYSTEM · DOCUMENTATION WORKSPACE</small><h1>Dokumentasi Jalur Merah</h1><p>Buat dokumentasi fisik barang yang terkena pemeriksaan jalur merah dan ekspor langsung ke Microsoft Word.</p></div><div className="rl-heading-mark">RM</div></header>
  <div className="rl-stats"><div><small>Jumlah barang</small><b>{doc.items.length}</b></div><div><small>Total foto</small><b>{totalPhotos}</b></div><div><small>Draft lokal</small><b>{drafts.length}</b></div></div>
  <nav className="rl-tabs"><button className={tab==='form'?'active':''} onClick={()=>setTab('form')}>＋ Dokumentasi Baru</button><button className={tab==='drafts'?'active':''} onClick={()=>{setTab('drafts');refresh()}}>Draft Tersimpan ({drafts.length})</button></nav>
  {error&&<div className="rl-alert error">{error}</div>}
  {tab==='form'?<>
   <section className="rl-card"><div className="rl-section-title"><div><small>01 · INFORMASI DOKUMEN</small><h2>Identitas dokumen pabean</h2><p>Masukkan data sesuai dokumen yang dipilih untuk pemeriksaan jalur merah.</p></div></div>
    <div className="rl-fields"><label>Kode Jenis Dokumen <input value={doc.documentCode} onChange={e=>setField('documentCode',e.target.value)} placeholder="Contoh: BC 2.7"/></label><label>Nomor Daftar <input value={doc.registerNumber} onChange={e=>setField('registerNumber',e.target.value)} placeholder="Contoh: 001234"/></label><label>Tanggal Daftar <input type="date" value={doc.documentDate} onChange={e=>setField('documentDate',e.target.value)}/></label></div>
   </section>
   <section className="rl-card"><div className="rl-section-title"><div><small>02 · DETAIL BARANG</small><h2>Daftar barang yang diperiksa</h2><p>Nomor seri diisi manual. Setiap barang memiliki kelompok foto masing-masing.</p></div><button className="rl-button primary" onClick={addItem}>＋ Tambah Barang</button></div>
    <div className="rl-items">{doc.items.map((item,index)=><article className="rl-item" key={item.id}><div className="rl-item-head"><div><span className="rl-item-number">BARANG {index+1}</span><h3>{item.itemCode||'Item baru'}</h3></div><button className="rl-icon-button danger" title="Hapus barang" onClick={()=>removeItem(item.id)}>×</button></div>
     <div className="rl-fields item-fields"><label>Nomor Seri Barang <input value={item.series} onChange={e=>updateItem(item.id,'series',e.target.value)} placeholder="Contoh: 1 atau A-01"/></label><label>Kode Item <input value={item.itemCode} onChange={e=>updateItem(item.id,'itemCode',e.target.value)} placeholder="Contoh: PSO123"/></label><label>Quantity <input type="number" min="0" step="any" value={item.qty} onChange={e=>updateItem(item.id,'qty',e.target.value)} placeholder="5"/></label><label>Satuan <input value={item.unit} onChange={e=>updateItem(item.id,'unit',e.target.value)} placeholder="Pairs"/></label><label>Jumlah Kemasan <input type="number" min="0" step="any" value={item.packageQty} onChange={e=>updateItem(item.id,'packageQty',e.target.value)} placeholder="1"/></label><label>Jenis Kemasan <input value={item.packageType} onChange={e=>updateItem(item.id,'packageType',e.target.value)} placeholder="BG"/></label></div>
     <div className="rl-photo-head"><div><b>Foto fisik barang</b><small>{item.photos.length} foto terlampir</small></div><label className="rl-upload">＋ Upload Foto<input type="file" accept="image/jpeg,image/png,image/webp,image/gif" multiple onChange={e=>{addPhotos(item.id,e.target.files);e.target.value=''}}/></label></div>
     {item.photos.length?<div className="rl-photo-grid">{item.photos.map(photo=><PhotoPreview key={photo.id} photo={photo} onRemove={()=>removePhoto(item.id,photo.id)}/>)}</div>:<div className="rl-empty-photos"><span>▧</span><b>Belum ada foto</b><small>Upload satu atau beberapa foto kondisi fisik barang ini.</small></div>}
    </article>)}</div><button className="rl-add-item" onClick={addItem}>＋ Tambahkan barang berikutnya</button>
   </section>
   <section className="rl-bottom-actions"><div><b>Siap membuat dokumentasi?</b><small>Periksa kembali data dan foto sebelum ekspor Word.</small></div><div><button className="rl-button secondary" onClick={save} disabled={busy}>Simpan Draft</button><button className="rl-button primary" onClick={exportFile} disabled={busy}>{busy?'MEMPROSES…':'⇩ Export Word (.docx)'}</button></div></section>
  </>:<section className="rl-card"><div className="rl-section-title"><div><small>03 · PENYIMPANAN LOKAL</small><h2>Draft dokumentasi</h2><p>Draft hanya tersedia pada browser dan perangkat tempat draft dibuat.</p></div><button className="rl-button secondary" onClick={()=>{setDoc(emptyDoc());setTab('form')}}>＋ Buat Baru</button></div>
   {!drafts.length?<div className="rl-empty-photos"><span>▤</span><b>Belum ada draft tersimpan</b><small>Simpan dokumentasi melalui tombol Simpan Draft.</small></div>:<div className="rl-drafts">{drafts.map(d=><div className="rl-draft" key={d.id}><div><b>{d.documentCode||'Tanpa kode'} · {d.registerNumber||'Tanpa nomor'}</b><small>Tanggal {formatDate(d.documentDate)} · {d.items.length} barang · {d.items.reduce((n,x)=>n+(x.photos?.length||0),0)} foto</small></div><div><button className="rl-button secondary" onClick={()=>load(d)}>Buka</button><button className="rl-icon-button danger" onClick={()=>removeDraft(d.id)}>×</button></div></div>)}</div>}
  </section>}
  <footer className="rl-foot">DATA TERSIMPAN DI BROWSER INI · INDEXEDDB · TIDAK ADA UPLOAD KE SERVER</footer>
  {toast&&<div className="rl-toast">{toast}<button onClick={()=>setToast('')}>×</button></div>}
 </main>
}
export default RedLane;
