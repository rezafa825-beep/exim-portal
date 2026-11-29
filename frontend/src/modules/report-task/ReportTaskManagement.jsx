import React,{useEffect,useMemo,useState} from 'react';
import * as XLSX from 'xlsx';
import './reportTaskManagement.css';
const DB='reza-exim-daily-v1', STORE='daily';
const dateNow=()=>{const p=new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Jakarta',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(new Date());const v=t=>p.find(x=>x.type===t)?.value;return v('year')+'-'+v('month')+'-'+v('day')};
const tomorrowJakarta=()=>{const d=new Date(dateNow()+'T00:00:00+07:00');d.setDate(d.getDate()+1);const p=new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Jakarta',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(d);const v=t=>p.find(x=>x.type===t)?.value;return v('year')+'-'+v('month')+'-'+v('day')};
const id=()=> 'task-'+Date.now().toString(36)+'-'+Math.random().toString(36).slice(2,7);
const blank=d=>({date:d,incoming:[],outgoing:[],target:'',notes:''});
const dbOpen=()=>new Promise((ok,no)=>{const r=indexedDB.open(DB,1);r.onupgradeneeded=()=>r.result.createObjectStore(STORE);r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)});
const get=async k=>{const d=await dbOpen();return new Promise((ok,no)=>{const r=d.transaction(STORE).objectStore(STORE).get(k);r.onsuccess=()=>{d.close();ok(r.result||null)};r.onerror=()=>no(r.error)})};
const put=async(k,v)=>{const d=await dbOpen();return new Promise((ok,no)=>{const t=d.transaction(STORE,'readwrite');t.objectStore(STORE).put(v,k);t.oncomplete=()=>{d.close();ok()};t.onerror=()=>no(t.error)})};
const active=t=>['Planned','Ongoing','Reschedule'].includes(t.status);
const validTask=t=>!!(t&&(t.supplier||t.customer||t.item||t.docType||t.count||t.etd||t.notes));
const norm=v=>String(v??'').trim().toLowerCase().replace(/\s+/g,' ');
const sameTask=(a,b)=>{const keys=['supplier','customer','item','docType','count','planned','etd','notes'];const pairs=keys.map(k=>[norm(a[k]),norm(b[k])]);return pairs.some(([x,y])=>x||y)&&pairs.every(([x,y])=>x===y)};
const mergeText=(a,b)=>[...new Set([a,b].map(x=>String(x||'').trim()).filter(Boolean))].join(' | ');
const dateDMY=v=>{if(!v)return '';const m=String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/);return m?m[3]+'-'+m[2]+'-'+m[1]:v;};
const taskSummary=t=>{const parts=[];if(t.supplier)parts.push(t.supplier);if(t.customer)parts.push(t.customer);if(t.item)parts.push(t.item);if(t.count)parts.push(t.count+' dokumen');if(t.docType)parts.push(t.docType);if(t.notes)parts.push(t.notes);if(t.planned)parts.push('Rencana '+dateDMY(t.planned));if(t.etd)parts.push('ETD '+dateDMY(t.etd));return parts.join(' — ');};
const status=s=>/cancel|batal/i.test(s)?'Canceled':/sudah masuk/i.test(s)?'Sudah Masuk':/selesai|done/i.test(s)?'Sudah Selesai':/resched|jadwal ulang/i.test(s)?'Reschedule':/ongoing|pending|proses|belum/i.test(s)?'Ongoing':'Planned';
const val=(s,names)=>{for(const n of names){const m=s.match(new RegExp('(?:^|[|;,])\\s*'+n+'\\s*:\\s*([^|;,]+)','i'));if(m)return m[1].trim()}return ''};
const category=s=>/dokumen keluar|pembuatan dokumen|bc 2.7 keluar|bc 4.1|customer\s*:/i.test(s)?'outgoing':/pemasukan barang|barang masuk|incoming|bc\s*4\.0|supplier\s*:|asal barang\s*:/i.test(s)?'incoming':'';
const parse=s=>{
 const out=[];let section='',planned='',row=0,reportMode=false,inRestore=false;
 const toISO=v=>{const m=v&&v.match(/\b(\d{2})-(\d{2})-(\d{4})\b/);return m?m[3]+'-'+m[2]+'-'+m[1]:''};
 const headerDate=line=>{const m=line.match(/\b(\d{2}-\d{2}-\d{4})\b/);return m?toISO(m[1]):''};
 const clean=v=>v?v.replace(/\s+/g,' ').trim():'';
 for(const raw of s.split(/\r?\n/)){
  const line=raw.trim();if(!line)continue;
  if(/^REPORT CLOSING/i.test(line)){reportMode=true;inRestore=false;section='';continue}
  if(/^DATA RESTORE/i.test(line)){reportMode=true;inRestore=true;section='';continue}
  if(reportMode&&!inRestore){
   if(/^Monthly Target:/i.test(line)){out.push({kind:'target',value:line.replace(/^Monthly Target:\\s*/i,'')});continue}
   continue;
  }
  if(reportMode&&inRestore&&!/^(?:PEMASUKAN BARANG|DOKUMEN KELUAR)\\s*\\|/i.test(line))continue;
  if(/akan ada barang masuk|pemasukan barang/i.test(line)){section='incoming';planned=headerDate(line)||planned;row=0;continue}
  if(/akan ada pembuatan dokumen|pembuatan dokumen/i.test(line)){section='outgoing';planned=headerDate(line)||planned;row=0;continue}
  if(/^(REPORT CLOSING|Tanggal:|REPORT TODAY|OUTSTANDING|NEXT DAY|MONTHLY TARGET|CANCELED|DATA RESTORE)/i.test(line)||/^(PEMASUKAN BARANG|DOKUMEN KELUAR)$/i.test(line)||line.startsWith('- '))continue;
  if(/^CATATAN UMUM:/i.test(line)){out.push({kind:'note',value:line.replace(/^CATATAN UMUM:\s*/i,'')});continue}
  if(/^(?:PEMASUKAN BARANG|DOKUMEN KELUAR)\s*\|/i.test(line)||category(line)){
   const c=category(line)||(/^DOKUMEN KELUAR/i.test(line)?'outgoing':'incoming');
   const st=line.match(/\[([^\]]+)\]/);
   const explicitStatus=st?.[1]||val(line,['Status']);
   const task={id:id(),category:c,identifier:val(line,['ID','Nomor','No']),supplier:val(line,['Supplier','Asal barang']),customer:val(line,['Customer']),item:val(line,['Barang','Jenis barang']),docType:val(line,['Dokumen','Jenis dokumen','BC']),count:val(line,['Jumlah dokumen','Qty dok']),planned:val(line,['Rencana','Tanggal rencana']),etd:val(line,['ETD']),status:status(explicitStatus),statusProvided:!!explicitStatus,notes:val(line,['Notes','Catatan','Keterangan'])};
   out.push({kind:'task',task});continue;
  }
  const numbered=line.match(/^\s*(\d+)\s*[\.\)]\s*(.+)$/);
  if(section&&numbered){
   row++;
   const body=clean(numbered[2]);
   if(section==='incoming'){
    const dash=body.match(/^(.+?)\s+-\s+(.+)$/);
    let supplier=dash?clean(dash[1]):body,item=dash?clean(dash[2]):'';
    let notes='';
    const parens=supplier.match(/\s*\(([^()]*)\)\s*$/);
    if(parens&&!/^SL$/i.test(clean(parens[1]))){notes=clean(parens[1]);supplier=clean(supplier.slice(0,parens.index));}
    const itemParens=item.match(/\s*\(([^()]*)\)\s*$/);
    if(itemParens){notes=[notes,clean(itemParens[1])].filter(Boolean).join('; ');item=clean(item.slice(0,itemParens.index));}
    out.push({kind:'task',task:{id:id(),category:'incoming',rowNumber:String(row),identifier:'',supplier,customer:'',item,docType:'',count:'',planned,status:'Planned',etd:'',notes}});
   }else{
    const etdMatch=body.match(/\s+ETD\s+(\d{2}-\d{2}-\d{4})\s*$/i);
    const etd=toISO(etdMatch?etdMatch[1]:'');
    const detail=etdMatch?clean(body.slice(0,etdMatch.index)):body;
    const m=detail.match(/^(.+?)\s+(\d+)\s+dokumen(?:\s+(.+))?$/i);
    if(m)out.push({kind:'task',task:{id:id(),category:'outgoing',rowNumber:String(row),identifier:'',supplier:'',customer:clean(m[1]),item:'',docType:clean(m[3]||''),count:m[2],planned,etd,status:'Planned',notes:''}});
    else out.push({kind:'note',value:body});
   }
   continue;
  }
  if(/monthly target|target bulanan|target\s*:/i.test(line)){out.push({kind:'target',value:line.replace(/^.*?(?:monthly target|target bulanan|target)\s*:\s*/i,'')});continue}
  if(section&&/^(dear all|selamat|terima kasih)/i.test(line))continue;
  out.push({kind:'note',value:line});
 }
 return out;
};
const taskLine=t=>{const a=[];[['No',t.rowNumber],['ID',t.identifier],['Supplier',t.supplier],['Customer',t.customer],['Barang',t.item],['Dokumen',t.docType],['Jumlah dokumen',t.count],['Rencana',t.planned],['ETD',t.etd],['Notes',t.notes]].forEach(([k,v])=>{if(v)a.push(k+': '+v)});return 'Status: '+t.status+(a.length?' | '+a.join(' | '):'')};
const closing=d=>{
 const all=[...d.incoming,...d.outgoing].filter(validTask);
 const done=all.filter(t=>['Sudah Masuk','Sudah Selesai'].includes(t.status));
 const pending=all.filter(active);
 const cancel=all.filter(t=>t.status==='Canceled');
 const lines=['REPORT CLOSING EXIM','Tanggal: '+dateDMY(d.date),'','REPORT TODAY'];
 const addGroup=(heading,items,empty)=>{lines.push('',heading);if(!items.length){lines.push('- '+empty);return;}items.forEach((t,i)=>lines.push((i+1)+'. '+(taskSummary(t)||'Pekerjaan')+' ['+t.status+']'));};
 addGroup('PEMASUKAN BARANG',done.filter(t=>t.category==='incoming'),'Tidak ada pemasukan barang yang selesai.');
 addGroup('DOKUMEN KELUAR',done.filter(t=>t.category==='outgoing'),'Tidak ada dokumen yang selesai.');
 addGroup('OUTSTANDING / ONGOING',pending,'Tidak ada pekerjaan tertunda.');
 addGroup('NEXT DAY TO DO',pending,'Tidak ada pekerjaan lanjutan.');
 lines.push('','MONTHLY TARGET');
 if(d.target&&d.target.trim())lines.push('Monthly Target: '+d.target.trim());else lines.push('- Belum diisi.');
 addGroup('CANCELED',cancel,'Tidak ada pekerjaan canceled.');
 const restore=all.filter(t=>active(t));
 lines.push('','DATA RESTORE — SALIN BARIS DI BAWAH UNTUK MELANJUTKAN');
 if(restore.length){restore.filter(t=>t.category==='incoming').forEach(t=>lines.push('PEMASUKAN BARANG | '+taskLine(t)));restore.filter(t=>t.category==='outgoing').forEach(t=>lines.push('DOKUMEN KELUAR | '+taskLine(t)));}else lines.push('- Tidak ada pekerjaan aktif untuk dilanjutkan.');
 const general=(d.notes||'').trim();
 if(general&&!/dear all|akan ada barang masuk|akan ada pembuatan dokumen|^\d+[.)]\s/m.test(general))lines.push('','CATATAN UMUM',general);
 return lines.join('\n');
};
const download=(name,txt)=>{const u=URL.createObjectURL(new Blob([txt],{type:name.endsWith('.json')?'application/json;charset=utf-8':'text/plain;charset=utf-8'}));const a=document.createElement('a');a.href=u;a.download=name;a.click();URL.revokeObjectURL(u)};
export default function ReportTaskManagement(){
 const [data,setData]=useState(null),[notes,setNotes]=useState(''),[preview,setPreview]=useState(null),[tab,setTab]=useState('incoming'),[closingText,setClosingText]=useState(''),[toast,setToast]=useState(''),[error,setError]=useState('');
 useEffect(()=>{(async()=>{try{const today=dateNow();let d=await get('current');if(!d)d=blank(today);if(d.date!==today){await put('previous',d);const carry=[...d.incoming,...d.outgoing].filter(active).map(t=>({...t,planned:t.status==='Reschedule'&&t.planned?t.planned:today,status:t.status==='Planned'&&t.planned&&t.planned<today?'Ongoing':t.status}));d={...blank(today),incoming:carry.filter(t=>t.category==='incoming'),outgoing:carry.filter(t=>t.category==='outgoing'),target:d.target||''};await put('current',d)}setData(d)}catch(e){setError('Penyimpanan lokal gagal dibuka: '+e.message)}})()},[]);
 const save=async d=>{setData(d);await put('current',d)};
 const all=useMemo(()=>data?[...data.incoming,...data.outgoing].filter(validTask):[],[data]),pending=all.filter(t=>active(t)&&(t.status!=='Planned'||!t.planned||t.planned<=data?.date));
 const analyze=()=>{const p=parse(notes);setPreview(p);setError('')};
 const commit=async()=>{let incoming=[...data.incoming],outgoing=[...data.outgoing],added=0,updated=0,target=data.target,general=data.notes;preview.forEach(p=>{if(p.kind==='target'){target=p.value;return}if(p.kind==='note'){general=mergeText(general,p.value);return}const list=p.task.category==='incoming'?incoming:outgoing;const key=norm(p.task.identifier);let ix=key?list.findIndex(t=>norm(t.identifier)===key||norm(t.rowNumber)===key):-1;if(ix<0)ix=list.findIndex(t=>sameTask(t,p.task));if(ix>=0){const old=list[ix];list[ix]={...old,...p.task,id:old.id,rowNumber:old.rowNumber||p.task.rowNumber,identifier:old.identifier||p.task.identifier,status:p.task.statusProvided?p.task.status:old.status,notes:mergeText(old.notes,p.task.notes)};updated++}else{const {statusProvided,...newTask}=p.task;list.push(newTask);added++}});await save({...data,incoming,outgoing,target,notes:general});setPreview(null);setNotes('');setToast(added+' pekerjaan baru · '+updated+' data cocok/diperbarui')};
 const update=async(cat,task,key,value)=>{const patch={[key]:value};if(key==='status'&&value==='Reschedule')patch.planned=tomorrowJakarta();const next=data[cat].map(t=>{if(t.id!==task.id)return t;const merged={...t,...patch};return {...merged,manualDraft:!validTask(merged)}});await save({...data,[cat]:next})};
 const markAllDone=async(cat)=>{const label=cat==='incoming'?'pemasukan barang':'pembuatan dokumen';const doneStatus=cat==='incoming'?'Sudah Masuk':'Sudah Selesai';const count=data[cat].filter(t=>validTask(t)&&active(t)).length;if(!count){setToast('Tidak ada pekerjaan aktif pada kategori ini.');return}if(!window.confirm('Tandai '+count+' pekerjaan '+label+' sebagai '+doneStatus+'? Pekerjaan Canceled dan yang sudah selesai tidak akan diubah.'))return;await save({...data,[cat]:data[cat].map(t=>validTask(t)&&active(t)?{...t,status:doneStatus}:t)});setToast(count+' pekerjaan berhasil ditandai '+doneStatus+'.')};
 const addManual=async(cat)=>{const draft={id:id(),category:cat,status:'Planned',planned:'',manualDraft:true};await save({...data,[cat]:[...data[cat],draft]});setTab(cat)};
 const remove=async(cat,task)=>{if(confirm('Hapus pekerjaan ini?'))save({...data,[cat]:data[cat].filter(t=>t.id!==task.id)})};
 const copy=async()=>{const txt=closing(data);setClosingText(txt);try{await navigator.clipboard.writeText(txt);setToast('Report Closing berhasil disalin')}catch{setToast('Pratinjau Report Closing siap disalin')}};
 const backupJson=()=>download('EXIM_Backup_'+data.date+'.json',JSON.stringify({version:1,exportedAt:new Date().toISOString(),data},null,2));
 const restoreJson=async e=>{const file=e.target.files&&e.target.files[0];if(!file)return;try{const parsed=JSON.parse(await file.text());const restored=parsed.data||parsed;if(!Array.isArray(restored.incoming)||!Array.isArray(restored.outgoing))throw new Error('Struktur file backup tidak sesuai.');if(!window.confirm('Pulihkan backup dan ganti data operasional saat ini?'))return;const next={...restored,date:dateNow()};await put('current',next);setData(next);setToast('Backup berhasil dipulihkan.')}catch(err){setToast('Restore gagal: '+err.message)}finally{e.target.value=''}};
 const excel=()=>{const wb=XLSX.utils.book_new();const rows=(a)=>a.filter(validTask).map(t=>({'No.':t.rowNumber,'Nomor / ID':t.identifier,Supplier:t.supplier,Customer:t.customer,'Jenis Barang':t.item,'Jenis Dokumen':t.docType,'Jumlah Dokumen':t.count,'Tanggal Rencana':t.planned,ETD:t.etd,Status:t.status,Notes:t.notes}));XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows(data.incoming)),'PEMASUKAN');XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows(data.outgoing)),'DOKUMEN_KELUAR');XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([['Tanggal',data.date],['Monthly Target',data.target],['Catatan Umum',data.notes]]),'RINGKASAN');XLSX.writeFile(wb,'EXIM_Report_'+data.date+'.xlsx');setToast('Excel berhasil dibuat')};
 if(error)return <main className="rtm-page"><div className="rtm-empty">{error}</div></main>;
 if(!data)return <main className="rtm-page"><div className="rtm-empty">Memuat data lokal…</div></main>;
 const dateLabel=new Date(data.date+'T00:00:00+07:00').toLocaleDateString('id-ID',{weekday:'long',day:'2-digit',month:'long',year:'numeric',timeZone:'Asia/Jakarta'});
 return <main className="rtm-page">
 <header className="rtm-heading"><div><small>REZA SYSTEM · DAILY EXIM WORKSPACE</small><h1>Report & Task Management EXIM</h1><p>Rekap pekerjaan, pending task, dan Report Closing dalam satu alur kerja.</p></div><aside><small>OPERASIONAL HARI INI</small><b>{dateLabel}</b><span>Asia/Jakarta · Local-first</span></aside></header>
 <div className="rtm-stats"><div><small>Total pekerjaan</small><b>{all.length}</b></div><div><small>Pending / ongoing</small><b>{pending.length}</b></div><div><small>Pemasukan barang</small><b>{data.incoming.length}</b></div><div><small>Dokumen keluar</small><b>{data.outgoing.length}</b></div></div>
 <section className="rtm-card"><div className="rtm-head"><div><small>01 · INPUT</small><h2>Rekap Report</h2><p>Tempel Notes bebas atau Report Closing hari sebelumnya. Kamu bisa kirim beberapa kali dalam sehari; input baru akan dicocokkan dengan data yang sudah ada.</p></div></div><textarea className="rtm-notes" rows="5" value={notes} onChange={e=>setNotes(e.target.value)} placeholder={'Contoh:\\nPemasukan barang | ID: AJU-001 | Supplier: Dongjin Textile | Barang: Fabric | Dokumen: BC 2.7 | Rencana: 2026-11-30 | Status: Ongoing | Notes: Belum IT Inventory\\nDokumen keluar | ID: OUT-001 | Customer: Adonia | Dokumen: BC 2.7 Keluar | Jumlah dokumen: 3 | ETD: 2026-12-01 | Status: Planned'}/><div className="rtm-actions"><span>Parser lokal · Bisa diproses berkali-kali · Data lama tetap tersimpan</span><button className="rtm-primary" disabled={!notes.trim()} onClick={analyze}>BACA NOTES & PREVIEW →</button></div>
 {preview&&<div className="rtm-preview"><b>Pratinjau {preview.length} baris</b>{preview.map((p,i)=><div className="rtm-proposal" key={i}><small>{p.kind==='task'?(p.task.category==='incoming'?'PEMASUKAN':'DOKUMEN KELUAR'):p.kind==='target'?'TARGET':'CATATAN'}</small><span>{p.kind==='task'?taskLine(p.task):p.value}</span></div>)}<div className="rtm-actions"><button className="rtm-secondary" onClick={()=>setPreview(null)}>Batal</button><button className="rtm-primary" onClick={commit}>KONFIRMASI & SIMPAN</button></div></div>}</section>
 <section className="rtm-card"><div className="rtm-head"><div><small>02 · WORKSPACE</small><h2>Daftar Pekerjaan</h2><p>Pending Task adalah tampilan pekerjaan yang belum selesai, bukan data duplikat.</p></div><b>{all.length} item</b></div><nav className="rtm-tabs"><button className={tab==='incoming'?'active':''} onClick={()=>setTab('incoming')}>Pemasukan Barang ({data.incoming.filter(validTask).length})</button><button className={tab==='outgoing'?'active':''} onClick={()=>setTab('outgoing')}>Pembuatan Dokumen / Dokumen Keluar ({data.outgoing.filter(validTask).length})</button><button className={tab==='pending'?'active':''} onClick={()=>setTab('pending')}>Pending Task ({pending.length})</button></nav>
 <TaskTable rows={tab==='incoming'?data.incoming.filter(validTask).concat(data.incoming.filter(t=>t.manualDraft)):tab==='outgoing'?data.outgoing.filter(validTask).concat(data.outgoing.filter(t=>t.manualDraft)):pending} update={update} remove={remove}/>{tab!=='pending'&&<div className="rtm-actions rtm-table-actions"><button className="rtm-secondary" onClick={()=>addManual(tab)}>+ TAMBAH PEKERJAAN MANUAL</button><button className="rtm-done-all" disabled={!data[tab].some(t=>validTask(t)&&active(t))} onClick={()=>markAllDone(tab)}>{tab==='incoming'?'TANDAI SEMUA PEMASUKAN SUDAH MASUK':'TANDAI SEMUA DOKUMEN SUDAH SELESAI'}</button></div>}</section>
 <section className="rtm-card"><div className="rtm-head"><div><small>03 · CLOSING</small><h2>Report Closing</h2><p>Menggunakan data pekerjaan yang sama dari Rekap Report.</p></div></div>{!all.length?<div className="rtm-empty">Belum ada pekerjaan untuk ditutup. Buat Rekap Report terlebih dahulu. Data pekerjaan akan otomatis muncul di bagian ini.</div>:<div className="rtm-summary"><div><b>{all.filter(t=>['Sudah Masuk','Sudah Selesai'].includes(t.status)).length}</b><small>Realisasi selesai</small></div><div><b>{pending.length}</b><small>Masih berjalan</small></div><div><b>{all.filter(t=>t.status==='Canceled').length}</b><small>Canceled</small></div></div>}
 <label>Monthly Target<textarea rows="2" value={data.target} onChange={e=>save({...data,target:e.target.value})} placeholder="Target tetap terkait bulan asalnya."/></label><label>Catatan umum / evaluasi<textarea rows="2" value={data.notes} onChange={e=>save({...data,notes:e.target.value})} placeholder="Kendala, penyebab, solusi, rekomendasi."/></label><div className="rtm-actions"><button className="rtm-primary" onClick={copy}>SALIN REPORT CLOSING</button><button className="rtm-secondary" onClick={()=>download('EXIM_Report_Closing_'+data.date+'.txt',closing(data))}>UNDUH TXT</button><button className="rtm-secondary" onClick={excel}>EXPORT EXCEL</button><button className="rtm-secondary" onClick={backupJson}>BACKUP JSON</button><button className="rtm-secondary" onClick={()=>document.getElementById('rtm-restore-json').click()}>RESTORE JSON</button><input id="rtm-restore-json" type="file" accept=".json,application/json" hidden onChange={restoreJson}/></div>{closingText&&<textarea className="rtm-output" rows="14" readOnly value={closingText}/>}</section>
 <footer className="rtm-foot">DATA LOKAL DI BROWSER · INDEXEDDB · EXPORT MANUAL KE SPREADSHEET</footer>{toast&&<div className="rtm-toast">{toast}<button onClick={()=>setToast('')}>×</button></div>}</main>
}
function TaskTable({rows,update,remove}){if(!rows.length)return <div className="rtm-empty">Belum ada pekerjaan pada kategori ini.</div>;return <div className="rtm-scroll"><table><thead><tr><th>No. / Nomor ID</th><th>Supplier / Customer</th><th>Barang / Dokumen</th><th>Jumlah dok.</th><th>Tanggal rencana</th><th>ETD</th><th>Status</th><th>Notes</th><th></th></tr></thead><tbody>{rows.map(t=>{const cat=t.category;const options=cat==='incoming'?['Planned','Ongoing','Sudah Masuk','Reschedule','Canceled']:['Planned','Ongoing','Sudah Selesai','Reschedule','Canceled'];return <tr key={t.id}><td><input value={t.identifier||t.rowNumber||''} placeholder="Nomor" onChange={e=>update(cat,t,'identifier',e.target.value)}/></td><td><input value={cat==='incoming'?t.supplier||'':t.customer||''} placeholder={cat==='incoming'?'Supplier':'Customer'} onChange={e=>update(cat,t,cat==='incoming'?'supplier':'customer',e.target.value)}/></td><td><input value={cat==='incoming'?t.item||'':t.docType||''} placeholder={cat==='incoming'?'Jenis barang':'Jenis dokumen'} onChange={e=>update(cat,t,cat==='incoming'?'item':'docType',e.target.value)}/></td><td><input className="rtm-count-input" value={t.count||''} onChange={e=>update(cat,t,'count',e.target.value)}/></td><td><input type="date" value={t.planned||''} onChange={e=>update(cat,t,'planned',e.target.value)}/></td><td>{cat==='outgoing'?<input type="date" value={t.etd||''} onChange={e=>update(cat,t,'etd',e.target.value)}/>: '—'}</td><td><select value={t.status} onChange={e=>update(cat,t,'status',e.target.value)}>{options.map(x=><option key={x}>{x}</option>)}</select></td><td><input value={t.notes||''} placeholder="Kendala / catatan" onChange={e=>update(cat,t,'notes',e.target.value)}/></td><td><button className="rtm-remove" onClick={()=>remove(cat,t)}>×</button></td></tr>})}</tbody></table></div>}
