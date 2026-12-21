import React,{useCallback,useEffect,useMemo,useState} from 'react';
import {createRoot} from 'react-dom/client';
import './style.css';
import RawMaterial from './modules/raw-material/RawMaterial';
import BC27Monthly from './modules/bc27-monthly/BC27Monthly';
import ReportTaskManagement from './modules/report-task/ReportTaskManagement';
import RedLane from './modules/red-lane/RedLane';
import {validateFiles} from './core/validate';
import {getCustomers,upsertCustomer,removeCustomer} from './core/customers';
import {getCustomerIdentityMaster,findCustomerIdentity} from './core/customerIdentityMaster';
import {addHistory,listHistory,getHistory,deleteHistory,deleteHistoryOlderThanDays,clearHistory} from './storage/history';

const labels={company:'Company',invoice_number:'Invoice Number',packing_list_number:'Packing List Number',surat_jalan:'Surat Jalan',total_cif:'Total Harga / CIF',item_price:'Harga per Item',total_gw:'Total Gross Weight (GW)',total_nw:'Total Net Weight (NW)',package:'Kemasan',item_gw:'GW per Item',item_nw:'NW per Item',item_code:'Item Code',item_name:'Item Name',sku:'SKU Invoice vs Draft',quantity:'Quantity'};
const docLabels={invoice:'Invoice',packing_list:'Packing List',surat_jalan:'Surat Jalan',draft_exim:'Draft CEISA'};

function Dashboard({open}){
  return <main className="portal-home">
    <section className="home-welcome">
      <div><span className="home-eyebrow">WORKSPACE · EXIM MANAGEMENT</span><h1>Selamat datang di REZA SYSTEM</h1><p className="home-slogan">Setiap kesulitan pasti ada kemudahan</p></div>
      <div className="home-welcome-mark" aria-hidden="true">RS</div>
    </section>
    <section className="home-section-head"><div><span className="home-section-kicker">YOUR WORKSPACE</span><h2>Modul kerja</h2><p>Pilih modul untuk memulai pekerjaan Anda.</p></div><span className="home-module-count"><b>06</b><span>MODUL AKTIF</span></span></section>
    <section className="home-cards">
      <button type="button" className="home-card" onClick={()=>open('validation')}><span className="home-card-top"><span className="home-icon">✓</span><span className="home-card-status active">Aktif</span></span><h3>EXIM Validation</h3><p>Cross-check Invoice, Packing List, dan Draft EXIM / CEISA secara otomatis, lengkap dengan History dan Customer Master.</p><span className="home-go">Buka modul <span aria-hidden="true">→</span></span></button>
      <button type="button" className="home-card" onClick={()=>open('report')}><span className="home-card-top"><span className="home-icon">▤</span><span className="home-card-status active">Aktif</span></span><h3>WhatsApp Report</h3><p>Buat laporan format WhatsApp dari satu atau beberapa file Excel, dengan pengaturan jalur dan pengecualian nomor daftar.</p><span className="home-go">Buka modul <span aria-hidden="true">→</span></span></button>
      <button type="button" className="home-card" onClick={()=>open('raw-material')}><span className="home-card-top"><span className="home-icon">▧</span><span className="home-card-status active">Aktif</span></span><h3>Pengambilan Data Bahan Baku</h3><p>Ambil data barang CEISA dan bentuk output BAHANBAKU serta BAHANBAKUTARIF.</p><span className="home-go">Buka modul <span aria-hidden="true">→</span></span></button>
      <button type="button" className="home-card" onClick={()=>open('bc27-monthly')}><span className="home-card-top"><span className="home-icon">▦</span><span className="home-card-status active">Aktif</span></span><h3>BC 2.7 Monthly Report</h3><p>Rekapitulasi barang keluar BC 2.7 dari beberapa file CEISA berdasarkan kode barang, satuan, dan kategori.</p><span className="home-go">Buka modul <span aria-hidden="true">→</span></span></button>
      <button type="button" className="home-card" onClick={()=>open('report-task')}><span className="home-card-top"><span className="home-icon">☷</span><span className="home-card-status active">Aktif</span></span><h3>Report & Task Management EXIM</h3><p>Kelola rekap pekerjaan harian, pending task, dan Report Closing dalam satu alur kerja.</p><span className="home-go">Buka modul <span aria-hidden="true">→</span></span></button>
      <button type="button" className="home-card" onClick={()=>open('red-lane')}><span className="home-card-top"><span className="home-icon">▧</span><span className="home-card-status active">Aktif</span></span><h3>Dokumentasi Jalur Merah</h3><p>Catat identitas dokumen, detail barang, dan foto fisik barang. Hasil dokumentasi dapat diekspor ke Microsoft Word.</p><span className="home-go">Buka modul <span aria-hidden="true">→</span></span></button>
      <div className="home-card home-card-disabled"><span className="home-card-top"><span className="home-icon">◷</span><span className="home-card-status planned">Dalam pengembangan</span></span><h3>Monitoring Subkontrak</h3><p>Modul monitoring kontrak dan transaksi subkontrak akan diintegrasikan pada tahap berikutnya.</p><span className="home-go">Belum tersedia</span></div>
    </section>
    <footer className="home-foot">REZA SYSTEM <span>·</span> File Excel diproses langsung di browser Anda</footer>
  </main>
}

function App(){
  const [page,setPage]=useState('new');
  const [module,setModule]=useState('home');
  const [reportOpened,setReportOpened]=useState(false);
  const [sidebarOpen,setSidebarOpen]=useState(true);
  const [result,setResult]=useState(null);
  const [busy,setBusy]=useState(false);
  const [error,setError]=useState('');
  const go=p=>{setPage(p);setError('');if(p!=='new')setResult(null)};
  const openModule=m=>{if(m==='report')setReportOpened(true);setModule(m)};
  return <div className={'portal-root'+(sidebarOpen?' sidebar-expanded':' sidebar-collapsed')}>
    <aside className="portal-sidebar">
      <button type="button" className="portal-sidebar-brand" onClick={()=>setSidebarOpen(v=>!v)} title="Tampilkan / sembunyikan menu"><span className="portal-mark">RS</span><span className="portal-sidebar-name"><b>REZA SYSTEM</b><small>INTEGRATED EXIM MANAGEMENT</small></span></button>
      <nav id="portal-navigation" className="portal-side-menu" aria-label="Navigasi utama">
        <div className="portal-nav-label">WORKSPACE</div>
        <button type="button" title="Dashboard" aria-label="Dashboard" className={module==='home'?'selected':''} aria-current={module==='home'?'page':undefined} onClick={()=>openModule('home')}><span>⌂</span><b>Dashboard</b></button>
        <button type="button" className={module==='validation'?'selected':''} aria-current={module==='validation'?'page':undefined} onClick={()=>openModule('validation')}><span>✓</span><b>EXIM Validation</b></button>
        <button type="button" className={module==='report'?'selected':''} aria-current={module==='report'?'page':undefined} onClick={()=>openModule('report')}><span>▤</span><b>WhatsApp Report</b></button>
        <button type="button" className={module==='raw-material'?'selected':''} aria-current={module==='raw-material'?'page':undefined} onClick={()=>openModule('raw-material')}><span>▧</span><b>Pengambilan Data Bahan Baku</b></button>
        <button type="button" className={module==='bc27-monthly'?'selected':''} aria-current={module==='bc27-monthly'?'page':undefined} onClick={()=>openModule('bc27-monthly')}><span>▦</span><b>BC 2.7 Monthly Report</b></button>
        <button type="button" className={module==='report-task'?'selected':''} aria-current={module==='report-task'?'page':undefined} onClick={()=>openModule('report-task')}><span>☷</span><b>Report & Task Management EXIM</b></button>
        <button type="button" className={module==='red-lane'?'selected':''} aria-current={module==='red-lane'?'page':undefined} onClick={()=>openModule('red-lane')}><span>▧</span><b>Dokumentasi Jalur Merah</b></button>
        <div className="portal-nav-label portal-nav-label-secondary">PENGEMBANGAN</div>
        <button type="button" className="menu-disabled" disabled title="Akan diintegrasikan pada tahap berikutnya" aria-label="Monitoring Subkontrak, dalam pengembangan"><span>◷</span><b>Monitoring Subkontrak</b></button>
      </nav>
      <div className="portal-sidebar-foot">Setiap kesulitan pasti ada kemudahan</div>
    </aside>
    <div className="portal-stage">
      <header className="portal-topbar">
        <div className="portal-topbar-context"><span className="portal-topbar-kicker">REZA SYSTEM / WORKSPACE</span><b>{({home:'Dashboard',validation:'EXIM Validation',report:'WhatsApp Report','raw-material':'Pengambilan Data Bahan Baku','bc27-monthly':'BC 2.7 Monthly Report','report-task':'Report & Task Management EXIM','red-lane':'Dokumentasi Jalur Merah'})[module]||'Workspace'}</b></div>
        <div className="portal-topbar-meta"><span className="portal-live-dot"></span><span>LOCAL PROCESSING</span><i></i><span>INDONESIA · WIB</span></div>
      </header>
      {module==='home'&&<Dashboard open={openModule}/>}
      {reportOpened&&<main className={'portal-report'+(module==='report'?'':' is-hidden')}><iframe title="WhatsApp Report Generator" src="./report/index.html?v=20261126-redesign2"/></main>}
      <div className={'shell'+(module==='validation'?'':' is-hidden')}>
        <aside><div className="brand">EXIM<span>VALIDATION</span></div><div className="brand-sub">DOCUMENT CONTROL</div>
          <nav aria-label="Navigasi EXIM Validation">{[['new','＋','New Validation'],['history','◷','History'],['customers','⚙','Customer Master']].map(([p,i,t])=><button key={p} type="button" title={t} aria-label={t} aria-current={page===p?'page':undefined} className={page===p?'active':''} onClick={()=>go(p)}><span aria-hidden="true">{i}</span><span className="validation-nav-text">{t}</span></button>)}</nav>
          <div className="side-note"><b>100% CLIENT-SIDE</b><br/>File stays in your browser<br/><small>GitHub Pages ready</small></div>
        </aside>
        <main><header className="top"><div><div className="eyebrow">EXIM DOCUMENT CONTROL</div><h1>{page==='new'?'New Validation':page==='history'?'Validation History':'Customer Master'}</h1></div><div className="pill"><i/> WEB · LOCAL PROCESSING</div></header>
          {page==='new'&&<NewValidation result={result} setResult={setResult} busy={busy} setBusy={setBusy} error={error} setError={setError}/>} 
          {page==='history'&&<History onOpen={x=>{setResult(x);setPage('new')}}/>}
          {page==='customers'&&<Customers/>}
        </main>
      </div>
      {module==='raw-material'&&<RawMaterial/>}
      {module==='bc27-monthly'&&<BC27Monthly/>}
      {module==='report-task'&&<ReportTaskManagement/>}
      {module==='red-lane'&&<RedLane/>}
    </div>
  </div>
}

function NewValidation({result,setResult,busy,setBusy,error,setError}){
  const [files,setFiles]=useState([]),[drag,setDrag]=useState(false),[currencyPreference,setCurrencyPreference]=useState('AUTO'),[showSummaryPopup,setShowSummaryPopup]=useState(false);
  const addFiles=useCallback(list=>{
    const incoming=[...list].filter(f=>/\.(xlsx|xls|xlsm)$/i.test(f.name));
    setFiles(prev=>{const map=new Map(prev.map(f=>[f.name+f.size,f]));incoming.forEach(f=>map.set(f.name+f.size,f));return [...map.values()]});
    if(incoming.length===0)setError('Pilih file Excel (.xlsx, .xls, atau .xlsm).'); else setError('');
  },[setError]);
  const onDrop=e=>{e.preventDefault();setDrag(false);addFiles(e.dataTransfer.files)};
  const remove=name=>setFiles(prev=>prev.filter(f=>f.name!==name));
  const submit=async()=>{if(!files.length)return;setBusy(true);setError('');setResult(null);setShowSummaryPopup(false);try{const j=await validateFiles(files,currencyPreference);await addHistory(j);setResult(j);setShowSummaryPopup(true);setFiles([])}catch(e){setError(e.message||'Validation gagal')}finally{setBusy(false)}};
  if(result)return <Result data={result} summaryOpen={showSummaryPopup} onCloseSummary={()=>setShowSummaryPopup(false)} onNew={()=>{setResult(null);setFiles([]);setShowSummaryPopup(false)}}/>;
  return <>
    <section className="card hero">
      <div className="hero-icon">✓</div><h2>Cross-check dokumen EXIM</h2>
      <p className="muted hero-copy">Upload dokumen Excel. Sistem mengenali jenis dokumen, membaca struktur file, lalu membandingkan data langsung di browser.</p>
      <div className="currency-choice"><label htmlFor="currency-preference">Valuta pembanding harga</label><select id="currency-preference" value={currencyPreference} onChange={e=>setCurrencyPreference(e.target.value)}><option value="AUTO">AUTO — ikuti default customer / valuta terdeteksi</option><option value="IDR">IDR — tanpa konversi kurs</option><option value="USD">USD — tanpa konversi kurs</option></select><small>AUTO mengikuti default mata uang customer jika tersedia (misalnya USD untuk PT. Chinli Plastic Technology Indonesia). Pilihan IDR/USD manual tetap dapat digunakan. Sistem tidak mengalikan kurs secara otomatis.</small></div>
      <label className={'drop '+(drag?'dragging':'')} onDragOver={e=>{e.preventDefault();setDrag(true)}} onDragLeave={()=>setDrag(false)} onDrop={onDrop}>
        <input type="file" accept=".xlsx,.xls,.xlsm" multiple onChange={e=>addFiles(e.target.files)}/>
        <strong>Tarik & lepas file Excel di sini</strong><span>atau klik untuk memilih file</span><small>Invoice · Packing List · Draft CEISA</small>
      </label>
      {files.length>0&&<div className="file-list">{files.map(f=><div className="file-row" key={f.name+f.size}><span className="file-type">XLS</span><div><b>{f.name}</b><small>{formatBytes(f.size)}</small></div><button type="button" onClick={()=>remove(f.name)} aria-label="Remove">×</button></div>)}<button type="button" className="link" onClick={()=>setFiles([])}>Clear all selected files</button></div>}
      <button type="button" className="primary wide" disabled={!files.length||busy} onClick={submit}>{busy?<><span className="spinner"/> MEMERIKSA DOKUMEN...</>:'CHECK DATA'}</button>
      {error&&<div className="error">⚠ {error}</div>}
    </section>
    <section className="privacy card"><div className="privacy-icon">⌁</div><div><b>Privasi data</b><p>File Excel diproses langsung oleh browser kamu dan tidak di-upload ke server. History dan Document Mapping tersimpan lokal di browser. Master Identitas Perusahaan dimuat dari data pusat GitHub.</p></div></section>
  </>
}
function formatBytes(n){if(n<1024)return `${n} B`;if(n<1024*1024)return `${(n/1024).toFixed(0)} KB`;return `${(n/1024/1024).toFixed(1)} MB`}

function Result({data,onNew,summaryOpen=false,onCloseSummary=()=>{}}){
  const r=data.result; const matched=r.overall_status==='MATCH';
  const docs=Object.entries(data.detected_documents||{});
  return <><section className="card result">
    <div className={'overall '+(matched?'ok':'bad')}><div className="overall-symbol">{matched?'✓':'!'}</div><div><b>{matched?'DATA MATCH':'DATA NOT MATCH'}</b><span>{matched?'Seluruh field wajib sesuai.':'Terdapat field yang perlu diperiksa kembali.'}</span></div></div>
    <p className="muted selected-currency">Valuta pembanding harga: <b>{data.currency_preference||'AUTO'}</b></p>
    <div className="summary-grid"><Info k="Customer" v={data.customer}/><Info k="Invoice" v={data.invoice.invoice_no} sub={data.invoice.invoice_date?`DATE : ${data.invoice.invoice_date}`:''}/><Info k="Packing List" v={data.packing_list.packing_list_no} sub={data.packing_list.packing_list_date?`DATE : ${data.packing_list.packing_list_date}`:''}/><Info k="Surat Jalan" v={data.surat_jalan?.surat_jalan||data.invoice.surat_jalan}/><Info k="Item Count" v={r.items.length}/></div>
    <div className="package-grid"><Info k="Kemasan Packing List" v={data.packing_list.package_type||'—'} sub={`Jumlah: ${data.packing_list.package_quantity??'—'}`}/><Info k="Kemasan Draft EXIM" v={data.draft.package_type||'—'} sub={`Jumlah: ${data.draft.package_quantity??'—'}`}/></div>
    <EntitasPanel entities={data.draft?.entities||[]}/>
    {docs.length>0&&<div className="detected"><b>Dokumen terdeteksi</b>{docs.map(([i,d])=><span key={i} className="doc-chip">{docLabels[d.type]||d.type}<small>{d.sheet}</small></span>)}</div>}
    <h2>Validation Summary</h2><table className="checks"><tbody>{Object.entries(r.checks).map(([k,v])=><tr key={k}><td>{labels[k]||k}</td><td><span className={'status '+(v==='MATCH'?'match':'mismatch')}>{v}</span></td></tr>)}</tbody></table>
    {r.mismatches?.length>0&&<div className="notes mismatch-box"><h2>Yang perlu diperiksa</h2>{r.mismatches.map(k=><div key={k}>• {labels[k]||k}</div>)}</div>}
    <h2>Item Detail</h2><p className="muted">Pencocokan Item Name menggunakan Invoice dan Draft EXIM sebagai acuan utama. Nama dari Packing List tetap ditampilkan sebagai informasi tambahan dan tidak menentukan status Item Name.</p><div className="table-wrap"><table className="items"><thead><tr><th>No</th><th>Invoice Code</th><th>PL Code</th><th>Draft Code</th>{data.customer?.toUpperCase().includes('ADONIA')&&<><th>SKU Invoice</th><th>Spesifikasi Lain Draft</th><th>SKU</th></>}<th>Invoice Name</th><th>PL Name</th><th>Draft Name</th><th>Qty Inv</th><th>Qty PL</th><th>Qty Draft</th><th>Harga Invoice</th><th>Harga Draft</th><th>Harga</th><th>GW PL</th><th>GW Draft</th><th>GW</th><th>NW PL</th><th>NW Draft</th><th>NW</th></tr></thead><tbody>{r.items.map(x=><tr key={x.sequence}><td>{x.sequence}</td><Cell v={x.invoice_code} s={x.item_code_cell_status?.invoice||x.item_code_status}/><Cell v={x.pl_code} s={x.item_code_cell_status?.pl||x.item_code_status}/><Cell v={x.draft_code} s={x.item_code_cell_status?.draft||x.item_code_status}/>{data.customer?.toUpperCase().includes('ADONIA')&&<><Cell v={x.invoice_sku} s={x.sku_status}/><Cell v={x.draft_sku} s={x.sku_status}/><Cell v={x.sku_status} s={x.sku_status}/></>}<Cell v={x.invoice_name} s={x.item_name_cell_status?.invoice||x.item_name_status}/><Cell v={x.pl_name} s={x.item_name_cell_status?.pl||x.item_name_status}/><Cell v={x.draft_name} s={x.item_name_cell_status?.draft||x.item_name_status}/><Cell v={x.invoice_quantity} s={x.quantity_status}/><Cell v={x.pl_quantity} s={x.quantity_status}/><Cell v={x.draft_quantity} s={x.quantity_status}/><Cell v={formatMoney(x.invoice_price,x.invoice_currency)} s={x.price_status}/><Cell v={formatMoney(x.draft_price,x.draft_currency)} s={x.price_status}/><Cell v={x.price_status} s={x.price_status}/><Cell v={formatNumber(x.pl_gross_weight)} s={x.gw_status}/><Cell v={formatNumber(x.draft_gross_weight)} s={x.gw_status}/><Cell v={x.gw_status} s={x.gw_status}/><Cell v={formatNumber(x.pl_net_weight)} s={x.nw_status}/><Cell v={formatNumber(x.draft_net_weight)} s={x.nw_status}/><Cell v={x.nw_status} s={x.nw_status}/></tr>)}</tbody></table></div>
    {r.notes?.length>0&&<div className="notes"><h2>Notes</h2>{r.notes.map(n=><div key={n}>• {n}</div>)}</div>}
    <div className="result-actions"><button type="button" className="secondary" onClick={onNew}>＋ New Validation</button></div>
  </section>{summaryOpen&&<ValidationSummaryPopup data={data} onClose={onCloseSummary}/>}</>
}
function EntitasPanel({entities=[],compact=false}){
  if(!entities.length)return null;
  const displayDate=value=>{const parts=String(value||'').split('-');return parts.length===3&&parts[0].length===4?`${parts[2]}-${parts[1]}-${parts[0]}`:(value||'—')};
  const statusLabel={MATCH:'SESUAI',NOT_MATCH:'TIDAK SESUAI',PARTIAL:'SEBAGIAN TERISI',NOT_CONFIGURED:'BELUM DIATUR',NOT_REGISTERED:'BELUM TERDAFTAR'};
  return <section className={'entitas-panel'+(compact?' is-compact':'')}>
    <div className="entitas-panel-head"><div><span className="entitas-kicker">DRAFT CEISA · SHEET ENTITAS</span><h3>Data Entitas Draft CEISA</h3><p>{entities.length} identitas perusahaan ditemukan · dibandingkan dengan Customer Master jika tersedia.</p></div><span className="entitas-count">{entities.length} ENTITAS</span></div>
    <div className="entitas-grid">{entities.map((entity,index)=><article className="entitas-card" key={entity.name+'-'+entity.identity_number+'-'+entity.skep_number+'-'+index}>
      <div className="entitas-card-head"><div><span className="entitas-index">ENTITAS {String(index+1).padStart(2,'0')}</span><h4>{entity.name}</h4></div><span className={'entitas-status '+String(entity.status||'NOT_CONFIGURED').toLowerCase().replaceAll('_','-')}>{statusLabel[entity.status]||'BELUM DICEK'}</span></div>
      <div className="entitas-meta"><span>Kode Entitas: <b>{entity.entity_code||'—'}</b></span><span>Seri: <b>{entity.series||'—'}</b></span></div>
      <div className="entitas-fields">
        <div><span>NPWP / NITKU</span><b>{entity.identity_number||'—'}</b></div>
        <div><span>Nomor SKEP KB</span><b>{entity.skep_number||'—'}</b></div>
        <div><span>Tanggal SKEP KB</span><b>{displayDate(entity.skep_date)}</b></div>
      </div>
      {entity.customer_master_name&&<p className="entitas-reference">Acuan Customer Master: <b>{entity.customer_master_name}</b></p>}
      {entity.mismatched_fields?.length>0&&<p className="entitas-warning">Tidak sesuai: {entity.mismatched_fields.join(', ')}</p>}
      {!entity.customer_master_name&&<p className="entitas-pending">Belum ada customer dengan nama yang cocok di Customer Master.</p>}
      {entity.status==='NOT_CONFIGURED'&&<p className="entitas-pending">Lengkapi data identitas perusahaan melalui Edit Customer untuk mengaktifkan pencocokan.</p>}
      {entity.status==='PARTIAL'&&<p className="entitas-pending">Sebagian data Customer Master belum diisi; hanya field yang tersedia yang dibandingkan.</p>}
    </article>)}</div>
  </section>;
}
function ValidationSummaryPopup({data,onClose}){
  const r=data.result||{};
  const entityChecks=(data.draft?.entities||[]).flatMap((entity,index)=>
    (entity.configured_fields||[]).map(label=>[
      'entity:'+index+':'+label,
      (entity.mismatched_fields||[]).includes(label)?'NOT MATCH':'MATCH'
    ])
  );
  const checks=[...Object.entries(r.checks||{}),...entityChecks];
  const matched=checks.filter(([,v])=>v==='MATCH').length;
  const mismatches=checks.filter(([,v])=>v!=='MATCH');
  const inv=data.invoice||{},pl=data.packing_list||{},draft=data.draft||{};
  const fieldDetails={
    company:`Invoice: ${inv.company_sender||'—'} → ${inv.company_receiver||'—'} · Draft: ${draft.company_sender||'—'} → ${draft.company_receiver||'—'}`,
    invoice_number:`Invoice: ${inv.invoice_no||'—'} · Draft: ${draft.invoice_no||'—'}`,
    packing_list_number:`Packing List: ${pl.packing_list_no||'—'} · Draft: ${draft.packing_list_no||'—'}`,
    surat_jalan:`Dokumen: ${data.surat_jalan?.surat_jalan||inv.surat_jalan||'—'} · Draft: ${draft.surat_jalan||'—'}`,
    total_cif:`Invoice: ${formatMoney(inv.total_cif,inv.total_cif_currency)} · Draft: ${formatMoney(draft.total_cif,draft.total_cif_currency)}`,
    total_gw:`Packing List: ${formatNumber(pl.total_gw)} · Draft: ${formatNumber(draft.total_gw)}`,
    total_nw:`Packing List: ${formatNumber(pl.total_nw)} · Draft: ${formatNumber(draft.total_nw)}`,
    package:`Packing List: ${pl.package_type||'—'} (${pl.package_quantity??'—'}) · Draft: ${draft.package_type||'—'} (${draft.package_quantity??'—'})`
  };
  for(const [key] of entityChecks){
    const [,index,label]=key.split(':');
    const entity=draft.entities[Number(index)];
    const field={'NPWP/NITKU':'identity_number','Nomor SKEP KB':'skep_number','Tanggal SKEP KB':'skep_date'}[label];
    if(field){
      labels[key]=entity.name+' · '+label;
      fieldDetails[key]='Draft: '+(entity.actual?.[field]||'—')+' · Master: '+(entity.expected?.[field]||'—');
    }
  }
  const itemFields=[
    ['item_code','Item Code','item_code_status',x=>`Invoice: ${x.invoice_code||'—'} · PL: ${x.pl_code||'—'} · Draft: ${x.draft_code||'—'}`],
    ['item_name','Item Name','item_name_status',x=>`Invoice: ${x.invoice_name||'—'} · Draft: ${x.draft_name||'—'}`],
    ['sku','SKU Invoice vs Draft','sku_status',x=>`Invoice: ${x.invoice_sku||'—'} · Draft: ${x.draft_sku||'—'}`],
    ['quantity','Quantity','quantity_status',x=>`Invoice: ${x.invoice_quantity??'—'} · PL: ${x.pl_quantity??'—'} · Draft: ${x.draft_quantity??'—'}`],
    ['item_price','Harga per Item','price_status',x=>`Invoice: ${formatMoney(x.invoice_price,x.invoice_currency)} · Draft: ${formatMoney(x.draft_price,x.draft_currency)}`],
    ['item_gw','GW per Item','gw_status',x=>`PL: ${formatNumber(x.pl_gross_weight)} · Draft: ${formatNumber(x.draft_gross_weight)}`],
    ['item_nw','NW per Item','nw_status',x=>`PL: ${formatNumber(x.pl_net_weight)} · Draft: ${formatNumber(x.draft_net_weight)}`]
  ];
  const itemIssues=itemFields.flatMap(([key,label,statusKey,describe])=>{
    if(!mismatches.some(([k])=>k===key))return [];
    return (r.items||[]).filter(x=>x[statusKey]==='NOT MATCH').map(x=>({key:key+':'+x.sequence,label:`Item No. ${x.sequence} · ${label}`,detail:describe(x)}));
  });
  return <div className="validation-summary-overlay" role="presentation">
    <section className="validation-summary-modal" role="dialog" aria-modal="true" aria-labelledby="validation-summary-title">
      <div className={'validation-summary-head '+(mismatches.length?'is-mismatch':'is-match')}>
        <div className="validation-summary-icon">{mismatches.length?'!':'✓'}</div>
        <div><span className="validation-summary-kicker">EXIM DOCUMENT CONTROL</span><h2 id="validation-summary-title">{mismatches.length?'VALIDATION NEEDS REVIEW':'VALIDATION SUCCESS'}</h2><p>{mismatches.length?'Ditemukan data yang belum sesuai. Periksa ringkasan sebelum melanjutkan.':'Seluruh data yang diperiksa sudah sesuai.'}</p></div>
        <button type="button" className="validation-summary-x" onClick={onClose} aria-label="Tutup ringkasan">×</button>
      </div>
      <EntitasPanel entities={draft.entities||[]} compact/>
      <div className="validation-summary-stats">
        <div><b>{checks.length}</b><span>Total pemeriksaan</span></div>
        <div className="summary-stat-good"><b>{matched}</b><span>Match</span></div>
        <div className={mismatches.length?'summary-stat-bad':''}><b>{mismatches.length}</b><span>Not match</span></div>
      </div>
      {mismatches.length===0?<div className="validation-summary-success"><span>✓</span><div><b>Semua pemeriksaan berhasil</b><p>Tidak ditemukan perbedaan pada field yang diperiksa. Detail hasil tetap tersedia di halaman validasi.</p></div></div>:<>
        <div className="validation-summary-section"><h3>Ringkasan data tidak sesuai</h3><p>Field berikut perlu diperiksa:</p>
          <div className="validation-summary-list">{mismatches.map(([key])=><div className="validation-summary-row" key={key}><span className="summary-alert-dot">!</span><div className="validation-summary-row-copy"><b>{labels[key]||key}</b>{fieldDetails[key]&&<small>{fieldDetails[key]}</small>}</div><span>NOT MATCH</span></div>)}</div>
        </div>
        {itemIssues.length>0&&<div className="validation-summary-section"><h3>Detail per item</h3><div className="validation-summary-item-list">{itemIssues.map(x=><div className="validation-summary-item" key={x.key}><b>{x.label}</b><p>{x.detail}</p></div>)}</div></div>}
      </>}
      <div className="validation-summary-actions"><button type="button" className="secondary" onClick={onClose}>Lihat detail hasil</button><button type="button" className="primary" onClick={onClose}>Tutup ringkasan</button></div>
    </section>
  </div>;
}
function formatMoney(v,c){if(v===null||v===undefined)return '—';return `${c||''} ${Number(v).toLocaleString('id-ID',{minimumFractionDigits:2,maximumFractionDigits:4})}`.trim()}
function formatNumber(v){if(v===null||v===undefined)return '—';return Number(v).toLocaleString('id-ID',{minimumFractionDigits:0,maximumFractionDigits:4})}
function Cell({v,s}){return <td className={s==='MATCH'?'cell-ok':s==='INFO'?'cell-info':'cell-bad'}>{v??'—'}</td>} function Info({k,v,sub}){return <div className="info"><span>{k}</span><b>{v||'—'}</b>{sub&&<small className="info-sub">{sub}</small>}</div>}

function History({onOpen}){
  const [rows,setRows]=useState([]),[err,setErr]=useState(''),[busy,setBusy]=useState(false);
  const refresh=useCallback(()=>listHistory().then(setRows).catch(e=>setErr(e.message)),[]);
  useEffect(()=>{deleteHistoryOlderThanDays(3).then(refresh).catch(e=>setErr(e.message))},[refresh]);
  const removeOne=async id=>{if(!window.confirm('Hapus record history ini?'))return;setBusy(true);try{await deleteHistory(id);await refresh()}catch(e){setErr(e.message)}finally{setBusy(false)}};
  const removeOlder=async()=>{if(!window.confirm('Hapus semua history yang lebih lama dari 3 hari?'))return;setBusy(true);try{const n=await deleteHistoryOlderThanDays(3);await refresh();setErr(n?`Berhasil menghapus ${n} record lama.`:'Tidak ada record yang lebih lama dari 3 hari.')}catch(e){setErr(e.message)}finally{setBusy(false)}};
  const removeAll=async()=>{if(!window.confirm('Hapus SEMUA history? Tindakan ini tidak dapat dibatalkan.'))return;setBusy(true);try{await clearHistory();await refresh();setErr('Semua history sudah dihapus.')}catch(e){setErr(e.message)}finally{setBusy(false)}};
  return <section className="card"><div className="section-head"><div><h2>Validation History</h2><p className="muted">Hasil tersimpan lokal di browser ini.</p></div><span className="count-badge">{rows.length} record</span></div><div className="history-actions"><button type="button" className="secondary" disabled={busy} onClick={removeOlder}>Hapus data lebih dari 3 hari</button><button type="button" className="secondary" disabled={busy||!rows.length} onClick={removeAll}>Hapus semua history</button></div>{err&&<div className="notice">{err}</div>}{rows.length===0?<Empty text="Belum ada hasil validasi."/>:<div className="table-wrap"><table><thead><tr><th>Date</th><th>Customer</th><th>Invoice</th><th>Packing List</th><th>Status</th><th>Action</th></tr></thead><tbody>{rows.map(x=><tr key={x.session_id}><td>{new Date(x.created_at).toLocaleString('id-ID')}</td><td>{x.customer||'—'}</td><td>{x.invoice?.invoice_no||'—'}</td><td>{x.packing_list?.packing_list_no||'—'}</td><td><span className={'status '+(x.result?.overall_status==='MATCH'?'match':'mismatch')}>{x.result?.overall_status}</span></td><td><button type="button" className="link" onClick={async()=>onOpen(await getHistory(x.session_id))}>View</button><button type="button" className="link danger-link" disabled={busy} onClick={()=>removeOne(x.session_id)}>Delete</button></td></tr>)}</tbody></table></div>}</section>
}
function Empty({text}){return <div className="empty">{text}</div>}

function Customers(){
  const [rows,setRows]=useState(getCustomers()),[edit,setEdit]=useState(null),[msg,setMsg]=useState(''),[err,setErr]=useState('');
  const identityRows=getCustomerIdentityMaster();
  const refresh=()=>setRows(getCustomers());
  const fresh=()=>{setErr('');setEdit({id:crypto.randomUUID(),customer_name:'',status:'ACTIVE',mappings:{invoice:{},packing_list:{},surat_jalan:{}},row_rule:{item_identifier:'ITEM NAME',aggregation_labels:'TOTAL;SUBTOTAL;GRAND TOTAL',continue_after_aggregation:true}})};
  const save=draft=>{try{upsertCustomer(draft);refresh();setMsg('Mapping customer tersimpan di browser ini. Identitas perusahaan tetap mengikuti master pusat GitHub.');setErr('');setEdit(null);}catch(e){setErr(e.message||'Customer gagal disimpan.')}};
  const del=row=>{if(!window.confirm(`Hapus mapping customer "${row.customer_name}" dari browser ini? Data identitas pada master pusat tidak akan terhapus.`))return;setRows(removeCustomer(row.id));setMsg(`Mapping customer ${row.customer_name} dihapus dari browser ini.`);setErr('');};
  const dateLabel=value=>{const p=String(value||'').split('-');return p.length===3?`${p[2]}-${p[1]}-${p[0]}`:value||'—'};
  return <div className="customer-master-page">
    <section className="card customer-central-card">
      <div className="section-head"><div><h2>Master Identitas Perusahaan</h2><p className="muted">Data pusat yang sama untuk seluruh user REZA SYSTEM. Perubahan dilakukan melalui file master di GitHub, lalu dipublikasikan melalui deployment aplikasi.</p></div><span className="count-badge">{identityRows.length} PERUSAHAAN</span></div>
      <div className="customer-source-note"><b>SUMBER DATA: GITHUB · MASTER TERPUSAT</b><span>User dapat melihat dan menggunakan data ini, tetapi tidak dapat mengubahnya dari browser.</span></div>
      <div className="table-wrap"><table className="customer-identity-table"><thead><tr><th>Nama Perusahaan</th><th>NPWP / NITKU</th><th>Nomor SKEP KB</th><th>Tanggal SKEP KB</th></tr></thead><tbody>{identityRows.map(x=><tr key={x.customer_name}><td><b>{x.customer_name}</b></td><td className="identity-number">{x.npwp_nitku}</td><td>{x.skep_kb_number}</td><td>{dateLabel(x.skep_kb_date)}</td></tr>)}</tbody></table></div>
    </section>
    <section className="card customer-mapping-card">
      <div className="section-head"><div><h2>Customer Document Mapping</h2><p className="muted">Pengaturan header Invoice, Packing List, dan Surat Jalan tetap tersimpan lokal di browser masing-masing user.</p></div><button type="button" className="primary" onClick={fresh}>＋ Add Mapping</button></div>
      {msg&&<div className="notice">✓ {msg}</div>}{err&&<div className="error">⚠ {err}</div>}
      <div className="table-wrap"><table><thead><tr><th>Customer</th><th>Status Mapping</th><th>Mapping</th><th>Action</th></tr></thead><tbody>{rows.map(x=><tr key={x.id}><td><b>{x.customer_name}</b>{findCustomerIdentity(x.customer_name)&&<small className="customer-central-tag">Terhubung ke master pusat</small>}</td><td><span className={'status '+(String(x.status).toUpperCase()==='ACTIVE'?'match':'mismatch')}>{x.status||'ACTIVE'}</span></td><td>Configured</td><td><button type="button" className="link" onClick={()=>{setErr('');setEdit(structuredClone(x))}}>Edit Mapping</button><button type="button" className="link" onClick={()=>{const copy=structuredClone(x);copy.id=crypto.randomUUID();copy.customer_name=`${x.customer_name} (Copy)`;setEdit(copy);setMsg('Mapping customer disalin. Ubah nama customer lalu simpan.')}}>Duplicate</button><button type="button" className="link danger-link" onClick={()=>del(x)}>Delete Mapping</button></td></tr>)}</tbody></table></div>
      {edit&&<CustomerEditor data={edit} close={()=>setEdit(null)} save={save}/>}
    </section>
  </div>
}
function CustomerEditor({data,close,save}){
  const [d,setD]=useState({...data});
  const identity=findCustomerIdentity(d.customer_name);
  const setMap=(doc,key,part,val)=>setD({...d,mappings:{...d.mappings,[doc]:{...d.mappings[doc],[key]:{...(d.mappings?.[doc]?.[key]||{}),[part]:val.split(';').map(x=>x.trim()).filter(Boolean)}}}});
  const get=(doc,key,part)=>part==='primary'?(d.mappings?.[doc]?.[key]?.primary||''):(d.mappings?.[doc]?.[key]?.alternatives||[]).join('; ');
  const fields=[['invoice','INVOICE_NUMBER'],['invoice','ITEM_CODE'],['invoice','ITEM_NAME'],['invoice','QUANTITY'],['invoice','AMOUNT'],['invoice','SURAT_JALAN'],['packing_list','PACKING_LIST_NO'],['packing_list','ITEM_CODE'],['packing_list','ITEM_NAME'],['packing_list','QUANTITY'],['packing_list','GROSS_WEIGHT'],['packing_list','NET_WEIGHT'],['packing_list','PACKAGE'],['surat_jalan','ITEM_CODE'],['surat_jalan','ITEM_NAME'],['surat_jalan','QUANTITY']];
  const dateLabel=value=>{const p=String(value||'').split('-');return p.length===3?`${p[2]}-${p[1]}-${p[0]}`:value||'—'};
  return <div className="modal-back"><div className="modal" role="dialog" aria-modal="true" aria-labelledby="customer-editor-title">
    <h2 id="customer-editor-title">{data.customer_name?'Edit Customer Mapping':'Add Customer Mapping'}</h2>
    <label>Customer Name<input value={d.customer_name} onChange={e=>setD({...d,customer_name:e.target.value})}/></label>
    <label>Status Mapping<select value={d.status||'ACTIVE'} onChange={e=>setD({...d,status:e.target.value})}><option>ACTIVE</option><option>INACTIVE</option></select></label>
    <h3>Identitas Perusahaan · Master Pusat</h3>
    {identity?<div className="customer-identity-readonly"><div><small>NPWP / NITKU</small><b>{identity.npwp_nitku}</b></div><div><small>Nomor SKEP KB</small><b>{identity.skep_kb_number}</b></div><div><small>Tanggal SKEP KB</small><b>{dateLabel(identity.skep_kb_date)}</b></div><p>Identitas ini bersumber dari GitHub dan tidak dapat diedit melalui form mapping.</p></div>:<div className="customer-identity-unlinked">Nama customer ini belum terdaftar pada Master Identitas Perusahaan pusat. Tambahkan identitasnya melalui file master di GitHub.</div>}
    <h3>Field Mapping</h3><p className="muted">Primary = header utama. Alternative = header lama/varian, pisahkan dengan ;</p>
    <div className="mapping-grid">{fields.map(([doc,key])=><div className="mapping-field" key={doc+key}><small>{doc} · {key}</small><input placeholder="Primary header" value={get(doc,key,'primary')} onChange={e=>setD({...d,mappings:{...d.mappings,[doc]:{...d.mappings[doc],[key]:{...(d.mappings?.[doc]?.[key]||{}),primary:e.target.value}}}})}/><input placeholder="Alternative headers; header lama" value={get(doc,key,'alternatives')} onChange={e=>setMap(doc,key,'alternatives',e.target.value)}/></div>)}</div>
    <h3>Packing List Row Rule</h3><label>Item Identifier<input value={d.row_rule?.item_identifier||''} onChange={e=>setD({...d,row_rule:{...d.row_rule,item_identifier:e.target.value}})}/></label><label>Aggregation Labels<input value={d.row_rule?.aggregation_labels||''} onChange={e=>setD({...d,row_rule:{...d.row_rule,aggregation_labels:e.target.value}})}/></label><label className="checkline"><input type="checkbox" checked={!!d.row_rule?.continue_after_aggregation} onChange={e=>setD({...d,row_rule:{...d.row_rule,continue_after_aggregation:e.target.checked}})}/> Continue after aggregation row</label>
    <div className="actions"><button type="button" className="secondary" onClick={close}>Cancel</button><button type="button" className="primary" onClick={()=>{if(!String(d.customer_name||'').trim()){window.alert('Nama customer wajib diisi.');return;}save(d)}}>Save Mapping</button></div>
  </div></div>
}
createRoot(document.getElementById('root')).render(<App/>);
