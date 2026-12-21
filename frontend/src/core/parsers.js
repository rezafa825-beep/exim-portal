import { cleanText, cleanCode, toNumber, normCompany, findHeader, findHeaderWithContinuation, resolveColumn, findInlineValue, findInlineDate, extractParties, isHeaderLikeRow } from './excelReader';

function getSheet(fileData, sheetName) {
  return fileData.sheets.find(s => s.name === sheetName);
}
function rowIsAggregation(value, labels) {
  return (labels || 'TOTAL;SUBTOTAL;GRAND TOTAL').split(';').map(x => x.trim().toUpperCase()).includes(cleanText(value).toUpperCase());
}
function toCurrencyNumber(value, currency) {
  const direct = toNumber(value);
  if (direct !== null || typeof value !== 'string') return direct;
  const text = cleanText(value);
  const prefix = new RegExp(`^${currency}\s*`, 'i');
  if (!prefix.test(text)) return null;
  return toNumber(text.replace(prefix, ''));
}

export function parseInvoice(fileData, mapping, sheetName, currencyPreference = 'AUTO') {
  const candidates = fileData.sheets.map(sheet => {
    const h = findHeader(sheet.rows, Object.values(mapping || {}).map(v => v.primary).concat(['ITEM NAME','QTY','AMOUNT','SKU']));
    return { sheet, h, score: h?.score || 0 };
  }).sort((a,b) => b.score-a.score);
  const selectedSheet = sheetName ? getSheet(fileData, sheetName) : candidates[0]?.sheet;
  const invoiceRequired = Object.values(mapping || {}).map(v => v.primary).filter(Boolean).concat(['ITEM NAME','QTY','AMOUNT']);
  const h = sheetName ? findHeader(selectedSheet?.rows || [], invoiceRequired) : candidates[0]?.h;
  if (!selectedSheet || !h) throw new Error('Header Invoice tidak ditemukan.');
  const sheet=selectedSheet, headers=h.headers;
  const cCode=resolveColumn(headers,mapping,'ITEM_CODE'), cName=resolveColumn(headers,mapping,'ITEM_NAME'), cSku=headers['SKU'] ?? headers['PRODUCT SKU'] ?? null, cQty=resolveColumn(headers,mapping,'QUANTITY');
  let cAmtUsd=headers['AMOUNT'] ?? headers['AMOUNT (USD)'] ?? headers['USD AMOUNT'] ?? null;
  let cAmtIdr=headers['AMOUNT (IDR)'] ?? headers['IDR AMOUNT'] ?? headers['AMOUNT RUPIAH'] ?? null;
  // Template SCF Chinli Technology memiliki dua kolom berjudul AMOUNT:
  // AMOUNT pertama (bagian kiri tabel) adalah USD, sedangkan AMOUNT terakhir
  // (setelah KURS dan UNIT PRICE) adalah IDR. findHeader menyimpan label duplikat
  // pada posisi terakhir, sehingga posisi keduanya perlu dipertahankan dari baris header asli.
  const amountColumns=(sheet.rows[h.row]||[])
    .map((value,index)=>({name:cleanText(value).toUpperCase(),index}))
    .filter(x=>x.name==='AMOUNT');
  const hasDualAmountColumns=amountColumns.length>1;
  if(hasDualAmountColumns){
    cAmtUsd=amountColumns[0].index;
    cAmtIdr=amountColumns[amountColumns.length-1].index;
  }
  const mappedAmt=resolveColumn(headers,mapping,'AMOUNT');
  const preference=String(currencyPreference||'AUTO').toUpperCase();
  let chosenCurrency='USD';
  let cAmt=hasDualAmountColumns
    ? (preference==='IDR'?cAmtIdr:cAmtUsd)
    : mappedAmt;
  if (preference==='IDR') { cAmt=cAmtIdr!==null?cAmtIdr:(headers['AMOUNT']!==undefined?headers['AMOUNT']:null); chosenCurrency='IDR'; }
  else if (preference==='USD') { cAmt=cAmtUsd!==null?cAmtUsd:(headers['AMOUNT']!==undefined?headers['AMOUNT']:null); chosenCurrency='USD'; }
  else {
    if (cAmt===null) cAmt=cAmtUsd!==null?cAmtUsd:cAmtIdr;
    const headerName=Object.keys(headers).find(k=>headers[k]===cAmt)||'';
    chosenCurrency=hasDualAmountColumns?'USD':(/IDR|RUPIAH/i.test(headerName)?'IDR':'USD');
  }
  const cSj=resolveColumn(headers,mapping,'SURAT_JALAN'), cInv=resolveColumn(headers,mapping,'INVOICE_NUMBER');
  const items=[]; let surat='', inv='';
  for (let r=h.row+1;r<sheet.rows.length;r++) {
    const row=sheet.rows[r]||[]; const name=cleanText(cName!==null?row[cName]:'');
    if (!name || rowIsAggregation(name,'TOTAL;SUBTOTAL;GRAND TOTAL') || isHeaderLikeRow(row,headers)) continue;
    const qty=toNumber(cQty!==null?row[cQty]:null);
    // Terima nominal yang tersimpan sebagai teks dengan prefiks mata uang, misalnya "USD 72.96".
    // Parsing ini hanya untuk nilai AMOUNT; perhitungan total tetap menjumlahkan harga tiap item.
    let rawUsd=toCurrencyNumber(cAmtUsd!==null?row[cAmtUsd]:null, 'USD'); const rawIdr=toCurrencyNumber(cAmtIdr!==null?row[cAmtIdr]:null, 'IDR');
    // Format Invoice PT. Chinli Plastic Technology Indonesia: kolom K berisi label USD, nominal berada di kolom L.
    if(rawUsd===null&&cAmtUsd!==null&&String(row[cAmtUsd]??'').trim().toUpperCase()==='USD') rawUsd=toNumber(row[cAmtUsd+1]);
    const genericAmountOnly=headers['AMOUNT']!==undefined&&headers['AMOUNT (USD)']===undefined&&headers['USD AMOUNT']===undefined&&cAmtIdr===null;
    const usd=preference==='IDR'&&genericAmountOnly?null:rawUsd;
    const idr=preference==='IDR'&&genericAmountOnly?rawUsd:(preference==='USD'&&genericAmountOnly?null:rawIdr);
    const chosenValue=(cAmt!==null?toNumber(row[cAmt]):null) ?? (chosenCurrency==='USD'?rawUsd:rawIdr);
    const amountCurrency=chosenCurrency;
    const priceValue=preference==='AUTO' ? chosenValue : (preference==='IDR'?(idr!==null?idr:(cAmtIdr===null&&headers['AMOUNT']!==undefined?chosenValue:null)):(usd!==null?usd:chosenValue));
    const priceUsd=preference==='USD'&&usd===null?priceValue:usd;
    const priceIdr=preference==='IDR'&&idr===null&&genericAmountOnly?priceValue:idr;
    // Baris keterangan seperti "KET : FOC" kadang memiliki nilai pada kolom QTY,
    // tetapi bukan barang. Jika kode barang kosong dan tidak ada nilai harga, abaikan.
    // Baris tanpa kode yang memiliki harga tetap dipertahankan agar anomali sumber terlihat.
    if(!cleanCode(cCode!==null?row[cCode]:'')&&(qty===null||priceValue===null)) continue;
    items.push({sequence:items.length+1,item_code:cleanCode(cCode!==null?row[cCode]:''),item_sku:cleanText(cSku!==null?row[cSku]:''),item_name:name,quantity:qty,amount:priceValue,price:{value:priceValue,currency:amountCurrency},prices:{USD:priceUsd,IDR:priceIdr},price_usd:priceUsd,price_idr:priceIdr});
    if (cSj!==null && cleanCode(row[cSj])) surat=cleanCode(row[cSj]);
    if (cInv!==null && cleanText(row[cInv])) inv=cleanText(row[cInv]);
  }
  if (!inv) inv=findInlineValue(sheet.rows,['INVOICE NO','INVOICE NUMBER']);
  if (!surat) surat=findInlineValue(sheet.rows,['SURAT JALAN','SURAT']);
  const invoiceDate=findInlineDate(sheet.rows);
  const total = items.some(x=>x.price.value!==null) ? items.reduce((v,x)=>v+(x.price.value??0),0) : null;
  const totalUsd = items.some(x=>x.price_usd!==null) ? items.reduce((v,x)=>v+(x.price_usd??0),0) : null;
  const totalIdr = items.some(x=>x.price_idr!==null) ? items.reduce((v,x)=>v+(x.price_idr??0),0) : null;
  return {document_type:'invoice',invoice_no:inv,invoice_date:invoiceDate,surat_jalan:surat,items,total_cif:total,total_cif_currency:chosenCurrency,total_cif_by_currency:{USD:totalUsd,IDR:totalIdr},...extractParties(sheet.rows)};
}

export function parsePackingList(fileData, mapping, rowRule, sheetName, customerName = '') {
  // Nomor PL biasanya berada di area metadata, jauh dari header tabel. Jangan ikutkan
  // field ini saat menentukan baris header agar parser tidak mulai membaca dari baris metadata.
  const required = Object.entries(mapping || {})
    .filter(([field]) => field !== 'PACKING_LIST_NO')
    .flatMap(([, value]) => [value.primary, ...(value.alternatives || [])])
    .filter(Boolean)
    .concat(['ITEM NAME', 'QTY', 'TOTAL QTY', 'GW', 'NW', 'KEMASAN', 'TOTAL POLYBAG']);
  const candidates = fileData.sheets.map(sheet => {
    const h = findHeaderWithContinuation(sheet.rows, required, 40, 2);
    const bonus = h ? ['ITEM NAME', 'GW', 'NW', 'KEMASAN'].filter(x => h.headers[x] !== undefined).length * 5 : 0;
    return { sheet, h, score: (h?.score || 0) + bonus };
  }).sort((a, b) => b.score - a.score);
  const selectedSheet = sheetName ? getSheet(fileData, sheetName) : candidates[0]?.sheet;
  const h = sheetName
    ? findHeaderWithContinuation(selectedSheet?.rows || [], required, 40, 2)
    : candidates[0]?.h;
  if (!selectedSheet || !h) throw new Error('Header Packing List tidak ditemukan.');

  const sheet = selectedSheet;
  // findHeaderWithContinuation hanya mengembalikan label dari baris header/sub-header
  // yang terdeteksi. Jangan menambahkan nilai dari baris data ke daftar header.
  const headers = { ...h.headers };

  const cCode = resolveColumn(headers, mapping, 'ITEM_CODE');
  const cName = resolveColumn(headers, mapping, 'ITEM_NAME');
  const cQty = resolveColumn(headers, mapping, 'QUANTITY');
  const cGw = resolveColumn(headers, mapping, 'GROSS_WEIGHT');
  const cNw = resolveColumn(headers, mapping, 'NET_WEIGHT');
  const cPkg = resolveColumn(headers, mapping, 'PACKAGE');
  const cPl = resolveColumn(headers, mapping, 'PACKING_LIST_NO');
  if (cName === null || cQty === null) {
    throw new Error('Kolom ITEM NAME atau TOTAL QTY Packing List tidak ditemukan pada header tabel.');
  }

  const items = [];
  let totalGw = 0, totalNw = 0, plno = '', pkgType = '', pkgQty = 0;
  const labels = rowRule?.aggregation_labels || 'TOTAL;SUBTOTAL;GRAND TOTAL';
  const isTotalRow = row => (row || []).some(v => /^(TOTAL|SUBTOTAL|GRAND TOTAL)\b/i.test(cleanText(v)));
  // Adonia: subtotal/total pada PL hanya baris ringkasan. Total GW/NW tetap
  // dihitung dari penjumlahan setiap baris barang valid, sama seperti metode item-sum.

  for (let r = h.row + 1; r < sheet.rows.length; r++) {
    const row = sheet.rows[r] || [];
    const name = cleanText(row[cName]);
    if (!name || rowIsAggregation(name, labels) || isHeaderLikeRow(row, headers)) continue;

    const qty = toNumber(row[cQty]);
    const gw = cGw !== null ? toNumber(row[cGw]) : null;
    const nw = cNw !== null ? toNumber(row[cNw]) : null;
    const itemCode = cCode !== null ? cleanCode(row[cCode]) : '';
    // Format SCRAP dapat memiliki baris ringkasan berlabel TOTAL QUANTITY, bukan hanya TOTAL.
    // Baris ringkasan tetap dipakai untuk total GW/NW di bawah, tetapi bukan item barang.
    if (isTotalRow(row)) continue;

    // Abaikan baris kosong/catatan, tetapi pertahankan baris yang punya identitas barang
    // meskipun quantity kosong agar kekurangan data tetap terlihat pada hasil validasi.
    if (!itemCode && qty === null && gw === null && nw === null) continue;

    items.push({
      sequence: items.length + 1,
      item_code: itemCode,
      item_name: name,
      quantity: qty,
      gross_weight: gw,
      net_weight: nw,
      package_value: cleanText(cPkg !== null ? row[cPkg] : ''),
      source_row: r + 1
    });
    if (gw !== null) totalGw += gw;
    if (nw !== null) totalNw += nw;
    if (cPl !== null && cleanText(row[cPl])) plno = cleanText(row[cPl]);
  }

  if (cPkg !== null) {
    // Pada format SCRAP Chinli Technology, jumlah kemasan berada di kolom TOTAL POLYBAG,
    // sedangkan jenisnya ("POLYBAG") ditulis pada baris ringkasan di kolom yang sama.
    // Karena itu, cari label kemasan di seluruh kolom tersebut, bukan hanya dua baris header.
    for (let rr = h.row + 1; rr < sheet.rows.length; rr++) {
      const raw = cleanText((sheet.rows[rr] || [])[cPkg]);
      if (raw && toNumber(raw) === null && !/^(KEMASAN|PACKAGE|TOTAL|TOTAL POLYBAG|GRAND TOTAL|GW|NW)$/i.test(raw)) {
        pkgType = raw;
        break;
      }
    }
    // Utamakan total kemasan eksplisit. Jika tidak ada, jumlahkan nilai kemasan hanya pada baris item valid.
    for (let rr = sheet.rows.length - 1; rr > h.row; rr--) {
      const row = sheet.rows[rr] || [];
      if (isTotalRow(row)) {
        const q = toNumber(row[cPkg]);
        if (q !== null) { pkgQty = Math.trunc(q); break; }
      }
    }
    if (!pkgQty) {
      for (const item of items) {
        const row = sheet.rows[item.source_row - 1] || [];
        const q = toNumber(row[cPkg]);
        if (q !== null) pkgQty += Math.trunc(q);
      }
    }
  }

  // Customer selain Adonia mempertahankan perilaku lama: bila ada baris TOTAL,
  // nilai eksplisit pada baris tersebut dapat menggantikan akumulasi item.
  // Khusus Adonia, jangan pernah menimpa hasil penjumlahan item dengan subtotal.
  const isAdonia = /ADONIA/i.test(customerName || '');
  if (!isAdonia) {
    for (let rr = h.row + 1; rr < sheet.rows.length; rr++) {
      const row = sheet.rows[rr] || [];
      if (!isTotalRow(row)) continue;
      const gw = cGw !== null ? toNumber(row[cGw]) : null;
      const nw = cNw !== null ? toNumber(row[cNw]) : null;
      if (gw !== null) totalGw = gw;
      if (nw !== null) totalNw = nw;
      break;
    }
  }

  if (!plno) plno = findInlineValue(sheet.rows, ['PACKING LIST NO', 'PL NO', 'INVOICE NO']);
  return {
    document_type: 'packing_list',
    packing_list_no: plno,
    packing_list_date: findInlineDate(sheet.rows),
    items: items.map(({ source_row, ...item }) => item),
    total_gw: totalGw,
    total_nw: totalNw,
    package_type: pkgType,
    package_quantity: pkgQty,
    ...extractParties(sheet.rows)
  };
}
export function parseSuratJalan(fileData, mapping = {}, sheetName) {
  const candidates = fileData.sheets.map(sheet => {
    const h = findHeader(sheet.rows, Object.values(mapping || {}).map(v => v.primary).concat(['ITEM NAME','QTY','KEMASAN']));
    return { sheet, h, score: h?.score || 0 };
  }).sort((a,b) => b.score-a.score);
  const chosen = sheetName
    ? { sheet: getSheet(fileData, sheetName), h: findHeader(getSheet(fileData, sheetName)?.rows || [], ['ITEM NAME','QTY','KEMASAN']) }
    : candidates[0];
  if (!chosen?.sheet || !chosen?.h) throw new Error('Header Surat Jalan tidak ditemukan.');
  const {sheet,h}=chosen;
  const headers=h.headers;
  const cCode=resolveColumn(headers,mapping,'ITEM_CODE');
  const cName=resolveColumn(headers,mapping,'ITEM_NAME');
  const cQty=resolveColumn(headers,mapping,'QUANTITY');
  const cPkg=resolveColumn(headers,mapping,'PACKAGE');
  const items=[]; let sj=''; let totalQty=0;
  for(let r=h.row+1;r<sheet.rows.length;r++){
    const row=sheet.rows[r]||[];
    const name=cleanText(cName!==null?row[cName]:'');
    if(!name || rowIsAggregation(name,'TOTAL;SUBTOTAL;GRAND TOTAL')) continue;
    const qty=toNumber(cQty!==null?row[cQty]:null);
    items.push({sequence:items.length+1,item_code:cleanCode(cCode!==null?row[cCode]:''),item_name:name,quantity:qty});
    totalQty += qty || 0;
  }
  sj=findInlineValue(sheet.rows,['SURAT JALAN','NO SURAT JALAN','DELIVERY NO']);
  if(!sj){ const head=sheet.rows.slice(0,10).flat().map(cleanText).join(' | '); const m=head.match(/\b(?:CM|SJ)-\d{4}-\d{4,}\b/i); if(m) sj=m[0]; }
  return {document_type:'surat_jalan',surat_jalan:sj,items,total_quantity:totalQty,...extractParties(sheet.rows)};
}

export function parseDraft(fileData) {
  const ent=getSheet(fileData,'ENTITAS'),dok=getSheet(fileData,'DOKUMEN'),bar=getSheet(fileData,'BARANG'),kem=getSheet(fileData,'KEMASAN');
  if(!ent) throw new Error('Sheet ENTITAS tidak ditemukan.');
  const eh=findHeader(ent.rows,['KODE ENTITAS','NAMA ENTITAS'],20);let sender='',receiver='';
  if(eh){const role=eh.headers['KODE ENTITAS'],name=eh.headers['NAMA ENTITAS'];for(let r=eh.row+1;r<ent.rows.length;r++){const rv=cleanText(ent.rows[r]?.[role]),nv=cleanText(ent.rows[r]?.[name]);if(rv==='3'&&nv)sender=nv;if(rv==='8'&&nv)receiver=nv;}}
  if(!receiver)receiver=cleanText(ent.rows[3]?.[5]||'');if(!sender)sender=cleanText(ent.rows[1]?.[5]||'');
  const entityRows=[];
  if(eh){
    const H=eh.headers;
    const col=(...names)=>{for(const name of names){const key=name.toUpperCase();if(H[key]!==undefined)return H[key];}return null;};
    const cSeries=col('SERI'),cCode=col('KODE ENTITAS'),cName=col('NAMA ENTITAS'),cIdentity=col('NOMOR IDENTITAS'),cAddress=col('ALAMAT ENTITAS'),cSkep=col('NOMOR IJIN ENTITAS','NOMOR IZIN ENTITAS'),cDate=col('TANGGAL IJIN ENTITAS','TANGGAL IZIN ENTITAS');
    const dateText=value=>{
      if(value instanceof Date&&!Number.isNaN(value.getTime())) {
        // Excel dates are local calendar dates, not UTC instants.
        const y=value.getFullYear(),m=String(value.getMonth()+1).padStart(2,'0'),d=String(value.getDate()).padStart(2,'0');
        return `${y}-${m}-${d}`;
      }
      if(typeof value==='number'&&Number.isFinite(value)){const d=new Date(Date.UTC(1899,11,30)+Math.round(value)*86400000);return d.toISOString().slice(0,10);}
      const raw=cleanText(value);if(!raw)return '';
      let m=raw.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
      if(m)return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;
      m=raw.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
      return m?`${m[1]}-${m[2].padStart(2,'0')}-${m[3].padStart(2,'0')}`:raw;
    };
    for(let r=eh.row+1;r<ent.rows.length;r++){
      const row=ent.rows[r]||[],name=cleanText(cName===null?'':row[cName]);
      if(!name)continue;
      const identity=cleanText(cIdentity===null?'':row[cIdentity]).replace(/[^0-9]/g,'');
      const skep=cleanText(cSkep===null?'':row[cSkep]);
      const date=dateText(cDate===null?'':row[cDate]);
      const entity={series:cleanText(cSeries===null?'':row[cSeries]),entity_code:cleanText(cCode===null?'':row[cCode]),name,identity_number:identity,address:cleanText(cAddress===null?'':row[cAddress]),skep_number:skep,skep_date:date};
      const key=[name.toUpperCase().replace(/^PT\.?\s*/,'').replace(/\s+/g,' ').trim(),identity,skep,date].join('|');
      const existing=entityRows.find(x=>x._key===key);
      if(existing){
        if(entity.series&&!existing.series_list.includes(entity.series))existing.series_list.push(entity.series);
        if(entity.entity_code&&!existing.entity_codes.includes(entity.entity_code))existing.entity_codes.push(entity.entity_code);
      }else entityRows.push({...entity,_key:key,series_list:entity.series?[entity.series]:[],entity_codes:entity.entity_code?[entity.entity_code]:[]});
    }
  }
  const entities=entityRows.map(({_key,...entity})=>({...entity,series:entity.series_list.join(', '),entity_code:entity.entity_codes.join(', ')}));
  const docs={};if(dok){for(const row of dok.rows){for(let i=0;i<row.length;i++){const v=cleanText(row[i]);if(['380','217','640'].includes(v)&&row[i+1])docs[v]=cleanText(row[i+1]);}}}
  const items=[];let gw=0,nw=0;
  if(bar){const bh=findHeader(bar.rows,['KODE BARANG'],10);if(bh){const H=bh.headers,cCode=H['KODE BARANG'],cName=H['URAIAN BARANG']??H['URAIAN']??H['DESCRIPTION']??H['URAIAN BARANG'],cSpec=H['SPESIFIKASI LAIN']??8,cQty=H['JUMLAH SATUAN'],cAmt=H['HARGA PENYERAHAN'],cBruto=H['BRUTO']??20,cNetto=H['NETTO']??19,cCifUsd=H['CIF'],cCifIdr=H['CIF RUPIAH'];for(let r=bh.row+1;r<bar.rows.length;r++){const row=bar.rows[r]||[],code=cleanCode(row[cCode]);if(!code)continue;const amt=toNumber(cAmt!==undefined?row[cAmt]:null),b=toNumber(row[cBruto]),n=toNumber(row[cNetto]),name=cleanText(cName!==undefined?row[cName]:''),sku=cleanText(row[cSpec]),qty=toNumber(cQty!==undefined?row[cQty]:null),cifUsd=toNumber(cCifUsd!==undefined?row[cCifUsd]:null),cifIdr=toNumber(cCifIdr!==undefined?row[cCifIdr]:null),cifValue=cifUsd!==null?cifUsd:(cifIdr!==null?cifIdr:null),cifCurrency=cifUsd!==null?'USD':(cifIdr!==null?'IDR':'');items.push({sequence:items.length+1,item_code:code,item_name:name,item_sku:sku,quantity:qty,price:{value:cifValue,currency:cifCurrency},prices:{USD:cifUsd,IDR:cifIdr},cif_usd:cifUsd,cif_idr:cifIdr,harga_penyerahan:amt,gross_weight:b,net_weight:n});gw+=b||0;nw+=n||0;}}}
  let packageType='',packageQty=0;if(kem){const kh=findHeader(kem.rows,['KODE KEMASAN','JUMLAH KEMASAN'],10)||findHeader(kem.rows,['KEMASAN','JUMLAH'],10);if(kh){const ct=kh.headers['KODE KEMASAN']??kh.headers['JENIS KEMASAN']??kh.headers['KEMASAN'],cq=kh.headers['JUMLAH KEMASAN']??kh.headers['JUMLAH']??kh.headers['QTY'];const types=new Set();for(let r=kh.row+1;r<kem.rows.length;r++){const row=kem.rows[r]||[],t=cleanText(row[ct]),q=toNumber(row[cq]);if(t&&q!==null&&!['KEMASAN','KODE KEMASAN'].includes(t.toUpperCase())){types.add(t);packageQty+=Math.trunc(q);}}packageType=[...types].join(', ');}}
  const totalCifUsd=items.some(x=>x.cif_usd!==null)?items.reduce((v,x)=>v+(x.cif_usd??0),0):null; const totalCifIdr=items.some(x=>x.cif_idr!==null)?items.reduce((v,x)=>v+(x.cif_idr??0),0):null;
  const cifCurrency=totalCifUsd!==null?'USD':'IDR';const totalCif=cifCurrency==='USD'?totalCifUsd:totalCifIdr;
  return {document_type:'draft_exim',company_sender:sender,company_receiver:receiver,entities,invoice_no:docs['380']||'',packing_list_no:docs['217']||'',surat_jalan:docs['640']||'',items,total_cif:totalCif,total_cif_currency:cifCurrency,total_cif_by_currency:{USD:totalCifUsd,IDR:totalCifIdr},total_gw:gw,total_nw:nw,package_type:packageType,package_quantity:packageQty};
}

