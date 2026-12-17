import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

let vite;
after(async () => { if (vite) await vite.close(); });

const makeRow = (headers, values) => {
  const row = [];
  for (const [key, value] of Object.entries(values)) row[headers.indexOf(key)] = value;
  return row;
};

test('Chinli Technology SCRAP workbook: Invoice, PL and Draft cross-check correctly', async () => {
  vite = await createServer({
    configFile: './vite.config.js',
    server: { middlewareMode: true },
    appType: 'custom'
  });
  const parsers = await vite.ssrLoadModule('/src/core/parsers.js');
  const reader = await vite.ssrLoadModule('/src/core/excelReader.js');
  const checker = await vite.ssrLoadModule('/src/core/crosscheck.js');
  const customers = await vite.ssrLoadModule('/src/core/customers.js');
  const customer = customers.findCustomer('PT. CHINLI PLASTIC TECHNOLOGY INDONESIA');

  assert.ok(customer, 'Chinli Technology customer mapping must exist');

  const plRows = [
    ['PT. CHINLI PLASTIC MATERIALS INDONESIA'],
    ['Jl. Kudu Keras No. 08 Blok Maun Kel. Tenjomaya,'],
    ['Kec. Ciledug,Kab.Cirebon,Jawa Barat 45188'],
    ['Tel : 0231 8858888'],
    ['PACKING LIST'],
    ['CONSIGNEE', 'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA', null, 'PACKING LIST NO:', null, 'CPMI-2026-00486FOC'],
    [null, 'Jl. Millenium Raya Blok L3 No.1A'],
    [null, 'Kec. Panongan, Kab.Tangerang, Banten'],
    [null, 'Fax : 021-29698038'],
    ['NOTIFY PARTY'],
    [null, null, null, 'DESTINATION: Same as consignee'],
    [null, null, null, 'PAYMENT TERM: T/T 60 Days'],
    ['NO', 'MATERIAL CODE', 'ITEM NAME', 'QTY KG', 'TOTAL POLYBAG', 'TOTAL QTY (KGS)', 'WEIGHT'],
    [null, null, null, null, null, null, 'GW', 'NW'],
    [1, 'SCRAP', 'SISA BAHAN BAKU/SCRAP', 321.3, 21, 321.3, 323.4, 321.3, 2.1],
    [null, null, 'TOTAL', 321.3, null, null, 323.4, 321.3],
    [null, null, 'KET : FOC'],
    [null, null, 'TOTAL QUANTITY', null, 21, 321.3, 'GW', 323.4],
    [null, null, null, null, 'POLYBAG', 'KGS', 'NW', 321.3]
  ];
  const invHeaders = ['NO','QTY','MATERIAL CODE','ITEM NAME','ITEM  CODE','NO PO','SURAT JALAN','U/PRICE','AMOUNT','NW','KURS','U/PRICE','TOTAL AMOUNT'];
  const invRows = [
    ['PT. CHINLI PLASTIC MATERIALS INDONESIA'],
    ['Jl. Kudu Keras No. 08 Blok Maun Kel. Tenjomaya,'],
    ['Kec. Ciledug,Kab.Cirebon,Jawa Barat 45188'],
    ['Tel : 0231 8858888'],
    ['INVOICE'],
    ['CONSIGNEE',null,null,null,null,null,null,'INVOICE NO:','CPMI-2026-00486FOC'],
    [null,null,null,'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA'],
    [null,null,null,'Jl. Millenium Raya Blok L3 No.1A'],
    [null,null,null,'Kec. Panongan, Kab.Tangerang, Banten'],
    ['NOTIFY PARTY'],
    [null,null,null,null,null,null,null,'DESTINATION: Same as consignee'],
    [null,null,null,null,null,null,null,'PAYMENT TERM: T/T 60 Days'],
    invHeaders,
    makeRow(invHeaders, {NO:1,QTY:321.3,'MATERIAL CODE':'SCRAP','ITEM NAME':'SISA BAHAN BAKU/SCRAP','SURAT JALAN':'CM-2026-02240','U/PRICE':0.02,AMOUNT:6.426,NW:321.3,KURS:14746,'TOTAL AMOUNT':94757.796})
  ];
  const invoiceWorkbook = {name:'04. 17-12 INVOICE SCRAP KK00173.xlsx',sheets:[
    {name:'PL',rows:plRows},{name:'INV',rows:invRows},{name:'SJ',rows:[
      ['PT. CHINLI PLASTIC MATERIALS INDONESIA'],['SURAT JALAN'],
      ['CUSTOMER','PT. CHINLI PLASTIC TECHNOLOGY INDONESIA',null,null,null,'CM-2026-02240'],
      ['STYLE','KK00173'],
      ['PO #','ITEM CODE','MATERIAL CODE','SPEC','COLOR','QTY','UNIT','TOTAL PACKAGING'],
      [null,null,'SCRAP','SISA BAHAN BAKU/SCRAP',null,321.3,'KGS','21 POLYBAG']
    ]}
  ]};

  const headerEnt = ['NOMOR AJU','SERI','KODE ENTITAS','KODE JENIS IDENTITAS','NOMOR IDENTITAS','NAMA ENTITAS','ALAMAT ENTITAS','NIB ENTITAS'];
  const headerDocs = ['NOMOR AJU','SERI','KODE DOKUMEN','NOMOR DOKUMEN','TANGGAL DOKUMEN','KODE FASILITAS','KODE IJIN'];
  const headerBar = ['NOMOR AJU','SERI BARANG','HS','KODE BARANG','URAIAN','MEREK','TIPE','UKURAN','SPESIFIKASI LAIN','KODE SATUAN','JUMLAH SATUAN','KODE KEMASAN','JUMLAH KEMASAN','KODE DOKUMEN ASAL','KODE KANTOR ASAL','NOMOR DAFTAR ASAL','TANGGAL DAFTAR ASAL','NOMOR AJU ASAL','SERI BARANG ASAL','NETTO','BRUTO','VOLUME','SALDO AWAL','SALDO AKHIR','JUMLAH REALISASI','CIF','CIF RUPIAH','NDPBM','FOB','ASURANSI','FREIGHT','NILAI TAMBAH','DISKON','HARGA PENYERAHAN'];
  const draftWorkbook = {name:'04. DRAFT KK00173 2026 TECHNO + MONITORING SCRAP 2110.xlsx',sheets:[
    {name:'ENTITAS',rows:[headerEnt,
      makeRow(headerEnt,{'NOMOR AJU':'000027CHD85720261217002110',SERI:'3','KODE ENTITAS':'3','NAMA ENTITAS':'CHINLI PLASTIC MATERIALS INDONESIA'}),
      makeRow(headerEnt,{'NOMOR AJU':'000027CHD85720261217002110',SERI:'8','KODE ENTITAS':'8','NAMA ENTITAS':'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA'})
    ]},
    {name:'DOKUMEN',rows:[headerDocs,
      makeRow(headerDocs,{'KODE DOKUMEN':'380','NOMOR DOKUMEN':'CPMI-2026-00486FOC'}),
      makeRow(headerDocs,{'KODE DOKUMEN':'217','NOMOR DOKUMEN':'CPMI-2026-00486FOC'}),
      makeRow(headerDocs,{'KODE DOKUMEN':'315','NOMOR DOKUMEN':'00173/KK/CPTI/XI/2026'}),
      makeRow(headerDocs,{'KODE DOKUMEN':'640','NOMOR DOKUMEN':'CM-2026-02240'})
    ]},
    {name:'BARANG',rows:[headerBar,
      makeRow(headerBar,{'NOMOR AJU':'000027CHD85720261217002110','SERI BARANG':1,HS:39159010,'KODE BARANG':'SCRAP','URAIAN':'SISA BAHAN BAKU/SCRAP','KODE SATUAN':'KGM','JUMLAH SATUAN':321.3,NETTO:321.3,BRUTO:323.4,CIF:6.426,NDPBM:18397,'HARGA PENYERAHAN':118219.122})
    ]},
    {name:'KEMASAN',rows:[['NOMOR AJU','SERI','KODE KEMASAN','JUMLAH KEMASAN','MEREK'],['000027CHD85720261217002110',1,'BG',21,null]]}
  ]};

  const invoice = parsers.parseInvoice(invoiceWorkbook, customer.mappings.invoice, 'INV', 'USD');
  const packingList = parsers.parsePackingList(invoiceWorkbook, customer.mappings.packing_list, customer.row_rule, 'PL');
  const draft = parsers.parseDraft(draftWorkbook);
  const result = checker.crosscheck(invoice, packingList, draft, null, {
    currencyPreference:'USD',
    customerName:customer.customer_name
  });

  assert.equal(invoice.company_sender, 'PT. CHINLI PLASTIC MATERIALS INDONESIA');
  assert.equal(invoice.company_receiver, 'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA');
  assert.equal(draft.company_sender, 'CHINLI PLASTIC MATERIALS INDONESIA');
  assert.equal(draft.company_receiver, 'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA');
  assert.equal(result.checks.company, 'MATCH');
  assert.equal(invoice.invoice_no, 'CPMI-2026-00486FOC');
  assert.equal(invoice.surat_jalan, 'CM-2026-02240');
  assert.equal(packingList.packing_list_no, 'CPMI-2026-00486FOC');
  assert.equal(packingList.items.length, 1);
  assert.equal(packingList.items[0].item_code, 'SCRAP');
  assert.equal(packingList.items[0].quantity, 321.3);
  assert.equal(packingList.package_type, 'POLYBAG');
  assert.equal(packingList.package_quantity, 21);
  assert.equal(packingList.total_gw, 323.4);
  assert.equal(packingList.total_nw, 321.3);
  assert.equal(draft.items.length, 1);
  assert.equal(draft.items[0].cif_usd, 6.426);
  assert.equal(result.items.length, 1);
  assert.equal(result.items[0].quantity_status, 'MATCH');
  assert.equal(result.items[0].price_status, 'MATCH');
  assert.equal(result.items[0].gw_status, 'MATCH');
  assert.equal(result.items[0].nw_status, 'MATCH');
  assert.equal(result.checks.package, 'MATCH');
  assert.equal(result.overall_status, 'MATCH', JSON.stringify({checks:result.checks,mismatches:result.mismatches,notes:result.notes,invoice,packingList,draft}));
});
