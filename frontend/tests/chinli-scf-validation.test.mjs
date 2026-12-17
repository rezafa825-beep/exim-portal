import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

let vite;
after(async () => { if (vite) await vite.close(); });

const makeRow = (headers, values) => {
  const row = Array(headers.length).fill('');
  for (const [key, value] of Object.entries(values)) row[headers.indexOf(key)] = value;
  return row;
};

test('Chinli Technology SCF EVA workbook: multi-row PL header, FOC note, and corrected 00496 document numbers', async () => {
  vite = await createServer({
    configFile: './vite.config.js',
    server: { middlewareMode: true },
    appType: 'custom'
  });
  const parsers = await vite.ssrLoadModule('/src/core/parsers.js');
  const checker = await vite.ssrLoadModule('/src/core/crosscheck.js');
  const customers = await vite.ssrLoadModule('/src/core/customers.js');
  const customer = customers.findCustomer('PT. CHINLI PLASTIC TECHNOLOGY INDONESIA');
  assert.ok(customer);

  const plRows = [
    ['PT. CHINLI PLASTIC MATERIALS INDONESIA'],
    ['Jl. Kudu Keras No. 08 Blok Maun Kel. Tenjomaya,'],
    ['Kec. Ciledug, Kab. Cirebon, Jawa Barat 45188'],
    ['PACKING LIST'],
    ['CONSIGNEE', '', 'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA', '', 'PACKING LIST NO: CPMI-2026-00496FOC'],
    ['', '', 'KAWASAN INDUSTRI MILENIUM'],
    ['NO', 'NO. PO', 'ITEM CODE', 'ITEM NAME', 'TOTAL QTY', 'KEMASAN', 'WEIGHT'],
    ['', '', '', '', 'SHEET', 'SHEET', 'GW', 'NW'],
    [1, 'CPTI-OTH-261215-10207', '32-5880002-0009', 'SCF EVA N-03 HD 25+-3 112cmX180cmX22mm color White', 15, 15, 21.75, 21.75],
    ['', '', '', '', 15, 15, 21.75, 21.75],
    ['', '', '', 'KET : FOC']
  ];
  // Replikasi posisi kolom Invoice asli: AMOUNT USD di W dan AMOUNT IDR di AD.
  const invoiceHeaders = Array(30).fill('');
  Object.assign(invoiceHeaders, {
    0:'NO',1:'QTY',2:'ITEM NAME',15:'REMARKS',17:'MATERIAL CODE CUSTOMER',
    18:'MATERIAL CODE CHINLI',19:'PO.NO',20:'SURAT JALAN',21:'U/PRICE',
    22:'AMOUNT',27:'KURS',28:'UNIT PRICE',29:'AMOUNT'
  });
  const invoiceItem = Array(30).fill('');
  Object.assign(invoiceItem, {
    0:1,1:15,2:'SCF EVA N-03 HD 25+-3 112cmX180cmX22mm color White',
    17:'32-5880002-0009',18:'32-5880002-0009',19:'CPTI-OTH-261215-10207',
    20:'CM-2026-02274',21:0.01,22:0.15
  });
  const invoiceIdrSummary = Array(30).fill('');
  Object.assign(invoiceIdrSummary,{27:17935,28:179.35,29:2690.25});
  const invRows = [
    ['PT. CHINLI PLASTIC MATERIALS INDONESIA'],
    ['Jl. Kudu Keras No. 08 Blok Maun Kel. Tenjomaya,'],
    ['INVOICE'],
    ['CONSIGNEE', '', 'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA'],
    ['INVOICE NO: CPMI-2026-00496FOC'],
    invoiceHeaders,
    invoiceItem,
    invoiceIdrSummary,
    makeRow(invoiceHeaders, {QTY:15,'ITEM NAME':'KET : FOC'})
  ];
  const sjRows = [
    ['PT. CHINLI PLASTIC MATERIALS INDONESIA'],
    ['SURAT JALAN'],
    ['CUSTOMER:', 'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA', '', '', '', '', '', '', '', 'CM-2026-02274'],
    ['PO #', 'ITEM CODE/MATERIAL CODE', 'SPEC', 'QTY', 'SATUAN', 'KEMASAN'],
    ['CPTI-OTH-261215-10207','32-5880002-0009','SCF EVA N-03 HD 25+-3 112cmX180cmX22mm color White',15,'SHEET','15 SHEET'],
    ['TOTAL','','',15]
  ];
  const invoiceWorkbook = {name:'01. SJ,INV,PL 00496FOC TECHNO (SCF EVA) 22MM 17-12-2026.xlsx',sheets:[
    {name:'PL ',rows:plRows},
    {name:'INV ',rows:invRows},
    {name:'SJ-',rows:sjRows}
  ]};

  const entHeaders = ['NOMOR AJU','SERI','KODE ENTITAS','KODE JENIS IDENTITAS','NOMOR IDENTITAS','NAMA ENTITAS','ALAMAT ENTITAS'];
  const docHeaders = ['NOMOR AJU','SERI','KODE DOKUMEN','NOMOR DOKUMEN','TANGGAL DOKUMEN'];
  const barHeaders = ['NOMOR AJU','SERI BARANG','HS','KODE BARANG','URAIAN','MEREK','TIPE','UKURAN','SPESIFIKASI LAIN','KODE SATUAN','JUMLAH SATUAN','KODE KEMASAN','JUMLAH KEMASAN','NETTO','BRUTO','CIF'];
  const draftWorkbook = {name:'01. Draf SCF 00496FOC TECHNO NEW (FOAM) 22MM 2119.xlsx',sheets:[
    {name:'ENTITAS',rows:[entHeaders,
      makeRow(entHeaders,{'KODE ENTITAS':'3','NAMA ENTITAS':'CHINLI PLASTIC MATERIALS INDONESIA'}),
      makeRow(entHeaders,{'KODE ENTITAS':'8','NAMA ENTITAS':'PT. CHINLI PLASTIC TECHNOLOGY INDONESIA'})
    ]},
    {name:'DOKUMEN',rows:[docHeaders,
      makeRow(docHeaders,{'KODE DOKUMEN':'640','NOMOR DOKUMEN':'CM-2026-02274'}),
      makeRow(docHeaders,{'KODE DOKUMEN':'217','NOMOR DOKUMEN':'CPMI-2026-00496FOC'}),
      makeRow(docHeaders,{'KODE DOKUMEN':'380','NOMOR DOKUMEN':'CPMI-2026-00496FOC'})
    ]},
    {name:'BARANG',rows:[barHeaders,
      makeRow(barHeaders,{'KODE BARANG':'32-5880002-0009','URAIAN':'SCF EVA N-03 HD 25+-3 112cmX180cmX22mm color White','KODE SATUAN':'ST','JUMLAH SATUAN':15,NETTO:21.75,BRUTO:21.75,CIF:0.15})
    ]},
    {name:'KEMASAN',rows:[['NOMOR AJU','SERI','KODE KEMASAN','JUMLAH KEMASAN'],['',1,'ST',15]]}
  ]};

  const invoice = parsers.parseInvoice(invoiceWorkbook, customer.mappings.invoice, 'INV ', 'USD');
  const packingList = parsers.parsePackingList(invoiceWorkbook, customer.mappings.packing_list, customer.row_rule, 'PL ');
  const suratJalan = parsers.parseSuratJalan(invoiceWorkbook, customer.mappings.surat_jalan || customer.mappings.invoice, 'SJ-');
  const draft = parsers.parseDraft(draftWorkbook);
  const result = checker.crosscheck(invoice, packingList, draft, suratJalan, {
    currencyPreference:'USD',
    customerName:customer.customer_name
  });

  assert.equal(invoice.invoice_no, 'CPMI-2026-00496FOC');
  assert.equal(packingList.packing_list_no, 'CPMI-2026-00496FOC');
  assert.equal(suratJalan.surat_jalan, 'CM-2026-02274');
  assert.equal(invoice.items.length, 1, 'KET: FOC note row must not become a second invoice item');
  assert.equal(packingList.items.length, 1, 'blank duplicate total row must not become a second PL item');
  assert.equal(invoice.items[0].item_code, '32-5880002-0009');
  assert.equal(packingList.items[0].item_code, '32-5880002-0009');
  assert.equal(invoice.items[0].quantity, 15);
  assert.equal(invoice.items[0].price.value, 0.15, 'USD AMOUNT must be read from column W, not duplicate IDR AMOUNT column AD');
  assert.equal(invoice.total_cif, 0.15, 'Invoice total CIF must preserve USD amount');
  assert.equal(invoice.total_cif_currency, 'USD');
  assert.equal(packingList.items[0].quantity, 15);
  assert.equal(packingList.total_gw, 21.75);
  assert.equal(packingList.total_nw, 21.75);
  assert.equal(packingList.package_type, 'SHEET');
  assert.equal(packingList.package_quantity, 15);
  assert.equal(result.checks.company, 'MATCH');
  assert.equal(result.checks.invoice_number, 'MATCH');
  assert.equal(result.checks.packing_list_number, 'MATCH');
  assert.equal(result.checks.surat_jalan, 'MATCH');
  assert.equal(result.checks.package, 'MATCH');
  assert.equal(result.checks.quantity, 'MATCH');
  assert.equal(result.checks.item_price, 'MATCH');
  assert.equal(result.checks.item_gw, 'MATCH');
  assert.equal(result.checks.item_nw, 'MATCH');
  assert.equal(result.overall_status, 'MATCH', JSON.stringify({checks:result.checks,mismatches:result.mismatches,notes:result.notes,invoice,packingList,draft,suratJalan}));
});
