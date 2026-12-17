import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

let vite;
let parsePackingList;
let crosscheck;

test('Packing List parser reads multi-row header, preserves duplicate codes and flags blank quantity', async () => {
  vite = await createServer({
    configFile: './vite.config.js',
    server: { middlewareMode: true },
    appType: 'custom'
  });
  const parsers = await vite.ssrLoadModule('/src/core/parsers.js');
  const crosschecks = await vite.ssrLoadModule('/src/core/crosscheck.js');
  const reader = await vite.ssrLoadModule('/src/core/excelReader.js');
  parsePackingList = parsers.parsePackingList;
  crosscheck = crosschecks.crosscheck;

  const fileData = {
    sheets: [{
      name: 'Table 1',
      rows: [
        ['INVOICE NO: CPMI-2026-01607'],
        ['PACKING LIST'],
        [],
        ['NO', 'MODEL', 'NO. PO', 'BUCKET', 'LOT CODE', 'ITEM CODE', 'ITEM NAME', 'TOTAL QTY (PAIRS)', 'KEMASAN', 'WEIGHT'],
        ['', '', '', '', '', '', '', '', '', 'GW', 'NW'],
        [1, 'MODEL-A', 'PO-1', 'B1', 'LOT-01', 'IU7406-003', 'LINING KNIT MATTE MICRO', 240, 2, 1.25, 1.10],
        [2, 'MODEL-A', 'PO-1', 'B2', 'LOT-02', 'IU7406-003', 'LINING KNIT MATTE MICRO', 960, 4, 2.50, 2.20],
        [3, 'MODEL-B', 'PO-2', 'B1', 'LOT-03', '644476-\\n186', 'LINING KNIT BRUSHED', 740, 3, 1.80, 1.60],
        ['', '', '', '', '', 'IU7412-003', 'ROW WITHOUT QTY', null, null, null, null],
        ['TOTAL', '', '', '', '', '', '', 1940, 9, 5.55, 4.90]
      ]
    }]
  };
  const mapping = {
    PACKING_LIST_NO: { primary: 'INVOICE NO', alternatives: [] },
    ITEM_CODE: { primary: 'ITEM CODE', alternatives: ['STYLE'] },
    ITEM_NAME: { primary: 'ITEM NAME', alternatives: [] },
    QUANTITY: { primary: 'TOTAL QTY (PAIRS)', alternatives: ['TOTAL QTY', 'QTY'] },
    PACKAGE: { primary: 'KEMASAN', alternatives: ['PACKAGE'] },
    GROSS_WEIGHT: { primary: 'GW', alternatives: ['GROSS WEIGHT'] },
    NET_WEIGHT: { primary: 'NW', alternatives: ['NET WEIGHT'] }
  };

  console.log('HEADER_DEBUG', JSON.stringify(reader.findHeaderWithContinuation(fileData.sheets[0].rows, ['ITEM CODE', 'ITEM NAME', 'TOTAL QTY (PAIRS)', 'GW', 'NW', 'KEMASAN'], 40, 2)));
  const parsed = parsePackingList(fileData, mapping, { aggregation_labels: 'TOTAL;SUBTOTAL;GRAND TOTAL' }, 'Table 1');
  assert.equal(parsed.packing_list_no, 'CPMI-2026-01607');
  assert.equal(parsed.items.length, 4, JSON.stringify(parsed));
  assert.deepEqual(parsed.items.slice(0, 3).map(x => x.item_code), ['IU7406-003', 'IU7406-003', '644476-186']);
  assert.deepEqual(parsed.items.slice(0, 3).map(x => x.quantity), [240, 960, 740]);
  assert.equal(parsed.items[3].quantity, null);
  assert.equal(parsed.total_gw, 5.55);
  assert.equal(parsed.total_nw, 4.90);

  const invoiceItems = [
    { item_code: 'IU7406-003', item_name: 'LINING KNIT MATTE MICRO', quantity: 240 },
    { item_code: 'IU7406-003', item_name: 'LINING KNIT MATTE MICRO', quantity: 960 }
  ];
  const draftItems = [
    { item_code: 'IU7406-003', item_name: 'LINING KNIT MATTE MICRO', quantity: 240 },
    { item_code: 'IU7406-003', item_name: 'LINING KNIT MATTE MICRO', quantity: 960 }
  ];
  const result = crosscheck(
    { company_sender: 'PT A', company_receiver: 'PT B', invoice_no: 'INV', surat_jalan: 'SJ', total_cif: 10, total_cif_currency: 'USD', total_cif_by_currency: { USD: 10 }, items: invoiceItems },
    { packing_list_no: 'PL', total_gw: 0, total_nw: 0, package_type: 'CT', package_quantity: 0, items: parsed.items.slice(0, 2) },
    { company_sender: 'PT A', company_receiver: 'PT B', invoice_no: 'INV', packing_list_no: 'PL', surat_jalan: 'SJ', total_cif: 10, total_cif_currency: 'USD', total_cif_by_currency: { USD: 10 }, total_gw: 0, total_nw: 0, package_type: 'CT', package_quantity: 0, items: draftItems },
    null,
    { currencyPreference: 'USD' }
  );
  assert.deepEqual(result.items.map(x => x.pl_quantity), [240, 960]);
  assert.equal(result.checks.quantity, 'MATCH');
});

after(async () => {
  if (vite) await vite.close();
});
