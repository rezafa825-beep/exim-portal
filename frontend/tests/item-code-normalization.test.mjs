import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

let vite;
after(async () => { if (vite) await vite.close(); });

test('CPMI regression: IU7412- 003 matches IU7412-003 across Invoice, PL and Draft', async () => {
  vite = await createServer({
    configFile: './vite.config.js',
    server: { middlewareMode: true },
    appType: 'custom'
  });
  const reader = await vite.ssrLoadModule('/src/core/excelReader.js');
  const checker = await vite.ssrLoadModule('/src/core/crosscheck.js');

  assert.equal(reader.normCode('IU7412- 003'), reader.normCode('IU7412-003'));
  assert.equal(reader.normCode('644476-\\n186'), reader.normCode('644476-186'));

  // Item codes and quantities transcribed from the three supplied CPMI workbooks.
  const rows = [
    ['IU7406-003', 240], ['IU7406-003', 960], ['IU7406-003', 480], ['IU7406-003', 240],
    ['IB4171-005', 780], ['IB4171-005', 2400],
    ['644476-186', 740], ['644476-186', 504], ['644476-186', 472],
    ['IU7412- 003', 360], ['IW6341-600', 342]
  ];
  const invoiceItems = rows.map(([item_code, quantity], i) => ({
    item_code, item_name: 'CPMI ITEM ' + (i + 1), quantity,
    price: { value: quantity / 10, currency: 'USD' },
    prices: { USD: quantity / 10 }
  }));
  const draftItems = rows.map(([item_code, quantity], i) => ({
    item_code, item_name: 'CPMI ITEM ' + (i + 1), quantity,
    price: { value: quantity / 10, currency: 'USD' },
    prices: { USD: quantity / 10 }
  }));
  const plItems = rows.map(([item_code, quantity], i) => ({
    item_code: i === 9 ? 'IU7412-003' : item_code,
    item_name: 'CPMI ITEM ' + (i + 1), quantity,
    gross_weight: 1, net_weight: 1
  }));

  const result = checker.crosscheck(
    {
      company_sender: 'PT CHINLI PLASTIC MATERIALS INDONESIA',
      company_receiver: 'PT SHOETOWN LIGUNG INDONESIA',
      invoice_no: 'CPMI-2026-01607', surat_jalan: 'CM-2026-02264',
      total_cif: 1758.62, total_cif_currency: 'USD',
      total_cif_by_currency: { USD: 1758.62 }, items: invoiceItems
    },
    {
      packing_list_no: 'CPMI-2026-01607', total_gw: 268.05, total_nw: 225.54,
      package_type: 'BOX', package_quantity: 25, items: plItems
    },
    {
      company_sender: 'PT CHINLI PLASTIC MATERIALS INDONESIA',
      company_receiver: 'PT SHOETOWN LIGUNG INDONESIA',
      invoice_no: 'CPMI-2026-01607', packing_list_no: 'CPMI-2026-01607',
      surat_jalan: 'CM-2026-02264', total_cif: 1758.62,
      total_cif_currency: 'USD', total_cif_by_currency: { USD: 1758.62 },
      total_gw: 268.05, total_nw: 225.54,
      package_type: 'BX', package_quantity: 25, items: draftItems
    },
    null,
    { currencyPreference: 'USD', customerName: 'PT. CHINLI PLASTIC MATERIALS INDONESIA' }
  );

  assert.equal(result.items.length, 11, 'No extra unmatched row should be appended');
  assert.equal(result.items[9].invoice_quantity, 360);
  assert.equal(result.items[9].pl_quantity, 360, 'PL 360 must attach to the matching IU7412 item');
  assert.equal(result.items[9].draft_quantity, 360);
  assert.equal(result.items[9].item_code_status, 'MATCH');
  assert.equal(result.items[9].quantity_status, 'MATCH');
  assert.equal(result.items[10].pl_quantity, 342);
  assert.equal(result.items[10].item_code_status, 'MATCH');
});
