import test, { after } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

let vite;
after(async () => { if (vite) await vite.close(); });

test('Invoice parser reads amount stored as text with USD prefix and still sums item amounts', async () => {
  vite = await createServer({
    configFile: './vite.config.js',
    server: { middlewareMode: true },
    appType: 'custom'
  });
  const parsers = await vite.ssrLoadModule('/src/core/parsers.js');
  const customers = await vite.ssrLoadModule('/src/core/customers.js');
  const customer = customers.findCustomer('PT. CHINLI PLASTIC TECHNOLOGY INDONESIA');
  assert.ok(customer);

  const rows = [
    ['INVOICE'],
    ['INVOICE NO', 'NO', 'QTY', 'ITEM NAME', 'MATERIAL CODE CUSTOMER', 'SURAT JALAN', 'AMOUNT'],
    ['CPMI-2026-01618', 1, 2717, 'ITEM 1', 'PSO30063', 'CM-2026-02286', 652.08],
    ['', 2, 1698, 'ITEM 2', 'PSO30064', 'CM-2026-02286', 407.52],
    ['', 3, 2978, 'ITEM 3', 'PSO30065', 'CM-2026-02286', 714.72],
    ['', 4, 304, 'ITEM 4', 'PSO30063', 'CM-2026-02286', 'USD          72.96'],
    ['', '', '', 'TOTAL', '', '', 1847.28]
  ];
  const workbook = { name: '03. CPMI-2026-01618 USD.xlsx', sheets: [{ name: 'Table 1', rows }] };

  const invoice = parsers.parseInvoice(workbook, customer.mappings.invoice, 'Table 1', 'USD');
  assert.equal(invoice.items.length, 4);
  assert.equal(invoice.items[3].price.value, 72.96);
  assert.equal(invoice.total_cif, 1847.28);
  assert.equal(invoice.total_cif_currency, 'USD');
});
