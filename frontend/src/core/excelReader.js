import * as XLSX from 'xlsx';

export async function readExcelFile(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true, raw: true });
  return {
    name: file.name,
    workbook,
    sheets: workbook.SheetNames.map(name => ({ name, rows: XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, raw: true, defval: '' }) }))
  };
}

export function cleanText(value) {
  if (value === null || value === undefined) return '';
  return String(value).replace(/\s+/g, ' ').trim();
}

// Kode barang di Excel kadang tertulis dengan baris baru setelah tanda hubung (mis. "644475-" lalu "094").
// Baris baru itu digabung kembali tanpa spasi agar kode sama dengan Invoice/Draft. Kode lain tidak berubah.
export function cleanCode(value) {
  if (value === null || value === undefined) return '';
  return cleanText(String(value).replace(/-[ \t]*[\r\n]+[ \t]*/g, '-'));
}

export function normCompany(value) {
  return cleanText(value).toUpperCase().replace(/^PT\.?\s*/, '').trim();
}
// Kode barang sering memiliki spasi/line break internal akibat format sel Excel,
// misalnya "IU7412- 003" vs "IU7412-003". Untuk pencocokan kode, hilangkan
// seluruh whitespace tanpa mengubah tanda baca yang memang bagian dari kode.
export function normCode(value) { return cleanCode(value).replace(/\s+/g, '').toUpperCase(); }
// Normalisasi khusus untuk perbandingan nama barang; teks asli tetap disimpan/ditampilkan.
// cleanText menghapus spasi awal/akhir, merapatkan spasi berulang, dan mengubah newline/tab menjadi spasi.
// Pada dokumen CPMI, 'Open Cell' dan 'OpenCell' merujuk frasa material yang sama.
export function normName(value) {
  return cleanText(value)
    .toUpperCase()
    .replace(/\bOPEN\s+CELL\b/g, 'OPENCELL');
}

export function toNumber(value) {
  if (value === null || value === undefined || value === '') return null;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  let s = cleanText(value).replace(/\s/g, '');
  if (s.includes(',') && s.includes('.')) {
    s = s.lastIndexOf(',') > s.lastIndexOf('.') ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  } else if (s.includes(',')) {
    s = s.replace(',', '.');
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

export function findHeaderWithContinuation(rows, required = [], maxRows = 40, continuationRows = 2) {
  const wanted = required.map(x => cleanText(x).toUpperCase()).filter(Boolean);
  const headerTokens = new Set([
    ...wanted,
    'NO', 'NO.', 'ITEM NAME', 'ITEM CODE', 'MATERIAL CODE', 'STYLE', 'SKU',
    'QTY', 'QUANTITY', 'TOTAL QTY', 'TOTAL QTY (PAIRS)',
    'GW', 'GROSS WT', 'GROSS WEIGHT', 'NW', 'NET WT', 'NET WEIGHT',
    'WEIGHT', 'KEMASAN', 'PACKAGE', 'PACKAGE TYPE', 'SIZE', 'SIZES'
  ]);
  const isNumeric = value => /^-?\d+(?:[.,]\d+)?$/.test(cleanText(value));
  let best = { score: 0, row: -1, headers: {} };

  for (let r = 0; r < Math.min(rows.length, maxRows); r++) {
    const headers = {};
    const addRow = (row, target) => {
      (row || []).forEach((value, col) => {
        const key = cleanText(value).toUpperCase();
        if (key && target[key] === undefined) target[key] = col;
      });
    };

    addRow(rows[r], headers);
    const directHits = wanted.filter(key => headers[key] !== undefined).length;

    // Gabungkan hanya baris lanjutan yang jelas berisi label header.
    // Jangan memasukkan baris data pertama ke dalam daftar header.
    for (let offset = 1; offset <= continuationRows && r + offset < rows.length; offset++) {
      const row = rows[r + offset] || [];
      const values = row.map(v => cleanText(v).toUpperCase()).filter(Boolean);
      const markers = values.filter(v => headerTokens.has(v)).length;
      const textValues = values.filter(v => !isNumeric(v));
      const looksLikeContinuation = markers > 0 && markers >= Math.min(2, textValues.length);
      if (looksLikeContinuation) addRow(row, headers);
    }

    const mergedHits = wanted.filter(key => headers[key] !== undefined).length;
    // Prioritaskan baris yang benar-benar memuat label utama; kandidat satu baris di atas
    // tabel tidak boleh menang hanya karena jendela continuation mencakup header tabel.
    const score = mergedHits * 10 + directHits;
    if (score > best.score) best = { score, row: r, headers };
  }

  return best.row >= 0 ? best : null;
}
export function findHeader(rows, required = [], maxRows = 40) {
  const wanted = required.map(x => cleanText(x).toUpperCase()).filter(Boolean);
  let best = { score: 0, row: -1, headers: {} };
  for (let r = 0; r < Math.min(rows.length, maxRows); r++) {
    const headers = {};
    (rows[r] || []).forEach((v, c) => { const h = cleanText(v).toUpperCase(); if (h) headers[h] = c; });
    const score = wanted.filter(h => h in headers).length;
    if (score > best.score) best = { score, row: r, headers };
  }
  return best.row >= 0 ? best : null;
}


export function isHeaderLikeRow(row, headers = {}) {
  const values = (row || []).map(cleanText).filter(Boolean).map(v => v.toUpperCase());
  if (!values.length) return true;
  const headerSet = new Set(Object.keys(headers || {}).map(v => cleanText(v).toUpperCase()));
  const generic = new Set(['NO','NO.','ITEM NAME','MATERIAL CODE','ITEM CODE','PRODUCT CODE','SKU','STYLE','QTY','QUANTITY','UNIT','KEMASAN','GW','NW','GROSS WEIGHT','NET WEIGHT','WEIGHT','AMOUNT','AMOUNT (IDR)','SURAT JALAN']);
  // Angka murni (mis. jumlah per ukuran "4") tidak dihitung sebagai judul kolom,
  // supaya baris data tidak salah dibuang saat header memiliki baris ukuran (3, 4, 5, ...).
  const isNumeric = v => /^-?\d+(?:[.,]\d+)?$/.test(v);
  const hits = values.filter(v => !isNumeric(v) && (headerSet.has(v) || generic.has(v))).length;
  return hits >= 2;
}

export function resolveColumn(headers, mapping, field) {
  const target = mapping?.[field] || {};
  const candidates = [target.primary, ...(target.alternatives || [])].filter(Boolean);
  for (const candidate of candidates) {
    const key = cleanText(candidate).toUpperCase();
    if (headers[key] !== undefined) return headers[key];
  }
  for (const candidate of candidates) {
    const key = cleanText(candidate).toUpperCase();
    const qualified = Object.entries(headers).filter(([h]) => h.startsWith(key) && ['(', '-', ':', '/'].includes(h.slice(key.length).trimStart()[0]));
    if (qualified.length === 1) return qualified[0][1];
  }
  return null;
}

export function findInlineValue(rows, labels) {
  const wanted = labels.map(x => cleanText(x).toUpperCase());
  for (const row of rows.slice(0, 30)) {
    for (let i = 0; i < row.length; i++) {
      const raw = row[i] == null ? '' : String(row[i]);
      const normalized = cleanText(raw);
      const up = normalized.toUpperCase();
      for (const label of wanted) {
        if (!up.startsWith(label)) continue;
        const rest = normalized.slice(label.length).replace(/^\s*[:#-]?\s*/, '');
        const firstLine = rest.split(/\r?\n/)[0].trim();
        const bounded = firstLine.split(/\b(?:DATE|DUE DATE|PO\s*NO\.?|NO\.?\s*KONTRAK|TANGGAL KONTRAK)\s*:/i)[0].trim();
        const token = bounded.match(/[A-Z0-9][A-Z0-9._/-]{3,}/i)?.[0];
        if (token) return token.replace(/[,:;]+$/, '');
        // Some templates place the document number two columns after its label, with a blank cell in between.
        for (let cc = i + 1; cc < Math.min(row.length, i + 4); cc++) {
          const next = cleanText(row[cc]);
          if (!next || /^(DATE|DUE DATE|PO\s*NO\.?|DESTINATION|PAYMENT TERM)\s*:/i.test(next)) continue;
          return next.split(/\r?\n/)[0].trim();
        }
      }
    }
  }
  return '';
}

export function findInlineDate(rows) {
  for (const row of rows.slice(0, 30)) {
    for (const cell of row) {
      if (cell === null || cell === undefined) continue;
      const raw = String(cell);
      const match = raw.match(/(?:^|\n)\s*DATE\s*:\s*([^\r\n]+)/i);
      if (!match) continue;
      const date = match[1].split(/\bDUE DATE\s*:/i)[0].trim();
      if (date) return date;
    }
  }
  return '';
}

export function extractParties(rows) {
  let sender = '';
  for (const row of rows.slice(0, 8)) {
    for (const cell of row) {
      const v = String(cell ?? '').split(/\r?\n/).map(cleanText).find(Boolean) || '';
      if (/^(PT\.?|CV\.?|UD\s)/i.test(v)) { sender = v; break; }
    }
    if (sender) break;
  }

  let receiver = '';
  const labels = ['CONSIGNEE', 'SHIP TO'];
  outer: for (let r = 0; r < Math.min(rows.length, 20); r++) {
    for (let c = 0; c < (rows[r] || []).length; c++) {
      const v = cleanText(rows[r][c]).toUpperCase();
      if (!labels.some(label => v.startsWith(label) && !v.startsWith(label + ' ADDRESS'))) continue;

      const lines = String(rows[r][c] ?? '').split(/\r?\n/).map(cleanText).filter(Boolean);
      const inline = (lines[0] || '').replace(/^(CONSIGNEE|SHIP TO)\s*[:#-]?\s*/i, '').trim();
      if (inline) { receiver = inline; break outer; }
      if (lines[1]) { receiver = lines[1]; break outer; }

      // Beberapa format Invoice meletakkan nama consignee pada kolom lain
      // di baris berikutnya, bukan pada kolom yang sama dengan label.
      const nearby = [];
      for (let rr = r; rr <= Math.min(rows.length - 1, r + 2); rr++) {
        for (const cell of (rows[rr] || [])) {
          for (const line of String(cell ?? '').split(/\r?\n/).map(cleanText).filter(Boolean)) {
            const upper = line.toUpperCase();
            if (/^(CONSIGNEE|SHIP TO|INVOICE NO|PACKING LIST NO|DATE\s*:|DUE DATE|PO\s*NO|DESTINATION|PAYMENT TERM|NOTIFY PARTY)\b/i.test(upper)) continue;
            nearby.push(line);
          }
        }
      }
      const legalEntity = nearby.find(line => /^(PT\.?|CV\.?|UD\s)/i.test(line));
      if (legalEntity) { receiver = legalEntity; break outer; }

      // Fallback untuk dokumen yang tidak menuliskan awalan badan usaha.
      for (let cc = c + 1; cc < (rows[r] || []).length; cc++) {
        const candidate = cleanText(rows[r][cc]).split('\n')[0];
        if (candidate && !/^(INVOICE NO|PACKING LIST NO|DATE|DUE DATE|PO\s*NO|DESTINATION|PAYMENT TERM)/i.test(candidate)) {
          receiver = candidate; break;
        }
      }
      if (!receiver) {
        for (let rr = r + 1; rr <= Math.min(rows.length - 1, r + 2); rr++) {
          const below = String((rows[rr] || [])[c] ?? '').split(/\r?\n/).map(cleanText).find(Boolean);
          if (below) { receiver = below; break; }
        }
      }
      if (receiver) break outer;
    }
  }
  return { company_sender: sender, company_receiver: receiver };
}

export function detectSheetType(rows, sheetName = '') {
  const text = rows.slice(0, 60).flat().map(cleanText).filter(Boolean).join(' | ').toUpperCase();
  const scores = { draft_exim: 0, packing_list: 0, invoice: 0, surat_jalan: 0, unknown: 0 };
  const names = sheetName.toUpperCase();
  if (['ENTITAS', 'DOKUMEN', 'BARANG'].every(x => text.includes(x))) scores.draft_exim += 100;
  if (['ENTITAS', 'DOKUMEN', 'BARANG'].every(x => names.includes(x))) scores.draft_exim += 1000;
  if (text.includes('PACKING LIST')) scores.packing_list += 30;
  if (['GW', 'NW', 'KEMASAN'].every(x => text.includes(x))) scores.packing_list += 15;
  if (text.includes('INVOICE') && text.includes('AMOUNT')) scores.invoice += 30;
  if (text.includes('SURAT JALAN')) scores.surat_jalan += 30;
  if (text.includes('ITEM NAME') && text.includes('QTY')) { scores.invoice += 5; scores.packing_list += 5; }
  const best = Object.entries(scores).filter(([k]) => k !== 'unknown').sort((a,b) => b[1]-a[1])[0];
  return { type: best?.[1] > 0 ? best[0] : 'unknown', scores };
}

export function detectWorkbook(fileData) {
  const docs = [];
  const allNames = new Set(fileData.sheets.map(s => s.name.toUpperCase()));
  if (['ENTITAS','DOKUMEN','BARANG'].every(x => allNames.has(x))) docs.push({ sheetName: '__WORKBOOK__', type: 'draft_exim', score: 1000 });
  for (const sheet of fileData.sheets) {
    const d = detectSheetType(sheet.rows, sheet.name);
    if (d.type !== 'unknown') docs.push({ sheetName: sheet.name, type: d.type, score: Math.max(...Object.values(d.scores)) });
  }
  return docs;
}
