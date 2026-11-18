#!/usr/bin/env node
/*
 * Ambil daftar referensi (kode objek pajak, satuan ukur, kode negara, fasilitas, dll.)
 * dari file template/converter resmi DJP, lalu tulis ke public/js/refs.js.
 *
 * Unduh file dari https://www.pajak.go.id/en/node/112031 lalu jalankan:
 *
 *   node tools/extract-refs.js \
 *     --faktur "Sample Faktur PK Template v.1.6.1.xlsx" \
 *     --bppu   "BPPU Excel to XML v.3.xlsx" \
 *     --bpmp   "BPMP Excel to XML v.3.xlsx" \
 *     --bp21   "BP21 Excel to XML v.4.xlsx" \
 *     --bpnr   "BPNR Excel to XML v.2.xlsx"
 *
 * Argumen yang tidak diberikan tidak diperbarui: daftarnya diambil dari refs.js yang sudah ada.
 */
'use strict';
const fs = require('fs');
const path = require('path');
const XLSX = require(path.join(__dirname, '../public/js/vendor/xlsx.full.min.js'));

const args = {};
for (let i = 2; i < process.argv.length; i += 2) args[process.argv[i].replace(/^--/, '')] = process.argv[i + 1];
const KINDS = ['faktur', 'bppu', 'bpmp', 'bp21', 'bpnr'];
const unknown = Object.keys(args).filter((k) => !KINDS.includes(k));
if (unknown.length || !Object.keys(args).length) {
  console.error(`Pakai minimal satu dari: ${KINDS.map((k) => '--' + k).join(', ')}`);
  process.exit(1);
}
const dest = path.join(__dirname, '../public/js/refs.js');
const old = fs.existsSync(dest) ? require(dest) : { source: {} };

const read = (p) => XLSX.read(fs.readFileSync(p), { type: 'buffer' });
const rows = (wb, s) => {
  if (!wb.Sheets[s]) throw new Error(`sheet "${s}" tidak ada`);
  const ws = wb.Sheets[s];
  const range = XLSX.utils.decode_range(ws['!ref']);
  range.s.r = 0; range.s.c = 0;
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false, range })
    .map((r) => r.map((v) => String(v).replace(/\s+/g, ' ').trim()));
};
const num = (v) => (v === '' || isNaN(Number(v)) ? v : Number(v));

// Blok "judul -> daftar" di satu kolom (mis. "Kode Fasilitas" lalu baris-baris di bawahnya)
function blocks(rs, col) {
  const out = {};
  let cur = null;
  for (const r of rs) {
    const a = r[col] || '';
    const b = r[col + 1] || '';
    if (/^kode /i.test(a) || /^status ptkp$/i.test(a)) { cur = a; out[cur] = []; continue; }
    if (!a) { cur = null; continue; }
    if (cur) out[cur].push({ code: a, name: b });
  }
  return out;
}

const parsers = {};

parsers.faktur = (file) => {
  const fwb = read(file);
  const gen = rows(fwb, 'REF-General');
  const sections = {};
  let sec = null;
  for (const r of gen.slice(1)) {
    if (r[0] && !r[1]) { sec = r[0]; sections[sec] = []; continue; }
    if (sec && r[0]) sections[sec].push({ code: r[0], name: r[1].replace(/^\d{2} - /, '') });
  }
  const kt = rows(fwb, 'REF-KetTambahan').slice(3).filter((r) => r[0]);
  const cf = rows(fwb, 'REF-CapFasilitas').slice(3).filter((r) => r[0]);
  const strip = (s) => s.replace(/^\d+\s*-\s*/, '');
  const faktur = {
    trxCodes: sections['Kode Transaksi'],
    buyerDocs: sections['Jenis ID Pembeli'],
    units: sections['Satuan Ukur'],
    countries: rows(fwb, 'REF-KodeNegara').slice(2).filter((r) => /^[A-Z]{2,3}$/.test(r[0])).map((r) => ({ code: r[0], name: r[1] })),
    addInfo07: kt.map((r) => ({ code: r[0], name: strip(r[1]) })),
    addInfo08: kt.filter((r) => r[2]).map((r) => ({ code: r[0], name: strip(r[2]) })),
    facility07: cf.map((r) => ({ code: r[0], name: strip(r[1]) })),
    facility08: cf.filter((r) => r[2]).map((r) => ({ code: r[0], name: strip(r[2]) })),
  };
  return faktur;
};

parsers.bppu = (file) => {
  const pr = rows(read(file), 'REF');
  const pb = blocks(pr, 5);
  const bppu = {
    objects: pr.slice(1).filter((r) => /^\d{2}-\d{3}-\d{2}$/.test(r[0])).map((r) => ({ code: r[0], name: r[1], rate: num(r[2]) })),
    certificates: pb['Kode Fasilitas'],
    govOpts: pb['Kode Pembayaran IP'],
    documents: pb['Kode Dokumen'],
  };
  return bppu;
};

parsers.bpmp = (file) => {
  const mr = rows(read(file), 'REF');
  const col = (c) => mr.slice(1).map((r) => r[c]).filter(Boolean);
  const bpmp = {
    counterpartOpts: col(1),
    ptkp: col(2),
    certificates: col(3),
    objects: mr.slice(1).filter((r) => /^\d{2}-\d{3}-\d{2}$/.test(r[5])).map((r) => ({ code: r[5], name: r[6] })),
  };
  return bpmp;
};

parsers.bp21 = (file) => {
  const br = rows(read(file), 'REF');
  const bb = blocks(br, 6);
  const bp21 = {
    objects: br.slice(1).filter((r) => /^\d{2}-\d{3}-\d{2}$/.test(r[0])).map((r) => ({ code: r[0], name: r[1], deemed: num(r[2]), rate: num(r[3]) })),
    certificates: bb['Kode Fasilitas'],
    documents: bb['Kode Dokumen'],
    ptkp: (bb['Status PTKP'] || []).map((x) => x.code),
  };
  return bp21;
};

// BPNR: satu kode objek pajak bisa punya beberapa baris (mis. 27-100-06 deemed 5/10/25), semuanya disimpan
parsers.bpnr = (file) => {
  const nr = rows(read(file), 'REF');
  const nb = blocks(nr, 6);
  return {
    objects: nr.slice(1).filter((r) => /^\d{2}-\d{3}-\d{2}$/.test(r[0])).map((r) => ({ code: r[0], name: r[1], deemed: num(r[2]), rate: num(r[3]) })),
    certificates: nb['Kode Fasilitas'],
    govOpts: nb['Kode Pembayaran IP'],
    documents: nb['Kode Dokumen'],
    countries: nr.slice(1).filter((r) => /^[A-Z]{3}$/.test(r[9])).map((r) => ({ code: r[9], name: r[10] })),
  };
};

const refs = { source: { ...old.source }, extracted: new Date().toISOString().slice(0, 10) };
for (const k of KINDS) {
  if (args[k]) {
    refs[k] = parsers[k](args[k]);
    refs.source[k] = path.basename(args[k]);
  } else if (old[k]) {
    refs[k] = old[k];
    console.log(`${k}: tidak diperbarui (dipakai dari refs.js lama)`);
  } else {
    console.error(`--${k} wajib diisi: refs.js belum punya daftar ${k}`);
    process.exit(1);
  }
}
for (const k of KINDS.filter((x) => args[x])) {
  for (const [kk, vv] of Object.entries(refs[k])) {
    if (!vv || !vv.length) throw new Error(`daftar ${k}.${kk} kosong; struktur file DJP mungkin berubah`);
    console.log(`${k}.${kk}: ${vv.length}`);
  }
}

const out = `/* File ini DIBUAT OTOMATIS oleh tools/extract-refs.js dari template resmi DJP. Jangan diedit manual. */
(function (root) {
  const REFS = ${JSON.stringify(refs, null, 1)};
  if (typeof module !== 'undefined' && module.exports) module.exports = REFS;
  else root.CoretaxRefs = REFS;
})(typeof window !== 'undefined' ? window : globalThis);
`;
fs.writeFileSync(dest, out);
console.log('Tersimpan:', dest);
