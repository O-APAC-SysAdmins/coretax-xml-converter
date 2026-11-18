// Tes: node test/run.js
// Opsional: DJP_DIR=/folder/berisi/file-djp node test/run.js  (uji file Excel resmi DJP)
'use strict';
const fs = require('fs');
const path = require('path');
const assert = require('assert');
const XLSX = require(path.join(__dirname, '../public/js/vendor/xlsx.full.min.js'));
const { FORMATS } = require('../public/js/formats.js');
const C = require('../public/js/converter.js');

const roundtrip = (wb) => XLSX.read(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
const byId = (id) => FORMATS.find((f) => f.id === id);
const errorsOf = (r) => r.issues.filter((i) => i.level === 'error');
let pass = 0;
let fail = 0;
const ok = (name, fn) => {
  try { fn(); pass++; console.log('  ✓', name); } catch (e) { fail++; console.log('  ✗', name, '\n    ', e.message.split('\n').join('\n     ')); }
};

// ---- helper: XML resmi -> workbook (layout template kita) ----
const items = (xml, tag) => [...xml.matchAll(new RegExp(`<${tag}>([\\s\\S]*?)</${tag}>`, 'g'))].map((m) => m[1]);
const children = (inner) => {
  const o = {};
  for (const m of inner.matchAll(/<(\w+)(?:\s[^>]*)?(?:\/>|>([^<]*)<\/\1>)/g)) o[m[1]] = m[2] == null ? '' : m[2].replace(/&amp;/g, '&');
  return o;
};
function workbookFromXml(fmt, xml) {
  const tin = xml.match(/<TIN>(\d+)<\/TIN>/)[1];
  const wb = XLSX.utils.book_new();
  const H = fmt.header.fields;
  const recs = items(xml, fmt.header.itemTag);
  const hrows = [[fmt.tinLabel, '', tin], [], H.map((f) => f.label)];
  const drows = fmt.detail ? [fmt.detail.fields.map((f) => f.label)] : null;
  recs.forEach((inner, i) => {
    const o = children(inner.replace(new RegExp(`<${fmt.detail ? fmt.detail.listTag : 'x_'}>[\\s\\S]*`), ''));
    hrows.push(H.map((f) => (f.tag === false ? String(i + 1) : (o[f.key] || ''))));
    if (fmt.detail) {
      items(inner, fmt.detail.itemTag).forEach((di) => {
        const d = children(di);
        drows.push(fmt.detail.fields.map((f) => (f.tag === false ? String(i + 1) : (d[f.key] || ''))));
      });
    }
  });
  const text = (aoa) => { const ws = XLSX.utils.aoa_to_sheet(aoa); for (const k of Object.keys(ws)) if (k[0] !== '!') ws[k].t = 's', ws[k].v = String(ws[k].v); return ws; };
  XLSX.utils.book_append_sheet(wb, text(hrows), fmt.header.sheet);
  if (fmt.detail) XLSX.utils.book_append_sheet(wb, text(drows), fmt.detail.sheet);
  return wb;
}
const canon = (xml) => xml.replace(/<\?xml[^>]*\?>/, '').replace(/>\s+</g, '><').trim();

console.log('1. Sampel XML resmi DJP → Excel → XML (harus identik)');
for (const id of ['faktur', 'bppu', 'bpmp', 'bp21', 'bpnr']) {
  ok(`${id}: hasil identik dengan sampel resmi`, () => {
    const fmt = byId(id);
    const official = fs.readFileSync(path.join(__dirname, 'fixtures', id + '.xml'), 'utf8');
    const r = C.convert(XLSX, roundtrip(workbookFromXml(fmt, official)), fmt);
    assert.deepStrictEqual(errorsOf(r), []);
    const a = canon(r.xml);
    const b = canon(official);
    if (a !== b) {
      let i = 0;
      while (a[i] === b[i]) i++;
      throw new Error(`beda di posisi ${i}:\n hasil : …${a.slice(Math.max(0, i - 80), i + 80)}\n resmi : …${b.slice(Math.max(0, i - 80), i + 80)}`);
    }
  });
}

console.log('2. Template buatan tool');
for (const f of FORMATS) {
  ok(`${f.id}: contoh di template valid & jenis terdeteksi`, () => {
    const wb = roundtrip(C.buildTemplate(XLSX, f));
    assert.ok(wb.SheetNames.includes('REF') && wb.SheetNames.includes('Petunjuk'));
    assert.strictEqual(C.detectFormat(XLSX, wb, FORMATS).id, f.id);
    const r = C.convert(XLSX, wb, f);
    assert.deepStrictEqual(errorsOf(r), []);
    assert.strictEqual(r.records.length, 1);
    assert.ok(r.xml.includes('<TIN>0012345678901000</TIN>'));
  });
}

console.log('3. Faktur: beberapa faktur, hitung otomatis, input berantakan');
ok('grouping, auto-hitung, NPWP angka, tanggal serial & DD/MM/YYYY, sinonim', () => {
  const f = byId('faktur');
  const H = f.header.fields.map((x) => x.label);
  const D = f.detail.fields.map((x) => x.label);
  const row = (L, o) => L.map((l) => (l in o ? o[l] : ''));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    ['NPWP Penjual', '', 12345678901000], [], H,
    row(H, { 'Baris': 1, 'Tanggal Faktur': 46328, 'Kode Transaksi': 4, 'NPWP/NIK Pembeli': 98765432109000, 'Nama Pembeli': 'PT A & B <x>', 'Alamat Pembeli': 'Jl. 1', 'Referensi': 'INV-1' }),
    row(H, { 'Baris': 2, 'Tanggal Faktur': '15/01/2026', 'Kode Transaksi': '01', 'Jenis ID Pembeli': 'nik', 'Nomor Dokumen Pembeli': '3171234567890001', 'Nama Pembeli': 'Budi', 'Alamat Pembeli': 'Jl. 2', 'Negara Pembeli': 'Indonesia' }),
    row(H, { 'Baris': 3, 'Tanggal Faktur': '2026-01-20', 'Kode Transaksi': '07', 'Keterangan Tambahan': '2', 'Cap Fasilitas': 'td.01102', 'NPWP/NIK Pembeli': '0098765432109000' }),
    ['END'],
  ]), 'Faktur');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    D,
    row(D, { 'Baris': 1, 'Barang/Jasa': 'barang', 'Nama Barang/Jasa': 'X', 'Nama Satuan Ukur': 'Unit', 'Harga Satuan': 1000000, 'Jumlah Barang Jasa': 2 }),
    row(D, { 'Baris': 1, 'Barang/Jasa': 'B', 'Kode Barang Jasa': 0, 'Nama Barang/Jasa': 'Y', 'Nama Satuan Ukur': 'UM.0033', 'Harga Satuan': '1.500.000,50', 'Jumlah Barang Jasa': 1, 'Tarif PPnBM': 10 }),
    row(D, { 'Baris': 2, 'Barang/Jasa': 'A', 'Nama Barang/Jasa': 'Z', 'Nama Satuan Ukur': 'kilogram', 'Harga Satuan': 100, 'Jumlah Barang Jasa': 3 }),
    row(D, { 'Baris': 3, 'Barang/Jasa': 'A', 'Nama Barang/Jasa': 'W', 'Nama Satuan Ukur': 'Piece', 'Harga Satuan': 100, 'Jumlah Barang Jasa': 1 }),
  ]), 'DetailFaktur');
  const r = C.convert(XLSX, roundtrip(wb), f);
  assert.deepStrictEqual(errorsOf(r), []);
  assert.strictEqual(r.tin, '0012345678901000');
  const [a, b, c] = r.records;
  assert.strictEqual(a.details.length, 2);
  assert.strictEqual(a.data.TaxInvoiceDate, '2026-11-02');
  assert.strictEqual(a.data.TrxCode, '04');
  assert.strictEqual(a.data.BuyerTin, '0098765432109000');
  assert.strictEqual(a.data.BuyerIDTKU, '0098765432109000000000');
  assert.strictEqual(a.data.SellerIDTKU, '0012345678901000000000');
  const [d1, d2] = a.details.map((x) => x.data);
  assert.strictEqual(d1.Opt, 'A');
  assert.strictEqual(d1.Unit, 'UM.0018');
  assert.strictEqual(d1.TaxBase, '2000000');
  assert.strictEqual(d1.OtherTaxBase, '1833333.33');
  assert.strictEqual(d1.VAT, '220000');
  assert.strictEqual(d1.STLG, '0');
  assert.strictEqual(d2.Price, '1500000.5');
  assert.strictEqual(d2.Code, '000000');
  assert.strictEqual(d2.STLG, '137500.05');
  assert.strictEqual(b.data.TaxInvoiceDate, '2026-01-15');
  assert.strictEqual(b.data.BuyerDocument, 'National ID');
  assert.strictEqual(b.data.BuyerCountry, 'IDN');
  assert.strictEqual(b.data.BuyerTin, '0000000000000000');
  assert.strictEqual(b.data.BuyerIDTKU, '000000');
  assert.strictEqual(b.details[0].data.Unit, 'UM.0003');
  assert.strictEqual(b.details[0].data.OtherTaxBase, '300'); // bukan kode 04
  assert.strictEqual(c.data.AddInfo, 'TD.00502');
  assert.strictEqual(c.data.FacilityStamp, 'TD.01102');
  assert.ok(r.xml.includes('<BuyerName>PT A &amp; B &lt;x&gt;</BuyerName>'));
  assert.ok(r.xml.includes('<AddInfo/>'));
});

console.log('4. Deteksi kesalahan');
ok('Faktur: kesalahan umum terdeteksi, tanpa error dobel, nomor baris tepat', () => {
  const f = byId('faktur');
  const H = f.header.fields.map((x) => x.label);
  const D = f.detail.fields.map((x) => x.label);
  const row = (L, o) => L.map((l) => (l in o ? o[l] : ''));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    ['NPWP Penjual', '', '123'], [], H,
    row(H, { 'Baris': 1, 'Tanggal Faktur': '31/02/2026', 'Kode Transaksi': '99', 'NPWP/NIK Pembeli': '12' }),
    row(H, { 'Baris': 1, 'Tanggal Faktur': '2026-01-01', 'Kode Transaksi': '07', 'NPWP/NIK Pembeli': '0098765432109000', 'Keterangan Tambahan': '99' }),
    row(H, { 'Baris': 2, 'Tanggal Faktur': '2026-01-01', 'Kode Transaksi': '01', 'Jenis ID Pembeli': 'Passport' }),
  ]), 'Faktur');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([[], [], D,
    row(D, { 'Baris': 5, 'Barang/Jasa': 'C', 'Nama Barang/Jasa': 'Q', 'Nama Satuan Ukur': 'ember', 'Harga Satuan': 'abc', 'Jumlah Barang Jasa': 1 }),
  ]), 'DetailFaktur');
  const r = C.convert(XLSX, roundtrip(wb), f);
  const msgs = errorsOf(r).map((i) => `${i.row || ''} ${i.field || ''}: ${i.msg}`);
  const has = (s) => assert.ok(msgs.some((m) => m.includes(s)), 'tidak ada: ' + s + '\n' + msgs.join('\n'));
  has('NPWP Penjual: harus 16 digit');
  has('4 Tanggal Faktur: tanggal tidak valid');
  has('4 Kode Transaksi: nilai "99" tidak dikenal');
  has('4 NPWP/NIK Pembeli: harus 16 digit');
  has('5 Baris: nomor Baris 1 dipakai lebih dari satu faktur');
  has('5 Keterangan Tambahan: kode "99" tidak ada');
  has('5 Cap Fasilitas: wajib diisi untuk kode transaksi 07');
  has('6 Nomor Dokumen Pembeli: wajib diisi');
  has('6 Alamat Pembeli: wajib diisi');
  has('4 Barang/Jasa: nilai "C" tidak dikenal');
  has('4 Nama Satuan Ukur: nilai "ember" tidak dikenal');
  has('4 Harga Satuan: bukan angka');
  has('4 Baris: tidak ada faktur dengan Baris 5');
  has('tidak memiliki detail');
  assert.ok(!msgs.some((m) => /Tanggal Faktur: wajib|Kode Transaksi: wajib|Harga Satuan: wajib|DPP: wajib/.test(m)), 'error dobel:\n' + msgs.join('\n'));
  assert.ok(!msgs.some((m) => m.startsWith('6 Nama Pembeli')), 'Nama boleh kosong untuk Passport');
});

ok('Bupot: aturan khusus (tarif otomatis, SP2D, masa pajak, paspor, SKD)', () => {
  const run = (id, rows) => {
    const fmt = byId(id);
    const L = fmt.header.fields.map((x) => x.label);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['NPWP Pemotong', '', '0012345678901000'], [], L,
      ...rows.map((o) => L.map((l) => (l in o ? o[l] : ''))),
      L.map(() => ''), [...L.map(() => ''), '0', '0'], // baris kosong + kolom bantu rumus di kanan tabel
    ]), 'DATA');
    return C.convert(XLSX, roundtrip(wb), fmt);
  };
  const base = { 'Masa Pajak': 3, 'Tahun Pajak': 2026, 'NPWP': '0098765432109000', 'Kode Objek Pajak': '24-104-05', 'DPP': 1000000, 'Jenis Dok. Referensi': 'Surat Tagihan', 'Nomor Dok. Referensi': 'X1', 'Tanggal Dok. Referensi': '01/03/2026', 'Tanggal Pemotongan': '15/03/2026' };
  let r = run('bppu', [base, { ...base, 'Opsi Pembayaran (IP)': 'Direct', 'Tanggal Pemotongan': '28/02/2026' }]);
  let e = errorsOf(r).map((i) => `${i.row} ${i.field}: ${i.msg}`);
  assert.strictEqual(r.records.length, 2, 'baris kosong/kolom bantu harus diabaikan');
  assert.strictEqual(r.records[0].data.Rate, '2');
  assert.strictEqual(r.records[0].data.Document, 'CommercialInvoice');
  assert.ok(e.some((m) => m.startsWith('5 Nomor SP2D')), e.join('\n'));
  assert.ok(e.some((m) => m.startsWith('5 Tanggal Pemotongan') && m.includes('lebih awal')), e.join('\n'));
  assert.ok(r.xml.includes('<SP2DNumber xsi:nil="true"/>'));

  const bp = { 'Masa Pajak': 3, 'Tahun Pajak': 2026, 'Status Pegawai': 'WNA', 'Status': 'K/1', 'Posisi': 'Staff', 'Penghasilan Kotor': 10000000, 'Tarif': 2, 'Tgl Pemotongan': '31/03/2026' };
  r = run('bpmp', [bp]);
  e = errorsOf(r).map((i) => `${i.field}: ${i.msg}`);
  assert.ok(e.some((m) => m.startsWith('Nomor Passport')), e.join('\n'));
  assert.strictEqual(r.records[0].data.TaxObjectCode, '21-100-01');

  const b21 = { 'Masa Pajak': 3, 'Tahun Pajak': 2026, 'NPWP': '3171234567890001', 'Status PTKP': 'TK/0', 'Kode Objek Pajak': '21-100-07', 'Penghasilan': 10000000, 'Tarif': 5, 'Jenis Dok. Referensi': 'Kontrak', 'Nomor Dok. Referensi': 'K1', 'Tanggal Dok. Referensi': '01/03/2026', 'Tanggal Pemotongan': '31/03/2026' };
  r = run('bp21', [b21, { ...b21, 'Kode Objek Pajak': '21-100-35', 'Tarif': '' }]);
  e = errorsOf(r).map((i) => `${i.row} ${i.field}: ${i.msg}`);
  assert.strictEqual(r.records[0].data.Deemed, '50');
  assert.ok(e.some((m) => m.startsWith('5 Tarif') && m.includes('TER')), e.join('\n'));
  assert.strictEqual(e.length, 1, e.join('\n'));
  const nr = { 'Masa Pajak': 3, 'Tahun Pajak': 2026, 'NPWP/TIN': 'TIN-USA-01', 'Nama Penerima Penghasilan': 'Contoh Inc', 'Kode Negara': 'United States of America (the)', 'Alamat Penerima Penghasilan': 'Contoh St 1', 'Kode Objek Pajak': '27-104-01', 'Penghasilan': 10000000, 'Jenis Dok. Referensi': 'Surat Tagihan', 'Nomor Dok. Referensi': 'X1', 'Tanggal Dok. Referensi': '01/03/2026', 'Tanggal Pemotongan': '15/03/2026' };
  r = run('bpnr', [
    nr,
    { ...nr, 'Fasilitas': 'SKD', 'Tarif': 10 },
    { ...nr, 'Kode Objek Pajak': '27-100-06' },
    { ...nr, 'Tarif': 15, 'Kode Negara': 'IDN', 'Penghasilan': 0 },
  ]);
  e = errorsOf(r).map((i) => `${i.row} ${i.field}: ${i.msg}`);
  const w = r.issues.filter((i) => i.level === 'warning').map((i) => `${i.row} ${i.field}: ${i.msg}`);
  const [n1, n2] = r.records.map((x) => x.data);
  assert.strictEqual(n1.Deemed, '100');
  assert.strictEqual(n1.Rate, '20');
  assert.strictEqual(n1.CounterpartCountry, 'USA');
  assert.strictEqual(n1.Document, 'CommercialInvoice');
  assert.strictEqual(n1.IDPlaceOfBusinessActivity, '0012345678901000000000');
  assert.strictEqual(n2.TaxCertificate, 'COD');
  assert.ok(e.some((m) => m.startsWith('5 Nomor Fasilitas')), e.join('\n'));
  assert.ok(e.some((m) => m.startsWith('6 Deemed') && m.includes('5, 10, 25')), e.join('\n'));
  assert.ok(e.some((m) => m.startsWith('7 Penghasilan') && m.includes('lebih dari 0')), e.join('\n'));
  assert.strictEqual(e.length, 3, e.join('\n'));
  assert.ok(!w.some((m) => m.startsWith('5 Tarif')), 'tarif SKD boleh beda:\n' + w.join('\n'));
  assert.ok(w.some((m) => m.startsWith('7 Tarif')), w.join('\n'));
  assert.ok(w.some((m) => m.startsWith('7 Kode Negara')), w.join('\n'));
  assert.ok(r.xml.includes('<CounterpartDob xsi:nil="true"/>'));
});

if (process.env.DJP_DIR) {
  console.log('5. File Excel resmi DJP (' + process.env.DJP_DIR + ')');
  const files = fs.readdirSync(process.env.DJP_DIR).filter((n) => /\.xlsx$/i.test(n));
  const expect = [[/faktur pk/i, 'faktur'], [/^bppu/i, 'bppu'], [/^bpmp/i, 'bpmp'], [/^bp21/i, 'bp21'], [/^bpnr/i, 'bpnr']];
  for (const n of files) {
    const e = expect.find(([re]) => re.test(n));
    if (!e) continue;
    ok(`${n}: terdeteksi ${e[1]} & terbaca`, () => {
      const wb = XLSX.read(fs.readFileSync(path.join(process.env.DJP_DIR, n)), { type: 'buffer' });
      const fmt = C.detectFormat(XLSX, wb, FORMATS);
      assert.strictEqual(fmt && fmt.id, e[1]);
      const r = C.convert(XLSX, wb, fmt);
      const errs = errorsOf(r);
      console.log(`      ${r.records.length} baris, ${errs.length} error, ${r.issues.filter((i) => i.level === 'warning').length} peringatan`);
      errs.slice(0, 8).forEach((i) => console.log(`      - ${i.sheet || ''}:${i.row || ''} ${i.field || ''}: ${i.msg}`));
      assert.ok(r.records.length > 0);
    });
  }
}

console.log(`\n${pass} lulus, ${fail} gagal`);
process.exit(fail ? 1 : 0);
