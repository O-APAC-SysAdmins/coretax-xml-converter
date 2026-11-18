/*
 * Inti konversi XLSX -> XML Coretax. Tidak bergantung pada DOM, sehingga
 * bisa diuji di Node (lihat test/run.js). Butuh objek SheetJS (XLSX).
 */
(function (root) {
  'use strict';

  const SAMPLE_TIN = '0012345678901000';

  // ---------- util ----------
  const norm = (s) => String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');
  const isBlank = (v) => v == null || (typeof v === 'string' && v.trim() === '');
  const round2 = (n) => Math.round((n + Number.EPSILON) * 100) / 100;

  function fmtNum(n) {
    // maksimal 2 desimal, tanpa pemisah ribuan
    const r = round2(n);
    return Number.isInteger(r) ? String(r) : r.toFixed(2).replace(/0$/, '');
  }

  function xmlEscape(s) {
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;')
      // buang karakter kontrol yang tidak valid di XML 1.0
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  }

  const fieldNames = (f) => [f.label, f.key].concat(f.aliases || []).map(norm);

  function enumLookup(f) {
    if (!f._lookup) {
      const m = new Map();
      Object.entries(f.synonyms || {}).forEach(([k, v]) => m.set(norm(k), v));
      f.values.forEach((v) => m.set(norm(v), v)); // kode resmi menang
      f._lookup = m;
    }
    return f._lookup;
  }

  // ---------- parsing nilai ----------
  function validYMD(y, m, d) {
    const dt = new Date(Date.UTC(y, m - 1, d));
    return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
  }

  function parseDate(v) {
    if (v instanceof Date) {
      return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
    }
    if (typeof v === 'number') {
      if (v < 1 || v > 2958465) return null;
      return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
    }
    const s = String(v).trim();
    let m, y, mo, d;
    if ((m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ].*)?$/))) {
      [y, mo, d] = [+m[1], +m[2], +m[3]];
    } else if ((m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/))) {
      // format Indonesia: DD/MM/YYYY
      [d, mo, y] = [+m[1], +m[2], +m[3]];
    } else if (/^\d+(\.\d+)?$/.test(s)) {
      return parseDate(Number(s));
    } else {
      return null;
    }
    if (!validYMD(y, mo, d)) return null;
    return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }

  function parseNumber(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    let s = String(v).trim().replace(/^rp\.?\s*/i, '').replace(/\s/g, '').replace(/%$/, '');
    if (s === '') return null;
    const hasDot = s.includes('.');
    const hasComma = s.includes(',');
    if (hasDot && hasComma) {
      // pemisah yang paling kanan = desimal
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (hasComma) {
      s = /^-?\d{1,3}(,\d{3})+$/.test(s) ? s.replace(/,/g, '') : s.replace(',', '.');
    } else if (hasDot && (s.match(/\./g) || []).length > 1) {
      s = s.replace(/\./g, ''); // 1.000.000
    }
    if (!/^-?\d+(\.\d+)?$/.test(s)) return null;
    return Number(s);
  }

  /**
   * Ubah nilai sel mentah menjadi string siap tulis ke XML.
   * return { value, num, error, warning }
   */
  function parseValue(f, raw) {
    if (isBlank(raw)) return { value: '' };
    switch (f.type) {
      case 'date': {
        const d = parseDate(raw);
        return d ? { value: d } : { error: `tanggal tidak valid: "${raw}" (gunakan DD/MM/YYYY)` };
      }
      case 'decimal': {
        const n = parseNumber(raw);
        if (n == null) return { error: `bukan angka: "${raw}"` };
        if (n < 0) return { error: `tidak boleh negatif: ${raw}` };
        const warning = Math.abs(round2(n) - n) > 1e-9 ? `dibulatkan ke 2 desimal: ${n} → ${fmtNum(n)}` : undefined;
        return { value: fmtNum(n), num: n, warning };
      }
      case 'int': {
        const n = parseNumber(raw);
        if (n == null || !Number.isInteger(n)) return { error: `harus bilangan bulat: "${raw}"` };
        if (f.min != null && n < f.min) return { error: `minimal ${f.min}, terisi ${n}` };
        if (f.max != null && n > f.max) return { error: `maksimal ${f.max}, terisi ${n}` };
        return { value: String(n), num: n };
      }
      case 'digits': {
        let warning;
        let s;
        if (typeof raw === 'number') {
          if (!Number.isInteger(raw)) return { error: `harus berupa digit: ${raw}` };
          s = BigInt(Math.round(raw)).toString();
          if (s.length > 15) {
            const msg = 'kolom ini masih berformat angka di Excel, jadi digit terakhirnya bisa berubah (Excel cuma menyimpan 15 digit). Ubah format kolomnya jadi Text, lalu ketik ulang nomornya';
            if (f.len && f.len > 16) return { error: msg };
            warning = msg;
          }
          // angka kehilangan nol di depan -> kembalikan
          const target = f.len || f.pad;
          if (target && s.length < target) s = s.padStart(target, '0');
        } else {
          s = String(raw).trim().replace(/^'/, '').replace(/[\s.\-]/g, '');
          if (f.pad && /^\d+$/.test(s) && s.length < f.pad) s = s.padStart(f.pad, '0');
        }
        if (!/^\d+$/.test(s)) return { error: `hanya boleh berisi angka: "${raw}"` };
        if (f.len && s.length !== f.len) return { error: `harus ${f.len} digit, terisi ${s.length} digit (${s})`, value: s };
        if (f.values && !f.values.includes(s)) return { error: `nilai "${s}" tidak dikenal (pilihan: ${f.values.join(', ')})` };
        return { value: s, warning };
      }
      case 'enum': {
        const s = String(raw).trim();
        const hit = enumLookup(f).get(norm(s));
        if (!hit) {
          const list = f.values.length > 15 ? 'lihat sheet REF di template' : 'pilihan: ' + f.values.join(', ');
          return { error: `nilai "${s}" tidak dikenal (${list})` };
        }
        return { value: hit };
      }
      default: {
        const s = (raw instanceof Date ? parseDate(raw) : String(raw)).trim();
        if (f.pattern && !f.pattern.test(s)) return { error: `format tidak sesuai: "${s}"` };
        if (f.known && !f.known.includes(s)) return { value: s, warning: `kode "${s}" tidak ada di daftar kode DJP, coba dicek lagi` };
        return { value: s };
      }
    }
  }

  // ---------- membaca sheet ----------
  function findSheet(wb, def) {
    const names = [def.sheet].concat(def.sheetAliases || []).map(norm);
    for (const n of names) {
      const hit = wb.SheetNames.find((s) => norm(s) === n);
      if (hit) return hit;
    }
    return null;
  }

  function sheetToRows(XLSX, ws) {
    if (!ws || !ws['!ref']) return [];
    // mulai dari A1 agar nomor baris sama dengan nomor baris di Excel
    const range = XLSX.utils.decode_range(ws['!ref']);
    range.s.r = 0;
    range.s.c = 0;
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true, range });
  }

  function locateHeader(rows, fields) {
    let best = { score: 0, row: -1, map: null };
    const lookup = new Map();
    fields.forEach((f) => fieldNames(f).forEach((n) => { if (!lookup.has(n)) lookup.set(n, f); }));
    const limit = Math.min(rows.length, 20);
    for (let r = 0; r < limit; r++) {
      const map = new Map();
      const used = new Set();
      (rows[r] || []).forEach((cell, c) => {
        const f = lookup.get(norm(cell));
        if (f && !used.has(f)) { map.set(c, f); used.add(f); }
      });
      if (map.size > best.score) best = { score: map.size, row: r, map };
    }
    return best;
  }

  function findTin(rows, aliases, beforeRow) {
    const names = aliases.map(norm);
    for (let r = 0; r < Math.max(beforeRow, 0); r++) {
      const row = rows[r] || [];
      for (let c = 0; c < row.length; c++) {
        if (names.includes(norm(row[c]))) {
          for (let k = c + 1; k < row.length; k++) if (!isBlank(row[k])) return row[k];
        }
      }
    }
    return null;
  }

  function readTable(rows, def, issues, sheetName) {
    const hdr = locateHeader(rows, def.fields);
    if (hdr.score < 3) {
      issues.push({ level: 'error', sheet: sheetName, msg: 'Judul kolom tidak ditemukan. Pakai template dari tombol "Unduh Template Excel" atau template resmi DJP.' });
      return { headerRow: -1, records: [] };
    }
    const present = new Set(hdr.map.values());
    def.fields.forEach((f) => {
      if (!present.has(f) && f.required && f.def == null) {
        issues.push({ level: 'error', sheet: sheetName, msg: `Kolom wajib "${f.label}" tidak ada.` });
      }
    });
    const cols = [...hdr.map.keys()];

    const records = [];
    for (let r = hdr.row + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const firstCell = row.find((v) => !isBlank(v));
      if (firstCell !== undefined && String(firstCell).trim().toUpperCase() === 'END') break;
      // baris kosong = semua kolom yang dikenali kosong (kolom bantu/rumus DJP diabaikan)
      if (cols.every((c) => isBlank(row[c]))) continue;
      const rec = { sheet: sheetName, row: r + 1, data: {}, invalid: new Set() };
      def.fields.forEach((f) => { rec.data[f.key] = ''; });
      for (const [c, f] of hdr.map) {
        const res = parseValue(f, row[c]);
        const where = { sheet: sheetName, row: r + 1, field: f.label };
        if (res.error) { rec.invalid.add(f.key); issues.push({ level: 'error', ...where, msg: res.error }); }
        if (res.warning) issues.push({ level: 'warning', ...where, msg: res.warning });
        if (res.value != null) rec.data[f.key] = res.value;
      }
      records.push(rec);
    }
    return { headerRow: hdr.row, records };
  }

  function applyDefaults(rec, fields) {
    fields.forEach((f) => {
      if (rec.data[f.key] === '' && f.def != null && !rec.invalid.has(f.key)) rec.data[f.key] = f.def;
    });
  }

  function checkRequired(rec, fields, issues) {
    fields.forEach((f) => {
      if (f.required && rec.data[f.key] === '' && !rec.invalid.has(f.key)) {
        issues.push({ level: 'error', sheet: rec.sheet, row: rec.row, field: f.label, msg: 'wajib diisi' });
      }
    });
  }

  // ---------- aturan khusus per jenis dokumen ----------
  const labelOf = (fmt, key) => {
    const f = fmt.header.fields.concat(fmt.detail ? fmt.detail.fields : []).find((x) => x.key === key);
    return f ? f.label : key;
  };

  function makeHelpers(rec, fmt, issues) {
    const where = { sheet: rec.sheet, row: rec.row };
    return {
      d: rec.data,
      err: (key, msg) => { rec.invalid.add(key); issues.push({ level: 'error', ...where, field: labelOf(fmt, key), msg }); },
      warn: (key, msg) => issues.push({ level: 'warning', ...where, field: key ? labelOf(fmt, key) : undefined, msg }),
      info: (msg) => issues.push({ level: 'info', ...where, msg }),
      ok: (key) => !rec.invalid.has(key),
    };
  }

  // Tanggal pemotongan tidak boleh sebelum masa pajak (aturan DJP)
  function checkPeriod(h) {
    const { d } = h;
    if (!d.WithholdingDate || !d.TaxPeriodMonth || !d.TaxPeriodYear) return;
    const start = `${d.TaxPeriodYear}-${String(d.TaxPeriodMonth).padStart(2, '0')}-01`;
    if (d.WithholdingDate < start) {
      h.err('WithholdingDate', `${d.WithholdingDate} lebih awal dari masa pajak ${d.TaxPeriodMonth}/${d.TaxPeriodYear}`);
    }
  }

  function fillIdtku(h, key, base, label) {
    if (!h.d[key] && base && h.ok(key)) {
      h.d[key] = base + '000000';
      return label;
    }
    return null;
  }

  // "2" -> "TD.00502" untuk Keterangan Tambahan / Cap Fasilitas
  function normalizeTd(h, key, prefix, list) {
    const v = h.d[key];
    if (!v) return;
    if (/^\d{1,2}$/.test(v)) h.d[key] = `TD.${prefix}${v.padStart(2, '0')}`;
    else h.d[key] = v.toUpperCase().replace(/\s/g, '');
    if (!list.some((x) => x.code === h.d[key])) {
      h.err(key, `kode "${v}" tidak ada di referensi DJP untuk kode transaksi ini (lihat sheet REF)`);
    }
  }

  function makeRules(REFS) {
    const refRate = (list, code) => (list.find((x) => x.code === code) || {});
    return {
      faktur: {
        header(rec, ctx, issues, fmt) {
          const h = makeHelpers(rec, fmt, issues);
          const { d } = h;
          const auto = [fillIdtku(h, 'SellerIDTKU', ctx.tin, 'ID TKU Penjual')];
          if (d.BuyerDocument === 'TIN') {
            if (!d.BuyerTin && h.ok('BuyerTin')) h.err('BuyerTin', 'wajib diisi (16 digit) bila Jenis ID Pembeli = TIN');
            auto.push(fillIdtku(h, 'BuyerIDTKU', d.BuyerTin, 'ID TKU Pembeli'));
            if (d.BuyerIDTKU && d.BuyerIDTKU.length !== 22) h.err('BuyerIDTKU', `harus 22 digit, terisi ${d.BuyerIDTKU.length} digit`);
            if (!d.BuyerName || !d.BuyerAdress) h.info('Nama/Alamat Pembeli kosong: Coretax akan mengisinya otomatis dari data NPWP');
          } else if (d.BuyerDocument) {
            if (!d.BuyerTin) d.BuyerTin = '0000000000000000';
            else if (d.BuyerTin !== '0000000000000000') h.warn('BuyerTin', `untuk Jenis ID ${d.BuyerDocument}, DJP meminta diisi 0000000000000000`);
            if (!d.BuyerIDTKU) d.BuyerIDTKU = '000000';
            if (!d.BuyerDocumentNumber || d.BuyerDocumentNumber === '-') h.err('BuyerDocumentNumber', `wajib diisi nomor ${d.BuyerDocument} bila Jenis ID Pembeli bukan TIN`);
            if (!d.BuyerName && d.BuyerDocument !== 'Passport') h.err('BuyerName', `wajib diisi bila Jenis ID Pembeli = ${d.BuyerDocument}`);
            if (!d.BuyerAdress) h.err('BuyerAdress', `wajib diisi bila Jenis ID Pembeli = ${d.BuyerDocument}`);
          }
          if (d.TrxCode === '07' || d.TrxCode === '08') {
            const k = d.TrxCode;
            if (!d.AddInfo) h.err('AddInfo', `wajib diisi untuk kode transaksi ${k}`);
            else normalizeTd(h, 'AddInfo', '005', REFS.faktur['addInfo' + k]);
            if (!d.FacilityStamp) h.err('FacilityStamp', `wajib diisi untuk kode transaksi ${k}`);
            else normalizeTd(h, 'FacilityStamp', '011', REFS.faktur['facility' + k]);
          } else if (d.AddInfo || d.FacilityStamp) {
            h.warn(d.AddInfo ? 'AddInfo' : 'FacilityStamp', 'hanya dipakai untuk kode transaksi 07/08; pastikan memang perlu diisi');
          }
          if (d.BuyerEmail && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.BuyerEmail)) h.warn('BuyerEmail', `format email meragukan: ${d.BuyerEmail}`);
          const a = auto.filter(Boolean);
          if (a.length) h.info(`diisi otomatis: ${a.join(', ')}`);
        },
        detail(rec, parent, issues, fmt) {
          const h = makeHelpers(rec, fmt, issues);
          const { d } = h;
          const n = (k) => (d[k] === '' ? null : Number(d[k]));
          const auto = [];
          const trx = parent ? parent.data.TrxCode : '';
          if (n('Price') != null && n('Qty') != null && h.ok('TotalDiscount')) {
            const expected = round2(n('Price') * n('Qty') - (n('TotalDiscount') || 0));
            if (d.TaxBase === '' && h.ok('TaxBase')) { d.TaxBase = fmtNum(expected); auto.push('DPP'); }
            else if (d.TaxBase !== '' && Math.abs(n('TaxBase') - expected) > 1) {
              h.warn('TaxBase', `DPP ${d.TaxBase} ≠ Harga × Jumlah − Diskon (${fmtNum(expected)})`);
            }
          }
          if (d.TaxBase === '') {
            if (h.ok('Price') && h.ok('Qty') && h.ok('TaxBase')) h.err('TaxBase', 'wajib diisi');
            return;
          }
          if (d.OtherTaxBase === '' && h.ok('OtherTaxBase')) {
            d.OtherTaxBase = fmtNum(trx === '04' ? n('TaxBase') * 11 / 12 : n('TaxBase'));
            auto.push('DPP Nilai Lain');
          }
          if (d.OtherTaxBase === '') return;
          const vat = n('OtherTaxBase') * (n('VATRate') || 0) / 100;
          if (d.VAT === '' && h.ok('VAT')) { d.VAT = fmtNum(vat); auto.push('PPN'); }
          else if (['01', '04', '09'].includes(trx) && Math.abs(n('VAT') - vat) > 1) {
            h.warn('VAT', `PPN ${d.VAT} ≠ Tarif PPN × DPP Nilai Lain (${fmtNum(vat)}). Untuk kode ${trx}, DJP mewajibkan sesuai rumus`);
          }
          if (d.STLG === '' && h.ok('STLG')) {
            d.STLG = fmtNum(n('OtherTaxBase') * (n('STLGRate') || 0) / 100);
            if (n('STLGRate')) auto.push('PPnBM');
          }
          if (auto.length) h.info(`dihitung otomatis: ${auto.join(', ')}`);
        },
      },
      bppu: {
        header(rec, ctx, issues, fmt) {
          const h = makeHelpers(rec, fmt, issues);
          const { d } = h;
          const auto = [
            fillIdtku(h, 'IDPlaceOfBusinessActivity', ctx.tin, 'ID TKU Pemotong'),
            fillIdtku(h, 'IDPlaceOfBusinessActivityOfIncomeRecipient', d.CounterpartTin, 'ID TKU Penerima'),
          ];
          const ref = refRate(REFS.bppu.objects, d.TaxObjectCode);
          if (d.Rate === '' && h.ok('Rate')) {
            if (typeof ref.rate === 'number') { d.Rate = fmtNum(ref.rate); auto.push(`Tarif ${d.Rate}%`); }
            else h.err('Rate', 'wajib diisi');
          } else if (typeof ref.rate === 'number' && d.Rate !== '' && Number(d.Rate) !== ref.rate && d.TaxCertificate === 'N/A') {
            h.warn('Rate', `tarif ${d.Rate}% berbeda dengan tarif referensi ${ref.rate}% untuk ${d.TaxObjectCode}`);
          }
          if (d.GovTreasurerOpt === 'Direct' && !d.SP2DNumber) h.err('SP2DNumber', 'wajib diisi bila Opsi Pembayaran = Direct');
          checkPeriod(h);
          const a = auto.filter(Boolean);
          if (a.length) h.info(`diisi otomatis: ${a.join(', ')}`);
        },
      },
      bpmp: {
        header(rec, ctx, issues, fmt) {
          const h = makeHelpers(rec, fmt, issues);
          const { d } = h;
          const a = fillIdtku(h, 'IDPlaceOfBusinessActivity', ctx.tin, 'ID TKU Pemotong');
          if (d.CounterpartOpt === 'Foreign' && !d.CounterpartPassport) h.err('CounterpartPassport', 'wajib diisi untuk pegawai asing (Foreign)');
          if (d.CounterpartOpt === 'Resident' && !d.CounterpartTin && h.ok('CounterpartTin')) h.err('CounterpartTin', 'wajib diisi (NIK 16 digit) untuk pegawai Resident');
          checkPeriod(h);
          if (a) h.info(`diisi otomatis: ${a}`);
        },
      },
      bp21: {
        header(rec, ctx, issues, fmt) {
          const h = makeHelpers(rec, fmt, issues);
          const { d } = h;
          const auto = [
            fillIdtku(h, 'IDPlaceOfBusinessActivity', ctx.tin, 'ID TKU Pemotong'),
            fillIdtku(h, 'IDPlaceOfBusinessActivityOfIncomeRecipient', d.CounterpartTin, 'ID TKU Penerima'),
          ];
          const ref = refRate(REFS.bp21.objects, d.TaxObjectCode);
          if (d.Deemed === '' && h.ok('Deemed')) {
            if (typeof ref.deemed === 'number') { d.Deemed = fmtNum(ref.deemed); auto.push(`Deemed ${d.Deemed}%`); }
            else h.err('Deemed', 'wajib diisi');
          } else if (typeof ref.deemed === 'number' && d.Deemed !== '' && Number(d.Deemed) !== ref.deemed && d.TaxCertificate === 'N/A') {
            h.warn('Deemed', `deemed ${d.Deemed}% berbeda dengan referensi ${ref.deemed}% untuk ${d.TaxObjectCode}`);
          }
          if (d.Rate === '' && h.ok('Rate')) {
            if (typeof ref.rate === 'number') { d.Rate = fmtNum(ref.rate); auto.push(`Tarif ${d.Rate}%`); }
            else h.err('Rate', ref.rate ? `wajib diisi (kode ${d.TaxObjectCode} memakai tarif ${ref.rate})` : 'wajib diisi');
          }
          checkPeriod(h);
          const a = auto.filter(Boolean);
          if (a.length) h.info(`diisi otomatis: ${a.join(', ')}`);
        },
      },
      bpnr: {
        header(rec, ctx, issues, fmt) {
          const h = makeHelpers(rec, fmt, issues);
          const { d } = h;
          const auto = [fillIdtku(h, 'IDPlaceOfBusinessActivity', ctx.tin, 'ID TKU Pemotong')];
          // satu kode bisa punya beberapa pilihan deemed (mis. 27-100-06: 5/10/25)
          const refs = REFS.bpnr.objects.filter((x) => x.code === d.TaxObjectCode);
          const options = (k) => [...new Set(refs.map((x) => x[k]).filter((v) => typeof v === 'number'))];
          // DJP: hanya SKD (COD) dan fasilitas lainnya (ETC) yang boleh berbeda dari referensi
          const free = d.TaxCertificate === 'COD' || d.TaxCertificate === 'ETC';
          [['Deemed', 'deemed', 'Deemed'], ['Rate', 'rate', 'Tarif']].forEach(([key, k, name]) => {
            const opts = options(k);
            if (d[key] === '' && h.ok(key)) {
              if (opts.length === 1) { d[key] = fmtNum(opts[0]); auto.push(`${name} ${d[key]}%`); }
              else h.err(key, opts.length ? `wajib diisi (pilihan untuk ${d.TaxObjectCode}: ${opts.join(', ')})` : 'wajib diisi');
            } else if (d[key] !== '' && opts.length && !free && !opts.includes(Number(d[key]))) {
              h.warn(key, `${name.toLowerCase()} ${d[key]}% berbeda dengan referensi ${opts.join('/')}% untuk ${d.TaxObjectCode}. Tanpa fasilitas SKD/lainnya, Coretax bisa menolaknya`);
            }
          });
          // XSD: Penghasilan, Deemed, dan Tarif harus lebih dari 0
          ['GrossIncome', 'Deemed', 'Rate'].forEach((key) => {
            if (d[key] !== '' && h.ok(key) && Number(d[key]) <= 0) h.err(key, 'harus lebih dari 0');
          });
          if (d.TaxCertificate === 'COD' && !d.CounterpartReceiptNumber) h.err('CounterpartReceiptNumber', 'wajib diisi nomor tanda terima SKD bila Fasilitas = COD (SKD)');
          else if (d.TaxCertificate !== 'COD' && d.CounterpartReceiptNumber) h.warn('CounterpartReceiptNumber', 'hanya dipakai untuk Fasilitas COD (SKD); pastikan Fasilitas sudah benar');
          if (d.CounterpartCountry === 'IDN') h.warn('CounterpartCountry', 'BPNR untuk penerima luar negeri; negara IDN biasanya salah isi');
          if (d.GovTreasurerOpt === 'Direct' && !d.SP2DNumber) h.err('SP2DNumber', 'wajib diisi bila Opsi Pembayaran = Direct');
          checkPeriod(h);
          const a = auto.filter(Boolean);
          if (a.length) h.info(`diisi otomatis: ${a.join(', ')}`);
        },
      },
    };
  }

  // ---------- XML ----------
  function buildXml(format, tin, records) {
    const out = [];
    const ind = (n) => '\t'.repeat(n);
    const empty = format.emptyStyle === 'nil' ? (tag) => `<${tag} xsi:nil="true"/>` : (tag) => `<${tag}/>`;
    const el = (n, tag, val) => out.push(ind(n) + (val === '' || val == null ? empty(tag) : `<${tag}>${xmlEscape(val)}</${tag}>`));
    const attrs = Object.entries(format.rootAttrs || {}).map(([k, v]) => ` ${k}="${xmlEscape(v)}"`).join('');

    out.push('<?xml version="1.0" encoding="utf-8"?>');
    out.push(`<${format.root}${attrs}>`);
    el(1, 'TIN', tin);
    out.push(`${ind(1)}<${format.header.listTag}>`);
    for (const rec of records) {
      out.push(`${ind(2)}<${format.header.itemTag}>`);
      for (const f of format.header.fields) if (f.tag !== false) el(3, f.key, rec.data[f.key]);
      if (format.detail) {
        out.push(`${ind(3)}<${format.detail.listTag}>`);
        for (const det of rec.details) {
          out.push(`${ind(4)}<${format.detail.itemTag}>`);
          for (const f of format.detail.fields) if (f.tag !== false) el(5, f.key, det.data[f.key]);
          out.push(`${ind(4)}</${format.detail.itemTag}>`);
        }
        out.push(`${ind(3)}</${format.detail.listTag}>`);
      }
      out.push(`${ind(2)}</${format.header.itemTag}>`);
    }
    out.push(`${ind(1)}</${format.header.listTag}>`);
    out.push(`</${format.root}>`);
    return out.join('\n') + '\n';
  }

  // ---------- API utama ----------
  function detectFormat(XLSX, wb, formats) {
    let best = null;
    for (const fmt of formats) {
      let score = 0;
      let possible = 0;
      for (const def of [fmt.header, fmt.detail].filter(Boolean)) {
        const name = findSheet(wb, def);
        const ws = wb.Sheets[name || wb.SheetNames[0]];
        const hit = locateHeader(sheetToRows(XLSX, ws), def.fields).score;
        score += hit + (name ? 1 : 0);
        possible += def.fields.length + 1;
      }
      // utamakan format yang paling banyak kolomnya cocok, lalu yang paling "penuh"
      const s = score + score / possible;
      if (!best || s > best.s) best = { format: fmt, s, score };
    }
    return best && best.score >= 5 ? best.format : null;
  }

  function convert(XLSX, wb, format, opts = {}) {
    const issues = [];
    const REFS = opts.refs || ((typeof module !== 'undefined' && module.exports) ? require('./refs.js') : root.CoretaxRefs);
    const rules = makeRules(REFS)[format.id] || {};

    // sheet utama
    let hName = findSheet(wb, format.header);
    if (!hName) {
      if (format.detail) {
        issues.push({ level: 'error', msg: `Sheet "${format.header.sheet}" tidak ditemukan. Sheet yang ada: ${wb.SheetNames.join(', ')}` });
        return { format, issues, records: [], tin: '', errors: 1, xml: '' };
      }
      hName = wb.SheetNames[0];
    }
    const hRows = sheetToRows(XLSX, wb.Sheets[hName]);
    const head = readTable(hRows, format.header, issues, hName);

    // NPWP penjual/pemotong
    const tinRaw = !isBlank(opts.tin) ? opts.tin : findTin(hRows, format.tinAliases, head.headerRow);
    let tin = '';
    if (isBlank(tinRaw)) {
      issues.push({ level: 'error', msg: `${format.tinLabel} belum diisi. Isi di sel C1 sheet "${hName}", atau di Pengaturan tambahan.` });
    } else {
      const r = parseValue({ type: 'digits', len: 16 }, tinRaw);
      if (r.error) issues.push({ level: 'error', field: format.tinLabel, msg: r.error });
      if (r.warning) issues.push({ level: 'warning', field: format.tinLabel, msg: r.warning });
      tin = r.error ? '' : r.value;
    }
    const ctx = { tin };

    const records = head.records;
    records.forEach((rec) => {
      applyDefaults(rec, format.header.fields);
      checkRequired(rec, format.header.fields, issues);
      if (rules.header) rules.header(rec, ctx, issues, format);
      rec.details = [];
    });

    // sheet detail (faktur)
    if (format.detail) {
      const keyH = format.header.keyField;
      const keyD = format.detail.keyField;
      const byKey = new Map();
      records.forEach((rec) => {
        const k = rec.data[keyH];
        if (k === '') return;
        if (byKey.has(k)) issues.push({ level: 'error', sheet: rec.sheet, row: rec.row, field: 'Baris', msg: `nomor Baris ${k} dipakai lebih dari satu faktur` });
        else byKey.set(k, rec);
      });
      const dName = findSheet(wb, format.detail);
      if (!dName) {
        issues.push({ level: 'error', msg: `Sheet "${format.detail.sheet}" tidak ditemukan.` });
      } else {
        const det = readTable(sheetToRows(XLSX, wb.Sheets[dName]), format.detail, issues, dName);
        det.records.forEach((d) => {
          applyDefaults(d, format.detail.fields);
          checkRequired(d, format.detail.fields, issues);
          const parent = byKey.get(d.data[keyD]);
          if (parent) parent.details.push(d);
          else if (d.data[keyD] !== '') issues.push({ level: 'error', sheet: d.sheet, row: d.row, field: 'Baris', msg: `tidak ada faktur dengan Baris ${d.data[keyD]} di sheet ${hName}` });
          if (rules.detail) rules.detail(d, parent, issues, format);
        });
      }
      records.forEach((rec) => {
        if (!rec.details.length) issues.push({ level: 'error', sheet: rec.sheet, row: rec.row, msg: `faktur Baris ${rec.data[keyH]} tidak memiliki detail barang/jasa di sheet ${format.detail.sheet}` });
      });
    }

    if (!records.length && !issues.some((i) => i.level === 'error')) {
      issues.push({ level: 'error', sheet: hName, msg: 'Tidak ada baris data.' });
    }

    const errors = issues.filter((i) => i.level === 'error').length;
    return { format, tin, records, issues, errors, xml: buildXml(format, tin, records) };
  }

  // ---------- template ----------
  function buildTemplate(XLSX, format) {
    const wb = XLSX.utils.book_new();
    const defs = [format.header, format.detail].filter(Boolean);
    const TEXT_ROWS = 500;

    defs.forEach((def, idx) => {
      const hr = (def.templateHeaderRow || 3) - 1; // index 0-based
      const aoa = [];
      if (idx === 0) aoa.push([format.tinLabel, '', SAMPLE_TIN]);
      while (aoa.length < hr) aoa.push([]);
      aoa.push(def.fields.map((f) => f.label));
      aoa.push(def.fields.map((f) => f.sample || ''));
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      // kolom teks diformat Text agar nol di depan & digit panjang tidak hilang
      const setText = (addr, v) => { ws[addr] = { t: 's', v, z: '@' }; };
      if (idx === 0) setText('C1', SAMPLE_TIN);
      def.fields.forEach((f, c) => {
        if (!['digits', 'text', 'enum'].includes(f.type)) return;
        for (let r = hr + 1; r <= hr + TEXT_ROWS; r++) setText(XLSX.utils.encode_cell({ r, c }), r === hr + 1 ? (f.sample || '') : '');
      });
      ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: hr + TEXT_ROWS, c: def.fields.length - 1 } });
      ws['!cols'] = def.fields.map((f) => ({ wch: Math.max(12, f.label.length + 2) }));
      XLSX.utils.book_append_sheet(wb, ws, def.sheet);
    });

    // sheet petunjuk
    const guide = [['Petunjuk pengisian — ' + format.name], [],
      ['Sheet', 'Kolom', 'Wajib', 'Default', 'Keterangan']];
    defs.forEach((def) => def.fields.forEach((f) => {
      const vals = f.values && f.values.length <= 15 ? 'Pilihan: ' + f.values.join(', ') : '';
      guide.push([def.sheet, f.label, f.required ? 'Ya' : '', f.def || '', [f.hint || '', vals].filter(Boolean).join(' — ')]);
    }));
    guide.push([], ['Catatan:'],
      [`• ${format.tinLabel} (16 digit) diisi di sel C1 sheet ${defs[0].sheet}.`],
      ['• Kolom NPWP / NIK / ID TKU harus berformat Text agar nol di depan & digit ke-16 tidak hilang. Template ini sudah diatur begitu.'],
      ['• Tanggal boleh berupa tanggal Excel, DD/MM/YYYY, atau YYYY-MM-DD.'],
      ['• Baris contoh silakan diganti. Baris berisi "END" (opsional) menandai akhir data.'],
      ['• Daftar kode lengkap ada di sheet REF.']);
    const gws = XLSX.utils.aoa_to_sheet(guide);
    gws['!cols'] = [{ wch: 14 }, { wch: 28 }, { wch: 7 }, { wch: 10 }, { wch: 110 }];
    XLSX.utils.book_append_sheet(wb, gws, 'Petunjuk');

    // sheet referensi (tabel berdampingan)
    if (format.refSheets && format.refSheets.length) {
      const aoa = [];
      let col = 0;
      const widths = [];
      format.refSheets.forEach((t) => {
        const put = (r, c, v) => { (aoa[r] = aoa[r] || [])[c] = v; };
        put(0, col, t.title);
        t.cols.forEach((h, i) => put(1, col + i, h));
        t.rows.forEach((row, ri) => row.forEach((v, i) => put(ri + 2, col + i, v)));
        t.cols.forEach((h, i) => { widths[col + i] = { wch: i === 1 ? 50 : 14 }; });
        widths[col + t.cols.length] = { wch: 3 };
        col += t.cols.length + 1;
      });
      for (let r = 0; r < aoa.length; r++) aoa[r] = Array.from(aoa[r] || [], (v) => (v == null ? '' : v));
      const rws = XLSX.utils.aoa_to_sheet(aoa);
      rws['!cols'] = widths;
      XLSX.utils.book_append_sheet(wb, rws, 'REF');
    }
    return wb;
  }

  const api = { convert, detectFormat, buildTemplate, buildXml, parseValue, parseDate, parseNumber };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.CoretaxConverter = api;
})(typeof window !== 'undefined' ? window : globalThis);
