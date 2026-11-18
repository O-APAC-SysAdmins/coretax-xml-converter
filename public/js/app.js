(function () {
  'use strict';

  const { FORMATS } = window.CoretaxFormats;
  const C = window.CoretaxConverter;
  const $ = (id) => document.getElementById(id);

  const LEVEL_LABEL = { error: 'Harus diperbaiki', warning: 'Perlu dicek', info: 'Catatan' };

  let current = FORMATS[0];
  let workbook = null;
  let lastFile = null;
  let result = null;
  let activeLevel = 'error';

  const rupiah = (n) => 'Rp ' + n.toLocaleString('id-ID', { maximumFractionDigits: 2 });

  function toast(msg) {
    const t = $('toast');
    t.textContent = msg;
    t.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => t.classList.remove('show'), 4000);
  }

  function esc(s) {
    return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  }

  function download(name, blob) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }

  function stamp() {
    const d = new Date();
    const p = (n) => String(n).padStart(2, '0');
    return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}`;
  }

  // ---------- langkah 1: pilih format ----------
  function renderFormats() {
    $('formatList').innerHTML = FORMATS.map((f) => `
      <button type="button" class="fmt" role="radio" data-id="${f.id}" aria-checked="${f.id === current.id}">
        <b>${esc(f.name)}</b><span>${esc(f.desc)}</span>
      </button>`).join('');
    $('tinLabel').textContent = current.tinLabel + ' (opsional)';
    $('helpMenu').innerHTML = `Buka menu <b>${esc(current.menu.replace(/ › Impor Data$/, ''))}</b>.`;
  }

  function selectFormat(id, silent) {
    const f = FORMATS.find((x) => x.id === id);
    if (!f || f === current) return;
    current = f;
    renderFormats();
    if (workbook && !silent) runConvert();
  }

  $('formatList').addEventListener('click', (e) => {
    const b = e.target.closest('.fmt');
    if (b) selectFormat(b.dataset.id);
  });

  $('btnTemplate').addEventListener('click', () => {
    const wb = C.buildTemplate(XLSX, current);
    XLSX.writeFile(wb, `Template_${current.fileName}.xlsx`);
    toast('Template sudah diunduh. Isi datanya, simpan, lalu pilih filenya di langkah 2.');
  });

  // ---------- langkah 2: baca file ----------
  const drop = $('drop');
  ['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', (e) => { if (e.dataTransfer.files[0]) loadFile(e.dataTransfer.files[0]); });
  drop.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); $('file').click(); } });
  $('file').addEventListener('change', (e) => { if (e.target.files[0]) loadFile(e.target.files[0]); e.target.value = ''; });
  $('tin').addEventListener('change', () => { if (workbook) runConvert(); });

  async function loadFile(file) {
    lastFile = file;
    $('fileName').textContent = file.name;
    try {
      const buf = await file.arrayBuffer();
      workbook = XLSX.read(buf, { type: 'array' });
    } catch (err) {
      workbook = null;
      showFatal('File tidak bisa dibuka. Pastikan filenya Excel (.xlsx) dan tidak dikunci password.');
      return;
    }
    const detected = C.detectFormat(XLSX, workbook, FORMATS);
    if (detected && detected !== current) {
      selectFormat(detected.id, true);
      toast(`Jenis dokumen otomatis diganti ke ${detected.name}, sesuai isi file.`);
    }
    runConvert();
  }

  // ---------- langkah 3: hasil ----------
  function runConvert() {
    result = C.convert(XLSX, workbook, current, { tin: $('tin').value.trim() });
    renderResult();
  }

  function showFatal(msg) {
    $('resultCard').hidden = false;
    $('banner').className = 'banner err';
    $('banner').innerHTML = esc(msg);
    $('stats').innerHTML = '';
    $('issuesBox').hidden = true;
    $('btnXml').disabled = true;
    $('btnIssues').hidden = true;
    $('dataTable').innerHTML = '';
    $('xmlPreview').textContent = '';
  }

  function computeStats(r) {
    const recs = r.records;
    const sum = (arr, fn) => arr.reduce((a, x) => a + (Number(fn(x)) || 0), 0);
    if (r.format.id === 'faktur') {
      const items = recs.flatMap((x) => x.details);
      return [
        ['Jumlah faktur', recs.length],
        ['Jumlah baris barang/jasa', items.length],
        ['Total DPP', rupiah(sum(items, (d) => d.data.TaxBase))],
        ['Total PPN', rupiah(sum(items, (d) => d.data.VAT))],
      ];
    }
    const d = (x) => x.data;
    const base = {
      bppu: (x) => d(x).TaxBase,
      bpmp: (x) => d(x).Gross,
      bp21: (x) => Number(d(x).Gross) * Number(d(x).Deemed || 100) / 100,
      bpnr: (x) => Number(d(x).GrossIncome) * Number(d(x).Deemed || 100) / 100,
    }[r.format.id];
    const shown = { bppu: (x) => d(x).TaxBase, bpnr: (x) => d(x).GrossIncome }[r.format.id] || ((x) => d(x).Gross);
    return [
      ['Jumlah bukti potong', recs.length],
      [r.format.id === 'bppu' ? 'Total DPP' : 'Total penghasilan bruto', rupiah(sum(recs, shown))],
      ['Perkiraan total PPh', rupiah(sum(recs, (x) => Number(base(x)) * Number(d(x).Rate) / 100))],
    ];
  }

  function renderResult() {
    const r = result;
    $('resultCard').hidden = false;
    const cnt = { error: 0, warning: 0, info: 0 };
    r.issues.forEach((i) => cnt[i.level]++);
    $('cntErr').textContent = cnt.error;
    $('cntWarn').textContent = cnt.warning;
    $('cntInfo').textContent = cnt.info;

    const banner = $('banner');
    if (cnt.error) {
      banner.className = 'banner err';
      banner.innerHTML = `❌ Ada ${cnt.error} data yang harus diperbaiki dulu sebelum XML bisa diunduh.
        <small>Di daftar bawah tertulis sheet, baris, dan kolom mana yang salah. Setelah diperbaiki, simpan file Excel-nya lalu pilih lagi filenya.</small>`;
    } else if (cnt.warning) {
      banner.className = 'banner warn';
      banner.innerHTML = `⚠️ XML sudah bisa diunduh, tapi ada ${cnt.warning} hal yang sebaiknya dicek dulu.
        <small>Ini tidak menghalangi unduhan, tapi bisa membuat data salah atau ditolak Coretax.</small>`;
    } else {
      banner.className = 'banner ok';
      banner.innerHTML = `✅ Semua data sudah benar. File XML siap diunduh lalu diimpor ke Coretax.
        <small>${esc(r.format.tinLabel)}: ${esc(r.tin)}</small>`;
    }

    $('stats').innerHTML = computeStats(r).map(([k, v]) => `<div class="stat"><div class="k">${esc(k)}</div><div class="v">${esc(v)}</div></div>`).join('');

    $('btnXml').disabled = cnt.error > 0 || !r.records.length;
    $('btnIssues').hidden = r.issues.length === 0;
    $('issuesBox').hidden = r.issues.length === 0;

    activeLevel = cnt.error ? 'error' : cnt.warning ? 'warning' : 'info';
    renderIssues();
    renderData();
    const xml = r.xml;
    $('xmlPreview').textContent = xml.length > 200000 ? xml.slice(0, 200000) + '\n… (sisanya tidak ditampilkan, tapi tetap ada di file yang diunduh)' : xml;
    $('resultCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function renderIssues() {
    document.querySelectorAll('.tab').forEach((t) => t.classList.toggle('active', t.dataset.level === activeLevel));
    const list = result.issues.filter((i) => i.level === activeLevel);
    $('issuesBody').innerHTML = list.length
      ? list.map((i) => `<tr class="lv-${i.level}"><td>${esc(i.sheet || '-')}</td><td>${i.row || '-'}</td><td>${esc(i.field || '-')}</td><td>${esc(i.msg)}</td></tr>`).join('')
      : '<tr><td colspan="4" class="muted">Tidak ada.</td></tr>';
  }

  document.querySelector('.tabs').addEventListener('click', (e) => {
    const t = e.target.closest('.tab');
    if (!t) return;
    activeLevel = t.dataset.level;
    renderIssues();
  });

  function renderData() {
    const r = result;
    const hf = r.format.header.fields.filter((f) => f.tag !== false || f.key === 'baris');
    const df = r.format.detail ? r.format.detail.fields.filter((f) => f.tag !== false) : [];
    const MAX = 300;
    let html = '<thead><tr><th>Baris Excel</th>' + hf.map((f) => `<th>${esc(f.label)}</th>`).join('') + '</tr></thead><tbody>';
    r.records.slice(0, MAX).forEach((rec) => {
      html += `<tr><td>${rec.row}</td>` + hf.map((f) => `<td>${esc(rec.data[f.key])}</td>`).join('') + '</tr>';
      if (df.length && rec.details.length) {
        html += `<tr class="sub-row"><td></td><td colspan="${hf.length}"><table><tr>${df.map((f) => `<th>${esc(f.label)}</th>`).join('')}</tr>` +
          rec.details.map((d) => '<tr>' + df.map((f) => `<td>${esc(d.data[f.key])}</td>`).join('') + '</tr>').join('') + '</table></td></tr>';
      }
    });
    if (r.records.length > MAX) html += `<tr><td colspan="${hf.length + 1}" class="muted">… ${r.records.length - MAX} baris lainnya tidak ditampilkan</td></tr>`;
    $('dataTable').innerHTML = html + '</tbody>';
  }

  $('btnXml').addEventListener('click', () => {
    if (!result || result.errors) return;
    const name = `${result.format.fileName}_${result.tin}_${stamp()}.xml`;
    download(name, new Blob([result.xml], { type: 'application/xml;charset=utf-8' }));
    toast(`File XML tersimpan: ${name} (cek folder Downloads)`);
  });

  $('btnIssues').addEventListener('click', () => {
    const rows = [['Status', 'Sheet', 'Baris', 'Kolom', 'Keterangan']].concat(
      result.issues.map((i) => [LEVEL_LABEL[i.level], i.sheet || '', i.row || '', i.field || '', i.msg]));
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [{ wch: 12 }, { wch: 14 }, { wch: 11 }, { wch: 24 }, { wch: 90 }];
    XLSX.utils.book_append_sheet(wb, ws, 'Perbaikan');
    const base = lastFile ? lastFile.name.replace(/\.[^.]+$/, '') : 'data';
    XLSX.writeFile(wb, `Daftar_Perbaikan_${base}.xlsx`);
  });

  renderFormats();
})();
