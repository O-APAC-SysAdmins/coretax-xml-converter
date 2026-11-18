/*
 * Definisi skema XML Coretax per jenis dokumen.
 *
 * Sumber: template & converter resmi DJP (https://www.pajak.go.id/en/node/112031)
 *   - Faktur PK : Sample Faktur PK Template v.1.6.1.xlsx + sampel XML v.1.4
 *   - BPPU      : BPPU Excel to XML v.3.xlsx (XSD tertanam) + bppu.xml
 *   - BPMP      : BPMP Excel to XML v.3.xlsx (XSD tertanam) + bpmp.xml
 *   - BP21      : BP21 Excel to XML v.4.xlsx (XSD tertanam) + bp21.xml
 *   - BPNR      : BPNR Excel to XML v.2.xlsx (XSD tertanam) + bpnr.xml
 * Daftar kode (satuan, negara, kode objek pajak, dst.) ada di js/refs.js.
 *
 * Setiap field:
 *   key      : nama tag XML (atau nama internal bila tag:false)
 *   tag      : false = tidak ditulis ke XML (mis. kolom "Baris")
 *   label    : judul kolom di template Excel (sama dengan template DJP)
 *   aliases  : judul kolom alternatif yang juga dikenali
 *   type     : text | digits | date | decimal | int | enum
 *   required : wajib diisi
 *   len/pad  : panjang tepat / pad nol kiri (digits)
 *   values   : nilai yang diizinkan (enum) ; synonyms: {teks: nilai}
 *   known    : daftar kode referensi DJP; nilai di luar daftar = peringatan
 *   def      : nilai default bila kosong
 *
 * Urutan field = urutan elemen di XML (sesuai XSD resmi). Jangan diubah.
 */
(function (root) {
  'use strict';

  const REFS = (typeof module !== 'undefined' && module.exports) ? require('./refs.js') : root.CoretaxRefs;
  const XSI = 'http://www.w3.org/2001/XMLSchema-instance';
  const codes = (list) => list.map((x) => (typeof x === 'string' ? x : x.code));
  const byName = (list) => Object.fromEntries(list.filter((x) => x.name).map((x) => [x.name, x.code]));
  const KOP = /^\d{2}-\d{3}-\d{2}$/;

  const DOC_SYNONYMS = Object.assign(byName(REFS.bppu.documents), {
    Faktur: 'TaxInvoice', Invoice: 'CommercialInvoice', Tagihan: 'CommercialInvoice',
    'Bukti Bayar': 'PaymentProof', Announchment: 'Announcement',
  });

  const FORMATS = [
    // ------------------------------------------------------------------ FAKTUR
    {
      id: 'faktur',
      name: 'Faktur Pajak Keluaran',
      desc: 'e-Faktur Pajak Keluaran (sheet Faktur + DetailFaktur).',
      menu: 'e-Faktur › Pajak Keluaran › Impor Data',
      root: 'TaxInvoiceBulk',
      rootAttrs: { 'xmlns:xsi': XSI, 'xsi:noNamespaceSchemaLocation': 'TaxInvoice.xsd' },
      emptyStyle: 'empty', // <Tag/>
      tinLabel: 'NPWP Penjual',
      tinAliases: ['NPWP Penjual', 'NPWP PKP'],
      fileName: 'Faktur_Keluaran',
      header: {
        sheet: 'Faktur',
        sheetAliases: ['Faktur'],
        templateHeaderRow: 3,
        listTag: 'ListOfTaxInvoice',
        itemTag: 'TaxInvoice',
        keyField: 'baris',
        fields: [
          { key: 'baris', tag: false, label: 'Baris', type: 'int', required: true, sample: '1', hint: 'Nomor urut faktur (1, 2, 3, ...). Dipakai untuk menghubungkan ke sheet DetailFaktur' },
          { key: 'TaxInvoiceDate', label: 'Tanggal Faktur', type: 'date', required: true, sample: '02/11/2026', hint: 'DD/MM/YYYY atau tanggal Excel' },
          { key: 'TaxInvoiceOpt', label: 'Jenis Faktur', type: 'enum', values: ['Normal'], def: 'Normal', sample: 'Normal', hint: 'Selalu Normal' },
          { key: 'TrxCode', label: 'Kode Transaksi', type: 'digits', pad: 2, required: true, values: codes(REFS.faktur.trxCodes), sample: '04', hint: 'Lihat sheet REF' },
          { key: 'AddInfo', label: 'Keterangan Tambahan', type: 'text', sample: '', hint: 'Wajib untuk kode transaksi 07/08 (kode TD.005xx, lihat sheet REF). Boleh diisi nomornya saja, mis. 2 = TD.00502' },
          { key: 'CustomDoc', label: 'Dokumen Pendukung', type: 'text', sample: '', hint: 'Nomor dokumen pendukung, mis. nomor aju SPPB, PJKEK#Nomor, PPKEK#Nomor' },
          { key: 'CustomDocMonthYear', label: 'Period Dok Pendukung', aliases: ['Periode Dok Pendukung'], type: 'digits', len: 6, sample: '', hint: 'MMYYYY dari tanggal dokumen pendukung, mis. 012025' },
          { key: 'RefDesc', label: 'Referensi', type: 'text', sample: 'INV/2026/0001', hint: 'Nomor invoice internal (opsional)' },
          { key: 'FacilityStamp', label: 'Cap Fasilitas', type: 'text', sample: '', hint: 'Wajib untuk kode transaksi 07/08 (kode TD.011xx, lihat sheet REF). Boleh diisi nomornya saja' },
          { key: 'SellerIDTKU', label: 'ID TKU Penjual', type: 'digits', len: 22, sample: '', hint: 'NITKU 22 digit. Kosongkan = NPWP Penjual + 000000' },
          { key: 'BuyerTin', label: 'NPWP/NIK Pembeli', aliases: ['NPWP Pembeli'], type: 'digits', len: 16, sample: '0098765432109000', hint: '16 digit. Isi 0000000000000000 (atau kosongkan) bila Jenis ID Pembeli bukan TIN' },
          { key: 'BuyerDocument', label: 'Jenis ID Pembeli', type: 'enum', values: codes(REFS.faktur.buyerDocs), synonyms: { NPWP: 'TIN', NIK: 'National ID', KTP: 'National ID', Paspor: 'Passport', Other: 'Other ID', Lainnya: 'Other ID', 'Dokumen Lainnya': 'Other ID' }, def: 'TIN', sample: 'TIN', hint: 'TIN (NPWP), National ID (NIK), Passport, Other ID' },
          { key: 'BuyerCountry', label: 'Negara Pembeli', type: 'enum', values: codes(REFS.faktur.countries), synonyms: byName(REFS.faktur.countries), def: 'IDN', sample: 'IDN', hint: 'Kode negara, mis. IDN. Lihat sheet REF' },
          { key: 'BuyerDocumentNumber', label: 'Nomor Dokumen Pembeli', type: 'text', sample: '-', hint: 'Untuk TIN isi - atau kosongkan; selain itu wajib nomor NIK/paspor/dokumen' },
          { key: 'BuyerName', label: 'Nama Pembeli', type: 'text', sample: 'PT Contoh Pembeli', hint: 'Untuk Jenis ID TIN/Passport boleh kosong (diisi otomatis oleh Coretax)' },
          { key: 'BuyerAdress', label: 'Alamat Pembeli', type: 'text', sample: 'Jl. Contoh No. 1, Jakarta', hint: 'Untuk Jenis ID TIN boleh kosong (diisi otomatis oleh Coretax)' },
          { key: 'BuyerEmail', label: 'Email Pembeli', type: 'text', sample: '' },
          { key: 'BuyerIDTKU', label: 'ID TKU Pembeli', type: 'digits', sample: '', hint: '22 digit untuk TIN; 000000 jika bukan TIN. Kosongkan = otomatis' },
        ],
      },
      detail: {
        sheet: 'DetailFaktur',
        sheetAliases: ['DetailFaktur', 'Detail Faktur'],
        templateHeaderRow: 1,
        listTag: 'ListOfGoodService',
        itemTag: 'GoodService',
        keyField: 'baris',
        fields: [
          { key: 'baris', tag: false, label: 'Baris', type: 'int', required: true, sample: '1', hint: 'Nomor Baris faktur induk di sheet Faktur' },
          { key: 'Opt', label: 'Barang/Jasa', type: 'enum', values: ['A', 'B'], synonyms: { Barang: 'A', Jasa: 'B' }, required: true, sample: 'A', hint: 'A = Barang, B = Jasa' },
          { key: 'Code', label: 'Kode Barang Jasa', type: 'digits', pad: 6, def: '000000', sample: '000000', hint: 'Kode HS/jasa 6 digit; 000000 bila tidak ada' },
          { key: 'Name', label: 'Nama Barang/Jasa', type: 'text', required: true, sample: 'Contoh Barang' },
          { key: 'Unit', label: 'Nama Satuan Ukur', type: 'enum', values: codes(REFS.faktur.units), synonyms: Object.assign(byName(REFS.faktur.units), { Pcs: 'UM.0021', Kg: 'UM.0003', Ltr: 'UM.0007', Box: 'UM.0022', Pc: 'UM.0021' }), required: true, sample: 'UM.0018', hint: 'Kode UM.00xx atau nama satuan (mis. Unit, Kilogram, Lainnya). Lihat sheet REF' },
          { key: 'Price', label: 'Harga Satuan', type: 'decimal', required: true, sample: '1000000' },
          { key: 'Qty', label: 'Jumlah Barang Jasa', type: 'decimal', required: true, sample: '1' },
          { key: 'TotalDiscount', label: 'Total Diskon', type: 'decimal', def: '0', sample: '0' },
          { key: 'TaxBase', label: 'DPP', type: 'decimal', sample: '1000000', hint: 'Kosongkan = Harga × Jumlah − Diskon' },
          { key: 'OtherTaxBase', label: 'DPP Nilai Lain', type: 'decimal', sample: '916666.67', hint: 'Kosongkan = 11/12 × DPP (kode 04) atau sama dengan DPP' },
          { key: 'VATRate', label: 'Tarif PPN', type: 'decimal', def: '12', sample: '12' },
          { key: 'VAT', label: 'PPN', type: 'decimal', sample: '110000', hint: 'Kosongkan = Tarif PPN × DPP Nilai Lain' },
          { key: 'STLGRate', label: 'Tarif PPnBM', type: 'decimal', def: '0', sample: '0' },
          { key: 'STLG', label: 'PPnBM', type: 'decimal', sample: '0', hint: 'Kosongkan = Tarif PPnBM × DPP Nilai Lain' },
        ],
      },
      refSheets: [
        { title: 'Kode Transaksi', cols: ['Kode', 'Keterangan'], rows: REFS.faktur.trxCodes.map((x) => [x.code, x.name]) },
        { title: 'Jenis ID Pembeli', cols: ['Kode', 'Keterangan'], rows: REFS.faktur.buyerDocs.map((x) => [x.code, x.name]) },
        { title: 'Satuan Ukur', cols: ['Kode', 'Nama'], rows: REFS.faktur.units.map((x) => [x.code, x.name]) },
        { title: 'Keterangan Tambahan (kode 07)', cols: ['Kode', 'Keterangan'], rows: REFS.faktur.addInfo07.map((x) => [x.code, x.name]) },
        { title: 'Keterangan Tambahan (kode 08)', cols: ['Kode', 'Keterangan'], rows: REFS.faktur.addInfo08.map((x) => [x.code, x.name]) },
        { title: 'Cap Fasilitas (kode 07)', cols: ['Kode', 'Keterangan'], rows: REFS.faktur.facility07.map((x) => [x.code, x.name]) },
        { title: 'Cap Fasilitas (kode 08)', cols: ['Kode', 'Keterangan'], rows: REFS.faktur.facility08.map((x) => [x.code, x.name]) },
        { title: 'Kode Negara', cols: ['Kode', 'Negara'], rows: REFS.faktur.countries.map((x) => [x.code, x.name]) },
      ],
    },

    // ------------------------------------------------------------------ BPPU
    {
      id: 'bppu',
      name: 'Bupot Unifikasi (BPPU)',
      desc: 'Bukti Potong/Pungut PPh Pasal 4(2), 15, 22, 23.',
      menu: 'eBupot › BPPU › Impor Data',
      root: 'BpuBulk',
      rootAttrs: { 'xmlns:xsi': XSI },
      emptyStyle: 'nil', // <Tag xsi:nil="true"/>
      tinLabel: 'NPWP Pemotong',
      tinAliases: ['NPWP Pemotong', 'NPWP Pemungut'],
      fileName: 'BPPU',
      header: {
        sheet: 'DATA',
        sheetAliases: ['DATA'],
        templateHeaderRow: 3,
        listTag: 'ListOfBpu',
        itemTag: 'Bpu',
        fields: [
          { key: 'TaxPeriodMonth', label: 'Masa Pajak', type: 'int', required: true, min: 1, max: 12, sample: '11' },
          { key: 'TaxPeriodYear', label: 'Tahun Pajak', type: 'int', required: true, min: 2024, max: 2100, sample: '2026' },
          { key: 'CounterpartTin', label: 'NPWP', aliases: ['NPWP/NIK'], type: 'digits', len: 16, required: true, sample: '0098765432109000', hint: 'NPWP/NIK penerima penghasilan (16 digit)' },
          { key: 'IDPlaceOfBusinessActivityOfIncomeRecipient', label: 'ID TKU Penerima Penghasilan', type: 'digits', len: 22, sample: '', hint: 'Kosongkan = NPWP + 000000' },
          { key: 'TaxCertificate', label: 'Fasilitas', type: 'enum', values: codes(REFS.bppu.certificates), synonyms: Object.assign(byName(REFS.bppu.certificates), { 'Tanpa Fasilitas': 'N/A', '-': 'N/A', SKB: 'TaxExAr23' }), def: 'N/A', sample: 'N/A', hint: 'N/A = tanpa fasilitas. Lihat sheet REF' },
          { key: 'TaxObjectCode', label: 'Kode Objek Pajak', type: 'text', required: true, pattern: KOP, known: codes(REFS.bppu.objects), sample: '24-104-14', hint: 'Format 99-999-99. Lihat sheet REF' },
          { key: 'TaxBase', label: 'DPP', type: 'decimal', required: true, sample: '1000000' },
          { key: 'Rate', label: 'Tarif', type: 'decimal', sample: '2', hint: 'Persen. Kosongkan = tarif sesuai Kode Objek Pajak' },
          { key: 'Document', label: 'Jenis Dok. Referensi', aliases: ['Jenis Dokumen Referensi'], type: 'enum', values: codes(REFS.bppu.documents), synonyms: DOC_SYNONYMS, required: true, sample: 'CommercialInvoice', hint: 'mis. CommercialInvoice (tagihan), TaxInvoice (faktur pajak), Contract, PaymentProof. Lihat sheet REF' },
          { key: 'DocumentNumber', label: 'Nomor Dok. Referensi', aliases: ['Nomor Dokumen Referensi'], type: 'text', required: true, sample: 'INV/2026/0001' },
          { key: 'DocumentDate', label: 'Tanggal Dok. Referensi', aliases: ['Tanggal Dokumen Referensi'], type: 'date', required: true, sample: '02/11/2026' },
          { key: 'IDPlaceOfBusinessActivity', label: 'ID TKU Pemotong', type: 'digits', len: 22, sample: '', hint: 'Kosongkan = NPWP Pemotong + 000000' },
          { key: 'GovTreasurerOpt', label: 'Opsi Pembayaran (IP)', aliases: ['Opsi Pembayaran'], type: 'enum', values: codes(REFS.bppu.govOpts), synonyms: byName(REFS.bppu.govOpts), def: 'N/A', sample: 'N/A', hint: 'Khusus instansi pemerintah (Imprest/Direct); selain itu N/A' },
          { key: 'SP2DNumber', label: 'Nomor SP2D (IP)', aliases: ['Nomor SP2D'], type: 'text', sample: '', hint: 'Wajib bila Opsi Pembayaran = Direct' },
          { key: 'WithholdingDate', label: 'Tanggal Pemotongan', type: 'date', required: true, sample: '02/11/2026', hint: 'Tidak boleh sebelum masa/tahun pajak' },
        ],
      },
      refSheets: [
        { title: 'Kode Objek Pajak', cols: ['Kode', 'Nama Objek Pajak', 'Tarif (%)'], rows: REFS.bppu.objects.map((x) => [x.code, x.name, x.rate]) },
        { title: 'Fasilitas', cols: ['Kode', 'Nama'], rows: REFS.bppu.certificates.map((x) => [x.code, x.name]) },
        { title: 'Jenis Dokumen Referensi', cols: ['Kode', 'Nama'], rows: REFS.bppu.documents.map((x) => [x.code, x.name]) },
        { title: 'Opsi Pembayaran (IP)', cols: ['Kode', 'Nama'], rows: REFS.bppu.govOpts.map((x) => [x.code, x.name]) },
      ],
    },

    // ------------------------------------------------------------------ BPMP
    {
      id: 'bpmp',
      name: 'Bupot PPh 21 Pegawai Tetap (BPMP)',
      desc: 'Bukti Potong PPh 21 bulanan pegawai tetap & pensiunan.',
      menu: 'eBupot › BPMP › Impor Data',
      root: 'MmPayrollBulk',
      rootAttrs: { 'xmlns:xsi': XSI },
      emptyStyle: 'nil',
      tinLabel: 'NPWP Pemotong',
      tinAliases: ['NPWP Pemotong'],
      fileName: 'BPMP',
      header: {
        sheet: 'DATA',
        sheetAliases: ['DATA'],
        templateHeaderRow: 3,
        listTag: 'ListOfMmPayroll',
        itemTag: 'MmPayroll',
        fields: [
          { key: 'TaxPeriodMonth', label: 'Masa Pajak', type: 'int', required: true, min: 1, max: 12, sample: '11' },
          { key: 'TaxPeriodYear', label: 'Tahun Pajak', type: 'int', required: true, min: 2024, max: 2100, sample: '2026' },
          { key: 'CounterpartOpt', label: 'Status Pegawai', type: 'enum', values: codes(REFS.bpmp.counterpartOpts), synonyms: { WNI: 'Resident', WNA: 'Foreign', Asing: 'Foreign', 'Dalam Negeri': 'Resident' }, def: 'Resident', sample: 'Resident', hint: 'Resident (WNI) atau Foreign (WNA)' },
          { key: 'CounterpartPassport', label: 'Nomor Passport', aliases: ['Nomor Paspor'], type: 'text', sample: '', hint: 'Wajib bila Status Pegawai = Foreign' },
          { key: 'CounterpartTin', label: 'NPWP/NIK/TIN', aliases: ['NIK', 'NPWP/NIK'], type: 'digits', len: 16, sample: '3171234567890001', hint: 'NIK pegawai (16 digit)' },
          { key: 'StatusTaxExemption', label: 'Status', aliases: ['Status PTKP', 'PTKP'], type: 'enum', values: REFS.bpmp.ptkp, required: true, sample: 'K/1', hint: REFS.bpmp.ptkp.join(', ') },
          { key: 'Position', label: 'Posisi', aliases: ['Jabatan'], type: 'text', required: true, sample: 'Staff' },
          { key: 'TaxCertificate', label: 'Sertifikat/Fasilitas', aliases: ['Fasilitas'], type: 'enum', values: REFS.bpmp.certificates, synonyms: { 'Tanpa Fasilitas': 'N/A', '-': 'N/A' }, def: 'N/A', sample: 'N/A', hint: REFS.bpmp.certificates.join(', ') },
          { key: 'TaxObjectCode', label: 'Kode Objek Pajak', type: 'text', required: true, pattern: KOP, known: codes(REFS.bpmp.objects), def: '21-100-01', sample: '21-100-01', hint: 'Default 21-100-01 (pegawai tetap). Lihat sheet REF' },
          { key: 'Gross', label: 'Penghasilan Kotor', aliases: ['Penghasilan Bruto', 'Bruto'], type: 'decimal', required: true, sample: '10000000' },
          { key: 'Rate', label: 'Tarif', aliases: ['Tarif TER'], type: 'decimal', required: true, sample: '2', hint: 'Tarif efektif (TER) dalam persen' },
          { key: 'IDPlaceOfBusinessActivity', label: 'ID TKU', aliases: ['ID TKU Pemotong'], type: 'digits', len: 22, sample: '', hint: 'ID TKU pemotong. Kosongkan = NPWP Pemotong + 000000' },
          { key: 'WithholdingDate', label: 'Tgl Pemotongan', aliases: ['Tanggal Pemotongan'], type: 'date', required: true, sample: '30/11/2026', hint: 'Tidak boleh sebelum masa/tahun pajak' },
        ],
      },
      refSheets: [
        { title: 'Kode Objek Pajak', cols: ['Kode', 'Nama Objek Pajak'], rows: REFS.bpmp.objects.map((x) => [x.code, x.name]) },
        { title: 'Status PTKP', cols: ['Kode'], rows: REFS.bpmp.ptkp.map((x) => [x]) },
        { title: 'Fasilitas', cols: ['Kode'], rows: REFS.bpmp.certificates.map((x) => [x]) },
      ],
    },

    // ------------------------------------------------------------------ BP21
    {
      id: 'bp21',
      name: 'Bupot PPh 21 Bukan Pegawai Tetap (BP21)',
      desc: 'Bukti Potong PPh 21 selain pegawai tetap: tenaga ahli, honorarium, pegawai tidak tetap, pesangon, dll.',
      menu: 'eBupot › BP21 › Impor Data',
      root: 'Bp21Bulk',
      rootAttrs: { 'xmlns:xsi': XSI },
      emptyStyle: 'nil',
      tinLabel: 'NPWP Pemotong',
      tinAliases: ['NPWP Pemotong'],
      fileName: 'BP21',
      header: {
        sheet: 'DATA',
        sheetAliases: ['DATA'],
        templateHeaderRow: 3,
        listTag: 'ListOfBp21',
        itemTag: 'Bp21',
        fields: [
          { key: 'TaxPeriodMonth', label: 'Masa Pajak', type: 'int', required: true, min: 1, max: 12, sample: '11' },
          { key: 'TaxPeriodYear', label: 'Tahun Pajak', type: 'int', required: true, min: 2024, max: 2100, sample: '2026' },
          { key: 'CounterpartTin', label: 'NPWP', aliases: ['NPWP/NIK', 'NIK'], type: 'digits', len: 16, required: true, sample: '3171234567890001', hint: 'NIK/NPWP penerima penghasilan (16 digit)' },
          { key: 'IDPlaceOfBusinessActivityOfIncomeRecipient', label: 'ID TKU Penerima Penghasilan', type: 'digits', len: 22, sample: '', hint: 'Kosongkan = NPWP + 000000' },
          { key: 'StatusTaxExemption', label: 'Status PTKP', aliases: ['PTKP'], type: 'enum', values: REFS.bp21.ptkp, required: true, sample: 'TK/0', hint: REFS.bp21.ptkp.join(', ') },
          { key: 'TaxCertificate', label: 'Fasilitas', type: 'enum', values: codes(REFS.bp21.certificates), synonyms: Object.assign(byName(REFS.bp21.certificates), { 'Tanpa Fasilitas': 'N/A', '-': 'N/A', SKB: 'TaxExAr21' }), def: 'N/A', sample: 'N/A', hint: 'Lihat sheet REF' },
          { key: 'TaxObjectCode', label: 'Kode Objek Pajak', type: 'text', required: true, pattern: KOP, known: codes(REFS.bp21.objects), sample: '21-100-07', hint: 'Lihat sheet REF' },
          { key: 'Gross', label: 'Penghasilan', aliases: ['Penghasilan Bruto', 'Penghasilan Kotor'], type: 'decimal', required: true, sample: '10000000' },
          { key: 'Deemed', label: 'Deemed', aliases: ['Norma'], type: 'decimal', sample: '50', hint: 'Persentase norma (50/100). Kosongkan = sesuai Kode Objek Pajak' },
          { key: 'Rate', label: 'Tarif', type: 'decimal', sample: '5', hint: 'Persen (TER/Pasal 17/harian). Kosongkan hanya bila tarif di REF berupa angka tetap' },
          { key: 'Document', label: 'Jenis Dok. Referensi', aliases: ['Jenis Dokumen Referensi'], type: 'enum', values: codes(REFS.bp21.documents), synonyms: DOC_SYNONYMS, required: true, sample: 'CommercialInvoice', hint: 'Lihat sheet REF' },
          { key: 'DocumentNumber', label: 'Nomor Dok. Referensi', aliases: ['Nomor Dokumen Referensi'], type: 'text', required: true, sample: 'INV/2026/0001' },
          { key: 'DocumentDate', label: 'Tanggal Dok. Referensi', aliases: ['Tanggal Dokumen Referensi'], type: 'date', required: true, sample: '02/11/2026' },
          { key: 'IDPlaceOfBusinessActivity', label: 'ID TKU Pemotong', type: 'digits', len: 22, sample: '', hint: 'Kosongkan = NPWP Pemotong + 000000' },
          { key: 'WithholdingDate', label: 'Tanggal Pemotongan', type: 'date', required: true, sample: '02/11/2026', hint: 'Tidak boleh sebelum masa/tahun pajak' },
        ],
      },
      refSheets: [
        { title: 'Kode Objek Pajak', cols: ['Kode', 'Nama Objek Pajak', 'Deemed (%)', 'Tarif'], rows: REFS.bp21.objects.map((x) => [x.code, x.name, x.deemed, x.rate]) },
        { title: 'Fasilitas', cols: ['Kode', 'Nama'], rows: REFS.bp21.certificates.map((x) => [x.code, x.name]) },
        { title: 'Jenis Dokumen Referensi', cols: ['Kode', 'Nama'], rows: REFS.bp21.documents.map((x) => [x.code, x.name]) },
        { title: 'Status PTKP', cols: ['Kode'], rows: REFS.bp21.ptkp.map((x) => [x]) },
      ],
    },

    // ------------------------------------------------------------------ BPNR
    {
      id: 'bpnr',
      name: 'Bupot PPh 26 Non Residen (BPNR)',
      desc: 'Bukti Potong PPh 26 untuk penerima penghasilan luar negeri: dividen, bunga, royalti, jasa, dll.',
      menu: 'eBupot › BPNR › Impor Data',
      root: 'BPNRBulk',
      rootAttrs: { 'xmlns:xsi': XSI },
      emptyStyle: 'nil',
      tinLabel: 'NPWP Pemotong',
      tinAliases: ['NPWP Pemotong'],
      fileName: 'BPNR',
      header: {
        sheet: 'DATA',
        sheetAliases: ['DATA'],
        templateHeaderRow: 3,
        listTag: 'ListOfBPNR',
        itemTag: 'BPNR',
        fields: [
          { key: 'TaxPeriodMonth', label: 'Masa Pajak', type: 'int', required: true, min: 1, max: 12, sample: '11' },
          { key: 'TaxPeriodYear', label: 'Tahun Pajak', type: 'int', required: true, min: 2024, max: 2100, sample: '2026' },
          { key: 'CounterpartTin', label: 'NPWP/TIN', aliases: ['TIN', 'TIN Penerima'], type: 'text', required: true, sample: 'TIN-SGP-0001', hint: 'Nomor pajak (TIN) penerima di negaranya, boleh berisi huruf dan tanda hubung. Untuk SKD harus sama dengan yang tertulis di SKD' },
          { key: 'CounterpartReceiptNumber', label: 'Nomor Fasilitas', aliases: ['Nomor SKD', 'Nomor Tanda Terima SKD'], type: 'text', sample: '', hint: 'Nomor tanda terima SKD WPLN. Wajib bila Fasilitas = COD (SKD)' },
          { key: 'CounterpartName', label: 'Nama Penerima Penghasilan', type: 'text', required: true, sample: 'Contoh Pte Ltd' },
          { key: 'CounterpartCountry', label: 'Kode Negara', aliases: ['Negara'], type: 'enum', values: codes(REFS.bpnr.countries), synonyms: byName(REFS.bpnr.countries), required: true, sample: 'SGP', hint: 'Kode negara 3 huruf, mis. SGP, USA, JPN. Lihat sheet REF' },
          { key: 'CounterpartAddress', label: 'Alamat Penerima Penghasilan', type: 'text', required: true, sample: 'Contoh Street 1, Singapore' },
          { key: 'CounterpartDob', label: 'Tanggal Lahir', type: 'date', sample: '', hint: 'Untuk penerima orang pribadi' },
          { key: 'CounterpartBirthCity', label: 'Tempat Lahir', type: 'text', sample: '', hint: 'Untuk penerima orang pribadi' },
          { key: 'CounterpartPassport', label: 'No. Paspor', aliases: ['Nomor Paspor', 'No. Passport', 'Nomor Passport'], type: 'text', sample: '', hint: 'Untuk penerima orang pribadi' },
          { key: 'CounterpartKitas', label: 'No. Kitas', aliases: ['Nomor Kitas', 'KITAS'], type: 'text', sample: '', hint: 'Untuk penerima orang pribadi yang punya KITAS' },
          { key: 'TaxCertificate', label: 'Fasilitas', type: 'enum', values: codes(REFS.bpnr.certificates), synonyms: Object.assign(byName(REFS.bpnr.certificates), { 'Tanpa Fasilitas': 'N/A', '-': 'N/A', SKD: 'COD', 'SKD WPLN': 'COD', 'P3B': 'COD', Lainnya: 'ETC' }), def: 'N/A', sample: 'N/A', hint: 'N/A = tanpa fasilitas, COD = SKD (tarif P3B), ETC = fasilitas lainnya, DTP = ditanggung pemerintah' },
          { key: 'TaxObjectCode', label: 'Kode Objek Pajak', type: 'text', required: true, pattern: KOP, known: codes(REFS.bpnr.objects), sample: '27-104-01', hint: 'Format 99-999-99, umumnya 27-xxx-xx. Lihat sheet REF' },
          { key: 'GrossIncome', label: 'Penghasilan', aliases: ['Penghasilan Bruto', 'Penghasilan Kotor'], type: 'decimal', required: true, sample: '10000000', hint: 'Penghasilan bruto dalam rupiah' },
          { key: 'Deemed', label: 'Deemed', aliases: ['Norma'], type: 'decimal', sample: '', hint: 'Persentase penghasilan neto (mis. 100, 25). Kosongkan = sesuai Kode Objek Pajak' },
          { key: 'Rate', label: 'Tarif', type: 'decimal', sample: '', hint: 'Persen. Kosongkan = tarif sesuai Kode Objek Pajak (umumnya 20). Isi tarif P3B bila memakai SKD' },
          { key: 'Document', label: 'Jenis Dok. Referensi', aliases: ['Jenis Dokumen Referensi'], type: 'enum', values: codes(REFS.bpnr.documents), synonyms: DOC_SYNONYMS, required: true, sample: 'CommercialInvoice', hint: 'mis. CommercialInvoice (tagihan), Contract, PaymentProof. Lihat sheet REF' },
          { key: 'DocumentNumber', label: 'Nomor Dok. Referensi', aliases: ['Nomor Dokumen Referensi'], type: 'text', required: true, sample: 'INV/2026/0001' },
          { key: 'DocumentDate', label: 'Tanggal Dok. Referensi', aliases: ['Tanggal Dokumen Referensi'], type: 'date', required: true, sample: '02/11/2026' },
          { key: 'GovTreasurerOpt', label: 'Opsi Pembayaran (IP)', aliases: ['Opsi Pembayaran'], type: 'enum', values: codes(REFS.bpnr.govOpts), synonyms: byName(REFS.bpnr.govOpts), def: 'N/A', sample: 'N/A', hint: 'Khusus instansi pemerintah (Imprest/Direct); selain itu N/A' },
          { key: 'SP2DNumber', label: 'Nomor SP2D (IP)', aliases: ['Nomor SP2D'], type: 'text', sample: '', hint: 'Wajib bila Opsi Pembayaran = Direct' },
          { key: 'WithholdingDate', label: 'Tanggal Pemotongan', type: 'date', required: true, sample: '02/11/2026', hint: 'Tidak boleh sebelum masa/tahun pajak' },
          { key: 'IDPlaceOfBusinessActivity', label: 'ID TKU Pemotong', type: 'digits', len: 22, sample: '', hint: 'Kosongkan = NPWP Pemotong + 000000' },
        ],
      },
      refSheets: [
        { title: 'Kode Objek Pajak', cols: ['Kode', 'Nama Objek Pajak', 'Deemed (%)', 'Tarif (%)'], rows: REFS.bpnr.objects.map((x) => [x.code, x.name, x.deemed, x.rate]) },
        { title: 'Fasilitas', cols: ['Kode', 'Nama'], rows: REFS.bpnr.certificates.map((x) => [x.code, x.name]) },
        { title: 'Jenis Dokumen Referensi', cols: ['Kode', 'Nama'], rows: REFS.bpnr.documents.map((x) => [x.code, x.name]) },
        { title: 'Opsi Pembayaran (IP)', cols: ['Kode', 'Nama'], rows: REFS.bpnr.govOpts.map((x) => [x.code, x.name]) },
        { title: 'Kode Negara', cols: ['Kode', 'Negara'], rows: REFS.bpnr.countries.map((x) => [x.code, x.name]) },
      ],
    },
  ];

  const api = { FORMATS, REFS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.CoretaxFormats = api;
})(typeof window !== 'undefined' ? window : globalThis);
