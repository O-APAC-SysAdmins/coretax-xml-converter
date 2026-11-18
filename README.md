# Konverter Excel → XML Coretax

Tool web sederhana untuk mengubah data Excel menjadi file XML yang bisa diimpor ke Coretax DJP.
Data aman: file Excel tidak di-upload ke mana-mana, semuanya diproses langsung di laptop/PC pengguna.

| Jenis dokumen | Sheet Excel | Root XML | Menu Coretax |
|---|---|---|---|
| Faktur Pajak Keluaran | `Faktur` + `DetailFaktur` | `TaxInvoiceBulk` | e-Faktur › Pajak Keluaran |
| Bupot Unifikasi (BPPU) | `DATA` | `BpuBulk` | eBupot › BPPU |
| Bupot PPh 21 Pegawai Tetap (BPMP) | `DATA` | `MmPayrollBulk` | eBupot › BPMP |
| Bupot PPh 21 Bukan Pegawai Tetap (BP21) | `DATA` | `Bp21Bulk` | eBupot › BP21 |
| Bupot PPh 26 Non Residen (BPNR) | `DATA` | `BPNRBulk` | eBupot › BPNR |

Struktur XML dan daftar kode mengikuti template & converter resmi DJP
([pajak.go.id › Template XML](https://www.pajak.go.id/en/node/112031)). Hasil konversi tool ini sudah diuji
identik dengan sampel XML resmi DJP untuk kelima jenis dokumen.

## Untuk pengguna (tim finance)

1. Buka link tool ini, atau buka `public/index.html` (klik dua kali, terbuka di Chrome/Edge).
2. Pilih jenis dokumen, lalu klik **Unduh Template Excel**. Template resmi DJP juga bisa langsung dipakai.
3. Isi template. NPWP Penjual/Pemotong diisi di sel **C1**. Sheet *Petunjuk* menjelaskan setiap kolom, dan sheet *REF* berisi daftar kode.
4. Tarik file Excel ke kotak di langkah 2.
5. Kalau ada **Kesalahan**, perbaiki baris yang disebutkan di Excel, simpan, lalu pilih ulang filenya.
6. Klik **Unduh File XML**, lalu impor di Coretax (menu Impor Data).

Yang dibantu otomatis:
- ID TKU yang kosong diisi `NPWP + 000000`.
- **Faktur**: DPP, DPP Nilai Lain (11/12 untuk kode 04), PPN, dan PPnBM dihitung bila dikosongkan. Satuan boleh ditulis dengan nama (mis. `Unit`, `Kilogram`). Keterangan Tambahan / Cap Fasilitas boleh ditulis nomornya saja (`2` → `TD.00502`).
- **BPPU**: Tarif diisi dari referensi Kode Objek Pajak bila kosong.
- **BP21**: Deemed (dan tarif tetap, bila ada) diisi dari referensi Kode Objek Pajak.
- **BPNR**: Deemed dan Tarif diisi dari referensi Kode Objek Pajak bila kosong. Fasilitas boleh ditulis `SKD` (→ `COD`), negara boleh ditulis namanya (mis. `Singapore` → `SGP`). NPWP/TIN penerima luar negeri boleh berisi huruf.
- Nilai seperti `NIK`, `Paspor`, `Surat Tagihan`, `Kontrak`, `Tanpa Fasilitas`, `SKD` otomatis diubah ke kode resmi.

Tips: kolom NPWP / NIK / ID TKU harus berformat **Text**. Kalau tersimpan sebagai angka, Excel memotongnya menjadi 15 digit. Template sudah diatur begitu. Kalau menyalin dari file lain, gunakan *Paste Values*.

## Untuk pengelola

| File | Isi |
|---|---|
| `public/` | **Semua file situs** (yang di-deploy) |
| `public/js/formats.js` | Skema tiap jenis dokumen: kolom Excel → tag XML, urutan, validasi |
| `public/js/refs.js` | Daftar kode resmi DJP (**dibuat otomatis**, jangan diedit manual) |
| `public/js/converter.js` | Baca Excel, validasi, buat XML (tanpa DOM, bisa dites di Node) |
| `public/js/app.js`, `public/index.html`, `public/styles.css` | Tampilan |
| `public/js/vendor/xlsx.full.min.js` | SheetJS 0.18.5 (disimpan lokal supaya bisa offline) |
| `public/_headers` | Header keamanan Cloudflare Pages (CSP) |
| `tools/extract-refs.js` | Ambil ulang daftar kode dari file resmi DJP |
| `test/` | Tes + sampel XML resmi DJP (`test/fixtures/`) |

```bash
node test/run.js                         # tes
DJP_DIR=/folder/file-djp node test/run.js # + uji file Excel resmi DJP
```

**Kalau DJP merilis template baru:**
1. Unduh file terbaru dari halaman Template XML DJP.
2. Perbarui daftar kode:
   ```bash
   node tools/extract-refs.js --faktur "Sample Faktur PK Template v.X.xlsx" \
     --bppu "BPPU Excel to XML v.X.xlsx" --bpmp "BPMP Excel to XML v.X.xlsx" --bp21 "BP21 Excel to XML v.X.xlsx" \
     --bpnr "BPNR Excel to XML v.X.xlsx"
   ```
   Cukup sebutkan file yang berubah. Jenis yang tidak disebut tetap memakai daftar lama di `refs.js`.
3. Kalau ada kolom/tag baru, tambahkan di `public/js/formats.js` dengan urutan sesuai sampel XML DJP, lalu ganti `test/fixtures/*.xml` dengan sampel terbaru.
4. Jalankan tes.

## Deploy (Cloudflare Pages)

Situs ini statis penuh: tanpa server, tanpa build. Di Cloudflare: **Workers & Pages → Create → Pages → Connect to Git**, pilih repo ini (repo private juga bisa), lalu atur:

- Framework preset: **None**
- Build command: *(kosong)*
- Build output directory: **`public`**

Setiap push ke branch utama akan otomatis ter-deploy.

`public/_headers` memasang Content-Security-Policy dengan `connect-src 'none'`, sehingga browser sendiri menolak
setiap upaya mengirim data keluar. Data Excel pengguna tidak pernah meninggalkan komputernya. Kalau suatu saat perlu
memuat sumber eksternal (mis. analytics), header ini harus disesuaikan.
