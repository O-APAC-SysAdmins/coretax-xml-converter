# Coretax XML Converter

A small web tool that turns Excel spreadsheets into XML files you can import into **Coretax**, the tax administration system of Indonesia's Directorate General of Taxes (DJP).

Coretax imports bulk data as XML. DJP's official Excel templates produce that XML through Excel's XML export feature, which Excel for macOS doesn't have. This tool does the conversion in the browser instead, so it works the same on macOS, Windows, and Linux.

The interface is in Bahasa Indonesia, because its users are Indonesian finance and tax teams.

![The converter after reading an Excel file with three tax invoices (dummy data)](docs/screenshot.png)

*Screenshot with dummy data.*

## Privacy

**English.** Your data stays on your computer. The Excel file is read and converted inside your browser, and nothing is uploaded to any server. The deployed site sends a Content-Security-Policy header with `connect-src 'none'`, so the browser itself refuses any attempt to send data out. You can check this yourself: open the page, turn off your internet connection, and convert a file. It still works.

**Bahasa Indonesia.** Data Anda tetap di komputer Anda. File Excel dibaca dan dikonversi langsung di browser, dan tidak ada yang di-upload ke server mana pun. Situs yang sudah di-deploy memasang header Content-Security-Policy dengan `connect-src 'none'`, sehingga browser sendiri menolak setiap upaya mengirim data keluar. Anda bisa membuktikannya sendiri: buka halamannya, matikan koneksi internet, lalu konversi file. Tool ini tetap berjalan.

## Supported documents

| Document | Indonesian name | Excel sheets | XML root | Coretax menu |
|---|---|---|---|---|
| Output VAT invoice | Faktur Pajak Keluaran | `Faktur` + `DetailFaktur` | `TaxInvoiceBulk` | e-Faktur › Pajak Keluaran |
| Unified withholding slip | Bupot Unifikasi (BPPU) | `DATA` | `BpuBulk` | eBupot › BPPU |
| PPh 21 slip, permanent employees | Bupot PPh 21 Pegawai Tetap (BPMP) | `DATA` | `MmPayrollBulk` | eBupot › BPMP |
| PPh 21 slip, non-permanent recipients | Bupot PPh 21 Bukan Pegawai Tetap (BP21) | `DATA` | `Bp21Bulk` | eBupot › BP21 |
| PPh 26 slip, non-residents | Bupot PPh 26 Non Residen (BPNR) | `DATA` | `BPNRBulk` | eBupot › BPNR |

The XML structure and code lists follow DJP's official templates and converters ([pajak.go.id › Template XML](https://www.pajak.go.id/en/node/112031)). The test suite checks that the output matches DJP's official sample XML byte for byte for all five document types.

## How to use

1. Open the site, or open `public/index.html` directly in Chrome or Edge.
2. Pick the document type and click **Unduh Template Excel** (download Excel template). DJP's official templates work too.
3. Fill in the template. The seller's or withholder's NPWP goes in cell **C1**. The *Petunjuk* sheet explains every column, and the *REF* sheet lists the valid codes.
4. Drag the Excel file onto the box in step 2.
5. If the tool lists errors under **Harus diperbaiki** (must fix), correct those rows in Excel, save, and select the file again.
6. Click **Unduh File XML** (download XML file), then import it in Coretax through the **Impor Data** menu.

What the tool fills in for you:

- An empty ID TKU becomes `NPWP + 000000`.
- **Faktur**: DPP, DPP Nilai Lain (11/12 for transaction code 04), PPN, and PPnBM are calculated when left empty. Units can be written by name (`Unit`, `Kilogram`). Keterangan Tambahan and Cap Fasilitas can be written as the number only (`2` becomes `TD.00502`).
- **BPPU**: the rate comes from the tax object code reference when left empty.
- **BP21**: the deemed percentage (and the fixed rate, where one exists) comes from the tax object code reference.
- **BPNR**: the deemed percentage and rate come from the tax object code reference when left empty. Facility can be written as `SKD` (becomes `COD`), and the country can be written by name (`Singapore` becomes `SGP`). A foreign recipient's TIN may contain letters.
- Values such as `NIK`, `Paspor`, `Surat Tagihan`, `Kontrak`, `Tanpa Fasilitas`, and `SKD` are converted to the official codes.

Format NPWP, NIK, and ID TKU columns as **Text**. If Excel stores them as numbers, it cuts them to 15 digits. The template already sets this up. When copying from another file, use *Paste Values*.

## For maintainers

| Path | Contents |
|---|---|
| `public/` | Every file the site serves (this is what gets deployed) |
| `public/js/formats.js` | Schema for each document type: Excel columns to XML tags, order, validation |
| `public/js/refs.js` | DJP's official code lists (**generated**, don't edit by hand) |
| `public/js/converter.js` | Reads Excel, validates, builds XML (no DOM, runs in Node for tests) |
| `public/js/app.js`, `public/index.html`, `public/styles.css` | User interface |
| `public/js/vendor/xlsx.full.min.js` | SheetJS 0.18.5, kept locally so the tool works offline |
| `public/_headers` | Cloudflare Pages security headers (CSP) |
| `tools/extract-refs.js` | Rebuilds the code lists from DJP's official files |
| `test/` | Tests and DJP's official sample XML (`test/fixtures/`) |
| `docs/` | README images |

```bash
node test/run.js                          # run the tests
DJP_DIR=/path/to/djp-files node test/run.js  # also test against DJP's official Excel files
```

**When DJP releases a new template:**

1. Download the latest files from DJP's Template XML page.
2. Update the code lists:
   ```bash
   node tools/extract-refs.js --faktur "Sample Faktur PK Template v.X.xlsx" \
     --bppu "BPPU Excel to XML v.X.xlsx" --bpmp "BPMP Excel to XML v.X.xlsx" --bp21 "BP21 Excel to XML v.X.xlsx" \
     --bpnr "BPNR Excel to XML v.X.xlsx"
   ```
   Pass only the files that changed. Document types you leave out keep their current lists in `refs.js`.
3. If DJP added columns or tags, add them to `public/js/formats.js` in the order of DJP's sample XML, and replace `test/fixtures/*.xml` with the latest samples.
4. Run the tests.

## Deploying (Cloudflare Pages)

The site is fully static: no server and no build step. In Cloudflare, go to **Workers & Pages › Create › Pages › Connect to Git**, pick this repository, and set:

- Framework preset: **None**
- Build command: *(empty)*
- Build output directory: **`public`**

Every push to the main branch deploys automatically.

`public/_headers` sets the Content-Security-Policy described under [Privacy](#privacy). If you ever need to load an external resource, such as analytics, you have to update that header, and the privacy statement above stops being true.

## Disclaimer

This is an unofficial tool and is not affiliated with DJP. Check the generated XML and the import result in Coretax before relying on it for a filing.
