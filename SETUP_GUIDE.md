# Premium Ops Template Setup

1. Upload file `premium_ops_google_sheets_template.xlsx` ke Google Drive.
2. Buka dengan Google Sheets.
3. Cek sheet `SETTING` dan sesuaikan:
   - produk
   - kategori
   - status stok
   - reseller
   - metode pembayaran
   - PIC
   - mapping durasi ke hari
4. Buka `Extensions -> Apps Script`.
5. Paste isi file `premium_ops_appsscript.gs`.
6. Simpan project lalu jalankan `onOpen` sekali untuk authorization.
7. Refresh Google Sheets.
8. Pakai menu `Premium Ops` untuk:
   - generate ID missing
   - sync sold status
   - update expired status
   - audit data

Workflow harian:
- Input stok baru di `MASTER_STOK`
- Input transaksi di `PENJUALAN`
- Cek `DASHBOARD`
- Review `AUDIT_STOK`
- Gunakan `LOG_AKTIVITAS` untuk trace warning / sync
