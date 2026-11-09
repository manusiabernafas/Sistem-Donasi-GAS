# Donasi Transparan (Google Apps Script)

Website galang dana: program donasi, transfer dengan kode unik, verifikasi pengurus, laporan penyaluran terbuka. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (program, donasi, kode unik, verifikasi, penyaluran, laporan)
- `Index.html`: halaman publik (program, detail, form donasi, laporan dana, cek donasi)
- `Admin.html`: panel pengurus (`?page=admin`)
- `Css.html`: gaya zine, ikon, fungsi bersama
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat 5 program dan data contoh.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama lembaga, tagline, kota, `wa_admin`, `rekening` (pisahkan `;`), `minimal_donasi`, `batas_bayar_jam`, `password_admin` (wajib diganti).
- **Program**: Kode, Judul, Kategori, Target, Mulai, Deadline, Lokasi, Ringkasan, Cerita, Status. Program `Ditutup` disembunyikan dari publik.
- **Donasi**: terisi otomatis. Status: Menunggu, Diterima, Ditolak.
- **Penyaluran**: dicatat dari panel pengurus.

## Alur pengurus
1. Buka mutasi rekening, ketik nominal yang masuk (misal `100162`) di kolom **Cocokkan mutasi**.
2. Donasi yang cocok disorot; tekan **Terima**. WhatsApp ucapan terima kasih langsung terbuka.
3. Saat dana disalurkan, catat di tab **Penyaluran** beserta link foto/nota (https).
4. Donasi tunai atau kotak amal dicatat di tab **Program**.

## Catatan keamanan
- Kode unik dipilih di dalam LockService, tidak bentrok dengan donasi menunggu bernominal sama.
- Dana terkumpul hanya dari donasi terverifikasi; penyaluran tidak bisa melebihi saldo program.
- Nomor HP donatur tidak pernah dikirim ke halaman publik; donatur bisa memilih anonim.
- Cek donasi wajib kode + 4 digit HP dan dibatasi percobaannya.
- Link bukti hanya menerima `https://`.
- Mengganti password admin di sheet langsung membatalkan sesi lama.
- Ekspor CSV memberi tanda `'` pada sel yang diawali `= + - @`.
