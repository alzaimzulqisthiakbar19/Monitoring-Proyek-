# Dasbor Pekerjaan Daerah Irigasi

Alur: halaman di GitHub Pages → Apps Script → Google Spreadsheet (data) dan Google Drive (foto).

## 1. Spreadsheet dan Apps Script
1. Buat Google Spreadsheet baru, lalu buka **Ekstensi > Apps Script**.
2. Hapus isi `Code.gs`, tempel isi file `Code.gs` dari paket ini, simpan.
3. Pilih fungsi `setup`, klik **Run**, setujui izinnya. Sheet `laporan`, `kurva`, dan folder foto akan dibuat.
4. **Project Settings > Script Properties**, tambahkan `KODE_ADMIN` dan `KODE_PELAKSANA` (dua kode berbeda, panjang, sulit ditebak).
5. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Anyone**. Salin URL yang berakhiran `/exec`.

## 2. GitHub
1. Di `index.html`, ganti `GANTI_DENGAN_URL_WEB_APP` dengan URL tadi.
2. Buat repository baru, unggah `index.html`, `Code.gs`, `README.md`.
3. **Settings > Pages > Deploy from a branch > main / (root)**.

Jangan pernah menulis kode akses di file mana pun di GitHub.

## 3. Link
- Admin: `https://NAMAAKUN.github.io/NAMAREPO/`
- Pelaksana: `https://NAMAAKUN.github.io/NAMAREPO/#isi`

## 4. Uji
Buka link pelaksana, kirim satu laporan dengan dua item dan foto. Cek sheet `laporan`, folder Drive, lalu dasbor admin.

## Catatan
- Jika `Code.gs` diubah: **Deploy > Manage deployments > Edit > New version** (URL tetap).
- Kurva S bisa diimpor dari menu dasbor, atau ditempel langsung ke sheet `kurva` (kab, di, tgl, rencana %, realisasi %). Nama harus sama dengan di form.
- Foto dibagikan "siapa pun yang punya link dapat melihat" agar tampil di dasbor.
- Repository gratis untuk Pages bersifat publik: daftar D.I., item pekerjaan, dan logo bisa dilihat orang. Data laporan tidak ikut.
