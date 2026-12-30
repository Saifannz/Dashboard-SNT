# Dashboard SNT online (diperbarui otomatis tiap jam)

Folder ini berisi semua yang dibutuhkan untuk menayangkan dashboard di GitHub Pages.
GitHub akan menjalankan `buat_dashboard_snt.py` tiap jam. Script itu mengambil jawaban GForm terbaru
dari link CSV Google Sheets, lalu menerbitkan ulang dashboard-nya.

## Langkah pemasangan (sekali saja)

1. **Buat repository**
   Masuk ke github.com, klik **New repository**. Beri nama misalnya `dashboard-snt`, pilih **Public**
   (GitHub Pages gratis hanya untuk repo publik), lalu klik **Create repository**.

2. **Unggah file**
   Di halaman repo, klik **uploading an existing file**. Seret semua isi folder ini ke sana:
   `buat_dashboard_snt.py`, `template_dashboard.html`, `template_kunci.html`, `Koordinat Lokasi SNT.csv`, `README_ONLINE.md`,
   dan folder `lib` serta `data_peta`. Klik **Commit changes**.
   (Folder `.github` diisi di langkah 5.)

3. **Simpan link GForm sebagai secret**
   Buka **Settings → Secrets and variables → Actions → New repository secret**.
   - Name: `SNT_CSV_GFORM`
   - Secret: link CSV hasil "Publikasikan ke web" dari Google Sheets jawaban GForm

   Linknya disimpan di sini, bukan di dalam file, supaya tidak terlihat di repo publik.

   Buat juga dua secret untuk login dashboard:
   - `SNT_PENGGUNA`: nama pengguna (huruf besar/kecil dianggap sama)
   - `SNT_SANDI`: sandi, minimal 12 karakter campuran huruf, angka, dan simbol

   Seluruh isi dashboard dienkripsi dengan sandi ini. Tanpa sandi yang benar, yang terlihat hanya halaman login.
   Untuk mengganti sandi, cukup ubah secret `SNT_SANDI`, lalu jalankan **Run workflow**.

   Opsional, untuk tab **Site plan** di panel lokasi:
   - `SNT_SITEPLAN`: tempel seluruh isi file `Siteplan SNT.csv` (ada di folder `dashboard_snt`)

   Daftar ini disimpan sebagai secret, bukan file di repo, supaya link Drive site plan tidak terlihat publik.
   Kalau ada site plan baru atau link berubah, ubah file CSV-nya di laptop, lalu tempel ulang isinya ke secret ini.
   Kolom `Halaman` diisi nomor halaman PDF yang berisi site plan (biasanya 1).

   Opsional, untuk tab **Calon lokasi 2027**:
   - `SNT_CSV_2027`: link CSV tab **Data Dashboard 2027** di spreadsheet tracker calon lokasi

   Cara mendapatkan linknya: buka spreadsheet tracker, klik **File → Bagikan → Publikasikan ke web**. Di bagian **Link**,
   ganti "Seluruh dokumen" menjadi tab **Data Dashboard 2027** saja, pilih format **Nilai yang dipisahkan koma (.csv)**,
   klik **Publikasikan**, lalu salin linknya. Jangan memublikasikan seluruh dokumen.
   Tab itu terisi otomatis dari tab "Tracker Pembangunan SNT 26/27", tanpa nama, email, nomor HP, nomor sertifikat,
   dan link dokumen. Data diubah di tab sumber, bukan di tab ini. Kalau secret ini kosong, tab Calon lokasi 2027 tidak tampil.

4. **Nyalakan GitHub Pages**
   Buka **Settings → Pages**. Di **Build and deployment → Source**, pilih **GitHub Actions**.

5. **Pasang jadwal otomatisnya**
   Kembali ke halaman utama repo, klik **Add file → Create new file**.
   Ketik nama file persis: `.github/workflows/perbarui.yml`
   Salin seluruh isi file `.github/workflows/perbarui.yml` dari folder ini, tempel, lalu klik **Commit changes**.

6. **Cek hasilnya**
   Buka tab **Actions**. Tunggu sampai "Perbarui dashboard SNT" bertanda centang hijau (sekitar 1 menit).
   Dashboard bisa dibuka di `https://NAMA-AKUN-GITHUB.github.io/dashboard-snt/`.
   Link persisnya juga muncul di **Settings → Pages**.

## Setelah terpasang

- Data diperbarui sendiri **tiap jam**. Jam pembaruan terakhir tertulis di header dashboard ("Data per ...").
- Untuk memperbarui **sekarang juga**: tab **Actions → Perbarui dashboard SNT → Run workflow**.
- Kalau ada lokasi SNT yang berubah, ganti file `Koordinat Lokasi SNT.csv` di repo
  (judul kolomnya harus tetap sama). Dashboard langsung dibuat ulang.
- Kalau judul pertanyaan di GForm diubah, pembaruan bisa gagal. GitHub akan mengirim email, dan
  penyebabnya tertulis di tab **Actions**. Dashboard yang terakhir berhasil tetap tayang.
- GitHub menghentikan jadwal otomatis kalau repo tidak diubah sama sekali selama 60 hari.
  Kalau itu terjadi, GitHub mengirim email. Buka tab **Actions** lalu klik **Enable workflow**.
- Kalau tanda di **Actions** hijau tetapi "Data per ..." di dashboard tidak berubah, buka `.github/workflows/perbarui.yml`
  di repo. Baris terakhirnya harus `uses: actions/deploy-pages@v4`. Kalau terpotong, tempel ulang seluruh isi file ini.
- Jadwal tiap jam dari GitHub bisa terlambat, kadang lebih dari satu jam. Untuk memperbarui saat itu juga, pakai **Run workflow**.

## Yang perlu diingat soal privasi

- Repo dan dashboard bisa dilihat siapa saja yang punya linknya.
- Nomor HP, NIP, nama PIC, dan nama surveyor tidak dimasukkan ke dashboard. Link berkas di Drive tetap tampil,
  jadi pastikan berkas Drive-nya hanya bisa dibuka orang yang berhak.
- Jangan unggah file Excel asli ke repo. `Koordinat Lokasi SNT .xlsx` punya sheet tersembunyi berisi
  nama, email, dan nomor WhatsApp peserta rapat. Yang diunggah cukup `Koordinat Lokasi SNT.csv`.
- Link CSV "Publikasikan ke web" bisa dibuka siapa saja yang tahu linknya. Jangan tampilkan kolom data pribadi
  di sheet yang dipublikasikan.
