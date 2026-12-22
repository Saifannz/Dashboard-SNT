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
   `buat_dashboard_snt.py`, `template_dashboard.html`, `Koordinat Lokasi SNT.csv`, `README_ONLINE.md`,
   dan folder `lib` serta `data_peta`. Klik **Commit changes**.
   (Folder `.github` diisi di langkah 5.)

3. **Simpan link GForm sebagai secret**
   Buka **Settings → Secrets and variables → Actions → New repository secret**.
   - Name: `SNT_CSV_GFORM`
   - Secret: link CSV hasil "Publikasikan ke web" dari Google Sheets jawaban GForm

   Linknya disimpan di sini, bukan di dalam file, supaya tidak terlihat di repo publik.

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

## Yang perlu diingat soal privasi

- Repo dan dashboard bisa dilihat siapa saja yang punya linknya.
- Nomor HP, NIP, dan nama PIC tidak dimasukkan ke dashboard. Nama surveyor dan link berkas di Drive tetap tampil,
  jadi pastikan berkas Drive-nya hanya bisa dibuka orang yang berhak.
- Jangan unggah file Excel asli ke repo. `Koordinat Lokasi SNT .xlsx` punya sheet tersembunyi berisi
  nama, email, dan nomor WhatsApp peserta rapat. Yang diunggah cukup `Koordinat Lokasi SNT.csv`.
- Link CSV "Publikasikan ke web" bisa dibuka siapa saja yang tahu linknya. Jangan tampilkan kolom data pribadi
  di sheet yang dipublikasikan.
