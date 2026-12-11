# Paket PSB Online — Ponpes Zubdatul Asrar NU Kota Parepare
Website: pmb.zubdatulasrar.sch.id (Odoo Online 19, paket One App Free)
Alur bisnis mengikuti baseline psb.alkhoirot.com: **Isi Formulir → Unggah Berkas → Verifikasi Panitia → Pengumuman (Portal Pendaftar)**.

## Isi paket
| File | Dipasang di | Isi |
|---|---|---|
| 01-navbar.html | atas semua halaman | Beranda, Profil Lembaga, Pendidikan, Pendaftaran, Kabar & Info, Galeri, Portal Pendaftar, Daftar Sekarang |
| 02-homepage.html | `/` | Hero + kartu gelombang aktif, statistik santri, sambutan pengasuh, profil/visi/misi, unit pendidikan, aktivitas santri, gelombang, warta (otomatis dari /blog), galeri |
| 03-info-psb.html | `/info-psb` | Alur 4 langkah, syarat & berkas, FAQ, jadwal gelombang |
| 04-formulir-pendaftaran.html | `/daftar` | Formulir satu halaman: data santri, orang tua, alamat berjenjang (provinsi → desa), unggah berkas, bukti cetak |
| 05-portal-pendaftar.html | `/portal` | Login nomor pendaftaran + tanggal lahir, status & timeline, pengumuman, jadwal kedatangan, unggah berkas susulan |
| 06-footer.html | bawah semua halaman | CTA, tautan, kontak |
| 08-admin-psb.html | `/admin-psb` (khusus admin) | Ringkasan pendaftar, buka/tutup pendaftaran, **Generate Tahun Ajaran Baru**, arsip per tahun |
| 07-google-apps-script-Code.gs | Google Apps Script | Backend: Sheets + Drive |

## Langkah 1 — Backend Google Sheets
1. Buat Google Spreadsheet baru, misalnya "PSB Zubdatul Asrar 2027-2028".
2. Pilih **Extensions → Apps Script**, hapus isinya, tempel `07-google-apps-script-Code.gs`, lalu simpan.
3. Pilih fungsi `setup` dan klik **Run**, lalu izinkan akses. Fungsi ini membuat 4 sheet (Pendaftar, Gelombang, Program, Pengaturan), folder Drive "PSB Zubdatul Asrar" berisi folder berkas per tahun ajaran, dan **token admin**. Token muncul di *Execution log*; simpan baik-baik. Jalankan `tampilkanTokenAdmin()` untuk melihatnya lagi, atau `gantiTokenAdmin()` untuk menggantinya.
4. Sesuaikan isi sheet:
   - **Gelombang**: nama, tanggal mulai/selesai (format YYYY-MM-DD), biaya. Status buka/tutup dihitung otomatis dari tanggal.
   - **Program**: pilihan program di formulir. Isi awalnya Wusta, Ulya, dan Tahfidz. Tambah baris untuk unit lain; isi TIDAK pada kolom terakhir untuk menutup sebuah program.
   - **Pengaturan**: tahun ajaran, prefix nomor, nomor WA panitia, email notifikasi, statistik, dan pengumuman umum untuk portal.
5. Pilih **Deploy → New deployment → Web app**, dengan *Execute as: Me* dan *Who has access: Anyone*. Salin URL yang berakhiran `/exec`.
6. Kalau Code.gs diubah di kemudian hari: pilih **Deploy → Manage deployments → Edit → New version**. URL-nya tetap sama.

## Langkah 2 — Pasang URL ke embed code
Ganti `GANTI_DENGAN_URL_WEB_APP_APPS_SCRIPT` dengan URL `/exec` di 5 file: 02, 03, 04, 05, 08.

## Langkah 3 — Halaman di Odoo (website PMB)
1. Buat halaman `/info-psb`, `/daftar`, dan `/portal` (**+ New → Page**). Pastikan URL-nya persis sama.
2. Di setiap halaman (termasuk Home): **Edit**, lalu seret snippet **Embed Code** tiga kali dan tempel *navbar → isi halaman → footer*.
3. Sembunyikan header dan footer bawaan Odoo di halaman-halaman tersebut: klik header/footer dalam mode Edit, lalu matikan opsi visibilitas halamannya. Dengan begitu navbar dan footer tidak dobel.
4. Halaman `/blog` tetap memakai header Odoo. Samakan menu Odoo (**Site → Menu Editor**) dengan menu navbar supaya konsisten.

## Langkah 4 — Halaman Admin PSB (tombol Generate Tahun Ajaran Baru)
1. Buat halaman `/admin-psb` dan tempel `08-admin-psb.html`. Jangan masukkan ke menu.
2. Di **Site → Properties** halaman itu, set **Visibility = Restricted Group → Internal User** (atau "With Password") agar hanya admin yang bisa membukanya.
3. Masuk dengan token admin. Dari halaman ini Anda bisa:
   - melihat ringkasan pendaftar per status dan per program;
   - membuka atau menutup pendaftaran;
   - menekan **Generate Tahun Ajaran Baru**: Apps Script membuat spreadsheet dan folder berkas baru, menyalin Program, Pengaturan, dan Gelombang (tanggal digeser +1 tahun), menutup pendaftaran tahun lama, lalu menjadikan tahun baru aktif. URL Web App tetap sama, jadi embed code di website tidak perlu diubah;
   - membuka arsip spreadsheet tahun-tahun sebelumnya.
4. Bagikan (share) folder Drive "PSB Zubdatul Asrar" ke akun panitia **sekali saja**. Spreadsheet dan folder tahun-tahun berikutnya dibuat di dalam folder itu, jadi aksesnya ikut terbagi otomatis.
5. Setelah generate, periksa tanggal di sheet Gelombang yang baru, lalu klik **Buka Pendaftaran**.

> Mengapa bukan tombol di menu backend Odoo? Paket One App Free tidak mengizinkan Studio maupun modul kustom, jadi tombolnya ditempatkan di halaman website yang dibatasi untuk user internal.

## Proses kerja panitia (di Google Sheets)
- Pendaftar baru masuk ke sheet **Pendaftar** dengan status *Menunggu Verifikasi*. Berkasnya tersimpan di folder Drive per pendaftar.
- Panitia mengubah kolom **Status** (Menunggu Verifikasi / Berkas Kurang / Terverifikasi / Diterima / Tidak Diterima / Mengundurkan Diri), lalu mengisi **Catatan Panitia** dan **Jadwal Kedatangan**. Semuanya langsung tampil di Portal Pendaftar.
- Kalau pendaftar mengunggah berkas susulan saat statusnya *Berkas Kurang*, status otomatis kembali ke *Menunggu Verifikasi*.
- Untuk menutup pendaftaran, isi `pendaftaran_dibuka` dengan TIDAK.

## Catatan
- Yang perlu diedit langsung di 02-homepage.html: sambutan pengasuh (tambahkan nama pengasuh) serta profil, visi, dan misi. Teks awalnya diambil dari halaman profil di website utama.
- Data wilayah diambil dari API gratis emsifa.com. Kalau API itu tidak bisa diakses, kolom alamat otomatis berubah menjadi isian teks biasa.
- Program SKCK dan santri internasional di baseline Al-Khoirot tidak disertakan karena tidak relevan untuk Zubdatul Asrar.
- Login portal memakai nomor pendaftaran + tanggal lahir, sama seperti baseline. Cara ini cukup untuk informasi status, tapi bukan autentikasi kuat. Jangan tampilkan data sensitif tambahan di portal.
