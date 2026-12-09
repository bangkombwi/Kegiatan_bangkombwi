Penyusun Kegiatan — GitHub Pages + Google Sheets

Arsitektur: GitHub Pages (hosting index.html) → Google Apps Script (API) → Google Sheets (database). Opsional: cadangan data otomatis ke GitHub (data/kegiatan.json).

1. Database + API (Google)
Buat Google Sheet baru (kosong).
Menu Extensions → Apps Script, hapus isi bawaan, tempel seluruh isi Code.gs, simpan.
Deploy → New deployment → Web app: Execute as Me, Who has access Anyone → Deploy → izinkan akses.
Salin Web app URL (berakhiran /exec). Tab Pengguna, Kegiatan, Tugas dibuat otomatis saat pertama dipakai. (Setiap mengubah Code.gs: Deploy → Manage deployments → Edit → New version.)
2. Online lewat GitHub Pages
Buka index.html, ganti GANTI_DENGAN_URL_WEB_APP dengan URL dari langkah 1.
Buat repo GitHub, unggah index.html (dan README.md).
Settings → Pages → Deploy from a branch → main / (root). Alamat: https://AKUN.github.io/NAMA-REPO/.
3. (Opsional) Cadangan ke GitHub
Buat repo privat khusus cadangan (data berisi NIP; jangan di repo publik).
Buat fine-grained token GitHub dengan izin Contents: Read and write hanya untuk repo itu.
Apps Script → Project Settings → Script properties: GH_REPO = akun/repo-cadangan, GH_TOKEN = token.
Triggers → Add trigger → backupGithub → Time-driven (mis. tiap jam/hari).
Login (Nama + PIN)
Daftar: isi Nama, NIP, buat PIN (minimal 4 digit angka, diketik dua kali), lalu buat pertanyaan dan jawaban pengaman sendiri. Masuk: cukup Nama dan PIN.
Profil (tombol 👤 Profil): pengguna bisa mengganti PIN sendiri (wajib PIN saat ini) dan mengganti pertanyaan/jawaban pengaman (wajib PIN saat ini). Setelah PIN diganti, perangkat lain harus masuk ulang.
Lupa PIN: di layar masuk pilih "Lupa PIN?", isi Nama dan NIP, jawab pertanyaan pengaman, lalu buat PIN baru. Semua perangkat lama otomatis keluar. Jawaban tidak membedakan huruf besar/kecil.
Akun lama (terdaftar sebelum ada PIN): pilih "Akun lama (belum punya PIN)? Buat PIN", isi Nama dan NIP, buat PIN dan pertanyaan pengaman.
Akun yang punya PIN tetapi belum punya pertanyaan pengaman: buka Profil dan atur pertanyaannya. Selama belum diatur, fitur lupa PIN tidak bisa dipakai oleh akun itu.
Reset oleh admin (bila pertanyaan juga terlupa): di tab Pengguna pada Google Sheet, kosongkan kolom salt, pinhash, sesi, tanya, dan jawab pada baris orang itu, lalu orang itu memakai "Akun lama? Buat PIN".
PIN dan jawaban disimpan sebagai hash bersalt (bukan teks asli). Perangkat menyimpan token sesi, bukan PIN. Setelah 5 kali salah (login, lupa PIN, atau ganti PIN), percobaan terkunci 15 menit.
Nama harus unik (tidak membedakan huruf besar/kecil). Maksimal 5 perangkat login bersamaan per akun.
Setelah menempel Code.gs baru, deploy versi baru (Deploy → Manage deployments → Edit → New version). Kolom baru di tab Pengguna ditambahkan otomatis.
Hak akses kegiatan, komentar, dan template
Pembuat kegiatan = pemilik. Hanya pemiliknya yang bisa menghapus kegiatan, serta menambah/menghapus tugas di dalamnya. Pengguna lain hanya bisa mencentang tugas dan memberi komentar. Aturan ini ditegakkan di server (Code.gs), bukan hanya disembunyikan di tampilan. Siapa pun tetap bisa membuat kegiatan sendiri.
Komentar: semua pengguna boleh berkomentar pada tugas mana pun; setiap orang hanya bisa menghapus komentarnya sendiri. Disimpan di tab Komentar (dibuat otomatis).
Template tugas: tiap kegiatan baru otomatis berisi tugas template (presensi, kendaraan untuk tamu, cek lokasi, pointer sambutan, susunan acara dan MC, konsumsi, dokumentasi, undangan, perlengkapan, laporan). Pembuat bisa menghilangkan centang item yang tidak perlu di form. Daftar template diubah di konstanta TEMPLATE pada Code.gs.
Tab Kegiatan mendapat kolom baru pembuatNip (otomatis). Kegiatan lama tanpa kolom itu dianggap milik orang yang namanya tercatat di kolom pembuat. Untuk memindahkan kepemilikan, isi pembuatNip (dan pembuat) dengan data pemilik baru.
Setelah menempel Code.gs baru, deploy versi baru; unggah ulang index.html ke GitHub (ingat mengisi API_URL).
Catatan keamanan
PIN 4 digit hanya cocok untuk tim internal. Siapa pun yang bisa mengedit Google Sheet dapat melihat hash PIN dan jawaban lalu menebaknya; batasi akses edit Sheet.
Pilih pertanyaan yang jawabannya sulit ditebak orang lain; jawaban yang terlalu pendek lebih mudah dibobol.
URL Web App bersifat publik; jangan bagikan di luar tim.
Jangan menaruh token GitHub di index.html; token hanya di Script properties.
