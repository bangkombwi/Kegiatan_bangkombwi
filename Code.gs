// Backend Penyusun Kegiatan (Google Apps Script).
// Data disimpan di Google Sheets; tab dibuat otomatis saat pertama dipakai.
// Login memakai Nama + PIN. PIN dan jawaban pengaman disimpan sebagai hash bersalt, bukan teks asli.
const KOLOM_SHEET = {
  Pengguna: ['nip', 'nama', 'daftar', 'salt', 'pinhash', 'sesi', 'tanya', 'jawab'],
  Kegiatan: ['id', 'judul', 'tanggal', 'lokasi', 'deskripsi', 'dibuat', 'pembuat', 'pembuatNip'],
  Tugas: ['id', 'kegiatanId', 'teks', 'selesai', 'nama', 'nip', 'waktu'],
  Komentar: ['id', 'tugasId', 'teks', 'nama', 'nip', 'waktu'],
};
// Tugas bawaan untuk setiap kegiatan baru. Pembuat bisa membuang centang item yang tidak diperlukan.
const TEMPLATE = [
  'Presensi / daftar hadir',
  'Kendaraan untuk tamu (penjemputan dan parkir)',
  'Cek lokasi (ruangan, sound system, proyektor, AC)',
  'Pointer sambutan',
  'Susunan acara dan MC',
  'Konsumsi',
  'Dokumentasi (foto/video)',
  'Undangan dan konfirmasi kehadiran',
  'Perlengkapan dan materi',
  'Laporan kegiatan',
];
// Mengembalikan sheet bernama namaSheet. Jika belum ada, sheet dibuat otomatis lengkap dengan baris header.
function ambilSheet(namaSheet) {
  const spreadsheet = SpreadsheetApp.getActive();
  const kolom = KOLOM_SHEET[namaSheet];
  let sheet = spreadsheet.getSheetByName(namaSheet);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(namaSheet);
    sheet.getRange(1, 1, sheet.getMaxRows(), kolom.length).setNumberFormat('@'); // seluruh kolom berformat teks agar NIP 18 digit tidak berubah menjadi notasi ilmiah
    sheet.getRange(1, 1, 1, kolom.length).setValues([kolom]);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < kolom.length) {
    // sheet versi lama belum punya kolom terbaru, jadi kolom dan headernya ditambahkan di sini
    const kolomBaru = sheet.getLastColumn() + 1;
    sheet.getRange(1, kolomBaru, sheet.getMaxRows(), kolom.length - kolomBaru + 1).setNumberFormat('@');
    sheet.getRange(1, 1, 1, kolom.length).setValues([kolom]);
  }
  return sheet;
}
// Ubah isi sel menjadi teks (tanggal jadi yyyy-MM-dd, sel kosong jadi string kosong).
const nilaiSel = v =>
  v == null
    ? ''
    : v instanceof Date
      ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : String(v);
// Membaca semua baris data sebuah sheet sebagai array objek (kunci = nama kolom). Baris yang kolom pertamanya kosong dilewati.
function bacaBaris(n) {
  const nilai = ambilSheet(n).getDataRange().getValues(),
    namaKolom = nilai.shift();
  return nilai
    .filter(baris => nilaiSel(baris[0]) !== '')
    .map(baris => Object.fromEntries(namaKolom.map((kolom, i) => [kolom, nilaiSel(baris[i])])));
}
// Seperti bacaBaris untuk tab Pengguna, tetapi tiap objek memuat nomor barisnya (row) agar mudah diperbarui.
function bacaPengguna() {
  const nilai = ambilSheet('Pengguna').getDataRange().getValues(),
    namaKolom = nilai.shift();
  return nilai
    .map((baris, i) => ({ row: i + 2, ...Object.fromEntries(namaKolom.map((kolom, j) => [kolom, nilaiSel(baris[j])])) }))
    .filter(pengguna => pengguna.nip !== '');
}
// Cari nomor baris (mulai dari 1) yang kolomnya bernilai tertentu. Hasil 0 berarti tidak ditemukan.
function cariBaris(n, col, val) {
  const v = ambilSheet(n).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (nilaiSel(v[i][col]) === String(val)) return i + 1;
  return 0;
}
// Tambah satu baris di bagian bawah sheet.
function tambahBaris(n, arr) {
  // format teks diatur dulu sebelum nilai diisi, supaya baris di atas 1000 pun tetap aman
  const s = ambilSheet(n),
    r = s.getLastRow() + 1;
  if (r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 200);
  const g = s.getRange(r, 1, 1, arr.length);
  g.setNumberFormat('@');
  g.setValues([arr.map(String)]);
}
function tambahBanyakBaris(n, list) {
  // menambah beberapa baris sekaligus (dipakai untuk tugas template)
  if (!list.length) return;
  const s = ambilSheet(n),
    r = s.getLastRow() + 1,
    last = r + list.length - 1;
  if (last > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), last - s.getMaxRows() + 200);
  const g = s.getRange(r, 1, list.length, list[0].length);
  g.setNumberFormat('@');
  g.setValues(list.map(a => a.map(String)));
}
function hapusKomentarTugas(ids) {
  // ids berbentuk objek {idTugas: 1}; semua komentar milik tugas itu dihapus
  const s = ambilSheet('Komentar'),
    v = s.getDataRange().getValues();
  for (let i = v.length - 1; i > 0; i--) if (ids[nilaiSel(v[i][1])]) s.deleteRow(i + 1);
}
// Isi beberapa sel berurutan pada satu baris, mulai dari kolom tertentu.
function isiSel(n, row, col, vals) {
  const g = ambilSheet(n).getRange(row, col, 1, vals.length);
  g.setNumberFormat('@');
  g.setValues([vals.map(String)]);
}
// Rapikan input: ubah ke teks, buang spasi berlebih, potong sesuai batas panjang.
const bersihkanTeks = (v, max) =>
  String(v == null ? '' : v)
    .trim()
    .replace(/\s+/g, ' ')
    .slice(0, max);
const normalisasiTeks = s => bersihkanTeks(s, 100).toLowerCase();
// Hash SHA-256 dari salt + teks, dikembalikan sebagai string heksadesimal.
function buatHash(salt, text) {
  return Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + text,
    Utilities.Charset.UTF_8,
  )
    .map(b => ('0' + (b & 255).toString(16)).slice(-2))
    .join('');
}
// batas percobaan salah: gagal 5 kali = terkunci 15 menit
const kunciPercobaan = s => 'f_' + buatHash('k', s).slice(0, 40);
const sedangTerkunci = k => Number(CacheService.getScriptCache().get(k) || 0) >= 5;
const catatPercobaanGagal = k => {
  const c = CacheService.getScriptCache();
  c.put(k, String(Number(c.get(k) || 0) + 1), 900);
};
// Buat token sesi baru untuk pengguna; yang disimpan di sheet hanya hash-nya.
function buatSesiBaru(pengguna) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  const list = (pengguna.sesi ? pengguna.sesi.split(',') : []).filter(Boolean).slice(-4); // simpan maksimal 5 sesi (perangkat) per akun
  list.push(buatHash('t', token));
  isiSel('Pengguna', pengguna.row, 6, [list.join(',')]);
  return token;
}
// Cocokkan NIP dan token dengan sesi tersimpan. Hasilnya data pengguna, atau null bila tidak sah.
function cekSesi(req) {
  if (!req.token || !req.nip) return null;
  const th = buatHash('t', String(req.token));
  return bacaPengguna().find(pengguna => pengguna.nip === String(req.nip) && pengguna.sesi.split(',').includes(th)) || null;
}
const pinValid = p => /^\d{4,12}$/.test(p);
const PESAN_FORMAT_PIN = 'PIN minimal 4 digit angka.';
const hashJawaban = (salt, a) => buatHash(salt, 'j:' + normalisasiTeks(a));
function cekPertanyaanPengaman(req) {
  // pertanyaan minimal 5 karakter, jawaban minimal 2 karakter
  const tanya = bersihkanTeks(req.tanya, 150),
    jawab = normalisasiTeks(req.jawab);
  if (tanya.length < 5) return { error: 'Pertanyaan pengaman minimal 5 karakter.' };
  if (jawab.length < 2) return { error: 'Jawaban pengaman minimal 2 karakter.' };
  return { tanya };
}
const PESAN_TERLALU_BANYAK_GAGAL = 'Terlalu banyak percobaan gagal. Coba lagi 15 menit lagi.';

// Pemilik kegiatan = pembuatnya (dicocokkan lewat NIP). Data lama yang belum punya pembuatNip dicocokkan lewat nama pembuat.
const adalahPemilik = (k, pengguna) =>
  k.pembuatNip ? k.pembuatNip === pengguna.nip : normalisasiTeks(k.pembuat) === normalisasiTeks(pengguna.nama);
const PESAN_BUKAN_PEMILIK =
  'Hanya pembuat kegiatan yang dapat menambah atau menghapus kegiatan dan tugasnya. Anda dapat mencentang tugas dan memberi komentar.';
// Data lengkap yang dikirim ke aplikasi setelah tiap aksi. Parameter pengguna dipakai untuk menandai kegiatan milik sendiri.
function ambilSemuaData(pengguna) {
  const kom = bacaBaris('Komentar');
  return {
    pengguna: bacaBaris('Pengguna').length,
    template: TEMPLATE,
    kegiatan: bacaBaris('Kegiatan').map(k => ({ ...k, milik: pengguna ? adalahPemilik(k, pengguna) : false })),
    tugas: bacaBaris('Tugas').map(t => ({
      ...t,
      selesai: t.selesai === 'ya',
      waktu: Number(t.waktu) || 0,
      komentar: kom
        .filter(x => x.tugasId === t.id)
        .map(x => ({
          id: x.id,
          teks: x.teks,
          nama: x.nama,
          nip: x.nip,
          waktu: Number(x.waktu) || 0,
        }))
        .sort((a, b) => a.waktu - b.waktu),
    })),
  };
}
// Bungkus objek menjadi respons JSON.
function kirimJson(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(
    ContentService.MimeType.JSON,
  );
}
function doGet() {
  return kirimJson({ ok: true });
} // sengaja tidak mengembalikan data lewat GET

// Pintu masuk semua aksi dari aplikasi. Hanya satu endpoint; jenis aksi dibedakan lewat req.action.
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const req = JSON.parse(e.postData.contents),
      now = String(Date.now());

    if (req.action === 'register') {
      const nama = bersihkanTeks(req.nama, 100),
        nip = String(req.nip || '').replace(/\s/g, ''),
        pin = String(req.pin || '');
      if (!nama || !/^\d{8,20}$/.test(nip))
        return kirimJson({ error: 'Nama dan NIP (angka) wajib diisi.' });
      if (!pinValid(pin)) return kirimJson({ error: PESAN_FORMAT_PIN });
      const qa = cekPertanyaanPengaman(req);
      if (qa.error) return kirimJson(qa);
      const us = bacaPengguna(),
        ada = us.find(pengguna => pengguna.nip === nip);
      if (ada)
        return kirimJson({
          error: ada.pinhash
            ? 'NIP sudah terdaftar. Silakan masuk dengan Nama dan PIN.'
            : 'NIP ini akun lama tanpa PIN. Pilih "Akun lama (belum punya PIN)? Buat PIN".',
        });
      if (us.some(pengguna => normalisasiTeks(pengguna.nama) === normalisasiTeks(nama)))
        return kirimJson({
          error: 'Nama sudah dipakai pengguna lain. Tambahkan nama belakang/gelar agar unik.',
        });
      const salt = Utilities.getUuid(),
        token = Utilities.getUuid() + Utilities.getUuid();
      tambahBaris('Pengguna', [
        nip,
        nama,
        now,
        salt,
        buatHash(salt, pin),
        buatHash('t', token),
        qa.tanya,
        hashJawaban(salt, req.jawab),
      ]);
      return kirimJson({ user: { nip, nama, token } });
    }
    if (req.action === 'login') {
      const nama = bersihkanTeks(req.nama, 100),
        pin = String(req.pin || ''),
        k = kunciPercobaan(normalisasiTeks(nama));
      if (sedangTerkunci(k))
        return kirimJson({ error: PESAN_TERLALU_BANYAK_GAGAL });
      const pengguna = bacaPengguna().find(
        x => x.pinhash && normalisasiTeks(x.nama) === normalisasiTeks(nama) && buatHash(x.salt, pin) === x.pinhash,
      );
      if (!pengguna) {
        catatPercobaanGagal(k);
        return kirimJson({ error: 'Nama atau PIN salah. (Akun lama? Pilih "Akun lama (belum punya PIN)? Buat PIN".)' });
      }
      CacheService.getScriptCache().remove(k);
      return kirimJson({ user: { nip: pengguna.nip, nama: pengguna.nama, token: buatSesiBaru(pengguna) } });
    }
    if (req.action === 'claimPin') {
      // akun lama (daftar sebelum ada PIN) membuat PIN pertama kali
      const nama = bersihkanTeks(req.nama, 100),
        nip = String(req.nip || '').replace(/\s/g, ''),
        pin = String(req.pin || ''),
        k = kunciPercobaan('c' + nip);
      if (sedangTerkunci(k))
        return kirimJson({ error: PESAN_TERLALU_BANYAK_GAGAL });
      if (!pinValid(pin)) return kirimJson({ error: PESAN_FORMAT_PIN });
      const qa = cekPertanyaanPengaman(req);
      if (qa.error) return kirimJson(qa);
      const pengguna = bacaPengguna().find(x => x.nip === nip);
      if (!pengguna || normalisasiTeks(pengguna.nama) !== normalisasiTeks(nama)) {
        catatPercobaanGagal(k);
        return kirimJson({ error: 'Nama dan NIP tidak cocok dengan akun terdaftar.' });
      }
      if (pengguna.pinhash)
        return kirimJson({ error: 'Akun ini sudah punya PIN. Silakan masuk dengan Nama dan PIN.' });
      const salt = Utilities.getUuid();
      isiSel('Pengguna', pengguna.row, 4, [salt, buatHash(salt, pin), '', qa.tanya, hashJawaban(salt, req.jawab)]);
      return kirimJson({ user: { nip: pengguna.nip, nama: pengguna.nama, token: buatSesiBaru(pengguna) } });
    }

    if (req.action === 'tanyaPengaman' || req.action === 'lupaPin') {
      // lupa PIN: dijawab lewat pertanyaan pengaman buatan pengguna sendiri
      const nama = bersihkanTeks(req.nama, 100),
        nip = String(req.nip || '').replace(/\s/g, ''),
        k = kunciPercobaan('r' + nip);
      if (sedangTerkunci(k)) return kirimJson({ error: PESAN_TERLALU_BANYAK_GAGAL });
      const x = bacaPengguna().find(v => v.nip === nip && normalisasiTeks(v.nama) === normalisasiTeks(nama));
      if (!x || !x.pinhash || !x.tanya) {
        catatPercobaanGagal(k);
        return kirimJson({
          error:
            'Data tidak cocok, atau pertanyaan pengaman belum diatur. Hubungi admin untuk reset PIN.',
        });
      }
      if (req.action === 'tanyaPengaman') return kirimJson({ tanya: x.tanya });
      if (!pinValid(String(req.pinBaru || ''))) return kirimJson({ error: PESAN_FORMAT_PIN });
      if (hashJawaban(x.salt, req.jawab) !== x.jawab) {
        catatPercobaanGagal(k);
        return kirimJson({ error: 'Jawaban salah.' });
      }
      CacheService.getScriptCache().remove(k);
      isiSel('Pengguna', x.row, 5, [buatHash(x.salt, String(req.pinBaru))]);
      x.sesi = ''; // semua perangkat lama dikeluarkan
      return kirimJson({ user: { nip: x.nip, nama: x.nama, token: buatSesiBaru(x) } });
    }

    const pengguna = cekSesi(req); // semua aksi di bawah ini butuh sesi yang sah
    if (!pengguna) return kirimJson({ error: 'Sesi berakhir. Silakan masuk lagi.' });
    const nama = pengguna.nama;
    if (req.action === 'logout') {
      const th = buatHash('t', String(req.token));
      isiSel('Pengguna', pengguna.row, 6, [
        pengguna.sesi
          .split(',')
          .filter(x => x && x !== th)
          .join(','),
      ]);
      return kirimJson({ ok: true });
    }
    if (req.action === 'getProfil') return kirimJson({ profil: { tanya: pengguna.tanya } });
    if (req.action === 'gantiPin' || req.action === 'setPengaman') {
      // butuh PIN saat ini
      const k = kunciPercobaan('p' + pengguna.nip),
        pinNow = String((req.action === 'gantiPin' ? req.pinLama : req.pin) || '');
      if (sedangTerkunci(k)) return kirimJson({ error: PESAN_TERLALU_BANYAK_GAGAL });
      if (!pengguna.pinhash || buatHash(pengguna.salt, pinNow) !== pengguna.pinhash) {
        catatPercobaanGagal(k);
        return kirimJson({ error: 'PIN saat ini salah.' });
      }
      CacheService.getScriptCache().remove(k);
      if (req.action === 'gantiPin') {
        if (!pinValid(String(req.pinBaru || ''))) return kirimJson({ error: PESAN_FORMAT_PIN });
        isiSel('Pengguna', pengguna.row, 5, [buatHash(pengguna.salt, String(req.pinBaru))]);
        isiSel('Pengguna', pengguna.row, 6, [buatHash('t', String(req.token))]); // perangkat lain harus masuk ulang
        return kirimJson({ ok: true });
      }
      const qa = cekPertanyaanPengaman(req);
      if (qa.error) return kirimJson(qa);
      isiSel('Pengguna', pengguna.row, 7, [qa.tanya, hashJawaban(pengguna.salt, req.jawab)]);
      return kirimJson({ ok: true, tanya: qa.tanya });
    }
    if (req.action === 'list') {
      // hanya mengambil data terbaru
    } else if (req.action === 'addKegiatan') {
      const judul = bersihkanTeks(req.judul, 150),
        tgl = String(req.tanggal || '');
      if (!judul) return kirimJson({ error: 'Nama kegiatan wajib diisi.' });
      if (tgl && !/^\d{4}-\d{2}-\d{2}$/.test(tgl))
        return kirimJson({ error: 'Format tanggal tidak valid.' });
      const id = Utilities.getUuid().slice(0, 8);
      tambahBaris('Kegiatan', [
        id,
        judul,
        tgl,
        bersihkanTeks(req.lokasi, 150),
        bersihkanTeks(req.deskripsi, 1000),
        now,
        nama,
        pengguna.nip,
      ]);
      const pilih = [...new Set((Array.isArray(req.template) ? req.template : []).map(Number))]
        .filter(i => Number.isInteger(i) && i >= 0 && i < TEMPLATE.length)
        .sort((a, b) => a - b);
      tambahBanyakBaris(
        'Tugas',
        pilih.map(i => [Utilities.getUuid().slice(0, 8), id, TEMPLATE[i], '', '', '', '']),
      );
    } else if (req.action === 'delKegiatan') {
      const kg = bacaBaris('Kegiatan').find(k => k.id === String(req.id));
      if (kg) {
        if (!adalahPemilik(kg, pengguna)) return kirimJson({ error: PESAN_BUKAN_PEMILIK });
        ambilSheet('Kegiatan').deleteRow(cariBaris('Kegiatan', 0, req.id));
        const t = ambilSheet('Tugas'),
          v = t.getDataRange().getValues(),
          ids = {};
        for (let i = v.length - 1; i > 0; i--)
          if (nilaiSel(v[i][1]) === String(req.id)) {
            ids[nilaiSel(v[i][0])] = 1;
            t.deleteRow(i + 1);
          }
        hapusKomentarTugas(ids);
      }
    } else if (req.action === 'addTugas') {
      const teks = bersihkanTeks(req.teks, 300);
      if (!teks) return kirimJson({ error: 'Tugas wajib diisi.' });
      const kg = bacaBaris('Kegiatan').find(k => k.id === String(req.kegiatanId));
      if (!kg) return kirimJson({ error: 'Kegiatan tidak ditemukan (mungkin sudah dihapus).' });
      if (!adalahPemilik(kg, pengguna)) return kirimJson({ error: PESAN_BUKAN_PEMILIK });
      tambahBaris('Tugas', [Utilities.getUuid().slice(0, 8), req.kegiatanId, teks, '', '', '', '']);
    } else if (req.action === 'delTugas') {
      const tg = bacaBaris('Tugas').find(t => t.id === String(req.id));
      if (tg) {
        const kg = bacaBaris('Kegiatan').find(k => k.id === tg.kegiatanId);
        if (kg && !adalahPemilik(kg, pengguna)) return kirimJson({ error: PESAN_BUKAN_PEMILIK });
        ambilSheet('Tugas').deleteRow(cariBaris('Tugas', 0, req.id));
        hapusKomentarTugas({ [tg.id]: 1 });
      }
    } else if (req.action === 'toggleTugas') {
      const r = cariBaris('Tugas', 0, req.id);
      if (r) isiSel('Tugas', r, 4, req.selesai ? ['ya', nama, pengguna.nip, now] : ['', '', '', '']);
    } else if (req.action === 'addKomentar') {
      // semua pengguna boleh berkomentar
      const teks = bersihkanTeks(req.teks, 500);
      if (!teks) return kirimJson({ error: 'Komentar wajib diisi.' });
      if (!cariBaris('Tugas', 0, req.tugasId))
        return kirimJson({ error: 'Tugas tidak ditemukan (mungkin sudah dihapus).' });
      tambahBaris('Komentar', [Utilities.getUuid().slice(0, 8), req.tugasId, teks, nama, pengguna.nip, now]);
    } else if (req.action === 'delKomentar') {
      // komentar hanya boleh dihapus oleh penulisnya
      const r = cariBaris('Komentar', 0, req.id);
      if (r) {
        if (nilaiSel(ambilSheet('Komentar').getRange(r, 5).getValue()) !== pengguna.nip)
          return kirimJson({ error: 'Anda hanya dapat menghapus komentar Anda sendiri.' });
        ambilSheet('Komentar').deleteRow(r);
      }
    } else {
      return kirimJson({ error: 'Aksi tidak dikenal.' });
    }
    return kirimJson(ambilSemuaData(pengguna));
  } catch (err) {
    console.error(err);
    return kirimJson({ error: 'Server sibuk atau terjadi kesalahan. Coba lagi.' });
  } finally {
    try {
      lock.releaseLock();
    } catch (x) {}
  }
}

// Opsional: cadangan data ke GitHub. Isi GH_REPO ("akun/repo") dan GH_TOKEN di Project Settings > Script properties,
// lalu pasang trigger berkala untuk fungsi ini. Pakai repo PRIVAT karena datanya memuat NIP.
function backupGithub() {
  const properti = PropertiesService.getScriptProperties(),
    repo = properti.getProperty('GH_REPO'),
    token = properti.getProperty('GH_TOKEN');
  if (!repo || !token) return;
  const url = 'https://api.github.com/repos/' + repo + '/contents/data/kegiatan.json';
  const headerHttp = { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json' };
  const fileLama = UrlFetchApp.fetch(url, { headers: headerHttp, muteHttpExceptions: true });
  const body = {
    message: 'Backup ' + new Date().toISOString(),
    content: Utilities.base64Encode(JSON.stringify(ambilSemuaData(), null, 2), Utilities.Charset.UTF_8),
  };
  if (fileLama.getResponseCode() === 200) body.sha = JSON.parse(fileLama.getContentText()).sha; // sha wajib saat menimpa file yang sudah ada
  UrlFetchApp.fetch(url, {
    method: 'put',
    headers: headerHttp,
    contentType: 'application/json',
    payload: JSON.stringify(body),
  });
}
