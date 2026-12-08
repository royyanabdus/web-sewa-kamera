const NAMA_SHEET = 'Pesanan';
const ZONA_WAKTU = 'Asia/Jakarta';
const DAFTAR_KAMERA = [
  'Canon EOS 800D',
  'Sony A6400',
  'Fujifilm X-T30',
  'Nikon D5600',
  'GoPro Hero 11'
];
const MAKS_HARI_SEWA = 30;

// Menampilkan halaman utama (index.html) sebagai template
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Sewa Kamera - LensaKu Rental')
    // Wajib agar tampilan responsif di HP
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Menyisipkan isi file lain (mis. style.html) ke index.html
function include(namaFile) {
  return HtmlService.createHtmlOutputFromFile(namaFile).getContent();
}

// Mencegah teks diawali = + - @ dibaca Sheets sebagai rumus (formula injection)
function aman(teks) {
  teks = String(teks || '').trim();
  return /^[=+\-@]/.test(teks) ? "'" + teks : teks;
}

// Validasi ulang di server (tidak bisa dilewati walau validasi browser dimatikan)
// Mengembalikan daftar pesan galat; kosong berarti data valid
function validasi(data) {
  const galat = [];
  const nama = String(data.nama || '').trim();
  const wa = String(data.whatsapp || '').replace(/[\s-]/g, '');
  const email = String(data.email || '').trim();
  const jumlah = Number(data.jumlah);
  const mulai = String(data.mulai || '');
  const selesai = String(data.selesai || '');
  const formatTgl = /^\d{4}-\d{2}-\d{2}$/;
  const hariIni = Utilities.formatDate(new Date(), ZONA_WAKTU, 'yyyy-MM-dd');

  if (nama.length < 3 || nama.length > 60) galat.push('Nama wajib diisi, 3–60 karakter.');
  if (!/^\d{10,13}$/.test(wa)) galat.push('Nomor WhatsApp harus 10–13 digit angka.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) galat.push('Format email tidak valid.');
  if (DAFTAR_KAMERA.indexOf(data.kamera) === -1) galat.push('Pilih kamera dari daftar.');
  if (!Number.isInteger(jumlah) || jumlah < 1 || jumlah > 5) galat.push('Jumlah unit harus bilangan bulat 1–5.');

  if (!formatTgl.test(mulai)) {
    galat.push('Tanggal mulai wajib diisi.');
  } else if (mulai < hariIni) {
    galat.push('Tanggal mulai tidak boleh sebelum hari ini.');
  }
  if (!formatTgl.test(selesai)) {
    galat.push('Tanggal selesai wajib diisi.');
  } else if (formatTgl.test(mulai)) {
    if (selesai < mulai) {
      galat.push('Tanggal selesai tidak boleh sebelum tanggal mulai.');
    } else {
      const hari = (new Date(selesai) - new Date(mulai)) / 86400000 + 1;
      if (hari > MAKS_HARI_SEWA) galat.push('Lama sewa maksimal ' + MAKS_HARI_SEWA + ' hari.');
    }
  }
  if (String(data.catatan || '').length > 300) galat.push('Catatan maksimal 300 karakter.');
  return galat;
}

// Dipanggil dari browser lewat google.script.run
function simpanPesanan(data) {
  const galat = validasi(data);
  if (galat.length > 0) {
    throw new Error(galat.join(' '));
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000); // cegah dua pesanan menimpa saat bersamaan
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMA_SHEET);
    if (!sheet) throw new Error('Sheet "' + NAMA_SHEET + '" tidak ditemukan.');
    sheet.appendRow([
      new Date(),
      aman(data.nama),
      "'" + String(data.whatsapp).replace(/[\s-]/g, ''), // tanda ' menjaga angka 0 di depan
      aman(data.email),
      data.kamera,
      Number(data.jumlah),
      data.mulai,
      data.selesai,
      aman(data.catatan)
    ]);
  } finally {
    lock.releaseLock();
  }
  return 'Pesanan sewa tersimpan. Kami akan menghubungi Anda lewat WhatsApp. Terima kasih!';
}
