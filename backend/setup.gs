/**
 * NurOSN (Nur Olimpiade Sains Nasional)
 * File: setup.gs
 * Fungsi: Inisialisasi Database Non-Destruktif (Safe Migrate) & Seed Data Standar Olimpiade
 */

function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

  var schemas = {
    'Users': [
      'user_id', 'nama_lengkap', 'email', 'password_hash', 'salt', 'role',
      'kelas', 'asal_sekolah', 'target_osn', 'status_akun', 'plan_type',
      'pro_expired_at', 'created_at', 'last_login'
    ],
    'Student_Profiles': [
      'user_id', 'target_harian_menit', 'total_soal_dikerjakan', 'total_benar',
      'materi_terakhir_id', 'materi_terakhir_judul', 'badges_json', 'updated_at'
    ],
    'Domains_Chapters': [
      'chapter_id', 'bidang', 'kode_bab', 'judul_bab', 'deskripsi',
      'urutan', 'status', 'created_at'
    ],
    'Lessons': [
      'lesson_id', 'chapter_id', 'bidang', 'judul_subbab', 'level_kesulitan',
      'akses_level', 'ringkasan_singkat', 'konten_blocks_json', 'urutan',
      'status', 'updated_at'
    ],
    'Questions': [
      'question_id', 'tipe_sumber', 'tahun_osn', 'tingkat_osn', 'sumber_resmi',
      'bidang', 'chapter_id', 'kelas_target', 'kesulitan', 'akses_level',
      'tipe_soal', 'pertanyaan_latex', 'opsi_a', 'opsi_b', 'opsi_c', 'opsi_d',
      'kunci_jawaban', 'hint_1', 'hint_2', 'pembahasan_8_langkah',
      'metode_alternatif', 'gambar_url', 'status', 'created_at'
    ],
    'Tricks': [
      'trick_id', 'bidang', 'judul_trik', 'konsep_inti', 'syarat_penggunaan',
      'contoh_soal_latex', 'metode_biasa_latex', 'metode_cepat_latex',
      'batasan_trik', 'akses_level', 'status', 'created_at'
    ],
    'Practice_Sets': [
      'set_id', 'judul_paket', 'kategori_paket', 'tingkat_osn', 'bidang_fokus',
      'durasi_menit', 'jumlah_soal', 'mode_default', 'akses_level',
      'question_ids_json', 'deskripsi', 'status', 'created_at'
    ],
    'Attempts': [
      'attempt_id', 'user_id', 'nama_siswa', 'set_id', 'judul_paket',
      'mode_pengerjaan', 'skor_persen', 'jumlah_benar', 'jumlah_salah',
      'jumlah_kosong', 'status_penilaian', 'detail_bidang_json',
      'jawaban_user_json', 'durasi_detik', 'submitted_at'
    ],
    'Bookmarks': [
      'bookmark_id', 'user_id', 'item_type', 'item_id', 'tag_label', 'created_at'
    ],
    'Subscriptions': [
      'trx_id', 'user_id', 'nama_siswa', 'email', 'package_id', 'nama_paket',
      'nominal', 'metode_pembayaran', 'bukti_url', 'status_verifikasi',
      'catatan_admin', 'created_at', 'verified_at'
    ],
    'Subscription_Packages': [
      'package_id', 'nama_paket', 'durasi_hari', 'harga_normal', 'harga_promo',
      'deskripsi_fitur', 'is_popular', 'status'
    ],
    'Media_Assets': [
      'media_id', 'judul_media', 'tipe_media', 'bidang', 'url_media',
      'ukuran_info', 'uploaded_by', 'created_at'
    ],
    'Import_Jobs': [
      'job_id', 'tipe_data', 'nama_file', 'total_baris', 'berhasil_upsert',
      'gagal_validasi', 'admin_email', 'created_at'
    ],
    'App_Settings': [
      'setting_key', 'setting_value', 'keterangan', 'updated_at'
    ]
  };

  var sheetNames = Object.keys(schemas);
  for (var i = 0; i < sheetNames.length; i++) {
    var name = sheetNames[i];
    var headers = schemas[name];
    var sheet = ss.getSheetByName(name);

    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#0f172a')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      sheet.setFrozenRows(1);
    } else {
      var existingCols = sheet.getLastColumn();
      if (existingCols < headers.length) {
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        sheet.getRange(1, 1, 1, headers.length)
          .setBackground('#0f172a')
          .setFontColor('#ffffff')
          .setFontWeight('bold');
      }
    }
  }

  seedInitialData_(ss, nowStr);
  SpreadsheetApp.flush();
  return 'Safe Migrate & Seed Data NurOSN berhasil dijalankan pada ' + nowStr;
}

function hashPasswordSetup_(password, salt) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + ':' + salt);
  var hex = '';
  for (var i = 0; i < raw.length; i++) {
    var v = (raw[i] + 256) % 256;
    var h = v.toString(16);
    if (h.length === 1) hex += '0';
    hex += h;
  }
  return hex;
}

function seedInitialData_(ss, nowStr) {
  var setSheet = ss.getSheetByName('App_Settings');
  if (setSheet.getLastRow() <= 1) {
    setSheet.getRange(2, 1, 6, 4).setValues([
      ['app_name', 'NurOSN', 'Nama resmi aplikasi', nowStr],
      ['app_tagline', 'Learn Smart, Think Beyond, Achieve Excellence.', 'Slogan aplikasi', nowStr],
      ['developer_name', 'Abik', 'Nama pengembang utama', nowStr],
      ['payment_info', 'Transfer Bank BSI 7123456789 a.n. NurOSN Edukasi atau QRIS Resmi NurOSN', 'Info pembayaran langganan Pro', nowStr],
      ['osn_weights', '{"Bilangan":30,"Aljabar":30,"Geometri dan Pengukuran":25,"Data dan Ketidakpastian":15}', 'Proporsi bobot soal OSN resmi (%)', nowStr],
      ['maintenance_mode', 'FALSE', 'Status pemeliharaan sistem', nowStr]
    ]);
  }

  var userSheet = ss.getSheetByName('Users');
  if (userSheet.getLastRow() <= 1) {
    var adminSalt = 'nurosn_adm_salt_2026';
    var adminHash = hashPasswordSetup_('AdminNurOSN#2026', adminSalt);
    var studentSalt = 'nurosn_stu_salt_2026';
    var studentHash = hashPasswordSetup_('SiswaJuara123', studentSalt);

    userSheet.getRange(2, 1, 2, 14).setValues([
      [
        'USR-ADMIN-001', 'Administrator NurOSN', 'admin@nurosn.id', adminHash, adminSalt,
        'admin', '-', 'Pusat Pembinaan NurOSN', 'Nasional', 'ACTIVE', 'PRO',
        '31/12/2030 23:59:59', nowStr, nowStr
      ],
      [
        'USR-STU-001', 'Alya Putri Ramadhani', 'alya.smp@nurosn.id', studentHash, studentSalt,
        'student', '8', 'SMP Negeri 1 Salatiga', 'OSN Provinsi', 'ACTIVE', 'FREE',
        '', nowStr, nowStr
      ]
    ]);

    var profSheet = ss.getSheetByName('Student_Profiles');
    if (profSheet.getLastRow() <= 1) {
      profSheet.getRange(2, 1, 1, 8).setValues([
        [
          'USR-STU-001', 45, 12, 9, 'LES-BIL-01',
          'Keterbagian dan Algoritma Pembagian Euclid',
          '["Langkah Pertama OSN","Penakluk Teori Bilangan"]', nowStr
        ]
      ]);
    }
  }

  var chapSheet = ss.getSheetByName('Domains_Chapters');
  if (chapSheet.getLastRow() <= 1) {
    chapSheet.getRange(2, 1, 4, 8).setValues([
      ['CHP-BIL-01', 'Bilangan', 'BIL-01', 'Teori Bilangan & Keterbagian', 'Konsep FPB, KPK, modulo, bilangan prima, dan persamaan Diophantine linear.', 1, 'PUBLISHED', nowStr],
      ['CHP-ALJ-01', 'Aljabar', 'ALJ-01', 'Manipulasi Aljabar & Sistem Persamaan', 'Pemfaktoran polinom, identitas aljabar, pertidaksamaan AM-GM, dan sistem persamaan.', 2, 'PUBLISHED', nowStr],
      ['CHP-GEO-01', 'Geometri dan Pengukuran', 'GEO-01', 'Kesebangunan Segitiga & Lingkaran', 'Dalil Menelaus, Ceva, sudut keliling, dan luas bangun datar kompleks.', 3, 'PUBLISHED', nowStr],
      ['CHP-DAT-01', 'Data dan Ketidakpastian', 'DAT-01', 'Kombinatorika & Peluang Diskrit', 'Prinsip perkalian, permutasi, kombinasi, dan prinsip sarang merpati (Pigeonhole).', 4, 'PUBLISHED', nowStr]
    ]);
  }

  var lesSheet = ss.getSheetByName('Lessons');
  if (lesSheet.getLastRow() <= 1) {
    var blocksBil = JSON.stringify([
      {
        type: 'teks',
        title: 'Konsep Dasar Keterbagian & Aritmetika Modular',
        body: 'Dalam olimpiade matematika, bilangan bulat $a$ dikatakan habis dibagi oleh bilangan bulat tak nol $b$ (ditulis $b \\mid a$) apabila terdapat bilangan bulat $k$ sehingga $$a = b \\times k$$ Jika dibagi $m$ bersisa $r$, kita menuliskannya dalam notasi kongruensi: $$a \\equiv r \\pmod{m}$$'
      },
      {
        type: 'rumus',
        title: 'Identitas Pangkat & Sisa Pembagian',
        body: 'Untuk setiap bilangan asli $n$ dan bilangan bulat $a, b$: $$a^n - b^n = (a - b)(a^{n-1} + a^{n-2}b + \\dots + b^{n-1})$$ Jika $a \\equiv b \\pmod{m}$, maka untuk setiap bilangan asli $k$ berlaku: $$a^k \\equiv b^k \\pmod{m}$$'
      },
      {
        type: 'contoh',
        title: 'Contoh Soal Tingkat OSN-K',
        body: 'Tentukan sisa pembagian $2^{2026} + 3^{2026}$ jika dibagi oleh $5$.\n\n**Pembahasan:**\nPerhatikan pola pangkat $2$ modulo $5$:\n$$\\begin{aligned} 2^1 &\\equiv 2 \\pmod{5} \\\\ 2^2 &= 4 \\equiv -1 \\pmod{5} \\\\ 2^{2026} &= (2^2)^{1013} \\equiv (-1)^{1013} = -1 \\equiv 4 \\pmod{5} \\end{aligned}$$\nSelanjutnya untuk pangkat $3$ modulo $5$:\n$$\\begin{aligned} 3^2 &= 9 \\equiv -1 \\pmod{5} \\\\ 3^{2026} &= (3^2)^{1013} \\equiv (-1)^{1013} = -1 \\equiv 4 \\pmod{5} \\end{aligned}$$\nJumlahkan keduanya:\n$$2^{2026} + 3^{2026} \\equiv 4 + 4 = 8 \\equiv \\boxed{3} \\pmod{5}$$'
      },
      {
        type: 'trik',
        title: 'Trik Cepat Residu Negatif (-1)',
        body: 'Saat mencari sisa pangkat besar, selalu cari pangkat kecil yang menghasilkan sisa $1$ atau $-1$ modulo pembagi agar perhitungan pangkat ribuan menyusut seketika.'
      }
    ]);

    var blocksAlj = JSON.stringify([
      {
        type: 'teks',
        title: 'Identitas Kuadrat & Pecahan Aljabar Bertingkat',
        body: 'Banyak soal aljabar OSN SMP terlihat rumit karena pangkat tinggi atau bentuk pecahan bertingkat, namun dapat disederhanakan menggunakan identitas dasar: $$(x + y)^2 = x^2 + 2xy + y^2$$ dan selisih dua kuadrat: $$x^2 - y^2 = (x - y)(x + y)$$'
      },
      {
        type: 'contoh',
        title: 'Contoh Sistem Persamaan Simetris',
        body: 'Diketahui sistem persamaan:\n$$\\begin{aligned} x + y &= 7 \\\\ xy &= 10 \\end{aligned}$$\nTentukan nilai dari $\\frac{1}{x^2} + \\frac{1}{y^2}$.\n\n**Pembahasan:**\nSamakan penyebut pecahan terlebih dahulu:\n$$\\frac{1}{x^2} + \\frac{1}{y^2} = \\frac{x^2 + y^2}{x^2 y^2} = \\frac{(x + y)^2 - 2xy}{(xy)^2}$$\nSubstitusikan nilai $x + y = 7$ dan $xy = 10$:\n$$\\frac{7^2 - 2(10)}{10^2} = \\frac{49 - 20}{100} = \\boxed{\\frac{29}{100}}$$'
      }
    ]);

    lesSheet.getRange(2, 1, 2, 11).setValues([
      [
        'LES-BIL-01', 'CHP-BIL-01', 'Bilangan', 'Keterbagian dan Aritmetika Modular',
        'Menengah', 'FREE', 'Memahami sifat habis dibagi, kongruensi modulo, dan pola sisa pangkat besar.',
        blocksBil, 1, 'PUBLISHED', nowStr
      ],
      [
        'LES-ALJ-01', 'CHP-ALJ-01', 'Aljabar', 'Identitas Aljabar & Pecahan Simetris',
        'Dasar', 'FREE', 'Teknik menyederhanakan bentuk kuadrat, akar, dan pecahan aljabar bertingkat.',
        blocksAlj, 1, 'PUBLISHED', nowStr
      ]
    ]);
  }

  var qSheet = ss.getSheetByName('Questions');
  if (qSheet.getLastRow() <= 1) {
    qSheet.getRange(2, 1, 6, 24).setValues([
      [
        'Q-OSN-001', 'ARSIP_OSN', '2025', 'Kabupaten/Kota', 'Arsip OSN-K Matematika SMP 2025',
        'Bilangan', 'CHP-BIL-01', '8', 'Menengah', 'FREE', 'PG',
        'Jika bilangan bulat positif $n$ memenuhi persamaan $\\frac{n^2 + 12}{n + 2}$ merupakan bilangan bulat, maka jumlah semua nilai $n$ yang mungkin adalah $\\dots$',
        '$10$', '$14$', '$18$', '$22$', 'D',
        'Ubah pembilang $n^2 + 12$ menjadi kelipatan $(n + 2)$ ditambah sisa konstanta menggunakan identitas $n^2 - 4 = (n - 2)(n + 2)$.',
        'Tuliskan $\\frac{n^2 + 12}{n + 2} = (n - 2) + \\frac{16}{n + 2}$. Karena $n$ bilangan bulat positif, maka $(n + 2)$ harus merupakan faktor positif dari $16$ yang lebih besar dari $2$.',
        '1. Diketahui: $n \\in \\mathbb{Z}^+$ dan $\\frac{n^2 + 12}{n + 2} \\in \\mathbb{Z}$.\n2. Ditanyakan: Jumlah seluruh nilai $n$ yang memenuhi.\n3. Konsep Matematika: Pembagian polinom dan faktor bilangan bulat.\n4. Rumus yang Diperlukan: $n^2 - 4 = (n - 2)(n + 2)$.\n5. Langkah Penyelesaian:\n$$\\begin{aligned} \\frac{n^2 + 12}{n + 2} &= \\frac{(n^2 - 4) + 16}{n + 2} \\\\ &= (n - 2) + \\frac{16}{n + 2} \\end{aligned}$$\n6. Perhitungan: Agar hasilnya bulat, $(n + 2)$ harus membagi $16$. Faktor positif dari $16$ adalah $1, 2, 4, 8, 16$. Karena $n \\geq 1$, maka $n + 2 \\geq 3$, sehingga:\n- $n + 2 = 4 \\implies n = 2$\n- $n + 2 = 8 \\implies n = 6$\n- $n + 2 = 16 \\implies n = 14$\nJumlah semua nilai $n = 2 + 6 + 14 = 22$.\n7. Jawaban Akhir: $$\\boxed{22}$$\n8. Alasan Pemilihan Metode: Pemisahan bagian bulat dan sisa pecahan mempersempit kandidat $n$ menjadi himpunan faktor hingga dari $16$.',
        'Dapat juga menggunakan pembagian bersusun polinom (Horner) untuk langsung memperoleh sisa $16$.',
        '', 'PUBLISHED', nowStr
      ],
      [
        'Q-OSN-002', 'ARSIP_OSN', '2025', 'Kabupaten/Kota', 'Arsip OSN-K Matematika SMP 2025',
        'Aljabar', 'CHP-ALJ-01', '8', 'Menengah', 'FREE', 'PG',
        'Diketahui sistem persamaan:\n$$\\begin{aligned} 2x + 3y &= 19 \\\\ 4x - y &= 17 \\end{aligned}$$\nNilai dari $\\sqrt{x^2 + y^2}$ adalah $\\dots$',
        '$4$', '$5$', '$\\sqrt{29}$', '$\\sqrt{34}$', 'D',
        'Eliminasi variabel $y$ dengan mengalikan persamaan kedua dengan $3$, lalu jumlahkan dengan persamaan pertama.',
        'Dari $14x = 70$ diperoleh $x = 5$, kemudian substitusikan untuk memperoleh $y = 3$, lalu hitung $\\sqrt{5^2 + 3^2}$.',
        '1. Diketahui: $2x + 3y = 19$ dan $4x - y = 17$.\n2. Ditanyakan: Nilai $\\sqrt{x^2 + y^2}$.\n3. Konsep Matematika: Sistem Persamaan Linear Dua Variabel (SPLDV) dan bentuk akar.\n4. Rumus yang Diperlukan: Eliminasi substitusi dan $\\sqrt{a^2 + b^2}$.\n5. Langkah Penyelesaian:\nKalikan persamaan kedua dengan $3$:\n$$\\begin{aligned} 2x + 3y &= 19 \\\\ 12x - 3y &= 51 \\end{aligned}$$\nJumlahkan kedua persamaan:\n$$14x = 70 \\implies x = \\frac{70}{14} = 5$$\nSubstitusikan $x = 5$ ke $4x - y = 17$:\n$$4(5) - y = 17 \\implies y = 20 - 17 = 3$$\n6. Perhitungan:\n$$\\sqrt{x^2 + y^2} = \\sqrt{5^2 + 3^2} = \\sqrt{25 + 9} = \\sqrt{34}$$\n7. Jawaban Akhir: $$\\boxed{\\sqrt{34}}$$\n8. Alasan Pemilihan Metode: Eliminasi langsung koefisien berlawanan tanda ($+3y$ dan $-3y$) menghindari pecahan pada langkah antara.',
        'Dapat menggunakan aturan Cramer dengan determinan matriks $2 \\times 2$.',
        '', 'PUBLISHED', nowStr
      ],
      [
        'Q-LAT-003', 'LATIHAN', '2026', 'Kabupaten/Kota', 'Bank Soal NurOSN',
        'Geometri dan Pengukuran', 'CHP-GEO-01', '8', 'Sulit', 'FREE', 'PG',
        'Sebuah segitiga siku-siku memiliki panjang sisi siku-siku $a = 6\\text{ cm}$ dan $b = 8\\text{ cm}$. Panjang jari-jari lingkaran dalam segitiga tersebut adalah $\\dots$',
        '$1\\text{ cm}$', '$2\\text{ cm}$', '$2,5\\text{ cm}$', '$3\\text{ cm}$', 'B',
        'Hitung terlebih dahulu panjang sisi miring $c$ menggunakan teorema Pythagoras $c = \\sqrt{a^2 + b^2}$.',
        'Gunakan rumus jari-jari lingkaran dalam segitiga siku-siku $r = \\frac{a + b - c}{2}$ atau $r = \\frac{L}{s}$.',
        '1. Diketahui: Segitiga siku-siku dengan $a = 6$, $b = 8$.\n2. Ditanyakan: Jari-jari lingkaran dalam ($r$).\n3. Konsep Matematika: Teorema Pythagoras dan lingkaran dalam segitiga.\n4. Rumus yang Diperlukan: $c = \\sqrt{a^2 + b^2}$ dan $r = \\frac{a + b - c}{2}$.\n5. Langkah Penyelesaian:\nHitung sisi miring $c$:\n$$c = \\sqrt{6^2 + 8^2} = \\sqrt{36 + 64} = \\sqrt{100} = 10$$\nHitung jari-jari lingkaran dalam:\n$$r = \\frac{6 + 8 - 10}{2} = \\frac{4}{2} = 2$$\n6. Perhitungan: Diperoleh $r = 2\\text{ cm}$.\n7. Jawaban Akhir: $$\\boxed{2\\text{ cm}}$$\n8. Alasan Pemilihan Metode: Rumus khusus $r = \\frac{a + b - c}{2}$ pada segitiga siku-siku jauh lebih cepat daripada menghitung semiperimeter terlebih dahulu.',
        'Menggunakan rumus umum $r = \\frac{\\text{Luas}}{s} = \\frac{\\frac{1}{2} \\times 6 \\times 8}{\\frac{6+8+10}{2}} = \\frac{24}{12} = 2$.',
        '', 'PUBLISHED', nowStr
      ],
      [
        'Q-LAT-004', 'LATIHAN', '2026', 'Kabupaten/Kota', 'Bank Soal NurOSN',
        'Data dan Ketidakpastian', 'CHP-DAT-01', '7', 'Mudah', 'FREE', 'PG',
        'Dari angka-angka $1, 2, 3, 4, 5$ akan disusun bilangan genap terdiri dari $3$ angka berbeda. Banyak bilangan yang dapat dibentuk adalah $\\dots$',
        '$18$', '$24$', '$36$', '$60$', 'B',
        'Agar bilangan tersebut genap, angka satuan (posisi paling belakang) harus dipilih dari angka genap yang tersedia yaitu $2$ atau $4$.',
        'Isi posisi satuan terlebih dahulu ($2$ pilihan), lalu posisi ratusan ($4$ sisa angka), dan puluhan ($3$ sisa angka).',
        '1. Diketahui: Himpunan angka $\\{1, 2, 3, 4, 5\\}$, disusun bilangan $3$ digit genap tanpa pengulangan.\n2. Ditanyakan: Banyak bilangan yang terbentuk.\n3. Konsep Matematika: Kaidah Pencacahan (Aturan Pengisian Tempat / Filling Slots).\n4. Rumus yang Diperlukan: $N = n_1 \\times n_2 \\times n_3$.\n5. Langkah Penyelesaian:\n- Slot Satuan (harus genap: $2$ atau $4$): ada $2$ pilihan.\n- Slot Ratusan (sisa dari $5$ angka setelah dipakai $1$): ada $4$ pilihan.\n- Slot Puluhan (sisa angka setelah dipakai $2$): ada $3$ pilihan.\n6. Perhitungan:\n$$N = 4 \\times 3 \\times 2 = 24$$\n7. Jawaban Akhir: $$\\boxed{24}$$\n8. Alasan Pemilihan Metode: Memulai pengisian dari slot bersyarat (satuan genap) mencegah terjadinya kasus tumpang tindih.',
        'Menghitung seluruh permutasi $P(5,3) = 60$ lalu dikalikan proporsi digit genap $\\frac{2}{5} \\times 60 = 24$.',
        '', 'PUBLISHED', nowStr
      ],
      [
        'Q-ARS-005', 'ARSIP_OSN', '2024', 'Provinsi', 'Arsip OSN-P Matematika SMP 2024',
        'Aljabar', 'CHP-ALJ-01', '9', 'Olimpiade', 'PRO', 'PG',
        'Jika $x + \\frac{1}{x} = 3$, maka nilai dari $x^4 + \\frac{1}{x^4}$ adalah $\\dots$',
        '$45$', '$47$', '$49$', '$81$', 'B',
        'Kuadratkan kedua ruas persamaan $x + \\frac{1}{x} = 3$ untuk menemukan nilai $x^2 + \\frac{1}{x^2}$ terlebih dahulu.',
        'Setelah memperoleh $x^2 + \\frac{1}{x^2} = 7$, kuadratkan kembali kedua ruas persamaan tersebut.',
        '1. Diketahui: $x + \\frac{1}{x} = 3$.\n2. Ditanyakan: Nilai $x^4 + \\frac{1}{x^4}$.\n3. Konsep Matematika: Identitas kuadrat bentuk resiprokal.\n4. Rumus yang Diperlukan: $\\left(a + \\frac{1}{a}\\right)^2 = a^2 + 2 + \\frac{1}{a^2}$.\n5. Langkah Penyelesaian:\nLangkah 1:\n$$\\begin{aligned} \\left(x + \\frac{1}{x}\\right)^2 &= 3^2 \\\\ x^2 + 2 + \\frac{1}{x^2} &= 9 \\\\ x^2 + \\frac{1}{x^2} &= 7 \\end{aligned}$$\nLangkah 2:\n$$\\begin{aligned} \\left(x^2 + \\frac{1}{x^2}\\right)^2 &= 7^2 \\\\ x^4 + 2 + \\frac{1}{x^4} &= 49 \\\\ x^4 + \\frac{1}{x^4} &= 47 \\end{aligned}$$\n6. Perhitungan: $49 - 2 = 47$.\n7. Jawaban Akhir: $$\\boxed{47}$$\n8. Alasan Pemilihan Metode: Pengkuadratan berulang secara bertahap jauh lebih cepat daripada mencari akar persamaan kuadrat $x^2 - 3x + 1 = 0$.',
        'Menggunakan identitas Newton atau relasi rekurensi $S_n = 3S_{n-1} - S_{n-2}$.',
        '', 'PUBLISHED', nowStr
      ],
      [
        'Q-LAT-006', 'LATIHAN', '2026', 'Provinsi', 'Bank Soal NurOSN',
        'Bilangan', 'CHP-BIL-01', '9', 'Olimpiade', 'PRO', 'ISIAN',
        'Tentukan dua digit terakhir dari $7^{2026}$.',
        '', '', '', '', '49',
        'Perhatikan pola dua digit terakhir (modulo $100$) dari pangkat $7$: $7^1 = 07, 7^2 = 49, 7^3 = 343, 7^4 = 2401$.',
        'Karena $7^4 \\equiv 1 \\pmod{100}$, bagi pangkat $2026$ dengan $4$ dan lihat sisanya.',
        '1. Diketahui: Bilangan berpangkat $7^{2026}$.\n2. Ditanyakan: Dua digit terakhir ($7^{2026} \\bmod 100$).\n3. Konsep Matematika: Aritmetika modular dan teorema Euler ($\\phi(100) = 40$, order $7$ mod $100$ adalah $4$).\n4. Rumus yang Diperlukan: $7^4 = 2401 \\equiv 1 \\pmod{100}$.\n5. Langkah Penyelesaian:\n$$\\begin{aligned} 2026 &= 4 \\times 506 + 2 \\\\ 7^{2026} &= (7^4)^{506} \\times 7^2 \\\\ &\\equiv 1^{506} \\times 49 \\pmod{100} \\end{aligned}$$\n6. Perhitungan: $1 \\times 49 = 49$.\n7. Jawaban Akhir: $$\\boxed{49}$$\n8. Alasan Pemilihan Metode: Memanfaatkan siklus $7^4 \\equiv 1 \\pmod{100}$ mereduksi pangkat ribuan menjadi $7^2$.',
        'Ekspansi binomial $(50 - 1)^{1013}$ modulo $100$.',
        '', 'PUBLISHED', nowStr
      ]
    ]);
  }

  var trickSheet = ss.getSheetByName('Tricks');
  if (trickSheet.getLastRow() <= 1) {
    trickSheet.getRange(2, 1, 2, 12).setValues([
      [
        'TRK-001', 'Aljabar', 'Trik Teleskopik Pecahan Berantai',
        'Menguraikan pecahan berbentuk $\\frac{1}{n(n+1)}$ menjadi selisih dua pecahan $\\frac{1}{n} - \\frac{1}{n+1}$ agar suku tengah saling meniadakan.',
        'Penyebut berupa perkalian dua faktor dengan selisih konstan.',
        'Hitung nilai dari $\\frac{1}{1 \\times 2} + \\frac{1}{2 \\times 3} + \\dots + \\frac{1}{99 \\times 100}$.',
        'Menyamakan penyebut seluruh $99$ pecahan ke KPK yang sangat besar (tidak efisien waktu).',
        '$$\\left(1 - \\frac{1}{2}\\right) + \\left(\\frac{1}{2} - \\frac{1}{3}\\right) + \\dots + \\left(\\frac{1}{99} - \\frac{1}{100}\\right) = 1 - \\frac{1}{100} = \\boxed{\\frac{99}{100}}$$',
        'Jika selisih faktor penyebut adalah $d$, wajib dikalikan faktor pengali $\\frac{1}{d}$ di depan kurung.',
        'FREE', 'PUBLISHED', nowStr
      ],
      [
        'TRK-002', 'Geometri dan Pengukuran', 'Trik Perbandingan Luas Segitiga Setinggi Sama',
        'Dua segitiga yang memiliki tinggi sama memiliki perbandingan luas yang tepat sama dengan perbandingan panjang alasnya.',
        'Titik puncak berimpit dan alas terletak pada satu garis lurus.',
        'Pada $\\triangle ABC$, titik $D$ pada $BC$ sehingga $BD : DC = 2 : 3$. Jika luas $\\triangle ABC = 50\\text{ cm}^2$, tentukan luas $\\triangle ABD$.',
        'Menghitung panjang alas dan tinggi masing-masing segitiga menggunakan trigonometri atau garis tinggi.',
        '$$\\text{Luas } \\triangle ABD = \\frac{2}{2 + 3} \\times 50 = \\frac{2}{5} \\times 50 = \\boxed{20\\text{ cm}^2}$$',
        'Pastikan kedua segitiga benar-benar berbagi garis tinggi yang tegak lurus terhadap garis alas yang sama.',
        'FREE', 'PUBLISHED', nowStr
      ]
    ]);
  }

  var setPacSheet = ss.getSheetByName('Practice_Sets');
  if (setPacSheet.getLastRow() <= 1) {
    setPacSheet.getRange(2, 1, 2, 13).setValues([
      [
        'PKT-OSNK-01', 'Simulasi Pemantapan OSN-K Paket 1', 'SIMULASI', 'Kabupaten/Kota',
        'Campuran Proporsional', 60, 4, 'UJIAN', 'FREE',
        '["Q-OSN-001","Q-OSN-002","Q-LAT-003","Q-LAT-004"]',
        'Simulasi terpadu mencakup 4 bidang utama OSN SMP dengan timer real-time.',
        'PUBLISHED', nowStr
      ],
      [
        'PKT-LAT-01', 'Drill Cepat Aljabar & Teori Bilangan', 'LATIHAN', 'Kabupaten/Kota',
        'Bilangan', 30, 3, 'BELAJAR', 'FREE',
        '["Q-OSN-001","Q-OSN-002","Q-ARS-005"]',
        'Latihan bertahap dilengkapi Hint 1 -> Hint 2 dan Pembahasan 8 Langkah.',
        'PUBLISHED', nowStr
      ]
    ]);
  }

  var pkgSheet = ss.getSheetByName('Subscription_Packages');
  if (pkgSheet.getLastRow() <= 1) {
    pkgSheet.getRange(2, 1, 3, 8).setValues([
      ['PKG-1M', 'NurOSN Pro 1 Bulan (Fokus OSN-K)', 30, 49000, 29000, 'Akses penuh seluruh Arsip OSN-P, Pembahasan 8 Langkah & Metode Alternatif, Simulasi Tanpa Batas.', 'FALSE', 'ACTIVE'],
      ['PKG-3M', 'NurOSN Pro 3 Bulan (Juara Provinsi)', 90, 129000, 75000, 'Paket terpopuler! Semua fitur Pro + Paket Simulasi OSN-P + Prioritas Evaluasi Isian Singkat.', 'TRUE', 'ACTIVE'],
      ['PKG-1Y', 'NurOSN Pro 1 Tahun (Pembinaan Penuh)', 365, 399000, 199000, 'Pendampingan belajar sepanjang tahun ajaran untuk kelas 7, 8, dan 9.', 'FALSE', 'ACTIVE']
    ]);
  }
}
