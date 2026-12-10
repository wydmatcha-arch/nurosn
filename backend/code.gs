/**
 * NurOSN (Nur Olimpiade Sains Nasional)
 * File: code.gs
 * Fungsi: Backend API, Caching Anti-Lag (CacheService), Pagination, Keamanan RBAC & Freemium
 */

var CACHE_TTL_SEC = 300;

function doGet(e) {
  var template = HtmlService.createTemplateFromFile('index');
  return template.evaluate()
    .setTitle('NurOSN — Platform Persiapan OSN Matematika SMP')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=5.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getNowWIB_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');
}

function getDateStampWIB_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd');
}

function hashPassword_(password, salt) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password) + ':' + String(salt));
  var hex = '';
  for (var i = 0; i < raw.length; i++) {
    var v = (raw[i] + 256) % 256;
    var h = v.toString(16);
    if (h.length === 1) hex += '0';
    hex += h;
  }
  return hex;
}

function generateSequentialId_(sheet, prefix) {
  var datePart = getDateStampWIB_();
  var fullPrefix = prefix + '-' + datePart + '-';
  var lastRow = sheet.getLastRow();
  var maxNum = 0;
  if (lastRow > 1) {
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (var i = 0; i < ids.length; i++) {
      var val = String(ids[i][0] || '');
      if (val.indexOf(fullPrefix) === 0) {
        var numStr = val.substring(fullPrefix.length);
        var num = parseInt(numStr, 10);
        if (!isNaN(num) && num > maxNum) {
          maxNum = num;
        }
      }
    }
  }
  var nextNum = String(maxNum + 1);
  while (nextNum.length < 4) {
    nextNum = '0' + nextNum;
  }
  return fullPrefix + nextNum;
}

function invalidateAppCache_() {
  try {
    var cache = CacheService.getScriptCache();
    cache.removeAll([
      'nurosn_bootstrap_meta',
      'nurosn_practice_sets_meta',
      'nurosn_chapters_meta',
      'nurosn_settings_map'
    ]);
  } catch (err) {}
}

function ensureSheetReady_(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    setupDatabase();
    sheet = ss.getSheetByName(sheetName);
  }
  return sheet;
}

function checkUserProStatus_(ss, userId) {
  if (!userId) return { isPro: false, planType: 'FREE' };
  var sheet = ensureSheetReady_(ss, 'Users');
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { isPro: false, planType: 'FREE' };
  var rows = sheet.getRange(2, 1, lastRow - 1, 14).getDisplayValues();
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] === userId) {
      var role = rows[i][5];
      var plan = rows[i][10];
      if (role === 'admin' || plan === 'PRO') {
        return { isPro: true, planType: 'PRO', role: role };
      }
      return { isPro: false, planType: 'FREE', role: role };
    }
  }
  return { isPro: false, planType: 'FREE', role: 'student' };
}

function apiGetBootstrapData() {
  var startMs = new Date().getTime();
  try {
    var cache = CacheService.getScriptCache();
    var cached = cache.get('nurosn_bootstrap_meta');
    if (cached) {
      var parsed = JSON.parse(cached);
      parsed.serverLatencyMs = new Date().getTime() - startMs;
      parsed.fromCache = true;
      return parsed;
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var setSheet = ensureSheetReady_(ss, 'App_Settings');
    var chapSheet = ensureSheetReady_(ss, 'Domains_Chapters');
    var pkgSheet = ensureSheetReady_(ss, 'Subscription_Packages');
    var pracSheet = ensureSheetReady_(ss, 'Practice_Sets');

    var settings = {};
    if (setSheet.getLastRow() > 1) {
      var sVals = setSheet.getRange(2, 1, setSheet.getLastRow() - 1, 2).getDisplayValues();
      for (var i = 0; i < sVals.length; i++) {
        settings[sVals[i][0]] = sVals[i][1];
      }
    }

    var chapters = [];
    if (chapSheet.getLastRow() > 1) {
      var cVals = chapSheet.getRange(2, 1, chapSheet.getLastRow() - 1, 8).getDisplayValues();
      for (var j = 0; j < cVals.length; j++) {
        if (cVals[j][6] === 'PUBLISHED') {
          chapters.push({
            chapter_id: cVals[j][0],
            bidang: cVals[j][1],
            kode_bab: cVals[j][2],
            judul_bab: cVals[j][3],
            deskripsi: cVals[j][4],
            urutan: parseInt(cVals[j][5], 10) || 1
          });
        }
      }
    }

    var packages = [];
    if (pkgSheet.getLastRow() > 1) {
      var pVals = pkgSheet.getRange(2, 1, pkgSheet.getLastRow() - 1, 8).getDisplayValues();
      for (var k = 0; k < pVals.length; k++) {
        if (pVals[k][7] === 'ACTIVE') {
          packages.push({
            package_id: pVals[k][0],
            nama_paket: pVals[k][1],
            durasi_hari: parseInt(pVals[k][2], 10) || 30,
            harga_normal: parseInt(pVals[k][3], 10) || 0,
            harga_promo: parseInt(pVals[k][4], 10) || 0,
            deskripsi_fitur: pVals[k][5],
            is_popular: pVals[k][6] === 'TRUE'
          });
        }
      }
    }

    var practiceSets = [];
    if (pracSheet.getLastRow() > 1) {
      var psVals = pracSheet.getRange(2, 1, pracSheet.getLastRow() - 1, 13).getDisplayValues();
      for (var m = 0; m < psVals.length; m++) {
        if (psVals[m][11] === 'PUBLISHED') {
          practiceSets.push({
            set_id: psVals[m][0],
            judul_paket: psVals[m][1],
            kategori_paket: psVals[m][2],
            tingkat_osn: psVals[m][3],
            bidang_fokus: psVals[m][4],
            durasi_menit: parseInt(psVals[m][5], 10) || 60,
            jumlah_soal: parseInt(psVals[m][6], 10) || 0,
            mode_default: psVals[m][7],
            akses_level: psVals[m][8],
            deskripsi: psVals[m][10]
          });
        }
      }
    }

    var result = {
      ok: true,
      settings: settings,
      chapters: chapters,
      packages: packages,
      practiceSets: practiceSets,
      fromCache: false,
      serverLatencyMs: new Date().getTime() - startMs
    };

    try {
      cache.put('nurosn_bootstrap_meta', JSON.stringify(result), CACHE_TTL_SEC);
    } catch (eCache) {}

    return result;
  } catch (err) {
    return { ok: false, message: 'Gagal memuat konfigurasi sistem: ' + err.message };
  }
}

function apiLoginUser(payload) {
  try {
    var email = String((payload && payload.email) || '').trim().toLowerCase();
    var password = String((payload && payload.password) || '');
    var loginPortal = String((payload && payload.portal) || 'student');

    if (!email || !password) {
      return { ok: false, message: 'Email dan kata sandi wajib diisi.' };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var userSheet = ensureSheetReady_(ss, 'Users');
    var lastRow = userSheet.getLastRow();
    if (lastRow <= 1) {
      return { ok: false, message: 'Akun tidak ditemukan.' };
    }

    var rows = userSheet.getRange(2, 1, lastRow - 1, 14).getDisplayValues();
    var nowStr = getNowWIB_();

    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (String(r[2]).trim().toLowerCase() === email) {
        if (r[9] !== 'ACTIVE') {
          return { ok: false, message: 'Akun dinonaktifkan. Hubungi pengelola NurOSN.' };
        }
        var role = r[5];
        if (loginPortal === 'admin' && role !== 'admin') {
          return { ok: false, message: 'Akses ditolak. Akun ini tidak memiliki hak akses Administrator.' };
        }
        if (loginPortal === 'student' && role === 'admin') {
          return { ok: false, message: 'Gunakan portal Login Khusus Admin untuk masuk sebagai pengelola.' };
        }

        var expectedHash = r[3];
        var salt = r[4];
        var actualHash = hashPassword_(password, salt);
        if (actualHash !== expectedHash) {
          return { ok: false, message: 'Email atau kata sandi tidak sesuai.' };
        }

        userSheet.getRange(i + 2, 14).setValue(nowStr);
        SpreadsheetApp.flush();

        var userObj = {
          user_id: r[0],
          nama_lengkap: r[1],
          email: r[2],
          role: role,
          kelas: r[6],
          asal_sekolah: r[7],
          target_osn: r[8],
          plan_type: r[10],
          pro_expired_at: r[11]
        };

        return { ok: true, user: userObj };
      }
    }
    return { ok: false, message: 'Email atau kata sandi tidak sesuai.' };
  } catch (err) {
    return { ok: false, message: 'Terjadi kesalahan saat masuk: ' + err.message };
  }
}

function apiRegisterStudent(payload) {
  try {
    var nama = String((payload && payload.nama_lengkap) || '').trim();
    var email = String((payload && payload.email) || '').trim().toLowerCase();
    var password = String((payload && payload.password) || '');
    var kelas = String((payload && payload.kelas) || '8').trim();
    var sekolah = String((payload && payload.asal_sekolah) || '').trim();
    var target = String((payload && payload.target_osn) || 'OSN Kabupaten/Kota').trim();

    if (!nama || !email || password.length < 6) {
      return { ok: false, message: 'Lengkapi nama, email valid, dan kata sandi minimal 6 karakter.' };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var userSheet = ensureSheetReady_(ss, 'Users');
    var lastRow = userSheet.getLastRow();

    if (lastRow > 1) {
      var emails = userSheet.getRange(2, 3, lastRow - 1, 1).getDisplayValues();
      for (var i = 0; i < emails.length; i++) {
        if (String(emails[i][0]).trim().toLowerCase() === email) {
          return { ok: false, message: 'Email sudah terdaftar. Silakan langsung masuk.' };
        }
      }
    }

    var nowStr = getNowWIB_();
    var userId = 'USR-' + getDateStampWIB_() + '-' + String(Math.floor(1000 + Math.random() * 9000));
    var salt = 'salt_' + new Date().getTime();
    var pwdHash = hashPassword_(password, salt);

    userSheet.appendRow([
      userId, nama, email, pwdHash, salt, 'student',
      kelas, sekolah, target, 'ACTIVE', 'FREE', '', nowStr, nowStr
    ]);

    var profSheet = ensureSheetReady_(ss, 'Student_Profiles');
    profSheet.appendRow([
      userId, 30, 0, 0, '', '', '["Langkah Pertama OSN"]', nowStr
    ]);

    SpreadsheetApp.flush();

    return {
      ok: true,
      user: {
        user_id: userId,
        nama_lengkap: nama,
        email: email,
        role: 'student',
        kelas: kelas,
        asal_sekolah: sekolah,
        target_osn: target,
        plan_type: 'FREE',
        pro_expired_at: ''
      }
    };
  } catch (err) {
    return { ok: false, message: 'Gagal mendaftar: ' + err.message };
  }
}

function apiGetLessons(params) {
  try {
    var bidang = String((params && params.bidang) || '').trim();
    var chapterId = String((params && params.chapter_id) || '').trim();
    var lessonId = String((params && params.lesson_id) || '').trim();
    var userId = String((params && params.user_id) || '').trim();

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var proInfo = checkUserProStatus_(ss, userId);
    var sheet = ensureSheetReady_(ss, 'Lessons');
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { ok: true, items: [] };

    var rows = sheet.getRange(2, 1, lastRow - 1, 11).getDisplayValues();
    var items = [];

    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (r[9] !== 'PUBLISHED') continue;
      if (bidang && r[2] !== bidang) continue;
      if (chapterId && r[1] !== chapterId) continue;
      if (lessonId && r[0] !== lessonId) continue;

      var isLocked = (r[5] === 'PRO' && !proInfo.isPro);
      items.push({
        lesson_id: r[0],
        chapter_id: r[1],
        bidang: r[2],
        judul_subbab: r[3],
        level_kesulitan: r[4],
        akses_level: r[5],
        ringkasan_singkat: r[6],
        konten_blocks_json: (lessonId && !isLocked) ? r[7] : '[]',
        is_locked: isLocked,
        urutan: parseInt(r[8], 10) || 1
      });
    }

    items.sort(function(a, b) { return a.urutan - b.urutan; });
    return { ok: true, items: items };
  } catch (err) {
    return { ok: false, message: 'Gagal memuat materi: ' + err.message };
  }
}

function apiGetQuestionsPaginated(params) {
  try {
    var tipeSumber = String((params && params.tipe_sumber) || '').trim();
    var tahun = String((params && params.tahun) || '').trim();
    var tingkat = String((params && params.tingkat) || '').trim();
    var bidang = String((params && params.bidang) || '').trim();
    var kesulitan = String((params && params.kesulitan) || '').trim();
    var keyword = String((params && params.keyword) || '').trim().toLowerCase();
    var offset = parseInt((params && params.offset) || 0, 10) || 0;
    var limit = parseInt((params && params.limit) || 10, 10) || 10;
    var includeAdminDrafts = Boolean(params && params.include_drafts);
    var userId = String((params && params.user_id) || '').trim();

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var proInfo = checkUserProStatus_(ss, userId);
    var sheet = ensureSheetReady_(ss, 'Questions');
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { ok: true, items: [], total: 0, hasMore: false };

    var rows = sheet.getRange(2, 1, lastRow - 1, 24).getDisplayValues();
    var matched = [];

    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (!includeAdminDrafts && r[22] !== 'PUBLISHED') continue;
      if (tipeSumber && r[1] !== tipeSumber) continue;
      if (tahun && r[2] !== tahun) continue;
      if (tingkat && r[3] !== tingkat) continue;
      if (bidang && r[5] !== bidang) continue;
      if (kesulitan && r[8] !== kesulitan) continue;
      if (keyword) {
        var hay = (r[0] + ' ' + r[4] + ' ' + r[5] + ' ' + r[11]).toLowerCase();
        if (hay.indexOf(keyword) === -1) continue;
      }

      var isLocked = (!includeAdminDrafts && r[9] === 'PRO' && !proInfo.isPro);
      matched.push({
        question_id: r[0],
        tipe_sumber: r[1],
        tahun_osn: r[2],
        tingkat_osn: r[3],
        sumber_resmi: r[4],
        bidang: r[5],
        chapter_id: r[6],
        kelas_target: r[7],
        kesulitan: r[8],
        akses_level: r[9],
        tipe_soal: r[10],
        pertanyaan_latex: r[11],
        opsi_a: r[12],
        opsi_b: r[13],
        opsi_c: r[14],
        opsi_d: r[15],
        kunci_jawaban: includeAdminDrafts ? r[16] : '',
        hint_1: isLocked ? 'Upgrade ke NurOSN Pro untuk membuka petunjuk bertingkat.' : r[17],
        hint_2: isLocked ? 'Upgrade ke NurOSN Pro untuk membuka petunjuk kedua.' : r[18],
        pembahasan_8_langkah: isLocked ? 'LOCKED_PRO' : r[19],
        metode_alternatif: isLocked ? 'LOCKED_PRO' : r[20],
        gambar_url: r[21],
        status: r[22],
        is_locked: isLocked
      });
    }

    var total = matched.length;
    var sliced = matched.slice(offset, offset + limit);
    return {
      ok: true,
      items: sliced,
      total: total,
      hasMore: (offset + limit) < total
    };
  } catch (err) {
    return { ok: false, message: 'Gagal memuat daftar soal: ' + err.message };
  }
}

function apiStartPracticeSession(params) {
  try {
    var setId = String((params && params.set_id) || '').trim();
    var bidang = String((params && params.bidang) || '').trim();
    var kesulitan = String((params && params.kesulitan) || '').trim();
    var jumlahSoal = parseInt((params && params.jumlah_soal) || 5, 10) || 5;
    var acak = Boolean(params && params.acak);
    var userId = String((params && params.user_id) || '').trim();

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var proInfo = checkUserProStatus_(ss, userId);
    var qSheet = ensureSheetReady_(ss, 'Questions');
    var qLast = qSheet.getLastRow();
    if (qLast <= 1) return { ok: false, message: 'Bank soal belum tersedia.' };

    var qRows = qSheet.getRange(2, 1, qLast - 1, 24).getDisplayValues();
    var qMap = {};
    var pool = [];

    for (var i = 0; i < qRows.length; i++) {
      var r = qRows[i];
      if (r[22] !== 'PUBLISHED') continue;
      if (r[9] === 'PRO' && !proInfo.isPro) continue;

      var isLocked = (r[9] === 'PRO' && !proInfo.isPro);
      var qObj = {
        question_id: r[0],
        tipe_sumber: r[1],
        tahun_osn: r[2],
        tingkat_osn: r[3],
        sumber_resmi: r[4],
        bidang: r[5],
        kesulitan: r[8],
        akses_level: r[9],
        tipe_soal: r[10],
        pertanyaan_latex: r[11],
        opsi_a: r[12],
        opsi_b: r[13],
        opsi_c: r[14],
        opsi_d: r[15],
        kunci_jawaban: r[16],
        hint_1: r[17],
        hint_2: r[18],
        pembahasan_8_langkah: isLocked ? 'LOCKED_PRO' : r[19],
        metode_alternatif: isLocked ? 'LOCKED_PRO' : r[20],
        gambar_url: r[21]
      };
      qMap[r[0]] = qObj;

      if (!setId) {
        if (bidang && bidang !== 'CAMPURAN' && r[5] !== bidang) continue;
        if (kesulitan && kesulitan !== 'SEMUA' && r[8] !== kesulitan) continue;
        pool.push(qObj);
      }
    }

    var selected = [];
    var sessionTitle = 'Latihan Mandiri OSN';
    var durasiMenit = 30;
    var modeDefault = String((params && params.mode) || 'BELAJAR');

    if (setId) {
      var setSheet = ensureSheetReady_(ss, 'Practice_Sets');
      var sLast = setSheet.getLastRow();
      if (sLast > 1) {
        var sRows = setSheet.getRange(2, 1, sLast - 1, 13).getDisplayValues();
        for (var j = 0; j < sRows.length; j++) {
          if (sRows[j][0] === setId) {
            if (sRows[j][8] === 'PRO' && !proInfo.isPro) {
              return { ok: false, message: 'Paket ini khusus anggota NurOSN Pro.' };
            }
            sessionTitle = sRows[j][1];
            durasiMenit = parseInt(sRows[j][5], 10) || 60;
            modeDefault = sRows[j][7] || modeDefault;
            var idList = [];
            try { idList = JSON.parse(sRows[j][9] || '[]'); } catch (e) {}
            for (var k = 0; k < idList.length; k++) {
              if (qMap[idList[k]]) selected.push(qMap[idList[k]]);
            }
            break;
          }
        }
      }
    } else {
      if (acak) {
        pool.sort(function() { return Math.random() - 0.5; });
      }
      selected = pool.slice(0, jumlahSoal);
      if (bidang && bidang !== 'CAMPURAN') sessionTitle = 'Latihan Bidang ' + bidang;
    }

    if (selected.length === 0) {
      return { ok: false, message: 'Tidak ada soal yang cocok dengan kriteria filter atau level akses Anda.' };
    }

    return {
      ok: true,
      session: {
        session_key: 'SES-' + new Date().getTime(),
        set_id: setId || 'CUSTOM',
        judul_paket: sessionTitle,
        durasi_menit: durasiMenit,
        mode: modeDefault,
        questions: selected
      }
    };
  } catch (err) {
    return { ok: false, message: 'Gagal memulai sesi latihan: ' + err.message };
  }
}

function apiSubmitAttempt(payload) {
  try {
    var userId = String((payload && payload.user_id) || '').trim();
    var namaSiswa = String((payload && payload.nama_siswa) || 'Siswa NurOSN').trim();
    var setId = String((payload && payload.set_id) || 'CUSTOM').trim();
    var judulPaket = String((payload && payload.judul_paket) || 'Latihan OSN').trim();
    var mode = String((payload && payload.mode) || 'BELAJAR').trim();
    var jawabanMap = (payload && payload.jawaban_map) || {};
    var questionIds = (payload && payload.question_ids) || [];
    var durasiDetik = parseInt((payload && payload.durasi_detik) || 0, 10) || 0;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var qSheet = ensureSheetReady_(ss, 'Questions');
    var qLast = qSheet.getLastRow();
    var qRows = qLast > 1 ? qSheet.getRange(2, 1, qLast - 1, 24).getDisplayValues() : [];
    var qMap = {};
    for (var i = 0; i < qRows.length; i++) {
      qMap[qRows[i][0]] = qRows[i];
    }

    var benar = 0;
    var salah = 0;
    var kosong = 0;
    var adaIsian = false;
    var domainStats = {
      'Bilangan': { total: 0, benar: 0 },
      'Aljabar': { total: 0, benar: 0 },
      'Geometri dan Pengukuran': { total: 0, benar: 0 },
      'Data dan Ketidakpastian': { total: 0, benar: 0 }
    };

    for (var j = 0; j < questionIds.length; j++) {
      var qid = questionIds[j];
      var qRow = qMap[qid];
      if (!qRow) continue;

      var bidang = qRow[5] || 'Bilangan';
      if (!domainStats[bidang]) domainStats[bidang] = { total: 0, benar: 0 };
      domainStats[bidang].total++;

      var tipeSoal = qRow[10];
      var kunci = String(qRow[16] || '').trim().toUpperCase();
      var jwb = String(jawabanMap[qid] || '').trim().toUpperCase();

      if (!jwb) {
        kosong++;
      } else if (tipeSoal === 'ISIAN') {
        adaIsian = true;
        if (jwb === kunci) {
          benar++;
          domainStats[bidang].benar++;
        } else {
          salah++;
        }
      } else {
        if (jwb === kunci) {
          benar++;
          domainStats[bidang].benar++;
        } else {
          salah++;
        }
      }
    }

    var totalSoal = questionIds.length || 1;
    var skorPersen = Math.round((benar / totalSoal) * 100);
    var statusPenilaian = adaIsian ? 'SELESAI (TERMASUK ISIAN)' : 'SELESAI';

    var attSheet = ensureSheetReady_(ss, 'Attempts');
    var attemptId = generateSequentialId_(attSheet, 'ATT');
    var nowStr = getNowWIB_();

    attSheet.appendRow([
      attemptId, userId, namaSiswa, setId, judulPaket, mode,
      skorPersen, benar, salah, kosong, statusPenilaian,
      JSON.stringify(domainStats), JSON.stringify(jawabanMap),
      durasiDetik, nowStr
    ]);

    if (userId) {
      var profSheet = ensureSheetReady_(ss, 'Student_Profiles');
      var pLast = profSheet.getLastRow();
      if (pLast > 1) {
        var pRows = profSheet.getRange(2, 1, pLast - 1, 8).getDisplayValues();
        for (var k = 0; k < pRows.length; k++) {
          if (pRows[k][0] === userId) {
            var prevSoal = parseInt(pRows[k][2], 10) || 0;
            var prevBenar = parseInt(pRows[k][3], 10) || 0;
            profSheet.getRange(k + 2, 3, 1, 2).setValues([[prevSoal + totalSoal, prevBenar + benar]]);
            profSheet.getRange(k + 2, 8).setValue(nowStr);
            break;
          }
        }
      }
    }

    SpreadsheetApp.flush();

    return {
      ok: true,
      result: {
        attempt_id: attemptId,
        skor_persen: skorPersen,
        benar: benar,
        salah: salah,
        kosong: kosong,
        total_soal: totalSoal,
        status_penilaian: statusPenilaian,
        domain_stats: domainStats,
        submitted_at: nowStr
      }
    };
  } catch (err) {
    return { ok: false, message: 'Gagal menyimpan hasil ujian: ' + err.message };
  }
}

function apiGetStudentDashboard(userId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var proInfo = checkUserProStatus_(ss, userId);
    var attSheet = ensureSheetReady_(ss, 'Attempts');
    var aLast = attSheet.getLastRow();

    var history = [];
    var domainAgg = {
      'Bilangan': { total: 0, benar: 0 },
      'Aljabar': { total: 0, benar: 0 },
      'Geometri dan Pengukuran': { total: 0, benar: 0 },
      'Data dan Ketidakpastian': { total: 0, benar: 0 }
    };

    if (aLast > 1) {
      var aRows = attSheet.getRange(2, 1, aLast - 1, 15).getDisplayValues();
      for (var i = aRows.length - 1; i >= 0; i--) {
        var r = aRows[i];
        if (r[1] === userId) {
          if (history.length < 10) {
            history.push({
              attempt_id: r[0],
              judul_paket: r[4],
              mode: r[5],
              skor_persen: parseInt(r[6], 10) || 0,
              benar: parseInt(r[7], 10) || 0,
              submitted_at: r[14]
            });
          }
          try {
            var ds = JSON.parse(r[11] || '{}');
            var keys = Object.keys(domainAgg);
            for (var k = 0; k < keys.length; k++) {
              var b = keys[k];
              if (ds[b]) {
                domainAgg[b].total += (parseInt(ds[b].total, 10) || 0);
                domainAgg[b].benar += (parseInt(ds[b].benar, 10) || 0);
              }
            }
          } catch (e) {}
        }
      }
    }

    return {
      ok: true,
      planType: proInfo.planType,
      history: history,
      domainMastery: domainAgg
    };
  } catch (err) {
    return { ok: false, message: 'Gagal memuat dashboard siswa: ' + err.message };
  }
}

function apiGetTricks(bidang) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureSheetReady_(ss, 'Tricks');
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { ok: true, items: [] };

    var rows = sheet.getRange(2, 1, lastRow - 1, 12).getDisplayValues();
    var list = [];
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (r[10] !== 'PUBLISHED') continue;
      if (bidang && bidang !== 'SEMUA' && r[1] !== bidang) continue;
      list.push({
        trick_id: r[0],
        bidang: r[1],
        judul_trik: r[2],
        konsep_inti: r[3],
        syarat_penggunaan: r[4],
        contoh_soal_latex: r[5],
        metode_biasa_latex: r[6],
        metode_cepat_latex: r[7],
        batasan_trik: r[8],
        akses_level: r[9]
      });
    }
    return { ok: true, items: list };
  } catch (err) {
    return { ok: false, message: 'Gagal memuat trik OSN: ' + err.message };
  }
}

function apiCreateSubscriptionOrder(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var subSheet = ensureSheetReady_(ss, 'Subscriptions');
    var trxId = generateSequentialId_(subSheet, 'TRX');
    var nowStr = getNowWIB_();

    subSheet.appendRow([
      trxId,
      String(payload.user_id || ''),
      String(payload.nama_siswa || ''),
      String(payload.email || ''),
      String(payload.package_id || ''),
      String(payload.nama_paket || ''),
      String(payload.nominal || '0'),
      String(payload.metode_pembayaran || 'Transfer / QRIS'),
      String(payload.bukti_url || ''),
      'PENDING',
      'Menunggu verifikasi admin',
      nowStr,
      ''
    ]);
    SpreadsheetApp.flush();
    return { ok: true, trx_id: trxId };
  } catch (err) {
    return { ok: false, message: 'Gagal membuat pesanan Pro: ' + err.message };
  }
}

function verifyAdminRole_(ss, adminUserId) {
  var info = checkUserProStatus_(ss, adminUserId);
  return info.role === 'admin';
}

function apiAdminGetOverview(adminUserId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!verifyAdminRole_(ss, adminUserId)) {
      return { ok: false, message: 'Akses ditolak.' };
    }

    var users = ensureSheetReady_(ss, 'Users').getLastRow() - 1;
    var lessons = ensureSheetReady_(ss, 'Lessons').getLastRow() - 1;
    var questions = ensureSheetReady_(ss, 'Questions').getLastRow() - 1;
    var sets = ensureSheetReady_(ss, 'Practice_Sets').getLastRow() - 1;
    var attempts = ensureSheetReady_(ss, 'Attempts').getLastRow() - 1;

    var subSheet = ensureSheetReady_(ss, 'Subscriptions');
    var subs = [];
    if (subSheet.getLastRow() > 1) {
      var sRows = subSheet.getRange(2, 1, subSheet.getLastRow() - 1, 13).getDisplayValues();
      for (var i = sRows.length - 1; i >= 0; i--) {
        subs.push({
          trx_id: sRows[i][0],
          user_id: sRows[i][1],
          nama_siswa: sRows[i][2],
          email: sRows[i][3],
          nama_paket: sRows[i][5],
          nominal: sRows[i][6],
          bukti_url: sRows[i][8],
          status_verifikasi: sRows[i][9],
          created_at: sRows[i][11]
        });
      }
    }

    return {
      ok: true,
      stats: {
        totalUsers: Math.max(0, users),
        totalLessons: Math.max(0, lessons),
        totalQuestions: Math.max(0, questions),
        totalSets: Math.max(0, sets),
        totalAttempts: Math.max(0, attempts)
      },
      subscriptions: subs
    };
  } catch (err) {
    return { ok: false, message: 'Gagal memuat statistik admin: ' + err.message };
  }
}

function apiAdminSaveQuestion(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!verifyAdminRole_(ss, payload.admin_user_id)) {
      return { ok: false, message: 'Akses admin tidak valid.' };
    }

    var sheet = ensureSheetReady_(ss, 'Questions');
    var nowStr = getNowWIB_();
    var qid = String(payload.question_id || '').trim() || ('Q-' + getDateStampWIB_() + '-' + Math.floor(100 + Math.random() * 900));

    var rowData = [
      qid,
      String(payload.tipe_sumber || 'LATIHAN'),
      String(payload.tahun_osn || '2026'),
      String(payload.tingkat_osn || 'Kabupaten/Kota'),
      String(payload.sumber_resmi || 'Bank Soal NurOSN'),
      String(payload.bidang || 'Bilangan'),
      String(payload.chapter_id || 'CHP-BIL-01'),
      String(payload.kelas_target || '8'),
      String(payload.kesulitan || 'Menengah'),
      String(payload.akses_level || 'FREE'),
      String(payload.tipe_soal || 'PG'),
      String(payload.pertanyaan_latex || ''),
      String(payload.opsi_a || ''),
      String(payload.opsi_b || ''),
      String(payload.opsi_c || ''),
      String(payload.opsi_d || ''),
      String(payload.kunci_jawaban || 'A').toUpperCase(),
      String(payload.hint_1 || ''),
      String(payload.hint_2 || ''),
      String(payload.pembahasan_8_langkah || ''),
      String(payload.metode_alternatif || ''),
      String(payload.gambar_url || ''),
      String(payload.status || 'PUBLISHED'),
      nowStr
    ];

    var lastRow = sheet.getLastRow();
    var updated = false;
    if (lastRow > 1) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (var i = 0; i < ids.length; i++) {
        if (ids[i][0] === qid) {
          sheet.getRange(i + 2, 1, 1, rowData.length).setValues([rowData]);
          updated = true;
          break;
        }
      }
    }
    if (!updated) {
      sheet.appendRow(rowData);
    }

    SpreadsheetApp.flush();
    invalidateAppCache_();
    return { ok: true, question_id: qid, updated: updated };
  } catch (err) {
    return { ok: false, message: 'Gagal menyimpan soal: ' + err.message };
  }
}

function apiAdminSaveLesson(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!verifyAdminRole_(ss, payload.admin_user_id)) {
      return { ok: false, message: 'Akses admin tidak valid.' };
    }

    var sheet = ensureSheetReady_(ss, 'Lessons');
    var nowStr = getNowWIB_();
    var lid = String(payload.lesson_id || '').trim() || ('LES-' + getDateStampWIB_() + '-' + Math.floor(100 + Math.random() * 900));

    var blocks = JSON.stringify([
      {
        type: 'teks',
        title: String(payload.judul_subbab || 'Materi OSN'),
        body: String(payload.konten_latex || '')
      },
      {
        type: 'contoh',
        title: 'Contoh Soal & Pembahasan',
        body: String(payload.contoh_latex || '')
      }
    ]);

    var rowData = [
      lid,
      String(payload.chapter_id || 'CHP-BIL-01'),
      String(payload.bidang || 'Bilangan'),
      String(payload.judul_subbab || ''),
      String(payload.level_kesulitan || 'Menengah'),
      String(payload.akses_level || 'FREE'),
      String(payload.ringkasan_singkat || ''),
      blocks,
      parseInt(payload.urutan || 1, 10) || 1,
      String(payload.status || 'PUBLISHED'),
      nowStr
    ];

    sheet.appendRow(rowData);
    SpreadsheetApp.flush();
    invalidateAppCache_();
    return { ok: true, lesson_id: lid };
  } catch (err) {
    return { ok: false, message: 'Gagal menyimpan materi: ' + err.message };
  }
}

function apiAdminSmartExamBuilder(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!verifyAdminRole_(ss, payload.admin_user_id)) {
      return { ok: false, message: 'Akses admin tidak valid.' };
    }

    var judul = String(payload.judul_paket || 'Paket Simulasi OSN Otomatis').trim();
    var tingkat = String(payload.tingkat_osn || 'Kabupaten/Kota').trim();
    var totalTarget = parseInt(payload.jumlah_soal || 10, 10) || 10;
    var durasi = parseInt(payload.durasi_menit || 90, 10) || 90;
    var akses = String(payload.akses_level || 'FREE').trim();

    var quotas = {
      'Bilangan': Math.max(1, Math.round(totalTarget * 0.30)),
      'Aljabar': Math.max(1, Math.round(totalTarget * 0.30)),
      'Geometri dan Pengukuran': Math.max(1, Math.round(totalTarget * 0.25)),
      'Data dan Ketidakpastian': Math.max(1, totalTarget - (Math.round(totalTarget * 0.30) * 2 + Math.round(totalTarget * 0.25)))
    };

    var qSheet = ensureSheetReady_(ss, 'Questions');
    var qLast = qSheet.getLastRow();
    var byDomain = {
      'Bilangan': [],
      'Aljabar': [],
      'Geometri dan Pengukuran': [],
      'Data dan Ketidakpastian': []
    };

    if (qLast > 1) {
      var qRows = qSheet.getRange(2, 1, qLast - 1, 24).getDisplayValues();
      for (var i = 0; i < qRows.length; i++) {
        if (qRows[i][22] === 'PUBLISHED' && byDomain[qRows[i][5]]) {
          byDomain[qRows[i][5]].push(qRows[i][0]);
        }
      }
    }

    var pickedIds = [];
    var domains = Object.keys(quotas);
    for (var d = 0; d < domains.length; d++) {
      var domName = domains[d];
      var pool = byDomain[domName].sort(function() { return Math.random() - 0.5; });
      var take = pool.slice(0, quotas[domName]);
      for (var t = 0; t < take.length; t++) {
        pickedIds.push(take[t]);
      }
    }

    var setSheet = ensureSheetReady_(ss, 'Practice_Sets');
    var setId = 'PKT-AUTO-' + Math.floor(1000 + Math.random() * 9000);
    var nowStr = getNowWIB_();

    setSheet.appendRow([
      setId, judul, 'SIMULASI', tingkat, 'Proporsional OSN (30/30/25/15)',
      durasi, pickedIds.length, 'UJIAN', akses, JSON.stringify(pickedIds),
      'Dirakit otomatis oleh Smart Exam Builder sesuai proporsi bobot OSN.',
      'PUBLISHED', nowStr
    ]);

    SpreadsheetApp.flush();
    invalidateAppCache_();
    return { ok: true, set_id: setId, total_terpilih: pickedIds.length };
  } catch (err) {
    return { ok: false, message: 'Gagal menjalankan Smart Exam Builder: ' + err.message };
  }
}

function apiAdminBulkUpsertQuestions(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!verifyAdminRole_(ss, payload.admin_user_id)) {
      return { ok: false, message: 'Akses admin tidak valid.' };
    }

    var rowsInput = payload.rows || [];
    var sheet = ensureSheetReady_(ss, 'Questions');
    var lastRow = sheet.getLastRow();
    var existingMap = {};
    if (lastRow > 1) {
      var ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (var i = 0; i < ids.length; i++) {
        existingMap[ids[i][0]] = i + 2;
      }
    }

    var nowStr = getNowWIB_();
    var successCount = 0;
    var toAppend = [];

    for (var j = 0; j < rowsInput.length; j++) {
      var item = rowsInput[j];
      if (!item.pertanyaan_latex || !item.bidang) continue;
      var qid = String(item.question_id || '').trim() || ('Q-IMP-' + getDateStampWIB_() + '-' + (j + 1));

      var rowArr = [
        qid,
        String(item.tipe_sumber || 'LATIHAN'),
        String(item.tahun_osn || '2026'),
        String(item.tingkat_osn || 'Kabupaten/Kota'),
        String(item.sumber_resmi || 'Impor Spreadsheet NurOSN'),
        String(item.bidang || 'Bilangan'),
        String(item.chapter_id || 'CHP-BIL-01'),
        String(item.kelas_target || '8'),
        String(item.kesulitan || 'Menengah'),
        String(item.akses_level || 'FREE'),
        String(item.tipe_soal || 'PG'),
        String(item.pertanyaan_latex || ''),
        String(item.opsi_a || ''),
        String(item.opsi_b || ''),
        String(item.opsi_c || ''),
        String(item.opsi_d || ''),
        String(item.kunci_jawaban || 'A').toUpperCase(),
        String(item.hint_1 || ''),
        String(item.hint_2 || ''),
        String(item.pembahasan_8_langkah || ''),
        String(item.metode_alternatif || ''),
        String(item.gambar_url || ''),
        'PUBLISHED',
        nowStr
      ];

      if (existingMap[qid]) {
        sheet.getRange(existingMap[qid], 1, 1, rowArr.length).setValues([rowArr]);
      } else {
        toAppend.push(rowArr);
      }
      successCount++;
    }

    if (toAppend.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
    }

    var jobSheet = ensureSheetReady_(ss, 'Import_Jobs');
    jobSheet.appendRow([
      'IMP-' + new Date().getTime(),
      'Questions',
      String(payload.file_name || 'upload.xlsx'),
      rowsInput.length,
      successCount,
      rowsInput.length - successCount,
      String(payload.admin_email || 'admin'),
      nowStr
    ]);

    SpreadsheetApp.flush();
    invalidateAppCache_();
    return { ok: true, imported: successCount };
  } catch (err) {
    return { ok: false, message: 'Gagal impor massal: ' + err.message };
  }
}

function apiAdminVerifySubscription(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!verifyAdminRole_(ss, payload.admin_user_id)) {
      return { ok: false, message: 'Akses admin tidak valid.' };
    }

    var trxId = String(payload.trx_id || '');
    var decision = String(payload.decision || 'APPROVED');
    var subSheet = ensureSheetReady_(ss, 'Subscriptions');
    var userSheet = ensureSheetReady_(ss, 'Users');
    var nowStr = getNowWIB_();

    if (subSheet.getLastRow() > 1) {
      var sRows = subSheet.getRange(2, 1, subSheet.getLastRow() - 1, 13).getDisplayValues();
      for (var i = 0; i < sRows.length; i++) {
        if (sRows[i][0] === trxId) {
          var targetUserId = sRows[i][1];
          subSheet.getRange(i + 2, 10, 1, 4).setValues([
            [decision, decision === 'APPROVED' ? 'Aktif Pro Terverifikasi' : 'Bukti tidak valid', sRows[i][11], nowStr]
          ]);

          if (decision === 'APPROVED' && userSheet.getLastRow() > 1) {
            var uRows = userSheet.getRange(2, 1, userSheet.getLastRow() - 1, 14).getDisplayValues();
            for (var u = 0; u < uRows.length; u++) {
              if (uRows[u][0] === targetUserId) {
                userSheet.getRange(u + 2, 11, 1, 2).setValues([['PRO', '31/12/2027 23:59:59']]);
                break;
              }
            }
          }
          break;
        }
      }
    }

    SpreadsheetApp.flush();
    return { ok: true };
  } catch (err) {
    return { ok: false, message: 'Gagal memverifikasi langganan: ' + err.message };
  }
}
