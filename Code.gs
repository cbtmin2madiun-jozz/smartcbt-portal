/**
 * ============================================================================
 * SMARTCBT EXAM PORTAL v3.0 - ENTERPRISE MADRASAH / KEMENAG EDITION (Code.gs)
 * Fondasi Inti v2.0 Dipertahankan Penuh + Ekspansi Fitur Baru:
 * 1. Pengaturan Logo & Nama Sekolah/Madrasah
 * 2. Manajemen Sesi Ujian (Sesi 1, Sesi 2, Sesi 3, dll.)
 * 3. Tipe Soal Pilihan Ganda (PG) & Essay (Uraian) + Penilaian Otomatis & Manual Essay
 * 4. Auto-Save Jawaban Sementara ke Server & LocalStorage
 * 5. Laporan & Statistik Lengkap (Distribusi Nilai, Tren Rata-Rata Antar Ujian, Pelanggaran)
 * ============================================================================
 */

const SPREADSHEET_ID = ''; // Kosongkan jika script terikat ke Google Sheets aktif

function getDB() {
  try {
    if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
      return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
    }
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (!active) {
      throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat ke Google Sheets.');
    }
    return active;
  } catch (e) {
    throw new Error('Koneksi Database Gagal: ' + e.message);
  }
}

/**
 * Inisialisasi seluruh struktur sheet & migrasi kolom baru secara aman tanpa merusak data lama
 */
function initDatabase() {
  const ss = getDB();
  const schemas = {
    'Users': ['ID_User', 'NISN_NIP', 'Nama_Lengkap', 'Kelas', 'Sesi_Ujian', 'Role', 'Password', 'Status'],
    'Bank_Soal': ['ID_Soal', 'Token_Ujian', 'Mapel', 'Tipe_Soal', 'Pertanyaan', 'Opsi_A', 'Opsi_B', 'Opsi_C', 'Opsi_D', 'Opsi_E', 'Kunci_Jawaban', 'Bobot'],
    'Jadwal_Ujian': ['Token_Ujian', 'Nama_Ujian', 'Mapel', 'Kelas_Target', 'Sesi_Target', 'Durasi_Menit', 'Status_Ujian', 'Tampilkan_Nilai', 'Acak_Soal', 'Acak_Opsi'],
    'Hasil_Ujian': ['Token_Ujian', 'NISN', 'Nama_Peserta', 'Kelas', 'Mapel', 'Skor_Akhir', 'Waktu_Submit', 'Analisis_Soal', 'Status_Koreksi', 'Jawaban_Essay_JSON'],
    'Monitoring_Realtime': ['Token_Ujian', 'NISN', 'Nama_Peserta', 'Kelas', 'Status_Aktivitas', 'Pelanggaran_Tab', 'Sisa_Waktu', 'Last_Ping', 'Draft_Jawaban'],
    'Pengaturan': ['Kunci', 'Nilai']
  };

  Object.keys(schemas).forEach(sheetName => {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(schemas[sheetName]);
      sheet.getRange(1, 1, 1, schemas[sheetName].length)
        .setBackground('#004D26')
        .setFontColor('#FFFFFF')
        .setFontWeight('bold');
      sheet.setFrozenRows(1);
    } else {
      // Pastikan header terbaru tersedia jika upgrade dari versi lama
      const currentHeaders = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
      schemas[sheetName].forEach((colName, idx) => {
        if (!currentHeaders.includes(colName)) {
          const targetCol = currentHeaders.length + 1;
          sheet.getRange(1, targetCol).setValue(colName).setBackground('#004D26').setFontColor('#FFFFFF').setFontWeight('bold');
          currentHeaders.push(colName);
        }
      });
    }
  });

  // Format kolom identitas sebagai Plain Text (@) agar 0 di depan tidak hilang
  const userSheet = ss.getSheetByName('Users');
  userSheet.getRange('A:H').setNumberFormat('@');
  if (userSheet.getLastRow() === 1) {
    userSheet.appendRow(['USR-001', 'admin', 'Administrator Madrasah', 'ALL', 'ALL', 'Admin', 'admin123', 'Aktif']);
    userSheet.appendRow(['USR-002', 'guru1', 'Budi Santoso, S.Pd.I', 'ALL', 'ALL', 'Proktor', 'guru123', 'Aktif']);
    userSheet.appendRow(['USR-003', '0081234567', 'Ahmad Fauzi', 'XII-IPA-1', 'Sesi 1', 'Siswa', '123456', 'Aktif']);
  }

  const settingSheet = ss.getSheetByName('Pengaturan');
  settingSheet.getRange('A:B').setNumberFormat('@');
  if (settingSheet.getLastRow() === 1) {
    settingSheet.appendRow(['NAMA_INSTANSI', 'MADRASAH ALIYAH NEGERI UNGGULAN']);
    settingSheet.appendRow(['LOGO_SEKOLAH', 'https://upload.wikimedia.org/wikipedia/commons/thumb/9/9a/Kementerian_Agama_new_logo.png/600px-Kementerian_Agama_new_logo.png']);
    settingSheet.appendRow(['RUNNING_TEXT', 'Selamat Datang di SmartCBT Exam Portal. Ujian berlangsung dalam mode layar penuh terkunci. Jawaban tersimpan otomatis setiap detik.']);
    settingSheet.appendRow(['MAX_PELANGGARAN_TAB', '3']);
  }

  const jadwalSheet = ss.getSheetByName('Jadwal_Ujian');
  if (jadwalSheet.getLastRow() === 1) {
    jadwalSheet.appendRow(['CBT2026', 'Asesmen Madrasah - Informatika', 'Informatika', 'XII-IPA-1', 'Sesi 1', 60, 'Aktif', 'YA', 'YA', 'YA']);
  }

  const soalSheet = ss.getSheetByName('Bank_Soal');
  if (soalSheet.getLastRow() === 1) {
    soalSheet.appendRow([
      'SL-001', 'CBT2026', 'Informatika', 'PG',
      'Protokol standar yang digunakan untuk mengamankan komunikasi data pada jaringan web melalui enkripsi TLS/SSL adalah...',
      'HTTP', 'HTTPS', 'FTP', 'SMTP', 'TELNET', 'B', 40
    ]);
    soalSheet.appendRow([
      'SL-002', 'CBT2026', 'Informatika', 'PG',
      'Struktur data yang menerapkan prinsip LIFO (Last In First Out) dalam pemrograman adalah...',
      'Queue', 'Linked List', 'Stack', 'Array', 'Tree', 'C', 40
    ]);
    soalSheet.appendRow([
      'SL-003', 'CBT2026', 'Informatika', 'ESSAY',
      'Jelaskan perbedaan mendasar antara arsitektur Client-Server dengan Peer-to-Peer beserta contoh penerapannya!',
      '', '', '', '', '', 'client server terpusat peer to peer setara', 20
    ]);
  }

  const hasilSheet = ss.getSheetByName('Hasil_Ujian');
  hasilSheet.getRange('A:E').setNumberFormat('@');

  return { status: 'success', message: 'Database v3.0 berhasil diinisialisasi & disinkronkan.' };
}

function doGet(e) {
  initDatabase();
  const template = HtmlService.createTemplateFromFile('index');
  return template.evaluate()
    .setTitle('SmartCBT Exam Portal | Kemenag Enterprise Assessment')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSheetObjects(sheetName) {
  const ss = getDB();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    initDatabase();
    sheet = ss.getSheetByName(sheetName);
  }
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getDisplayValues();
  const headers = data[0];
  return data.slice(1).map((row, idx) => {
    let obj = { _rowIndex: idx + 2 };
    headers.forEach((h, i) => {
      obj[h] = row[i] !== undefined && row[i] !== null ? String(row[i]).trim() : '';
    });
    return obj;
  });
}

function getPortalConfig() {
  try {
    const rows = getSheetObjects('Pengaturan');
    const config = {};
    rows.forEach(r => { if (r.Kunci) config[r.Kunci] = r.Nilai; });
    return { status: 'success', data: config };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

/**
 * Login Multi-Role dengan Validasi Kelas & Sesi Ujian + Pemulihan Draft Jawaban Otomatis
 */
function loginUser(username, password, tokenUjian) {
  try {
    if (!username || !password) {
      return { status: 'error', message: 'NISN/Username dan Kata Sandi wajib diisi.' };
    }

    const cleanUser = String(username).trim();
    const cleanPass = String(password).trim();
    const cleanToken = String(tokenUjian || '').trim().toUpperCase();

    const users = getSheetObjects('Users');
    const user = users.find(u =>
      u.NISN_NIP.toLowerCase() === cleanUser.toLowerCase() &&
      u.Password === cleanPass
    );

    if (!user) {
      return { status: 'error', message: 'NISN/Username atau Kata Sandi tidak sesuai.' };
    }
    if (user.Status.toLowerCase() !== 'aktif') {
      return { status: 'error', message: 'Akun Anda berstatus Nonaktif. Hubungi Administrator.' };
    }

    if (user.Role === 'Siswa') {
      if (!cleanToken) {
        return { status: 'error', message: 'Peserta ujian wajib mengisi Token Ujian.' };
      }

      const jadwals = getSheetObjects('Jadwal_Ujian');
      const jadwal = jadwals.find(j => j.Token_Ujian.toUpperCase() === cleanToken);

      if (!jadwal) {
        return { status: 'error', message: 'Token Ujian "' + cleanToken + '" tidak ditemukan.' };
      }
      if (jadwal.Status_Ujian.toLowerCase() !== 'aktif') {
        return { status: 'error', message: 'Sesi ujian dengan token "' + cleanToken + '" saat ini sedang Nonaktif.' };
      }
      if (jadwal.Kelas_Target.toUpperCase() !== 'ALL' && jadwal.Kelas_Target.toUpperCase() !== user.Kelas.toUpperCase()) {
        return { status: 'error', message: 'Token ini hanya untuk kelas ' + jadwal.Kelas_Target + ', sedangkan kelas Anda ' + user.Kelas + '.' };
      }
      const sesiJadwal = (jadwal.Sesi_Target || 'ALL').toUpperCase();
      const sesiUser = (user.Sesi_Ujian || 'Sesi 1').toUpperCase();
      if (sesiJadwal !== 'ALL' && sesiJadwal !== sesiUser) {
        return { status: 'error', message: 'Ujian ini dijadwalkan untuk ' + jadwal.Sesi_Target + ', sedangkan Anda terdaftar pada ' + (user.Sesi_Ujian || '-') + '.' };
      }

      // Cek apakah sudah pernah submit
      const hasils = getSheetObjects('Hasil_Ujian');
      const sudahUjian = hasils.find(h =>
        h.Token_Ujian.toUpperCase() === cleanToken &&
        h.NISN.toLowerCase() === user.NISN_NIP.toLowerCase()
      );

      if (sudahUjian) {
        return {
          status: 'already_submitted',
          message: 'Anda sudah menyelesaikan ujian ini.',
          user: user,
          jadwal: jadwal,
          hasil: sudahUjian
        };
      }

      // Cek apakah ada draft jawaban tersimpan di Monitoring_Realtime untuk dipulihkan
      const mons = getSheetObjects('Monitoring_Realtime');
      const prevMon = mons.find(m => m.Token_Ujian.toUpperCase() === cleanToken && m.NISN.toLowerCase() === user.NISN_NIP.toLowerCase());
      const savedDraft = (prevMon && prevMon.Draft_Jawaban) ? prevMon.Draft_Jawaban : '{}';
      const prevViolations = prevMon ? (parseInt(prevMon.Pelanggaran_Tab || '0', 10) || 0) : 0;

      updateMonitoringStatus(cleanToken, user.NISN_NIP, user.Nama_Lengkap, user.Kelas, 'Sedang Mengerjakan', prevViolations, jadwal.Durasi_Menit + ':00', savedDraft);
      return {
        status: 'success',
        user: user,
        jadwal: jadwal,
        savedDraft: savedDraft,
        prevViolations: prevViolations
      };
    }

    return { status: 'success', user: user };
  } catch (e) {
    return { status: 'error', message: 'Error Login: ' + e.message };
  }
}

/**
 * Ambil Soal Ujian (Mendukung PG & Essay tanpa membocorkan kunci jawaban PG)
 */
function getExamQuestions(tokenUjian) {
  try {
    const cleanToken = String(tokenUjian || '').trim().toUpperCase();
    const jadwals = getSheetObjects('Jadwal_Ujian');
    const jadwal = jadwals.find(j => j.Token_Ujian.toUpperCase() === cleanToken);
    if (!jadwal) return { status: 'error', message: 'Jadwal ujian tidak ditemukan.' };

    const allSoal = getSheetObjects('Bank_Soal').filter(s => s.Token_Ujian.toUpperCase() === cleanToken);
    const sanitized = allSoal.map(s => {
      const tipe = (s.Tipe_Soal || 'PG').toUpperCase();
      return {
        ID_Soal: s.ID_Soal,
        Tipe_Soal: tipe,
        Pertanyaan: s.Pertanyaan,
        Bobot: parseFloat(s.Bobot) || 1,
        Opsi: tipe === 'PG' ? [
          { kode: 'A', teks: s.Opsi_A },
          { kode: 'B', teks: s.Opsi_B },
          { kode: 'C', teks: s.Opsi_C },
          { kode: 'D', teks: s.Opsi_D },
          { kode: 'E', teks: s.Opsi_E }
        ].filter(o => o.teks && o.teks.trim() !== '') : []
      };
    });

    return { status: 'success', jadwal: jadwal, soal: sanitized };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

/**
 * Koreksi Otomatis (PG + Auto-Keyword Essay) & Simpan ke Hasil_Ujian
 */
function submitExamAnswers(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const ss = getDB();
    const hasilSheet = ss.getSheetByName('Hasil_Ujian');
    const cleanToken = String(payload.tokenUjian || '').trim().toUpperCase();
    const cleanNisn = String(payload.nisn || '').trim();
    const namaPeserta = String(payload.namaPeserta || '').trim();
    const kelas = String(payload.kelas || '').trim();
    const jawabanSiswa = payload.jawabanSiswa || {};
    const pelanggaranTab = parseInt(payload.pelanggaranTab || 0, 10);

    const existing = getSheetObjects('Hasil_Ujian').find(h =>
      h.Token_Ujian.toUpperCase() === cleanToken &&
      h.NISN.toLowerCase() === cleanNisn.toLowerCase()
    );
    if (existing) {
      return {
        status: 'success',
        tampilkanNilai: 'YA',
        skorAkhir: existing.Skor_Akhir,
        benar: '-',
        salah: '-',
        kosong: '-',
        waktuSubmit: existing.Waktu_Submit
      };
    }

    const jadwals = getSheetObjects('Jadwal_Ujian');
    const jadwal = jadwals.find(j => j.Token_Ujian.toUpperCase() === cleanToken);
    const mapel = jadwal ? jadwal.Mapel : 'Umum';
    const tampilkanNilai = jadwal ? jadwal.Tampilkan_Nilai : 'YA';

    const bankSoal = getSheetObjects('Bank_Soal').filter(s => s.Token_Ujian.toUpperCase() === cleanToken);
    let totalBobot = 0;
    let bobotDiperoleh = 0;
    let benar = 0;
    let salah = 0;
    let kosong = 0;
    let hasEssay = false;
    let detailAnalisis = [];
    let essayRecords = [];

    bankSoal.forEach((soal, idx) => {
      const bobot = parseFloat(soal.Bobot) || 1;
      totalBobot += bobot;
      const tipe = (soal.Tipe_Soal || 'PG').toUpperCase();
      const rawJwb = String(jawabanSiswa[soal.ID_Soal] || '').trim();

      if (tipe === 'ESSAY') {
        hasEssay = true;
        if (!rawJwb) {
          kosong++;
          detailAnalisis.push(`No.${idx + 1}[${soal.ID_Soal}][ESSAY]:KOSONG`);
          essayRecords.push({ id: soal.ID_Soal, tanya: soal.Pertanyaan, jawab: '', bobotMax: bobot, skorDiberikan: 0 });
        } else {
          // Penilaian awal berbasis kecocokan kata kunci (bisa disesuaikan guru di menu Koreksi Essay)
          const kunciKeywords = String(soal.Kunci_Jawaban || '').toLowerCase().split(/[,;|]+/).map(k => k.trim()).filter(Boolean);
          let skorAutoEssay = 0;
          if (kunciKeywords.length > 0) {
            const jwbLower = rawJwb.toLowerCase();
            const matched = kunciKeywords.filter(kw => jwbLower.includes(kw)).length;
            skorAutoEssay = Math.round((matched / kunciKeywords.length) * bobot * 100) / 100;
          } else {
            skorAutoEssay = bobot; // Jika kunci kata kunci kosong, beri bobot penuh sementara sampai dikoreksi manual
          }
          bobotDiperoleh += skorAutoEssay;
          benar++;
          detailAnalisis.push(`No.${idx + 1}[${soal.ID_Soal}][ESSAY]:TERJAWAB(SkorAwal:${skorAutoEssay}/${bobot})`);
          essayRecords.push({ id: soal.ID_Soal, tanya: soal.Pertanyaan, jawab: rawJwb, bobotMax: bobot, skorDiberikan: skorAutoEssay });
        }
      } else {
        const jwb = rawJwb.toUpperCase();
        const kunci = String(soal.Kunci_Jawaban || '').trim().toUpperCase();
        let statusJwb = 'KOSONG';

        if (!jwb) {
          kosong++;
        } else if (jwb === kunci) {
          benar++;
          bobotDiperoleh += bobot;
          statusJwb = 'BENAR';
        } else {
          salah++;
          statusJwb = 'SALAH';
        }
        detailAnalisis.push(`No.${idx + 1}[${soal.ID_Soal}]:${jwb || '-'}(Kunci:${kunci})=${statusJwb}`);
      }
    });

    const skorAkhir = totalBobot > 0 ? Math.round((bobotDiperoleh / totalBobot) * 10000) / 100 : 0;
    const waktuSubmit = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    const analisisRingkas = `Benar:${benar} | Salah:${salah} | Kosong:${kosong} | PindahTab:${pelanggaranTab} || ` + detailAnalisis.join('; ');
    const statusKoreksi = hasEssay ? 'Perlu Review Essay' : 'Selesai Otomatis';

    const nextRow = hasilSheet.getLastRow() + 1;
    hasilSheet.getRange(nextRow, 1, 1, 5).setNumberFormat('@');
    hasilSheet.getRange(nextRow, 1, 1, 10).setValues([[
      cleanToken,
      cleanNisn,
      namaPeserta,
      kelas,
      mapel,
      skorAkhir,
      waktuSubmit,
      analisisRingkas,
      statusKoreksi,
      JSON.stringify({ totalBobot: totalBobot, bobotPG: bobotDiperoleh - essayRecords.reduce((a, b) => a + b.skorDiberikan, 0), essays: essayRecords })
    ]]);

    updateMonitoringStatus(cleanToken, cleanNisn, namaPeserta, kelas, 'Selesai Ujian', pelanggaranTab, '00:00', JSON.stringify(jawabanSiswa));

    return {
      status: 'success',
      tampilkanNilai: tampilkanNilai,
      skorAkhir: skorAkhir,
      benar: benar,
      salah: salah,
      kosong: kosong,
      waktuSubmit: waktuSubmit
    };
  } catch (e) {
    return { status: 'error', message: 'Gagal menyimpan jawaban: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Simpan Nilai Koreksi Manual Essay oleh Guru/Proktor
 */
function updateEssayGrading(rowIndex, updatedEssayPayload) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName('Hasil_Ujian');
    const idx = parseInt(rowIndex, 10);
    const totalBobot = parseFloat(updatedEssayPayload.totalBobot) || 100;
    const bobotPG = parseFloat(updatedEssayPayload.bobotPG) || 0;
    const essays = updatedEssayPayload.essays || [];
    const totalEssayScore = essays.reduce((acc, item) => acc + (parseFloat(item.skorDiberikan) || 0), 0);
    const newSkorAkhir = totalBobot > 0 ? Math.round(((bobotPG + totalEssayScore) / totalBobot) * 10000) / 100 : 0;

    sheet.getRange(idx, 6).setValue(newSkorAkhir);
    sheet.getRange(idx, 9).setValue('Sudah Dikoreksi Guru');
    sheet.getRange(idx, 10).setValue(JSON.stringify(updatedEssayPayload));

    return { status: 'success', message: 'Nilai Essay berhasil diperbarui. Skor Akhir baru: ' + newSkorAkhir };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

/**
 * Update status monitoring peserta + Auto-Save Draft Jawaban
 */
function updateMonitoringStatus(tokenUjian, nisn, namaPeserta, kelas, statusAktivitas, pelanggaranTab, sisaWaktu, draftJawabanJson) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName('Monitoring_Realtime');
    const rows = getSheetObjects('Monitoring_Realtime');
    const cleanToken = String(tokenUjian || '').trim().toUpperCase();
    const cleanNisn = String(nisn || '').trim();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'HH:mm:ss');

    const found = rows.find(r =>
      r.Token_Ujian.toUpperCase() === cleanToken &&
      r.NISN.toLowerCase() === cleanNisn.toLowerCase()
    );

    if (found) {
      const currentTab = Math.max(parseInt(found.Pelanggaran_Tab || '0', 10), parseInt(pelanggaranTab || '0', 10));
      const draftToSave = draftJawabanJson !== undefined ? draftJawabanJson : (found.Draft_Jawaban || '{}');
      sheet.getRange(found._rowIndex, 5, 1, 5).setValues([[statusAktivitas, currentTab, sisaWaktu, nowStr, draftToSave]]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, 4).setNumberFormat('@');
      sheet.getRange(nextRow, 1, 1, 9).setValues([[cleanToken, cleanNisn, namaPeserta, kelas, statusAktivitas, pelanggaranTab || 0, sisaWaktu, nowStr, draftJawabanJson || '{}']]);
    }
    return { status: 'success' };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function getDashboardData() {
  try {
    return {
      status: 'success',
      users: getSheetObjects('Users'),
      soal: getSheetObjects('Bank_Soal'),
      jadwal: getSheetObjects('Jadwal_Ujian'),
      hasil: getSheetObjects('Hasil_Ujian'),
      monitoring: getSheetObjects('Monitoring_Realtime'),
      config: getPortalConfig().data || {}
    };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function saveJadwalUjian(data) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName('Jadwal_Ujian');
    const rows = getSheetObjects('Jadwal_Ujian');
    const cleanToken = String(data.Token_Ujian || '').trim().toUpperCase();
    if (!cleanToken) throw new Error('Token Ujian wajib diisi.');

    const existing = rows.find(r => r.Token_Ujian.toUpperCase() === cleanToken);
    const rowValues = [
      cleanToken,
      String(data.Nama_Ujian || '').trim(),
      String(data.Mapel || '').trim(),
      String(data.Kelas_Target || 'ALL').trim(),
      String(data.Sesi_Target || 'ALL').trim(),
      parseInt(data.Durasi_Menit, 10) || 60,
      data.Status_Ujian || 'Aktif',
      data.Tampilkan_Nilai || 'YA',
      data.Acak_Soal || 'YA',
      data.Acak_Opsi || 'YA'
    ];

    if (existing) {
      sheet.getRange(existing._rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, 5).setNumberFormat('@');
      sheet.getRange(nextRow, 1, 1, rowValues.length).setValues([rowValues]);
    }
    return { status: 'success', message: 'Jadwal & Sesi ujian "' + cleanToken + '" berhasil disimpan.' };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function deleteRowByIndex(sheetName, rowIndex) {
  try {
    const allowed = ['Users', 'Bank_Soal', 'Jadwal_Ujian', 'Hasil_Ujian', 'Monitoring_Realtime'];
    if (!allowed.includes(sheetName)) throw new Error('Sheet tidak valid.');
    const ss = getDB();
    const sheet = ss.getSheetByName(sheetName);
    const idx = parseInt(rowIndex, 10);
    if (idx < 2 || idx > sheet.getLastRow()) {
      throw new Error('Baris data sudah berubah. Silakan klik Sinkron Data.');
    }
    sheet.deleteRow(idx);
    return { status: 'success', message: 'Data berhasil dihapus.' };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function saveSingleSoal(data) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName('Bank_Soal');
    const rows = getSheetObjects('Bank_Soal');
    const idSoal = (data.ID_Soal && data.ID_Soal.trim() !== '')
      ? data.ID_Soal.trim()
      : ('SL-' + Utilities.getUuid().slice(0, 6).toUpperCase());

    const tipeSoal = String(data.Tipe_Soal || 'PG').trim().toUpperCase();
    const existing = rows.find(r => r.ID_Soal === idSoal);
    const rowValues = [
      idSoal,
      String(data.Token_Ujian || '').trim().toUpperCase(),
      String(data.Mapel || '').trim(),
      tipeSoal,
      String(data.Pertanyaan || '').trim(),
      tipeSoal === 'PG' ? String(data.Opsi_A || '').trim() : '',
      tipeSoal === 'PG' ? String(data.Opsi_B || '').trim() : '',
      tipeSoal === 'PG' ? String(data.Opsi_C || '').trim() : '',
      tipeSoal === 'PG' ? String(data.Opsi_D || '').trim() : '',
      tipeSoal === 'PG' ? String(data.Opsi_E || '').trim() : '',
      tipeSoal === 'PG' ? String(data.Kunci_Jawaban || 'A').trim().toUpperCase() : String(data.Kunci_Essay || '').trim(),
      parseFloat(data.Bobot) || 10
    ];

    if (existing) {
      sheet.getRange(existing._rowIndex, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }
    return { status: 'success', message: 'Butir soal (' + tipeSoal + ') berhasil disimpan.' };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function batchImportSoal(soalList) {
  try {
    if (!Array.isArray(soalList) || soalList.length === 0) {
      throw new Error('Tidak ada data soal valid untuk diimpor.');
    }
    const ss = getDB();
    const sheet = ss.getSheetByName('Bank_Soal');
    const rowsToAdd = soalList
      .filter(s => s.Pertanyaan && String(s.Pertanyaan).trim() !== '')
      .map((s, i) => {
        const tipe = String(s.Tipe_Soal || 'PG').trim().toUpperCase();
        return [
          s.ID_Soal || ('SL-' + Date.now().toString().slice(-4) + '-' + (i + 1)),
          String(s.Token_Ujian || 'CBT2026').trim().toUpperCase(),
          String(s.Mapel || 'Umum').trim(),
          tipe,
          String(s.Pertanyaan || '').trim(),
          tipe === 'PG' ? String(s.Opsi_A || '').trim() : '',
          tipe === 'PG' ? String(s.Opsi_B || '').trim() : '',
          tipe === 'PG' ? String(s.Opsi_C || '').trim() : '',
          tipe === 'PG' ? String(s.Opsi_D || '').trim() : '',
          tipe === 'PG' ? String(s.Opsi_E || '').trim() : '',
          tipe === 'PG' ? String(s.Kunci_Jawaban || 'A').trim().toUpperCase() : String(s.Kunci_Jawaban || '').trim(),
          parseFloat(s.Bobot) || 10
        ];
      });

    if (rowsToAdd.length === 0) throw new Error('Kolom Pertanyaan kosong semua.');
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAdd.length, 12).setValues(rowsToAdd);
    return { status: 'success', message: rowsToAdd.length + ' butir soal berhasil diimpor ke Bank Soal.' };
  } catch (e) {
    return { status: 'error', message: 'Gagal import soal: ' + e.message };
  }
}

function saveSingleUser(data) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName('Users');
    const rows = getSheetObjects('Users');
    const cleanNisn = String(data.NISN_NIP || '').trim();
    if (!cleanNisn) throw new Error('NISN / Username wajib diisi.');

    const existing = rows.find(r =>
      (data.ID_User && r.ID_User === data.ID_User) ||
      r.NISN_NIP.toLowerCase() === cleanNisn.toLowerCase()
    );
    const idUser = existing ? existing.ID_User : ('USR-' + Utilities.getUuid().slice(0, 6).toUpperCase());

    const rowValues = [
      idUser,
      cleanNisn,
      String(data.Nama_Lengkap || '').trim(),
      String(data.Kelas || 'UMUM').trim(),
      String(data.Sesi_Ujian || 'Sesi 1').trim(),
      data.Role || 'Siswa',
      String(data.Password || '123456').trim(),
      data.Status || 'Aktif'
    ];

    if (existing) {
      sheet.getRange(existing._rowIndex, 1, 1, rowValues.length).setNumberFormat('@').setValues([rowValues]);
    } else {
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1, 1, rowValues.length).setNumberFormat('@').setValues([rowValues]);
    }
    return { status: 'success', message: 'Data pengguna berhasil disimpan.' };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

function batchUploadSiswa(siswaList) {
  try {
    if (!Array.isArray(siswaList) || siswaList.length === 0) {
      throw new Error('Data siswa pada file kosong.');
    }
    const ss = getDB();
    const sheet = ss.getSheetByName('Users');
    const existingUsers = getSheetObjects('Users');
    const existingNisn = new Set(existingUsers.map(u => u.NISN_NIP.toLowerCase()));

    const rowsToAdd = [];
    siswaList.forEach((s, i) => {
      const nisn = String(s.NISN_NIP || '').trim();
      const nama = String(s.Nama_Lengkap || '').trim();
      if (nisn && nama && !existingNisn.has(nisn.toLowerCase())) {
        existingNisn.add(nisn.toLowerCase());
        rowsToAdd.push([
          'USR-' + Date.now().toString().slice(-4) + '-' + (i + 1),
          nisn,
          nama,
          String(s.Kelas || 'UMUM').trim(),
          String(s.Sesi_Ujian || 'Sesi 1').trim(),
          'Siswa',
          String(s.Password || nisn).trim(),
          'Aktif'
        ]);
      }
    });

    if (rowsToAdd.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToAdd.length, 8).setNumberFormat('@').setValues(rowsToAdd);
    }
    return { status: 'success', message: rowsToAdd.length + ' peserta baru berhasil diunggah dan dikelompokkan per kelas.' };
  } catch (e) {
    return { status: 'error', message: 'Gagal upload siswa: ' + e.message };
  }
}

function savePortalConfig(configObj) {
  try {
    const ss = getDB();
    const sheet = ss.getSheetByName('Pengaturan');
    const rows = getSheetObjects('Pengaturan');

    Object.keys(configObj).forEach(key => {
      const found = rows.find(r => r.Kunci === key);
      if (found) {
        sheet.getRange(found._rowIndex, 2).setNumberFormat('@').setValue(String(configObj[key]));
      } else {
        const nextRow = sheet.getLastRow() + 1;
        sheet.getRange(nextRow, 1, 1, 2).setNumberFormat('@').setValues([[key, String(configObj[key])]]);
      }
    });
    return { status: 'success', message: 'Pengaturan identitas sekolah & sistem berhasil diperbarui.' };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}
