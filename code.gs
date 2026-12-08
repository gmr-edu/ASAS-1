/**
 * BACKEND GOOGLE APPS SCRIPT (Code.gs)
 * ASAS Ganjil Kelas IV (2026/2027) - SD Islam Hidayatullah Taman Hudaya Martapura
 * Menyimpan hasil kuis siswa lintas perangkat ke Google Sheets & menyinkronkan ke Portal Guru.
 */

const SHEET_REKAP = 'Rekap_Nilai_ASAS';
const SHEET_DETAIL = 'Detail_TP_ASAS';

const SUBJECT_KEYS = ['bi', 'ipas', 'mtk', 'pancasila', 'seni', 'pjok'];
const SUBJECT_LABELS = {
  bi: 'Bahasa Indonesia',
  ipas: 'IPAS',
  mtk: 'Matematika',
  pancasila: 'Pendidikan Pancasila',
  seni: 'Seni Rupa',
  pjok: 'PJOK'
};

const STUDENTS = [
  "Ahmad Rizkianor", "Arsyila Romeesa Farzana", "Fadhil Abbas", "Ibrahim Amjad Assegaf",
  "Ikhwan Faris", "Khanza Azkiya", "Nur Amira Najmi", "Maulida Fitria",
  "Muhammad Abidzar Alghifari", "Muhammad Aliff Ali", "Muhammad Arya", "Muhammad Ashim",
  "Muhammad Husin Al Ghojali", "Muhammad Nauval Setiawan", "Muhammad Nizam Akbar",
  "Muhammad Rezky Firdaus", "Muhammad Risky", "Muhammad Wafi", "Naina Faira",
  "Novita Syaifi", "Nur Asyifa", "Purnama Inayah", "Sa'da Alifa", "Siti Fatimah",
  "Syarifah Haibatul Azizah", "Ulvi Aidi Ariani", "Uswatun Hasanah", "Vanya Nazila"
];

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAll';
  if (action === 'getAll') {
    return jsonResponse(getAllResults());
  }
  return jsonResponse({ status: 'ok', message: 'API ASAS Kelas IV Aktif' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse(e.postData.contents);
    const action = body.action || 'submitQuiz';

    if (action === 'submitQuiz') {
      const saved = saveStudentResult(body);
      return jsonResponse({ status: 'ok', data: saved });
    }
    if (action === 'resetAll') {
      if (body.password !== 'Tahura*1028') {
        return jsonResponse({ status: 'error', message: 'Password salah' });
      }
      resetSheets();
      return jsonResponse({ status: 'ok', message: 'Semua data berhasil direset' });
    }
    return jsonResponse({ status: 'error', message: 'Aksi tidak dikenali' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let shRekap = ss.getSheetByName(SHEET_REKAP);
  if (!shRekap) {
    shRekap = ss.insertSheet(SHEET_REKAP);
    const headers = [
      'No', 'Nama Siswa', 'Bahasa Indonesia', 'IPAS', 'Matematika',
      'Pendidikan Pancasila', 'Seni Rupa', 'PJOK', 'Rata-Rata Keseluruhan', 'Terakhir Update'
    ];
    shRekap.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#064e3b').setFontColor('#ffffff');
    const rows = STUDENTS.map((name, idx) => [idx + 1, name, '', '', '', '', '', '', '', '']);
    shRekap.getRange(2, 1, rows.length, headers.length).setValues(rows);
    shRekap.setFrozenRows(1);
    shRekap.autoResizeColumns(1, headers.length);
  }

  let shDetail = ss.getSheetByName(SHEET_DETAIL);
  if (!shDetail) {
    shDetail = ss.insertSheet(SHEET_DETAIL);
    const headersDetail = [
      'Timestamp', 'Nama Siswa', 'Kode Mapel', 'Mata Pelajaran',
      'Benar', 'Total Soal', 'Nilai Akhir Mapel', 'Rincian Nilai Per TP (JSON)'
    ];
    shDetail.getRange(1, 1, 1, headersDetail.length).setValues([headersDetail]).setFontWeight('bold').setBackground('#065f46').setFontColor('#ffffff');
    shDetail.setFrozenRows(1);
    shDetail.autoResizeColumns(1, headersDetail.length);
  }

  return { ss, shRekap, shDetail };
}

function saveStudentResult(payload) {
  const { shRekap, shDetail } = getOrCreateSheets();
  const studentName = String(payload.studentName || '').trim();
  const subjectKey = String(payload.subjectKey || '').trim();
  const subjectName = SUBJECT_LABELS[subjectKey] || payload.subjectName || subjectKey;
  const finalScore = Number(payload.finalScore || 0);
  const correctCount = Number(payload.correctCount || 0);
  const totalQuestions = Number(payload.totalQuestions || 40);
  const tpBreakdown = payload.tpBreakdown || [];
  const timestamp = Utilities.formatDate(new Date(), 'Asia/Makassar', 'dd/MM/yyyy HH:mm:ss') + ' WITA';

  // 1. Update atau tambah baris di Detail_TP_ASAS
  const detailData = shDetail.getDataRange().getValues();
  let foundDetailRow = -1;
  for (let i = 1; i < detailData.length; i++) {
    if (String(detailData[i][1]).trim() === studentName && String(detailData[i][2]).trim() === subjectKey) {
      foundDetailRow = i + 1;
      break;
    }
  }
  const detailRowValues = [
    timestamp, studentName, subjectKey, subjectName,
    correctCount, totalQuestions, finalScore, JSON.stringify(tpBreakdown)
  ];
  if (foundDetailRow > 0) {
    shDetail.getRange(foundDetailRow, 1, 1, detailRowValues.length).setValues([detailRowValues]);
  } else {
    shDetail.appendRow(detailRowValues);
  }

  // 2. Update matriks Rekap_Nilai_ASAS
  const rekapData = shRekap.getDataRange().getValues();
  const colIndex = SUBJECT_KEYS.indexOf(subjectKey) + 3; // Kolom C = 3
  let foundRekapRow = -1;
  for (let i = 1; i < rekapData.length; i++) {
    if (String(rekapData[i][1]).trim() === studentName) {
      foundRekapRow = i + 1;
      break;
    }
  }
  if (foundRekapRow === -1) {
    foundRekapRow = shRekap.getLastRow() + 1;
    shRekap.getRange(foundRekapRow, 1, 1, 2).setValues([[foundRekapRow - 1, studentName]]);
  }

  if (colIndex >= 3) {
    shRekap.getRange(foundRekapRow, colIndex).setValue(finalScore);
  }

  // Hitung rata-rata seluruh mapel yang sudah dikerjakan
  const rowVals = shRekap.getRange(foundRekapRow, 3, 1, SUBJECT_KEYS.length).getValues()[0];
  const validScores = rowVals.filter(v => v !== '' && v !== null && !isNaN(Number(v))).map(Number);
  const overallAvg = validScores.length > 0
    ? Math.round((validScores.reduce((a, b) => a + b, 0) / validScores.length) * 100) / 100
    : '';
  shRekap.getRange(foundRekapRow, 9).setValue(overallAvg);
  shRekap.getRange(foundRekapRow, 10).setValue(timestamp);

  return { studentName, subjectKey, finalScore, timestamp };
}

function getAllResults() {
  const { shDetail } = getOrCreateSheets();
  const data = shDetail.getDataRange().getValues();
  const results = {};

  for (let i = 1; i < data.length; i++) {
    const [timestamp, studentName, subjectKey, subjectName, correctCount, totalQuestions, finalScore, tpJson] = data[i];
    if (!studentName || !subjectKey) continue;
    if (!results[studentName]) results[studentName] = {};
    let parsedTp = [];
    try {
      parsedTp = JSON.parse(tpJson || '[]');
    } catch (e) {
      parsedTp = [];
    }
    results[studentName][subjectKey] = {
      timestamp,
      subjectName,
      correctCount: Number(correctCount),
      totalQuestions: Number(totalQuestions),
      finalScore: Number(finalScore),
      tpBreakdown: parsedTp
    };
  }
  return { status: 'ok', results };
}

function resetSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s1 = ss.getSheetByName(SHEET_REKAP);
  const s2 = ss.getSheetByName(SHEET_DETAIL);
  if (s1) ss.deleteSheet(s1);
  if (s2) ss.deleteSheet(s2);
  getOrCreateSheets();
}
