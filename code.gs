/**
 * =========================================================================
 * GOOGLE APPS SCRIPT BACKEND — KUIS ASAS 1 (KELAS 4 SD)
 * - Menyajikan antarmuka web melalui doGet() (file HTML: index)
 * - Menyimpan/memperbarui hasil siswa via doPost() ke Google Spreadsheet
 * - Mengambil data hasil seluruh siswa via doGet(?action=getResults)
 * =========================================================================
 */

const SHEET_NAME = 'Rekap_ASAS1_Kelas4';
const WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbwR286eF7J8-zTmw3UuyDCAtirfrs6s3p1vnvwKRVam4MnL9Lq2P9VNweb9k8Cs0KPZ/exec';

/**
 * Mengambil atau membuat sheet rekap hasil siswa kelas 4 di Spreadsheet aktif.
 * Jika gagal mengakses Spreadsheet aktif, melempar pesan error yang jelas.
 */
function getOrCreateRecapSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan skrip terikat pada Google Spreadsheet.');
    }

    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      const headers = [
        'Timestamp',
        'No Absen',
        'Nama Siswa',
        'IPAS',
        'Matematika',
        'Pendidikan Pancasila',
        'Seni Rupa',
        'PJOK',
        'Bahasa Indonesia',
        'Rata-Rata Umum',
        'Detail JSON'
      ];
      sheet.appendRow(headers);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#ECFDF5')
        .setFontColor('#065F46');
    }

    return sheet;
  } catch (err) {
    throw new Error('Gagal menyiapkan sheet rekap: ' + err.message);
  }
}

/**
 * Menangani permintaan HTTP GET:
 * - ?action=getResults -> mengembalikan daftar hasil siswa dalam format JSON
 * - Tanpa parameter -> mengembalikan halaman HTML ('index') untuk Web App
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (params.action === 'getResults') {
      const results = readSavedResults_();
      return ContentService
        .createTextOutput(JSON.stringify({
          status: 'ok',
          webAppUrl: WEB_APP_URL,
          total: results.length,
          results: results
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return HtmlService
      .createHtmlOutputFromFile('index')
      .setTitle('Kuis ASAS 1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'error',
        message: err.message
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Menangani permintaan HTTP POST untuk menyimpan hasil akhir siswa per mapel & per TP.
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Data permintaan POST kosong.');
    }

    let payload;
    try {
      payload = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      throw new Error('Format JSON pada payload tidak valid: ' + parseErr.message);
    }

    const savedRecord = upsertStudentResult_(payload);

    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'ok',
        webAppUrl: WEB_APP_URL,
        message: 'Hasil siswa berhasil disimpan ke Spreadsheet.',
        record: savedRecord
      }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'error',
        message: err.message
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Membaca seluruh baris rekap hasil siswa dari sheet dan mengonversinya menjadi objek terstruktur.
 */
function readSavedResults_() {
  const sheet = getOrCreateRecapSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  return values.map((row) => {
    let parsedDetail = {};
    if (row[10]) {
      try {
        parsedDetail = JSON.parse(row[10]);
      } catch (err) {
        parsedDetail = {};
      }
    }

    const no = String(row[1] || '-').trim();
    const name = String(row[2] || '').trim();
    const key = `${no.toLowerCase()}|${name.toLowerCase()}`;

    return {
      key: key,
      updatedAt: String(row[0] || ''),
      no: no,
      name: name,
      subjectScores: {
        ipas: Number(row[3] || 0),
        matematika: Number(row[4] || 0),
        pancasila: Number(row[5] || 0),
        seni: Number(row[6] || 0),
        pjok: Number(row[7] || 0),
        bahasa: Number(row[8] || 0)
      },
      grandAvg: Number(row[9] || 0),
      answers: parsedDetail.answers || {},
      tpBreakdown: parsedDetail.tpBreakdown || {}
    };
  }).filter((item) => item.name !== '');
}

/**
 * Memperbarui baris jika siswa sudah tercatat (berdasarkan No Absen + Nama Siswa),
 * atau menambahkan baris baru jika belum ada.
 */
function upsertStudentResult_(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Payload hasil siswa tidak valid.');
  }

  const sheet = getOrCreateRecapSheet();
  const no = String(payload.no || '-').trim();
  const name = String(payload.name || '').trim();

  if (!name) {
    throw new Error('Nama siswa wajib diisi sebelum menyimpan hasil.');
  }

  const scores = payload.subjectScores || {};
  const ipas = Number(scores.ipas || 0);
  const matematika = Number(scores.matematika || 0);
  const pancasila = Number(scores.pancasila || 0);
  const seni = Number(scores.seni || 0);
  const pjok = Number(scores.pjok || 0);
  const bahasa = Number(scores.bahasa || 0);

  const grandAvg = payload.grandAvg !== undefined
    ? Number(payload.grandAvg)
    : Number(((ipas + matematika + pancasila + seni + pjok + bahasa) / 6).toFixed(2));

  const timeZone = Session.getScriptTimeZone() || 'Asia/Makassar';
  const timestampStr = Utilities.formatDate(new Date(), timeZone, 'dd/MM/yyyy HH:mm:ss');

  const detailJson = JSON.stringify({
    answers: payload.answers || {},
    tpBreakdown: payload.tpBreakdown || {}
  });

  const rowData = [
    timestampStr,
    no,
    name,
    ipas,
    matematika,
    pancasila,
    seni,
    pjok,
    bahasa,
    grandAvg,
    detailJson
  ];

  const lastRow = sheet.getLastRow();
  let matchedRowIndex = -1;

  if (lastRow > 1) {
    const existing = sheet.getRange(2, 2, lastRow - 1, 2).getValues();
    for (let i = 0; i < existing.length; i++) {
      const exNo = String(existing[i][0] || '').trim().toLowerCase();
      const exName = String(existing[i][1] || '').trim().toLowerCase();
      if (exNo === no.toLowerCase() && exName === name.toLowerCase()) {
        matchedRowIndex = i + 2;
        break;
      }
    }
  }

  if (matchedRowIndex > 0) {
    sheet.getRange(matchedRowIndex, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }

  return {
    key: `${no.toLowerCase()}|${name.toLowerCase()}`,
    updatedAt: timestampStr,
    no: no,
    name: name,
    subjectScores: {
      ipas: ipas,
      matematika: matematika,
      pancasila: pancasila,
      seni: seni,
      pjok: pjok,
      bahasa: bahasa
    },
    grandAvg: grandAvg
  };
}
