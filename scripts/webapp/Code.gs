// Spreadsheet ID kini diambil dari Script Properties (kunci: SS_ID)
function getSpreadsheet() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) {
    throw new Error("Script property 'SS_ID' belum disetel. Buka Project Settings → Script properties → tambah 'SS_ID' dengan ID Spreadsheet.");
  }
  return SpreadsheetApp.openById(id);
}

// Fungsi utama untuk menampilkan aplikasi web
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle("Sistem Manajemen Poin Siswa")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Memuat semua data awal dari Spreadsheet
 * MODIFIKASI: Memuat juga data Guru dan Config (LogFolderId)
 */
function loadAppData() {
  try {
    const ss = getSpreadsheet();

    // 1. Memuat Kelas
    const kelasSheet = ss.getSheetByName("Kelas");
    const classMap = new Map();
    if (kelasSheet && kelasSheet.getLastRow() > 1) {
      const kelasData = kelasSheet.getRange(2, 1, kelasSheet.getLastRow() - 1, 2).getValues();
      kelasData.forEach(row => {
        const className = row[0];
        const studentName = row[1];
        if (className && studentName) {
          if (!classMap.has(className)) {
            classMap.set(className, { id: className, name: className, students: [] });
          }
          classMap.get(className).students.push(studentName);
        }
      });
    }
    const classes = Array.from(classMap.values());

    // 2. Memuat Riwayat Poin (11 kolom)
    const poinSheet = ss.getSheetByName("Riwayat Poin");
    const expectedHeaders = [
      "id", "date", "Nama Siswa", "Kelas", "Jenis Poin",
      "Nilai", "Deskripsi", "Tindak Lanjut", "Nama Guru", "Catatan", "Foto"
    ];
    if (poinSheet) {
      const headerRange = poinSheet.getRange("A1:K1");
      const headerValues = headerRange.getValues()[0];
      if (!headerValues[0]) {
        headerRange.setValues([expectedHeaders]);
        headerRange.setFontWeight("bold");
        SpreadsheetApp.flush();
      }
    }

    let points = [];
    if (poinSheet && poinSheet.getLastRow() > 1) {
      const typeToEnglish = { "Pelanggaran": "violation", "Apresiasi": "appreciation" };
      const poinData = poinSheet.getRange(2, 1, poinSheet.getLastRow() - 1, 11).getValues();
      points = poinData.map(row => {
        const actions = (row[7] || '').toString()
          .split(',')
          .map(s => s.trim())
          .filter(Boolean);
        return {
          id: row[0],
          date: row[1],
          studentName: row[2],
          className: row[3],
          type: typeToEnglish[row[4]] || row[4],
          value: parseInt(row[5], 10) || 0,
          description: row[6] || '',
          followUpActions: actions,
          teacherName: row[8] || '',
          notes: row[9] || '',
          photoUrl: row[10] || ''
        };
      }).filter(p => p.id);
    }

    // 3. Memuat Daftar Pelanggaran
    const pelanggaranSheet = ss.getSheetByName("Eksekusi Poin");
    let violations = [];
    if (pelanggaranSheet && pelanggaranSheet.getLastRow() > 2) {
      const pelanggaranData = pelanggaranSheet.getRange(3, 3, pelanggaranSheet.getLastRow() - 2, 3).getValues();
      violations = pelanggaranData.map(row => ({
        description: row[0],
        point: parseInt(row[1], 10) || 0,
        additional: row[2] || ''
      })).filter(v => v.description);
    }

    // 4. Memuat Daftar Guru
    const guruSheet = ss.getSheetByName("Guru");
    let teachers = [];
    if (guruSheet && guruSheet.getLastRow() > 1) {
      const guruData = guruSheet.getRange(2, 1, guruSheet.getLastRow() - 1, 1).getValues();
      teachers = guruData.map(row => row[0]).filter(Boolean);
    }

    // 5. Memuat Konfigurasi (LogFolderId)
    const configSheet = ss.getSheetByName("Config");
    let config = { logFolderId: null };
    if (configSheet) {
      const configKey = configSheet.getRange("A2").getValue();
      if (configKey === "LogFolderId") {
        config.logFolderId = configSheet.getRange("B2").getValue();
      }
    }

    points.sort((a, b) => new Date(b.date) - new Date(a.date));

    return { classes, points, violations, teachers, config };
  } catch (e) {
    Logger.log(e);
    throw new Error('Gagal memuat data dari Spreadsheet: ' + e.message);
  }
}

/**
 * Menyimpan semua data kembali ke Spreadsheet (11 kolom termasuk Foto)
 */
function saveAppData(appData) {
  try {
    const ss = getSpreadsheet();
    const classes = appData.classes || [];
    const points = appData.points || [];

    // 1. Menyimpan Kelas
    const kelasSheet = ss.getSheetByName("Kelas");
    if (kelasSheet) {
      const kelasRows = [];
      classes.forEach(cls => {
        (cls.students || []).forEach(student => {
          kelasRows.push([cls.name, student]);
        });
      });
      if (kelasSheet.getMaxRows() > 1) {
        kelasSheet.getRange("A2:B" + kelasSheet.getMaxRows()).clearContent();
      }
      if (kelasRows.length > 0) {
        kelasSheet.getRange(2, 1, kelasRows.length, 2).setValues(kelasRows);
      }
    }

    // 2. Menyimpan Riwayat Poin (11 kolom)
    const poinSheet = ss.getSheetByName("Riwayat Poin");
    if (poinSheet) {
      const typeToIndonesian = { violation: "Pelanggaran", appreciation: "Apresiasi" };
      const poinRows = points.map(p => [
        p.id,
        p.date,
        p.studentName,
        p.className,
        typeToIndonesian[p.type] || p.type,
        p.value,
        p.description,
        (p.followUpActions || []).join(', '),
        p.teacherName,
        p.notes,
        p.photoUrl || ''
      ]);

      if (poinSheet.getMaxRows() > 1) {
        poinSheet.getRange("A2:K" + poinSheet.getMaxRows()).clearContent();
      }
      if (poinRows.length > 0) {
        poinSheet.getRange(2, 1, poinRows.length, 11).setValues(poinRows);
      }
    }

    return "Data berhasil disimpan ke Google Sheet.";
  } catch (e) {
    Logger.log(e);
    throw new Error('Gagal menyimpan data ke Spreadsheet: ' + e.message);
  }
}

// ==========================================================
// BARU: Fungsi untuk Upload Foto ke Folder Google Drive
// ==========================================================
/**
 * Menerima file foto (Base64), menyimpannya ke Folder Drive, dan mengembalikan link file.
 *
 * @param {string} fileData Data Base64 dari file.
 * @param {string} fileName Nama file asli.
 * @param {string} fileType Tipe MIME file (misal: "image/jpeg").
 * @param {string} className Nama kelas siswa.
 * @param {string} studentName Nama siswa (bisa lebih dari satu, dipisah koma).
 * @param {string} pointDate Tanggal kejadian (dari input form) dalam format yyyy-mm-dd.
 * @param {string} logFolderId ID dari Google Drive Folder yang jadi target.
 * @returns {string} URL ke file foto yang baru diupload.
 */
function uploadPhotoToFolder(fileData, fileName, fileType, className, studentName, pointDate, logFolderId) {
  try {
    if (!logFolderId) {
      throw new Error("ID Google Drive Folder tidak ditemukan di sheet 'Config' (sel B2).");
    }
    let folder;
    try {
      folder = DriveApp.getFolderById(logFolderId);
    } catch (e) {
      throw new Error("Gagal membuka Google Drive Folder. Pastikan ID di sheet 'Config' (B2) benar dan Anda memiliki akses.");
    }

    const decodedData = Utilities.base64Decode(fileData);
    const blob = Utilities.newBlob(decodedData, fileType, fileName);

    const date = new Date(pointDate + 'T12:00:00');
    const timeZone = Session.getScriptTimeZone();
    const formattedDate = Utilities.formatDate(date, timeZone, "yyyy-MM-dd");

    // Format: 2025-11-07 - Nama Siswa - Nama Kelas - nama_file_asli.jpg
    const newFileName = `${formattedDate} - ${studentName} - ${className} - ${fileName}`;

    const file = folder.createFile(blob).setName(newFileName);
    return file.getUrl();
  } catch (e) {
    Logger.log(e);
    throw new Error('Gagal memproses foto ke Google Drive: ' + e.message);
  }
}
