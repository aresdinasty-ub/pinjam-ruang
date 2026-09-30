// ==========================================
// KONFIGURASI ID (HARAP DISESUAIKAN)
// ==========================================
const DOC_TEMPLATE_ID = '1Zag9qqIlB48R1diVWnvd1mgHB8I0L6LxdbWvNdcc2QU'; 
const FOLDER_PDF_ID = '1VGb-LqcqrJjD9D53o4Q0fQMEPvJkIVse';
const FONNTE_TOKEN = 'qbptt9Wyf3Yg7HY1ZCv3';
const NOMOR_WA_ADMIN_ULT = '085234213888'; // Ganti dengan nomor WA Admin ULT yang asli

// ==========================================
// 1. FUNGSI UNTUK MENDETEKSI ROLE USER (DEFAULT)
// ==========================================
function getUserContext() {
  return { email: Session.getActiveUser().getEmail(), role: "GUEST" };
}

// ==========================================
// 2. FUNGSI LOGIN PETUGAS (DARI POP-UP)
// ==========================================
function loginPetugas(username, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetUser = ss.getSheetByName("user");
  
  if (!sheetUser) return { success: false, message: "Sheet 'user' tidak ditemukan di database." };
  
  const data = sheetUser.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(username) && String(data[i][1]) === String(password)) {
      return { success: true, role: String(data[i][2]).toUpperCase() };
    }
  }
  return { success: false, message: "Kode User atau Password salah!" };
}

// ==========================================
// 3. FUNGSI MENYIMPAN VERIFIKASI (MENGGUNAKAN UUID)
// ==========================================
function updateVerifikasiData(uuidId, jenisVerif, nilaiBaru) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets()[0]; 
  const data = sheet.getDataRange().getValues();
  const headers = data[0];

  const colIndexVerif = headers.indexOf(jenisVerif === 'ULT' ? 'VERIFIKASI ULT' : 'VERIFIKASI KAUR');
  const colIndexUUID = headers.indexOf('UUID');

  if (colIndexVerif !== -1 && colIndexUUID !== -1) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][colIndexUUID]).trim() === String(uuidId).trim()) {
        sheet.getRange(i + 1, colIndexVerif + 1).setValue(nilaiBaru);
        return true;
      }
    }
  }
  return false;
}

// ==========================================
// 4. AMBIL DATA RUANGAN DARI KOLOM "RUANGAN" DI FORM RESPONSES
// ==========================================
function getRoomsData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheets()[0]; // Mengambil sheet pertama (Form Responses)
    if (!sheet) return [];

    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];

    const headers = data[0];
    
    // Mencari indeks kolom dengan nama 'RUANGAN'
    const idxRuangan = headers.findIndex(h => String(h).trim().toUpperCase() === 'RUANGAN');

    if (idxRuangan === -1) {
      Logger.log("Kolom 'RUANGAN' tidak ditemukan pada sheet Form Responses.");
      return [];
    }

    // Mengambil nilai unik dari kolom RUANGAN
    let roomsSet = new Set();
    for (let i = 1; i < data.length; i++) {
      let roomVal = String(data[i][idxRuangan]).trim();
      if (roomVal !== "" && roomVal !== "-") {
        roomsSet.add(roomVal);
      }
    }

    // Mengembalikan daftar ruangan yang sudah diurutkan (A-Z)
    return Array.from(roomsSet).sort();
  } catch (e) {
    Logger.log("Error getRoomsData: " + e.message);
    return [];
  }
}

// ==========================================
// 5. TAMPILAN KALENDER & AMBIL DATA EVENT
// ==========================================
function doGet() {
  return HtmlService.createTemplateFromFile('index')
      .evaluate() 
      .setTitle('Kalender Kegiatan & Peminjaman')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getEventsData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const range = sheet.getDataRange();
  const data = range.getValues();
  const displayData = range.getDisplayValues(); 
  const headers = data[0];

  const idxNama = headers.indexOf('NAMA KEGIATAN');
  const idxTglMulai = headers.indexOf('TANGGAL KEGIATAN (MULAI)');
  const idxTglAkhir = headers.indexOf('TANGGAL KEGIATAN (AKHIR)');
  const idxJamMulai = headers.indexOf('JAM MULAI');
  const idxJamSelesai = headers.indexOf('JAM SELESAI');
  const idxRuangan = headers.indexOf('RUANGAN');
  
  const idxTimestamp = headers.indexOf('Timestamp');
  const idxPemohon = headers.indexOf('NAMA PEMOHON');
  const idxOrganisasi = headers.indexOf('ORGANISASI');
  const idxVerifULT = headers.indexOf('VERIFIKASI ULT');
  const idxVerifKAUR = headers.indexOf('VERIFIKASI KAUR');
  const idxBukti = headers.findIndex(h => String(h).toUpperCase().includes('BUKTI DUKUNG'));
  const idxUUID = headers.indexOf('UUID'); // Tambahan pencarian kolom UUID
  
  const events = [];
  const tz = Session.getScriptTimeZone(); 

  const today = new Date();
  const batasBulanLalu = new Date(today.getFullYear(), today.getMonth() - 1, 1);
  batasBulanLalu.setHours(0, 0, 0, 0);

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const displayRow = displayData[i]; 
    
    if (row[idxNama] && row[idxTglMulai]) {
      
      // Ambil nilai UUID sebagai No Surat
      let nomorSuratStr = (idxUUID !== -1 && row[idxUUID]) ? String(row[idxUUID]).trim() : "-";
        
      let tglMulai = row[idxTglMulai];
      let tglAkhir = row[idxTglAkhir];
      let startStr = "", endStr = "";
      let tglMulaiObj = null;

      if (tglMulai instanceof Date) {
        tglMulaiObj = tglMulai;
        startStr = Utilities.formatDate(tglMulai, tz, "yyyy-MM-dd");
      } else {
        let parts = String(tglMulai).split('/');
        if (parts.length === 3) {
          tglMulaiObj = new Date(parts[2], parts[1]-1, parts[0]);
          startStr = `${parts[2]}-${parts[1]}-${parts[0]}`;
        } else startStr = tglMulai;
      }

      if (tglMulaiObj && !isNaN(tglMulaiObj.getTime())) {
        if (tglMulaiObj < batasBulanLalu) continue;
      }

      if (tglAkhir) {
        if (tglAkhir instanceof Date) {
          let nextDay = new Date(tglAkhir);
          nextDay.setDate(nextDay.getDate() + 1);
          endStr = Utilities.formatDate(nextDay, tz, "yyyy-MM-dd");
        } else {
          let parts = String(tglAkhir).split('/');
          if (parts.length === 3) {
            let endDayDate = new Date(`${parts[2]}-${parts[1]}-${parts[0]}`);
            endDayDate.setDate(endDayDate.getDate() + 1);
            endStr = `${endDayDate.getFullYear()}-${String(endDayDate.getMonth() + 1).padStart(2, '0')}-${String(endDayDate.getDate()).padStart(2, '0')}`;
          } else endStr = tglAkhir;
        }
      }

      function bersihkanJam(jamStr) {
        if (!jamStr || jamStr === "-") return "-";
        let match = jamStr.match(/(\d{1,2}:\d{2})/); 
        return match ? match[1] : jamStr;
      }
      let jamMulaiStr = (idxJamMulai !== -1) ? bersihkanJam(displayRow[idxJamMulai]) : "-";
      let jamSelesaiStr = (idxJamSelesai !== -1) ? bersihkanJam(displayRow[idxJamSelesai]) : "-";
      let ruanganStr = (idxRuangan !== -1 && row[idxRuangan]) ? row[idxRuangan] : "-";

      function formatTglPopUpIndo(tgl, isTimestamp = false) {
        if (!tgl || tgl === "-") return "-";
        let dObj = null;
        if (tgl instanceof Date) dObj = tgl;
        else if (String(tgl).split('/').length === 3) dObj = new Date(String(tgl).split('/')[2], String(tgl).split('/')[1]-1, String(tgl).split('/')[0]);
        if (!dObj) return String(tgl);
        const namaBulan = ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"];
        let d = String(dObj.getDate()).padStart(2, '0');
        let m = namaBulan[dObj.getMonth()];
        let y = dObj.getFullYear();
        if (isTimestamp) {
          let hr = String(dObj.getHours()).padStart(2, '0');
          let mn = String(dObj.getMinutes()).padStart(2, '0');
          return `${d} ${m} ${y} ${hr}:${mn}`;
        }
        return `${d} ${m} ${y}`;
      }

      let fMulai = formatTglPopUpIndo(tglMulai);
      let fAkhir = formatTglPopUpIndo(tglAkhir);
      let tglKegiatanStr = (fAkhir && fAkhir !== "-" && fAkhir !== fMulai) ? `${fMulai} s.d. ${fAkhir}` : fMulai;

      let tglPengajuanStr = "-";
      if (idxTimestamp !== -1 && row[idxTimestamp]) tglPengajuanStr = formatTglPopUpIndo(row[idxTimestamp], true);
      let buktiStr = (idxBukti !== -1 && row[idxBukti]) ? row[idxBukti] : "";

      events.push({
        title: row[idxNama],
        start: startStr,
        end: endStr ? endStr : startStr,
        extendedProps: {
          nomorSurat: nomorSuratStr,
          uuidId: nomorSuratStr, // ID Utama menggunakan UUID (Nomor Surat)
          jamMulai: jamMulaiStr,
          jamSelesai: jamSelesaiStr,
          ruangan: ruanganStr,
          timestamp: tglPengajuanStr,
          pemohon: (idxPemohon !== -1 && row[idxPemohon]) ? row[idxPemohon] : "-",
          organisasi: (idxOrganisasi !== -1 && row[idxOrganisasi]) ? row[idxOrganisasi] : "-", 
          tglKegiatanStr: tglKegiatanStr,
          verifULT: (idxVerifULT !== -1 && row[idxVerifULT]) ? row[idxVerifULT] : "Menunggu Verifikasi",
          verifKAUR: (idxVerifKAUR !== -1 && row[idxVerifKAUR]) ? row[idxVerifKAUR] : "Menunggu Verifikasi",
          bukti: buktiStr
        }
      });
    }
  }
  return events;
}

// ==========================================
// 6. TRIGGER ON FORM SUBMIT (GENERATE UUID & CEK BENTROK)
// ==========================================
function onFormSubmit(e) {
  const sheet = e.source.getActiveSheet();
  const rowIdx = e.range.getRow();
  
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const newRowData = sheet.getRange(rowIdx, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];

  const idxRuangan = headers.indexOf('RUANGAN');
  const idxTglMulai = headers.indexOf('TANGGAL KEGIATAN (MULAI)');
  const idxJamMulai = headers.indexOf('JAM MULAI');
  const idxJamSelesai = headers.indexOf('JAM SELESAI');
  const idxVerifULT = headers.indexOf('VERIFIKASI ULT');
  const idxVerifKAUR = headers.indexOf('VERIFIKASI KAUR');
  const colUUID = headers.indexOf('UUID') + 1;

  // --- A. GENERATE & SIMPAN UUID (NOMOR SURAT) ---
  const tglPengajuanObj = new Date();
  const romawiBulan = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];
  const bulanRomawi = romawiBulan[tglPengajuanObj.getMonth()];
  const tahunSurat = tglPengajuanObj.getFullYear();
  const uuid = String(rowIdx).padStart(3, '0') + "/" + bulanRomawi + "/FIA/" + tahunSurat;
  
  if (colUUID > 0) sheet.getRange(rowIdx, colUUID).setValue(uuid);

  // --- B. VALIDASI BENTROK (DOUBLE BOOKING) ---
  const ruanganBaru = idxRuangan !== -1 ? newRowData[idxRuangan].trim() : "";
  const tglMulaiBaru = idxTglMulai !== -1 ? newRowData[idxTglMulai].trim() : "";
  const jamMulaiBaru = idxJamMulai !== -1 ? newRowData[idxJamMulai].trim() : "";
  const jamSelesaiBaru = idxJamSelesai !== -1 ? newRowData[idxJamSelesai].trim() : "";

  if (!ruanganBaru || !tglMulaiBaru || !jamMulaiBaru || !jamSelesaiBaru) return;

  let isBentrok = false;
  
  // Ambil data sebelumnya (baris 2 sampai sebelum baris yang baru masuk)
  if (rowIdx > 2) {
    const allData = sheet.getRange(2, 1, rowIdx - 2, sheet.getLastColumn()).getDisplayValues();

    for (let i = 0; i < allData.length; i++) {
      let rowData = allData[i];
      let statusKAUR = idxVerifKAUR !== -1 ? String(rowData[idxVerifKAUR]).toUpperCase() : "";

      if (statusKAUR.includes("TOLAK")) continue;

      if (rowData[idxRuangan] === ruanganBaru && rowData[idxTglMulai] === tglMulaiBaru) {
         let eksMulai = parseInt(String(rowData[idxJamMulai]).replace(":", ""), 10);
         let eksSelesai = parseInt(String(rowData[idxJamSelesai]).replace(":", ""), 10);
         let baruMulai = parseInt(jamMulaiBaru.replace(":", ""), 10);
         let baruSelesai = parseInt(jamSelesaiBaru.replace(":", ""), 10);

         if (!isNaN(eksMulai) && !isNaN(eksSelesai) && !isNaN(baruMulai) && !isNaN(baruSelesai)) {
             if ((baruMulai >= eksMulai && baruMulai < eksSelesai) ||
                 (baruSelesai > eksMulai && baruSelesai <= eksSelesai) ||
                 (baruMulai <= eksMulai && baruSelesai >= eksSelesai)) {
                 isBentrok = true;
                 break;
             }
         }
      }
    }
  }

  // --- C. EKSEKUSI PENOLAKAN ---
  if (isBentrok) {
     if (idxVerifULT !== -1) sheet.getRange(rowIdx, idxVerifULT + 1).setValue("Ditolak (Bentrok)");
     if (idxVerifKAUR !== -1) sheet.getRange(rowIdx, idxVerifKAUR + 1).setValue("Ditolak (Bentrok)");
  }
}

// ==========================================
// 7. FUNGSI UTILITY UNTUK MODULARISASI HTML
// ==========================================
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}