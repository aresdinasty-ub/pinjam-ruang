// ==========================================
// KONFIGURASI (MENGAMBIL DARI SCRIPT PROPERTIES)
// ==========================================
function getConfig(key) {
  return PropertiesService.getScriptProperties().getProperty(key) || "";
}

const ROLE_SUPERADMIN = "SUPERADMIN";
const ROLE_VERIFIKATOR = "VERIFIKATOR";
const ROLE_VALIDATOR = "VALIDATOR";
const ROLE_GUEST = "GUEST";

// ==========================================
// KONSTANTA & HELPER BARU (PERBAIKAN PRIORITAS 1-2)
// ==========================================
const SHEET_DATA = "Form Responses 1";
const KODE_UNIT = "FIA";
const MAX_FILE_BYTES = 5 * 1024 * 1024; // 5 MB
const MIME_PER_EKSTENSI = {
  pdf: "application/pdf",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  png: "image/png",
  webp: "image/webp"
};
const BULAN_ROMAWI = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"];

// Satu-satunya cara mengambil sheet data (menggantikan getSheets()[0] yang rawan salah sheet)
function getDataSheet(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_DATA) || ss.getSheets()[0];
}

function bacaHeader(sheet) {
  const lastCol = sheet.getLastColumn();
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim().toUpperCase());
}

// Peta indeks kolom (header harus sudah UPPERCASE & trim)
function buildColMap(headers) {
  const idx = nama => headers.indexOf(nama);
  return {
    timestamp: idx('TIMESTAMP'),
    emailAddress: headers.findIndex(h => h === 'EMAIL ADDRESS' || h === 'EMAIL' || h.includes('EMAIL')),
    pemohon: idx('NAMA PEMOHON'),
    nimNikNip: headers.findIndex(h => h === 'NIM/NIK/NIP' || h.includes('NIM') || h.includes('NIK') || h.includes('NIP')),
    noHp: headers.findIndex(h => h === 'NO HP' || h === 'NO. HP' || h.includes('NO HP') || h.includes('WHATSAPP') || h.includes('TELEPON')),
    organisasi: idx('ORGANISASI'),
    jenisKegiatan: idx('JENIS KEGIATAN'),
    jumlahPeserta: idx('JUMLAH PESERTA'),
    nama: idx('NAMA KEGIATAN'),
    ruangan: idx('RUANGAN'),
    noRuangKelas: idx('NOMOR RUANG KELAS'),
    tglMulai: idx('TANGGAL KEGIATAN (MULAI)'),
    tglAkhir: idx('TANGGAL KEGIATAN (AKHIR)'),
    jamMulai: idx('JAM MULAI'),
    jamSelesai: idx('JAM SELESAI'),
    saranaPrasarana: headers.findIndex(h => h === 'SARANA DAN PRASARANA' || h === 'PERLENGKAPAN' || h.includes('SARANA') || h.includes('PERLENGKAPAN')),
    bukti: headers.findIndex(h => h.includes('BUKTI DUKUNG')),
    verifULT: idx('VERIFIKASI ULT'),
    verifKAUR: idx('VERIFIKASI KAUR'),
    uuid: idx('UUID'),
    catatan: idx('CATATAN'),
    linkPdf: idx('LINK PDF')
  };
}

// Otomatis menambahkan kolom header baru di sisi paling kanan jika belum ada. Panggil di dalam lock.
function pastikanKolomAda(sheet, namaHeader) {
  const target = String(namaHeader).trim().toUpperCase();
  const headers = bacaHeader(sheet);
  const existingIdx = headers.indexOf(target);
  if (existingIdx !== -1) return existingIdx;

  const colBaru = sheet.getLastColumn() + 1;
  if (colBaru > sheet.getMaxColumns()) {
    sheet.insertColumnAfter(sheet.getMaxColumns());
  }
  sheet.getRange(1, colBaru).setValue(namaHeader).setFontWeight("bold");
  return colBaru - 1;
}

// Kolom yang mutlak diperlukan; jika hilang, proses dihentikan dengan pesan jelas
function kolomWajibHilang(c) {
  const wajib = {
    'NAMA KEGIATAN': c.nama,
    'RUANGAN': c.ruangan,
    'TANGGAL KEGIATAN (MULAI)': c.tglMulai,
    'JAM MULAI': c.jamMulai,
    'JAM SELESAI': c.jamSelesai,
    'VERIFIKASI ULT': c.verifULT,
    'VERIFIKASI KAUR': c.verifKAUR,
    'UUID': c.uuid
  };
  return Object.keys(wajib).filter(k => wajib[k] === -1);
}

function isoTanggalValid(s) {
  const m = String(s || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return false;
  const y = +m[1], mo = +m[2], d = +m[3];
  const dt = new Date(y, mo - 1, d);
  return dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d;
}

// ------------------------------------------
// BENTROK JADWAL (satu implementasi untuk form web, Google Form, & ubah status)
// ------------------------------------------
function normKunci(s) {
  return String(s || "").trim().replace(/\s+/g, " ").toUpperCase();
}

// "Ruang Kelas 3.3, 3.4" -> Set{"3.3","3.4"}. Kosong = seluruh ruangan.
function parseDaftarKelas(raw) {
  const s = String(raw || "").replace(/ruang\s*kelas/ig, " ");
  const set = new Set();
  s.split(/[,;&\/]|\bdan\b/i).forEach(p => {
    const t = p.trim().toUpperCase();
    if (t && t !== "-") set.add(t);
  });
  return set;
}

// Bentrok jika salah satu sisi memesan seluruh ruangan, atau kedua sisi punya nomor kelas yang sama
function kelasIrisan(a, b) {
  if (a.size === 0 || b.size === 0) return true;
  for (const x of a) if (b.has(x)) return true;
  return false;
}

// Jadwal dianggap "memblokir" ruangan selama belum dibatalkan/ditolak
function jadwalMasihAktif(stULT, stKAUR) {
  const u = String(stULT || "").toUpperCase();
  const k = String(stKAUR || "").toUpperCase();
  return !(u.includes("BATAL") || k.includes("TOLAK") || k.includes("BATAL"));
}

function bacaKandidatDariBaris(sheet, c, rowNumber) {
  const lastCol = sheet.getLastColumn();
  const rng = sheet.getRange(rowNumber, 1, 1, lastCol);
  const v = rng.getValues()[0];
  const d = rng.getDisplayValues()[0];
  const tglMulai = c.tglMulai !== -1 ? parseDateToStartOfDay(v[c.tglMulai]) : null;
  const tglAkhir = (c.tglAkhir !== -1 ? parseDateToStartOfDay(v[c.tglAkhir]) : null) || tglMulai;
  return {
    ruangan: c.ruangan !== -1 ? normKunci(v[c.ruangan]) : "",
    kelas: c.noRuangKelas !== -1 ? parseDaftarKelas(d[c.noRuangKelas]) : new Set(),
    tglMulai: tglMulai,
    tglAkhir: tglAkhir,
    jamMulaiMin: c.jamMulai !== -1 ? parseTimeToMinutes(v[c.jamMulai], d[c.jamMulai]) : null,
    jamSelesaiMin: c.jamSelesai !== -1 ? parseTimeToMinutes(v[c.jamSelesai], d[c.jamSelesai]) : null
  };
}

function kandidatLengkap(k) {
  return !!(k.ruangan && k.tglMulai && k.tglAkhir && k.jamMulaiMin !== null && k.jamSelesaiMin !== null);
}

// Mengembalikan null bila aman, atau info jadwal yang bentrok.
// excludeRow = nomor baris yang diabaikan (baris itu sendiri), -1 jika tidak ada.
function cekBentrokJadwal(sheet, c, kandidat, excludeRow) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || c.ruangan === -1 || c.tglMulai === -1 || c.jamMulai === -1 || c.jamSelesai === -1) return null;

  const rng = sheet.getRange(2, 1, lastRow - 1, lastCol);
  const vals = rng.getValues();
  const disps = rng.getDisplayValues();

  for (let i = 0; i < vals.length; i++) {
    const rowNumber = i + 2;
    if (rowNumber === excludeRow) continue;
    const r = vals[i];
    const d = disps[i];

    if (!jadwalMasihAktif(c.verifULT !== -1 ? r[c.verifULT] : "", c.verifKAUR !== -1 ? r[c.verifKAUR] : "")) continue;
    if (normKunci(r[c.ruangan]) !== kandidat.ruangan) continue;

    const kelasEks = c.noRuangKelas !== -1 ? parseDaftarKelas(d[c.noRuangKelas]) : new Set();
    if (!kelasIrisan(kandidat.kelas, kelasEks)) continue;

    const tMulaiEks = parseDateToStartOfDay(r[c.tglMulai]);
    if (!tMulaiEks) continue;
    const tAkhirEks = (c.tglAkhir !== -1 ? parseDateToStartOfDay(r[c.tglAkhir]) : null) || tMulaiEks;
    const tanggalIrisan = kandidat.tglMulai.getTime() <= tAkhirEks.getTime() &&
                          kandidat.tglAkhir.getTime() >= tMulaiEks.getTime();
    if (!tanggalIrisan) continue;

    const jmEks = parseTimeToMinutes(r[c.jamMulai], d[c.jamMulai]);
    const jsEks = parseTimeToMinutes(r[c.jamSelesai], d[c.jamSelesai]);
    if (jmEks === null || jsEks === null) continue;

    if (kandidat.jamMulaiMin < jsEks && kandidat.jamSelesaiMin > jmEks) {
      return {
        baris: rowNumber,
        nama: c.nama !== -1 ? String(r[c.nama] || "-") : "-",
        uuid: c.uuid !== -1 ? String(r[c.uuid] || "-") : "-",
        jam: `${formatJamDisplay(d[c.jamMulai])} - ${formatJamDisplay(d[c.jamSelesai])}`
      };
    }
  }
  return null;
}

// ------------------------------------------
// NOMOR SURAT (reset per tahun, sinkron dengan isi sheet, tanpa lompatan akibat jumlah baris)
// Panggil HANYA di dalam lock.
// ------------------------------------------
function ambilNomorBerikut(sheet, c, tahun) {
  const props = PropertiesService.getScriptProperties();
  const key = "UUID_COUNTER_" + tahun;
  let terakhir = parseInt(props.getProperty(key) || "0", 10) || 0;

  const lastRow = sheet.getLastRow();
  if (c.uuid !== -1 && lastRow >= 2) {
    const re = new RegExp("^(\\d+)/[IVX]+/" + KODE_UNIT + "/" + tahun + "$");
    sheet.getRange(2, c.uuid + 1, lastRow - 1, 1).getValues().forEach(r => {
      const m = String(r[0]).trim().match(re);
      if (m) terakhir = Math.max(terakhir, parseInt(m[1], 10));
    });
  }
  const berikut = terakhir + 1;
  props.setProperty(key, String(berikut));
  return berikut;
}

function buatNomorSurat(nomor, tgl) {
  return String(nomor).padStart(3, '0') + "/" + BULAN_ROMAWI[tgl.getMonth()] + "/" + KODE_UNIT + "/" + tgl.getFullYear();
}

// ------------------------------------------
// FILE BUKTI DUKUNG: validasi di server, simpan, & sharing terkontrol
// ------------------------------------------
function deteksiMimeDariIsi(b) {
  const u = i => b[i] & 0xFF; // Byte[] Apps Script bertanda -> 0..255
  if (b.length >= 4 && u(0) === 0x25 && u(1) === 0x50 && u(2) === 0x44 && u(3) === 0x46) return "application/pdf"; // %PDF
  if (b.length >= 3 && u(0) === 0xFF && u(1) === 0xD8 && u(2) === 0xFF) return "image/jpeg";
  if (b.length >= 4 && u(0) === 0x89 && u(1) === 0x50 && u(2) === 0x4E && u(3) === 0x47) return "image/png";
  if (b.length >= 12 && u(0) === 0x52 && u(1) === 0x49 && u(2) === 0x46 && u(3) === 0x46 &&
      u(8) === 0x57 && u(9) === 0x45 && u(10) === 0x42 && u(11) === 0x50) return "image/webp";
  return null;
}

// Mengembalikan {ok:true, bytes:null} bila tidak ada file; {ok:false,message} bila ditolak;
// {ok:true, bytes, mime, namaFile} bila valid.
function validasiFileBukti(formData) {
  if (!formData.fileBuktiBase64) return { ok: true, bytes: null };
  if (!formData.fileBuktiName) return { ok: false, message: "Nama file bukti dukung tidak valid." };

  let bytes;
  try {
    bytes = Utilities.base64Decode(formData.fileBuktiBase64);
  } catch (e) {
    return { ok: false, message: "File bukti dukung tidak dapat dibaca." };
  }
  if (bytes.length === 0) return { ok: false, message: "File bukti dukung kosong." };
  if (bytes.length > MAX_FILE_BYTES) return { ok: false, message: "Ukuran file Bukti Dukung maksimal 5 MB." };

  const namaAsli = String(formData.fileBuktiName).split(/[\\\/]/).pop();
  const m = namaAsli.match(/\.([A-Za-z0-9]+)$/);
  const ext = m ? m[1].toLowerCase() : "";
  const mimeEkspektasi = MIME_PER_EKSTENSI[ext];
  if (!mimeEkspektasi) {
    return { ok: false, message: "Format file bukti dukung hanya boleh PDF, JPG, PNG, atau WEBP." };
  }
  const mimeAsli = deteksiMimeDariIsi(bytes);
  if (mimeAsli !== mimeEkspektasi) {
    return { ok: false, message: "Isi file tidak sesuai dengan ekstensinya. Unggah PDF/JPG/PNG/WEBP yang asli." };
  }

  const dasar = namaAsli.replace(/\.[^.]*$/, "").replace(/[^A-Za-z0-9._-]+/g, "_").substring(0, 60) || "bukti";
  return { ok: true, bytes: bytes, mime: mimeAsli, namaFile: dasar + "." + ext };
}

// Mode via Script Properties: ANYONE | DOMAIN | PRIVATE
function terapkanSharing(file, configKey, modeDefault) {
  const mode = String(getConfig(configKey) || modeDefault).toUpperCase();
  try {
    if (mode === "ANYONE") {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } else if (mode === "DOMAIN") {
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    } else {
      file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    }
  } catch (e) {
    Logger.log("Gagal mengatur sharing (" + configKey + "=" + mode + "): " + e.message);
  }
}

function simpanBuktiDukung(fileInfo, uuid) {
  const folderId = getConfig('FOLDER_BUKTI_ID') || getConfig('FOLDER_PDF_ID');
  if (!folderId) {
    return { url: "", warning: "Folder bukti dukung belum dikonfigurasi, file bukti tidak tersimpan." };
  }
  try {
    const folder = DriveApp.getFolderById(folderId);
    const safeNo = uuid.replace(/[\/\\:*?"<>|]/g, "-");
    const blob = Utilities.newBlob(fileInfo.bytes, fileInfo.mime, `BUKTI_${safeNo}_${fileInfo.namaFile}`);
    const file = folder.createFile(blob);
    terapkanSharing(file, 'BUKTI_SHARING', 'DOMAIN');
    return { url: file.getUrl(), warning: "" };
  } catch (e) {
    Logger.log("Gagal menyimpan bukti dukung: " + e.message);
    return { url: "", warning: "File bukti dukung gagal disimpan ke Drive." };
  }
}

// Menulis link bukti/PDF ke baris dengan UUID tertentu (dicari ulang, aman jika baris bergeser). Panggil di dalam lock.
function tulisLinkByUuid(sheet, uuid, links) {
  const lastRow = sheet.getLastRow();
  const c = buildColMap(bacaHeader(sheet));
  if (c.uuid === -1 || lastRow < 2) return false;
  const kolom = sheet.getRange(2, c.uuid + 1, lastRow - 1, 1).getValues();
  for (let i = kolom.length - 1; i >= 0; i--) {
    if (String(kolom[i][0]).trim() === uuid) {
      const baris = i + 2;
      if (links.bukti && c.bukti !== -1) sheet.getRange(baris, c.bukti + 1).setValue(links.bukti);
      if (links.pdf && c.linkPdf !== -1) sheet.getRange(baris, c.linkPdf + 1).setValue(links.pdf);
      return true;
    }
  }
  return false;
}

// ==========================================
// 1. DETEKSI SSO EMAIL UB & ROLE DARI SHEET 'username'
// ==========================================
function getUserContext() {
  const email = (Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  const hasSessionEmail = Boolean(email);
  const isUbEmail = email.endsWith("@ub.ac.id") || email.endsWith("@student.ub.ac.id");

  if (!email || !email.endsWith("@ub.ac.id")) {
    return {
      email: email || "",
      displayEmail: email || "Pengunjung Umum",
      nama: "Pengunjung",
      role: ROLE_GUEST,
      hasSessionEmail: hasSessionEmail,
      isUbEmail: isUbEmail
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetUser = ss.getSheetByName("username");
  if (!sheetUser) {
    return {
      email: email,
      displayEmail: email,
      nama: email,
      role: ROLE_GUEST,
      hasSessionEmail: true,
      isUbEmail: true
    };
  }

  const data = sheetUser.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const rowEmail = String(data[i][0] || "").trim().toLowerCase();
    if (rowEmail === email) {
      const nama = String(data[i][1] || email).trim();
      const role = String(data[i][2] || ROLE_GUEST).trim().toUpperCase();
      if ([ROLE_SUPERADMIN, ROLE_VERIFIKATOR, ROLE_VALIDATOR].includes(role)) {
        return {
          email: email,
          displayEmail: email,
          nama: nama,
          role: role,
          hasSessionEmail: true,
          isUbEmail: true
        };
      }
    }
  }

  return {
    email: email,
    displayEmail: email,
    nama: email,
    role: ROLE_GUEST,
    hasSessionEmail: true,
    isUbEmail: true
  };
}


// ==========================================
// 2. SIMPAN VERIFIKASI & VALIDASI (SERVER-SIDE AUTH)
// ==========================================
function updateVerifikasiData(uuidId, jenisVerif, nilaiBaru, catatanInput) {
  const user = getUserContext();
  if (user.role === ROLE_GUEST) {
    return { success: false, message: "Akses ditolak. Akun Anda tidak memiliki hak akses petugas." };
  }

  const uuidBersih = String(uuidId || "").trim();
  if (!uuidBersih || uuidBersih === "-") {
    return { success: false, message: "Data ini belum memiliki nomor surat (UUID), sehingga status tidak dapat diubah." };
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: "Server sedang sibuk. Silakan coba beberapa saat lagi." };
  }

  let hasilSimpan = null;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getDataSheet(ss);
    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h).trim().toUpperCase());
    const c = buildColMap(headers);

    const idxUUID = c.uuid;
    const idxULT = c.verifULT;
    const idxKAUR = c.verifKAUR;
    const idxCatatan = c.catatan;

    if (idxUUID === -1 || idxULT === -1 || idxKAUR === -1) {
      return { success: false, message: "Kolom UUID / VERIFIKASI ULT / VERIFIKASI KAUR tidak ditemukan." };
    }

    let targetRowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idxUUID]).trim() === uuidBersih) {
        targetRowIdx = i;
        break;
      }
    }

    if (targetRowIdx === -1) {
      return { success: false, message: "Data dengan nomor surat tersebut tidak ditemukan." };
    }

    const statusULTSaatIni = String(data[targetRowIdx][idxULT] || "Dalam Proses").trim();
    const statusKAURSaatIni = String(data[targetRowIdx][idxKAUR] || "Menunggu Validasi").trim();
    const catatanBersih = String(catatanInput || "").trim();

    // --- ATURAN ROLE & STATE MACHINE ---
    let kolomTulis = -1;

    if (jenisVerif === 'ULT') {
      if (user.role !== ROLE_VERIFIKATOR && user.role !== ROLE_SUPERADMIN) {
        return { success: false, message: "Hanya Verifikator ULT atau SuperAdmin yang dapat mengubah Verifikasi ULT." };
      }

      const allowedULT = ["Dalam Proses", "Dalam Pengajuan", "Ditangguhkan", "Dibatalkan"];
      if (!allowedULT.includes(nilaiBaru)) {
        return { success: false, message: "Status Verifikasi ULT tidak valid." };
      }

      if ((nilaiBaru === "Dibatalkan" || nilaiBaru === "Ditangguhkan") && !catatanBersih) {
        return { success: false, message: `Status '${nilaiBaru}' wajib menyertakan catatan/keterangan.` };
      }

      kolomTulis = idxULT;

    } else if (jenisVerif === 'KAUR') {
      if (user.role !== ROLE_VALIDATOR && user.role !== ROLE_SUPERADMIN) {
        return { success: false, message: "Hanya Validator atau SuperAdmin yang dapat melakukan Validasi." };
      }

      const allowedKAUR = ["Disetujui", "Ditolak", "Batal"];
      if (!allowedKAUR.includes(nilaiBaru)) {
        return { success: false, message: "Status Validasi tidak valid." };
      }

      if (user.role === ROLE_VALIDATOR && statusULTSaatIni !== "Dalam Pengajuan") {
        return { success: false, message: "Validasi hanya dapat dilakukan setelah status Verifikasi ULT menjadi 'Dalam Pengajuan'." };
      }

      if (nilaiBaru === "Batal") {
        if (user.role === ROLE_VALIDATOR && statusKAURSaatIni !== "Disetujui") {
          return { success: false, message: "Status 'Batal' hanya dapat dipilih untuk kegiatan yang sebelumnya telah Disetujui." };
        }
        if (!catatanBersih) {
          return { success: false, message: "Pembatalan kegiatan wajib menyertakan alasan yang dapat dipertanggungjawabkan." };
        }
      }

      kolomTulis = idxKAUR;
    } else {
      return { success: false, message: "Jenis verifikasi tidak dikenali." };
    }

    // --- CEK BENTROK ULANG ---
    const statusULTBaru = (jenisVerif === 'ULT') ? nilaiBaru : statusULTSaatIni;
    const statusKAURBaru = (jenisVerif === 'KAUR') ? nilaiBaru : statusKAURSaatIni;
    const aktifSebelum = jadwalMasihAktif(statusULTSaatIni, statusKAURSaatIni);
    const aktifSesudah = jadwalMasihAktif(statusULTBaru, statusKAURBaru);

    const rowNumber = targetRowIdx + 1;
    if (aktifSesudah && (!aktifSebelum || nilaiBaru === "Disetujui")) {
      const kandidat = bacaKandidatDariBaris(sheet, c, rowNumber);
      if (kandidatLengkap(kandidat)) {
        const b = cekBentrokJadwal(sheet, c, kandidat, rowNumber);
        if (b) {
          return {
            success: false,
            message: `Status tidak dapat diubah ke '${nilaiBaru}' karena jadwal bentrok dengan kegiatan "${b.nama}" (No: ${b.uuid}) pada jam ${b.jam}. Selesaikan atau batalkan jadwal tersebut terlebih dahulu.`
          };
        }
      }
    }

    // Tulis status baru ke sheet
    sheet.getRange(rowNumber, kolomTulis + 1).setValue(nilaiBaru);

    // Simpan catatan jika ada input catatan dan kolom CATATAN tersedia
    let catatanAkhir = idxCatatan !== -1 ? String(data[targetRowIdx][idxCatatan] || "").trim() : "";
    if (catatanBersih && idxCatatan !== -1) {
      const tz = Session.getScriptTimeZone();
      const waktu = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm");
      const logBaru = `[${waktu} - ${user.nama} (${user.role}) - ${nilaiBaru}]: ${catatanBersih}`;
      catatanAkhir = catatanAkhir ? `${catatanAkhir}\n${logBaru}` : logBaru;
      sheet.getRange(rowNumber, idxCatatan + 1).setValue(catatanAkhir);
    }

    // Siapkan data notifikasi WA sebelum melepas lock
    const row = data[targetRowIdx];
    const displayRow = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];

    const ruanganStr = (c.ruangan !== -1 && row[c.ruangan]) ? String(row[c.ruangan]).trim() : "-";
    const noKelasStr = (c.noRuangKelas !== -1 && displayRow[c.noRuangKelas]) ? String(displayRow[c.noRuangKelas]).trim() : "";
    let ruanganLengkap = ruanganStr;
    if (noKelasStr && noKelasStr !== "-") {
      const labelKelas = noKelasStr.toLowerCase().startsWith("ruang kelas")
        ? noKelasStr
        : `Ruang Kelas ${noKelasStr}`;
      ruanganLengkap = `${ruanganStr} - (${labelKelas})`;
    }

    const tglMulaiObj = (c.tglMulai !== -1) ? parseDateToStartOfDay(row[c.tglMulai]) : null;
    const tglAkhirObj = (c.tglAkhir !== -1 ? parseDateToStartOfDay(row[c.tglAkhir]) : null) || tglMulaiObj;
    let tglKegiatan = "-";
    if (tglMulaiObj) {
      const fMulai = formatTglIndo(tglMulaiObj);
      const fAkhir = formatTglIndo(tglAkhirObj);
      tglKegiatan = (fAkhir !== fMulai) ? `${fMulai} s.d. ${fAkhir}` : fMulai;
    }

    const jamMulaiStr = (c.jamMulai !== -1) ? formatJamDisplay(displayRow[c.jamMulai]) : "-";
    const jamSelesaiStr = (c.jamSelesai !== -1) ? formatJamDisplay(displayRow[c.jamSelesai]) : "-";

hasilSimpan = {
      catatanTerbaru: catatanAkhir,
      kirimKeKaur: (jenisVerif === 'ULT' && nilaiBaru === 'Dalam Pengajuan' && statusULTSaatIni !== 'Dalam Pengajuan'),
      infoWa: {
        uuid: uuidBersih,
        pemohon: (c.pemohon !== -1 && row[c.pemohon]) ? String(row[c.pemohon]).trim() : "Pemohon",
        noHp: (c.noHp !== -1 && displayRow[c.noHp]) ? String(displayRow[c.noHp]).trim() : "",
        organisasi: (c.organisasi !== -1 && row[c.organisasi]) ? String(row[c.organisasi]).trim() : "-",
        jenisKegiatan: (c.jenisKegiatan !== -1 && row[c.jenisKegiatan]) ? String(row[c.jenisKegiatan]).trim() : "-",
        jumlahPeserta: (c.jumlahPeserta !== -1 && displayRow[c.jumlahPeserta]) ? String(displayRow[c.jumlahPeserta]).trim() : "-",
        namaKegiatan: (c.nama !== -1 && row[c.nama]) ? String(row[c.nama]).trim() : "-",
        ruanganLengkap: ruanganLengkap,
        tglKegiatan: tglKegiatan,
        jamKegiatan: `${jamMulaiStr} s.d. ${jamSelesaiStr} WIB`,
        saranaPrasarana: (c.saranaPrasarana !== -1 && displayRow[c.saranaPrasarana]) ? String(displayRow[c.saranaPrasarana]).trim() : "-",
        buktiUrl: (c.bukti !== -1 && row[c.bukti]) ? String(row[c.bukti]).trim() : "",
        linkPdf: (c.linkPdf !== -1 && row[c.linkPdf]) ? String(row[c.linkPdf]).trim() : "",
        verifikatorNama: user.nama || user.email || "Verifikator ULT",
        jenisVerif: jenisVerif,
        statusBaru: nilaiBaru,
        catatanBaru: catatanBersih
      }
    };

    clearEventsCache();
  } catch (err) {
    return { success: false, message: "Terjadi kesalahan server: " + err.message };
  } finally {
    lock.releaseLock();
  }

  // --- DI LUAR LOCK: KIRIM NOTIFIKASI WHATSAPP KE PEMOHON ---
  const resWa = kirimNotifikasiWaPerubahanStatus(hasilSimpan.infoWa);
  if (!resWa.sent) {
    Logger.log("Notifikasi WA pemohon (" + uuidBersih + " -> " + nilaiBaru + ") gagal: " + resWa.error);
  }

  // --- DI LUAR LOCK: KIRIM NOTIFIKASI WHATSAPP KE KAUR JIKA ULT -> 'Dalam Pengajuan' ---
  let resWaKaur = { sent: false, error: "" };
  if (hasilSimpan.kirimKeKaur) {
    resWaKaur = kirimNotifikasiWaKeKaur(hasilSimpan.infoWa);
    if (!resWaKaur.sent) {
      Logger.log("Notifikasi WA KAUR (" + uuidBersih + ") gagal: " + resWaKaur.error);
    }
  }

  return {
    success: true,
    message: "Status berhasil diperbarui.",
    catatanTerbaru: hasilSimpan.catatanTerbaru,
    waTerkirim: resWa.sent,
    waError: resWa.error,
    waKaurDipicu: hasilSimpan.kirimKeKaur,
    waKaurTerkirim: resWaKaur.sent,
    waKaurError: resWaKaur.error
  };
}

// ==========================================
// 2B. UBAH RUANGAN KEGIATAN (KHUSUS SUPERADMIN, VERIFIKATOR, VALIDATOR)
// ==========================================
function updateRuanganKegiatan(uuidId, ruanganBaruInput) {
  const user = getUserContext();
  if (![ROLE_SUPERADMIN, ROLE_VERIFIKATOR, ROLE_VALIDATOR].includes(user.role)) {
    return { success: false, message: "Akses ditolak. Hanya SuperAdmin, Verifikator, atau Validator yang dapat mengubah ruangan." };
  }

  const uuidBersih = String(uuidId || "").trim();
  const ruanganBaru = String(ruanganBaruInput || "").trim();
  if (!uuidBersih || uuidBersih === "-") {
    return { success: false, message: "Nomor surat (UUID) tidak valid." };
  }
  if (!ruanganBaru) {
    return { success: false, message: "Ruangan baru wajib dipilih." };
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: "Server sedang sibuk. Silakan coba beberapa saat lagi." };
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getDataSheet(ss);
    const range = sheet.getDataRange();
    const data = range.getValues();
    const displayData = range.getDisplayValues();
    const headers = data[0].map(h => String(h).trim().toUpperCase());
    const c = buildColMap(headers);

    if (c.uuid === -1 || c.ruangan === -1) {
      return { success: false, message: "Kolom UUID atau RUANGAN tidak ditemukan di sheet." };
    }

    let targetRowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][c.uuid]).trim() === uuidBersih) {
        targetRowIdx = i;
        break;
      }
    }

    if (targetRowIdx === -1) {
      return { success: false, message: "Data dengan nomor surat tersebut tidak ditemukan." };
    }

    const rowNumber = targetRowIdx + 1;
    const ruanganLama = String(data[targetRowIdx][c.ruangan] || "-").trim();
    if (ruanganLama === ruanganBaru) {
      return { success: true, message: "Tidak ada perubahan ruangan.", ruanganBaru: ruanganBaru };
    }

    const stULT = c.verifULT !== -1 ? String(data[targetRowIdx][c.verifULT] || "") : "";
    const stKAUR = c.verifKAUR !== -1 ? String(data[targetRowIdx][c.verifKAUR] || "") : "";

    // Cek bentrok jadwal di ruangan baru apabila kegiatan masih berstatus aktif
    if (jadwalMasihAktif(stULT, stKAUR)) {
      const kandidat = bacaKandidatDariBaris(sheet, c, rowNumber);
      kandidat.ruangan = normKunci(ruanganBaru);
      if (kandidatLengkap(kandidat)) {
        const b = cekBentrokJadwal(sheet, c, kandidat, rowNumber);
        if (b) {
          return {
            success: false,
            message: `Tidak dapat memindahkan ke "${ruanganBaru}" karena bentrok dengan kegiatan "${b.nama}" (No: ${b.uuid}) pada jam ${b.jam}.`
          };
        }
      }
    }

    // Simpan ruangan baru
    sheet.getRange(rowNumber, c.ruangan + 1).setValue(amankanTeksSheet(ruanganBaru, false));

    // Bentuk format ruanganLengkap baru (tetap mempertahankan Nomor Ruang Kelas jika ada)
    const noKelasStr = (c.noRuangKelas !== -1 && displayData[targetRowIdx][c.noRuangKelas])
      ? String(displayData[targetRowIdx][c.noRuangKelas]).trim()
      : "";
    let ruanganLengkapBaru = ruanganBaru;
    if (noKelasStr !== "" && noKelasStr !== "-") {
      const labelKelas = noKelasStr.toLowerCase().startsWith("ruang kelas")
        ? noKelasStr
        : `Ruang Kelas ${noKelasStr}`;
      ruanganLengkapBaru = `${ruanganBaru} - (${labelKelas})`;
    }

    // Catat riwayat perubahan ruangan di kolom CATATAN (Audit Trail)
    let catatanAkhir = c.catatan !== -1 ? String(data[targetRowIdx][c.catatan] || "").trim() : "";
    if (c.catatan !== -1) {
      const tz = Session.getScriptTimeZone();
      const waktu = Utilities.formatDate(new Date(), tz, "dd/MM/yyyy HH:mm");
      const logBaru = `[${waktu} - ${user.nama} (${user.role}) - Ubah Ruangan]: "${ruanganLama}" -> "${ruanganBaru}"`;
      catatanAkhir = catatanAkhir ? `${catatanAkhir}\n${logBaru}` : logBaru;
      sheet.getRange(rowNumber, c.catatan + 1).setValue(catatanAkhir);
    }

    clearEventsCache();

    return {
      success: true,
      message: `Ruangan berhasil diubah menjadi "${ruanganBaru}".`,
      ruanganBaru: ruanganBaru,
      ruanganLengkapBaru: ruanganLengkapBaru,
      catatanTerbaru: catatanAkhir
    };
  } catch (err) {
    return { success: false, message: "Terjadi kesalahan server: " + err.message };
  } finally {
    lock.releaseLock();
  }
}


// ==========================================
// HELPER: AMBIL DAFTAR MASTER UNIK DARI SHEET TERTENTU (DEFAULT KOLOM A)
// ==========================================
function getMasterListFromSheet(sheetName, headerCandidates) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      Logger.log("Sheet '" + sheetName + "' tidak ditemukan.");
      return [];
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
      .map(h => String(h).trim().toUpperCase());

    let colIdx = -1;
    for (let i = 0; i < headerCandidates.length; i++) {
      colIdx = headers.indexOf(headerCandidates[i].toUpperCase());
      if (colIdx !== -1) break;
    }
    if (colIdx === -1) colIdx = 0; // Fallback ke Kolom A

    const values = sheet.getRange(2, colIdx + 1, lastRow - 1, 1).getDisplayValues();
    const resultSet = new Set();

    for (let i = 0; i < values.length; i++) {
      const val = String(values[i][0] || "").trim();
      if (val !== "" && val !== "-") {
        resultSet.add(val);
      }
    }

    return Array.from(resultSet);
  } catch (e) {
    Logger.log("Error membaca sheet '" + sheetName + "': " + e.message);
    return [];
  }
}

// ==========================================
// 3. AMBIL DATA MASTER (RUANGAN, ORGANISASI, JENIS KEGIATAN)
// ==========================================
function getRoomsData() {
  return getMasterListFromSheet("ruang", ["NAMA RUANG"]);
}

function getOrganisasiData() {
  return getMasterListFromSheet("org", ["OR3GANISASI", "ORGANISASI"]);
}

function getJenisKegiatanData() {
  return getMasterListFromSheet("keg", ["JENIS KEGIATAN"]);
}

// ==========================================
// 3B. AMBIL OPSI DROPDOWN FORM (RUANG: 'ruang', ORG: 'org', JENIS: 'keg')
// ==========================================
function getFormOptionsData() {
  try {
    return {
      rooms: getRoomsData(),
      jenisKegiatan: getJenisKegiatanData(),
      organisasi: getOrganisasiData(),
      roomInfo: getRoomInfoMap()
    };
  } catch (e) {
    Logger.log("Error getFormOptionsData: " + e.message);
    return { rooms: [], jenisKegiatan: [], organisasi: [], roomInfo: {} };
  }
}


// ==========================================
// 4. TAMPILAN KALENDER & AMBIL DATA EVENT (DENGAN CACHING)
// ==========================================
function doGet() {
  return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('Jadwal Peminjaman Ruangan - FIA UB')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


function clearEventsCache() {
  const cache = CacheService.getScriptCache();
  cache.removeAll(['events_data_public', 'events_data_staff']);
}

function getEventsData() {
  const user = getUserContext();
  const isStaff = (user.role !== ROLE_GUEST);
  const cacheKey = isStaff ? 'events_data_staff' : 'events_data_public';
  const cache = CacheService.getScriptCache();
  const cached = cache.get(cacheKey);

  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) { /* lanjutkan baca dari sheet */ }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getDataSheet(ss);
  const range = sheet.getDataRange();
  const data = range.getValues();
  if (data.length < 2) return [];

  const displayData = range.getDisplayValues();
  const headers = data[0].map(h => String(h).trim().toUpperCase());
  const c = buildColMap(headers);

  // Pastikan seluruh kolom wajib tersedia sebelum memproses baris
  const hilang = kolomWajibHilang(c);
  if (hilang.length > 0) {
    Logger.log("getEventsData: kolom wajib tidak ditemukan di sheet: " + hilang.join(", "));
    return [];
  }

  const events = [];
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const batasBulanLalu = new Date(today.getFullYear(), today.getMonth() - 1, 1);
  batasBulanLalu.setHours(0, 0, 0, 0);

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const displayRow = displayData[i];

    if (row[c.nama] && row[c.tglMulai]) {
      const nomorSuratStr = (c.uuid !== -1 && row[c.uuid]) ? String(row[c.uuid]).trim() : "-";
      const tglMulaiObj = parseDateToStartOfDay(row[c.tglMulai]);
      const tglAkhirObj = (c.tglAkhir !== -1 ? parseDateToStartOfDay(row[c.tglAkhir]) : null) || tglMulaiObj;

      if (!tglMulaiObj) continue;
      if (tglAkhirObj < batasBulanLalu) continue;

      const startStr = Utilities.formatDate(tglMulaiObj, tz, "yyyy-MM-dd");
      const nextDay = new Date(tglAkhirObj.getTime());
      nextDay.setDate(nextDay.getDate() + 1);
      const endStr = Utilities.formatDate(nextDay, tz, "yyyy-MM-dd");

      const jamMulaiStr = (c.jamMulai !== -1) ? formatJamDisplay(displayRow[c.jamMulai]) : "-";
      const jamSelesaiStr = (c.jamSelesai !== -1) ? formatJamDisplay(displayRow[c.jamSelesai]) : "-";

      const ruanganStr = (c.ruangan !== -1 && row[c.ruangan]) ? String(row[c.ruangan]).trim() : "-";
      const noRuangKelasStr = (c.noRuangKelas !== -1 && displayRow[c.noRuangKelas]) ? String(displayRow[c.noRuangKelas]).trim() : "";

      let ruanganLengkapStr = ruanganStr;
      if (noRuangKelasStr !== "" && noRuangKelasStr !== "-") {
        const labelKelas = noRuangKelasStr.toLowerCase().startsWith("ruang kelas")
          ? noRuangKelasStr
          : `Ruang Kelas ${noRuangKelasStr}`;
        ruanganLengkapStr = `${ruanganStr} - (${labelKelas})`;
      }

      const fMulai = formatTglIndo(tglMulaiObj);
      const fAkhir = formatTglIndo(tglAkhirObj);
      const tglKegiatanStr = (fAkhir !== fMulai) ? `${fMulai} s.d. ${fAkhir}` : fMulai;

      const tglPengajuanStr = (c.timestamp !== -1 && row[c.timestamp])
        ? formatTglIndo(row[c.timestamp], true)
        : "-";

      // Keamanan: data sensitif hanya dikirim ke petugas (non-GUEST)
      const buktiStr = (isStaff && c.bukti !== -1 && row[c.bukti]) ? String(row[c.bukti]).trim() : "";
      const noHpStr = (isStaff && c.noHp !== -1 && displayRow[c.noHp]) ? String(displayRow[c.noHp]).trim() : "";
      const linkPdfStr = (isStaff && c.linkPdf !== -1 && row[c.linkPdf]) ? String(row[c.linkPdf]).trim() : "";

      const catatanStr = (c.catatan !== -1 && row[c.catatan]) ? String(row[c.catatan]).trim() : "";
      const saranaStr = (c.saranaPrasarana !== -1 && displayRow[c.saranaPrasarana]) ? String(displayRow[c.saranaPrasarana]).trim() : "-";

      events.push({
        title: String(row[c.nama]).trim(),
        start: startStr,
        end: endStr,
        extendedProps: {
          nomorSurat: nomorSuratStr,
          uuidId: nomorSuratStr,
          jamMulai: jamMulaiStr,
          jamSelesai: jamSelesaiStr,
          ruangan: ruanganStr,
          noRuangKelas: noRuangKelasStr,
          ruanganLengkap: ruanganLengkapStr,
          noHp: noHpStr,
          timestamp: tglPengajuanStr,
          pemohon: (c.pemohon !== -1 && row[c.pemohon]) ? String(row[c.pemohon]).trim() : "-",
          organisasi: (c.organisasi !== -1 && row[c.organisasi]) ? String(row[c.organisasi]).trim() : "-",
          tglKegiatanStr: tglKegiatanStr,
          verifULT: (c.verifULT !== -1 && row[c.verifULT]) ? String(row[c.verifULT]).trim() : "Dalam Proses",
          verifKAUR: (c.verifKAUR !== -1 && row[c.verifKAUR]) ? String(row[c.verifKAUR]).trim() : "Menunggu Validasi",
          bukti: buktiStr,
          catatan: catatanStr,
          linkPdf: linkPdfStr,
          saranaPrasarana: saranaStr
        }
      });
    }
  }

  // Simpan di cache selama 45 detik (jika ukuran JSON < 95KB)
  try {
    const jsonStr = JSON.stringify(events);
    if (jsonStr.length < 95000) {
      cache.put(cacheKey, jsonStr, 45);
    }
  } catch (e) { /* abaikan jika melebihi batas cache */ }

  return events;
}

// ==========================================
// 5. TRIGGER ON FORM SUBMIT (UUID AMAN & CEK BENTROK MULTI-HARI)
// ==========================================
function onFormSubmit(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (errLock) {
    // Jangan melempar error: catat agar baris bisa dibenahi manual (UUID/status belum terisi)
    Logger.log("onFormSubmit: gagal memperoleh lock untuk baris " +
      ((e && e.range) ? e.range.getRow() : "?") + ". UUID & status belum diisi.");
    return;
  }

  try {
    // Pakai sheet dari event, BUKAN getActiveSheet() yang bisa mengembalikan sheet lain
    const sheet = e.range.getSheet();
    const rowIdx = e.range.getRow();
    const lastCol = sheet.getLastColumn();
    const c = buildColMap(bacaHeader(sheet));

    // --- A. NOMOR SURAT (reset per tahun, sinkron dengan isi sheet) ---
    const tglPengajuanObj = new Date();
    const nomor = ambilNomorBerikut(sheet, c, tglPengajuanObj.getFullYear());
    const uuid = buatNomorSurat(nomor, tglPengajuanObj);
    if (c.uuid !== -1) sheet.getRange(rowIdx, c.uuid + 1).setValue(uuid);

    // --- B. VALIDASI WAKTU & BENTROK (ruangan + nomor kelas, multi-hari) ---
    const kandidat = bacaKandidatDariBaris(sheet, c, rowIdx);
    let alasanBatal = "";

    if (kandidatLengkap(kandidat)) {
      if (kandidat.tglAkhir.getTime() < kandidat.tglMulai.getTime()) {
        alasanBatal = "Dibatalkan otomatis oleh sistem: tanggal selesai lebih awal dari tanggal mulai.";
      } else if (kandidat.jamSelesaiMin <= kandidat.jamMulaiMin) {
        alasanBatal = "Dibatalkan otomatis oleh sistem: jam selesai harus lebih akhir dari jam mulai.";
      } else {
        const b = cekBentrokJadwal(sheet, c, kandidat, rowIdx);
        if (b) {
          alasanBatal = `Dibatalkan otomatis oleh sistem: Jadwal bentrok dengan kegiatan "${b.nama}" (No: ${b.uuid}).`;
        }
      }
    }

    // --- C. SET STATUS AWAL ATAU PENOLAKAN OTOMATIS ---
    if (alasanBatal) {
      if (c.verifULT !== -1) sheet.getRange(rowIdx, c.verifULT + 1).setValue("Dibatalkan");
      if (c.verifKAUR !== -1) sheet.getRange(rowIdx, c.verifKAUR + 1).setValue("Ditolak");
      if (c.catatan !== -1) sheet.getRange(rowIdx, c.catatan + 1).setValue(alasanBatal);
    } else {
      if (c.verifULT !== -1) sheet.getRange(rowIdx, c.verifULT + 1).setValue("Dalam Proses");
      if (c.verifKAUR !== -1) sheet.getRange(rowIdx, c.verifKAUR + 1).setValue("Menunggu Validasi");
    }

    clearEventsCache();
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 5B. FUNGSI GENERATE PDF & KIRIM EMAIL KONFIRMASI
// ==========================================
function gantiPlaceholder(body, tag, nilai) {
  const teksAman = String(nilai === null || nilai === undefined || nilai === "" ? "-" : nilai)
    .replace(/\$/g, "\\$");
  body.replaceText("\\{\\{" + tag + "\\}\\}", teksAman);
}

function generatePdfDariBaris(dataForm) {
  const templateId = getConfig('DOC_TEMPLATE_ID');
  const folderId = getConfig('FOLDER_PDF_ID');

  if (!templateId || !folderId) {
    const msg = "DOC_TEMPLATE_ID atau FOLDER_PDF_ID belum diatur di Script Properties.";
    Logger.log(msg);
    return { url: "", blob: null, namaFile: "", error: msg };
  }

  let tempDocFile = null;
  try {
    const folderTujuan = DriveApp.getFolderById(folderId);
    const templateFile = DriveApp.getFileById(templateId);

    // Pastikan file template bertipe Google Docs (bukan .docx mentah)
    if (templateFile.getMimeType() !== MimeType.GOOGLE_DOCS) {
      const msg = "Template pada DOC_TEMPLATE_ID masih berupa file Word (.docx). Buka file di Google Drive lalu pilih File > Save as Google Docs, kemudian gunakan ID file Google Docs tersebut.";
      Logger.log(msg);
      return { url: "", blob: null, namaFile: "", error: msg };
    }

    // Format Nama PDF: nomoruuid_nama pemohon.pdf
    const safeNoSurat = String(dataForm.noSurat || "SURAT").replace(/[\/\\:*?"<>|]/g, "-");
    const safeNamaPemohon = String(dataForm.pemohon || "Pemohon").trim().substring(0, 50).replace(/[\/\\:*?"<>|]/g, "");
    const namaFilePdf = `${safeNoSurat}_${safeNamaPemohon}.pdf`;

    // 1. Salin template Google Docs sementara
    tempDocFile = templateFile.makeCopy(`TEMP_${safeNoSurat}`, folderTujuan);
    const doc = DocumentApp.openById(tempDocFile.getId());
    const body = doc.getBody();

    // 2. Ganti seluruh placeholder {{...}} dengan data hasil formulir
    gantiPlaceholder(body, "NO_SURAT", dataForm.noSurat);
    gantiPlaceholder(body, "TGL_PENGAJUAN", dataForm.tglPengajuan);
    gantiPlaceholder(body, "NAMA_PEMOHON", dataForm.pemohon);
    gantiPlaceholder(body, "NIM_NIK_NIP", dataForm.nimNikNip);
    gantiPlaceholder(body, "NO_HP", dataForm.noHp);
    gantiPlaceholder(body, "ORGANISASI", dataForm.organisasi);
    gantiPlaceholder(body, "JENIS_KEGIATAN", dataForm.jenisKegiatan);
    gantiPlaceholder(body, "JUMLAH_PESERTA", dataForm.jumlahPeserta);
    gantiPlaceholder(body, "NAMA_KEGIATAN", dataForm.namaKegiatan);
    gantiPlaceholder(body, "RUANGAN", dataForm.ruanganLengkap);
    gantiPlaceholder(body, "TGL_KEGIATAN", dataForm.tglKegiatan);
    gantiPlaceholder(body, "JAM_KEGIATAN", dataForm.jamKegiatan);
    gantiPlaceholder(body, "PERLENGKAPAN", dataForm.saranaPrasarana);

    // 3. Simpan perubahan pada Docs sebelum dikonversi ke PDF
    doc.saveAndClose();

    // 4. Konversi Docs menjadi PDF & simpan di folder tujuan
    const pdfBlob = tempDocFile.getAs(MimeType.PDF).setName(namaFilePdf);
    const pdfFile = folderTujuan.createFile(pdfBlob);

    terapkanSharing(pdfFile, 'PDF_SHARING', 'ANYONE');

    // 5. Hapus file Google Docs sementara (pindahkan ke sampah)
    tempDocFile.setTrashed(true);

    return {
      url: pdfFile.getUrl(),
      blob: pdfBlob,
      namaFile: namaFilePdf,
      error: ""
    };
  } catch (err) {
    Logger.log("Gagal membuat PDF: " + err.message);
    if (tempDocFile) {
      try { tempDocFile.setTrashed(true); } catch (e) {}
    }
    return { url: "", blob: null, namaFile: "", error: err.message };
  }
}

// Kirim Email Konfirmasi + Lampiran PDF ke Email Pemohon
function kirimEmailKonfirmasiPdf(emailTujuan, dataForm, pdfResult) {
  if (!emailTujuan) return { sent: false, error: "Alamat email pemohon kosong." };

  try {
    const subjek = `[FIA UB] Bukti Pengajuan Peminjaman Ruangan - ${dataForm.noSurat}`;
    const bodyTeks =
      `Yth. ${dataForm.pemohon},\n\n` +
      `Pengajuan peminjaman ruangan Anda telah tercatat di sistem FIA UB dengan rincian:\n` +
      `- Nomor Surat    : ${dataForm.noSurat}\n` +
      `- Nama Kegiatan  : ${dataForm.namaKegiatan}\n` +
      `- Ruangan        : ${dataForm.ruanganLengkap}\n` +
      `- Tanggal        : ${dataForm.tglKegiatan}\n` +
      `- Waktu          : ${dataForm.jamKegiatan}\n` +
      `- Sarana/Prasarana: ${dataForm.saranaPrasarana}\n` +
      `- Status Awal    : Dalam Proses (Verifikasi ULT)\n\n` +
      (pdfResult && pdfResult.url ? `Tautan Formulir PDF: ${pdfResult.url}\n\n` : "") +
      `Formulir pengajuan PDF juga terlampir pada email ini.\n\n` +
      `Hormat kami,\nUnit Layanan Terpadu (ULT) - FIA Universitas Brawijaya`;

    const bodyHtml = `
      <div style="font-family: Arial, sans-serif; color: #333; max-width: 600px; margin: 0 auto; border: 1px solid #e2e8f0; border-radius: 8px; overflow: hidden;">
        <div style="background-color: #1b538e; color: #ffffff; padding: 16px 20px;">
          <h3 style="margin: 0; font-size: 16px;">Bukti Pengajuan Peminjaman Ruangan</h3>
          <div style="font-size: 12px; opacity: 0.9; margin-top: 4px;">Fakultas Ilmu Administrasi - Universitas Brawijaya</div>
        </div>
        <div style="padding: 20px; font-size: 13px; line-height: 1.6;">
          <p style="margin-top: 0;">Yth. <strong>${dataForm.pemohon}</strong>,</p>
          <p>Pengajuan peminjaman ruangan Anda telah berhasil tercatat di sistem dengan rincian sebagai berikut:</p>
          <table style="width: 100%; border-collapse: collapse; margin: 12px 0; font-size: 13px;">
            <tr><td style="padding: 6px 0; color: #666; width: 38%;">Nomor Surat</td><td style="padding: 6px 0; font-weight: bold; color: #1b538e;">: ${dataForm.noSurat}</td></tr>
            <tr><td style="padding: 6px 0; color: #666;">Nama Kegiatan</td><td style="padding: 6px 0; font-weight: bold;">: ${dataForm.namaKegiatan}</td></tr>
            <tr><td style="padding: 6px 0; color: #666;">Ruangan</td><td style="padding: 6px 0;">: ${dataForm.ruanganLengkap}</td></tr>
            <tr><td style="padding: 6px 0; color: #666;">Tanggal</td><td style="padding: 6px 0;">: ${dataForm.tglKegiatan}</td></tr>
            <tr><td style="padding: 6px 0; color: #666;">Waktu</td><td style="padding: 6px 0;">: ${dataForm.jamKegiatan}</td></tr>
            <tr><td style="padding: 6px 0; color: #666;">Sarana &amp; Prasarana</td><td style="padding: 6px 0;">: ${dataForm.saranaPrasarana}</td></tr>
            <tr><td style="padding: 6px 0; color: #666;">Status Saat Ini</td><td style="padding: 6px 0;">: <strong>Dalam Proses (Verifikasi ULT)</strong></td></tr>
          </table>
          ${pdfResult && pdfResult.url ? `
          <div style="margin: 18px 0; text-align: center;">
            <a href="${pdfResult.url}" style="background-color: #1b538e; color: #ffffff; text-decoration: none; padding: 10px 18px; border-radius: 6px; font-weight: bold; display: inline-block;">
              Buka / Unduh Formulir PDF
            </a>
          </div>` : ""}
          <p style="color: #555; font-size: 12px; margin-bottom: 0;">
            Formulir pengajuan dalam format PDF juga telah dilampirkan pada email ini. Simpan email ini sebagai bukti pengajuan Anda.
          </p>
        </div>
        <div style="background-color: #f8fafc; padding: 12px 20px; font-size: 11px; color: #64748b; border-top: 1px solid #e2e8f0;">
          Email ini dikirim otomatis oleh Sistem Peminjaman Ruangan FIA UB. Mohon tidak membalas email ini.
        </div>
      </div>
    `;

    const opsiEmail = {
      to: emailTujuan,
      subject: subjek,
      body: bodyTeks,
      htmlBody: bodyHtml,
      name: "Sistem Peminjaman Ruangan FIA UB"
    };

    if (pdfResult && pdfResult.blob) {
      opsiEmail.attachments = [pdfResult.blob];
    }

    MailApp.sendEmail(opsiEmail);
    return { sent: true, error: "" };
  } catch (err) {
    Logger.log("Gagal mengirim email ke " + emailTujuan + ": " + err.message);
    return { sent: false, error: err.message };
  }
}

// ==========================================
// FUNGSI UJI CEPAT (Jalankan sekali di Editor Apps Script untuk tes & aktivasi izin)
// ==========================================
function tesKoneksiPdfDanEmail() {
  const emailSaya = Session.getActiveUser().getEmail();
  const dataDummy = {
    noSurat: "TES-001/XII/FIA/2026",
    tglPengajuan: formatTglIndo(new Date(), false),
    pemohon: "Uji Coba Sistem",
    nimNikNip: "2014058003271001",
    noHp: "085234213888",
    organisasi: "FIA UB",
    jenisKegiatan: "Uji Coba",
    jumlahPeserta: "10",
    namaKegiatan: "Tes Generate PDF & Email",
    ruanganLengkap: "AULA A - Gd. A Lt. 4",
    tglKegiatan: formatTglIndo(new Date(), false),
    jamKegiatan: "08:00 s.d. 10:00 WIB",
    saranaPrasarana: "Microphone 2, Proyektor"
  };

  const resPdf = generatePdfDariBaris(dataDummy);
  Logger.log("Hasil PDF: " + JSON.stringify({ url: resPdf.url, namaFile: resPdf.namaFile, error: resPdf.error }));

  if (emailSaya) {
    const resEmail = kirimEmailKonfirmasiPdf(emailSaya, dataDummy, resPdf);
    Logger.log("Hasil Email ke " + emailSaya + ": " + JSON.stringify(resEmail));
  }
}

// ==========================================
// 5C. NOTIFIKASI WHATSAPP VIA FONNTE (PEMOHON & ADMIN ULT)
// ==========================================
function normalisasiTargetWa(raw) {
  return String(raw || "")
    .split(/[,\n;]+/)
    .map(item => {
      let digits = item.replace(/\D/g, "");
      if (!digits) return "";
      if (digits.startsWith("0")) digits = "62" + digits.substring(1);
      else if (digits.startsWith("8")) digits = "62" + digits;
      return digits;
    })
    .filter(Boolean)
    .join(",");
}

function kirimPesanFonnte(targetNomor, pesan) {
  const token = getConfig("FONNTE_TOKEN").trim();
  if (!token) {
    return { sent: false, error: "Properti skrip FONNTE_TOKEN belum diisi." };
  }

  const targetBersih = normalisasiTargetWa(targetNomor);
  if (!targetBersih) {
    return { sent: false, error: "Nomor WhatsApp tujuan kosong atau tidak valid." };
  }

  try {
    const response = UrlFetchApp.fetch("https://api.fonnte.com/send", {
      method: "post",
      headers: {
        Authorization: token
      },
      payload: {
        target: targetBersih,
        message: pesan,
        countryCode: "62"
      },
      muteHttpExceptions: true
    });

    const httpCode = response.getResponseCode();
    const rawBody = response.getContentText();
    let parsed = {};
    try {
      parsed = JSON.parse(rawBody);
    } catch (e) { /* respons bukan JSON */ }

    if (httpCode >= 200 && httpCode < 300 && parsed.status === true) {
      return { sent: true, error: "" };
    }

    const errDetail = parsed.reason || parsed.detail || ("HTTP " + httpCode);
    Logger.log("Fonnte gagal ke " + targetBersih + ": " + rawBody);
    return { sent: false, error: errDetail };
  } catch (err) {
    Logger.log("Error koneksi Fonnte ke " + targetBersih + ": " + err.message);
    return { sent: false, error: err.message };
  }
}

function kirimNotifikasiWaPengajuan(dataForm, noHpPemohon, pdfUrl, buktiUrl) {
  // 1. Pesan WhatsApp untuk Pemohon
  const pesanPemohon =
    `*BUKTI PENGAJUAN PEMINJAMAN RUANGAN*\n` +
    `*FIA - Universitas Brawijaya*\n\n` +
    `Yth. *${dataForm.pemohon}*,\n` +
    `Pengajuan peminjaman ruangan Anda telah tercatat di sistem:\n\n` +
    `• No. Surat : *${dataForm.noSurat}*\n` +
    `• Kegiatan  : ${dataForm.namaKegiatan}\n` +
    `• Ruangan   : ${dataForm.ruanganLengkap}\n` +
    `• Tanggal   : ${dataForm.tglKegiatan}\n` +
    `• Waktu     : ${dataForm.jamKegiatan}\n` +
    `• Sarpras   : ${dataForm.saranaPrasarana}\n` +
    `• Status    : *Dalam Proses (Verifikasi ULT)*\n\n` +
    (pdfUrl ? `Unduh Formulir PDF:\n${pdfUrl}\n\n` : "") +
    `Silakan cetak & tandatangani formulir PDF tersebut lalu serahkan ke ULT FIA UB. Pantau status verifikasi secara berkala pada aplikasi jadwal.\n\n` +
    `_Pesan otomatis Sistem Peminjaman Ruangan FIA UB._`;

  const resPemohon = kirimPesanFonnte(noHpPemohon, pesanPemohon);

  // 2. Pesan WhatsApp untuk Admin ULT (mendukung 1 atau beberapa nomor dipisah koma di NOMOR_WA_ADMIN_ULT)
  const noWaAdminUlt = getConfig("NOMOR_WA_ADMIN_ULT").trim();
  const pesanAdmin =
    `*PENGAJUAN PEMINJAMAN RUANGAN BARU*\n` +
    `_Perlu Verifikasi ULT FIA UB_\n\n` +
    `• No. Surat   : *${dataForm.noSurat}*\n` +
    `• Pemohon     : ${dataForm.pemohon}\n` +
    `• NIM/NIK/NIP : ${dataForm.nimNikNip}\n` +
    `• No. HP      : ${dataForm.noHp}\n` +
    `• Organisasi  : ${dataForm.organisasi}\n` +
    `• Jenis Keg.  : ${dataForm.jenisKegiatan} (${dataForm.jumlahPeserta} peserta)\n` +
    `• Kegiatan    : *${dataForm.namaKegiatan}*\n` +
    `• Ruangan     : ${dataForm.ruanganLengkap}\n` +
    `• Tanggal     : ${dataForm.tglKegiatan}\n` +
    `• Waktu       : ${dataForm.jamKegiatan}\n` +
    `• Sarpras     : ${dataForm.saranaPrasarana}\n` +
    (buktiUrl ? `• Bukti Dukung: ${buktiUrl}\n` : "") +
    (pdfUrl ? `• Formulir PDF: ${pdfUrl}\n` : "") +
    `\nSilakan buka aplikasi Jadwal Peminjaman Ruangan untuk melakukan Verifikasi ULT.`;

  const resAdmin = kirimPesanFonnte(noWaAdminUlt, pesanAdmin);

  return {
    pemohon: resPemohon,
    admin: resAdmin
  };
}

// Jalankan 1x dari Editor Apps Script untuk mengaktifkan izin UrlFetchApp & tes kirim WA ke Admin ULT
function tesKoneksiFonnte() {
  const noAdmin = getConfig("NOMOR_WA_ADMIN_ULT");
  const res = kirimPesanFonnte(noAdmin, "✅ Tes koneksi notifikasi WhatsApp Fonnte Sistem Peminjaman Ruangan FIA UB berhasil.");
  Logger.log("Hasil Tes Fonnte ke " + noAdmin + ": " + JSON.stringify(res));
}

// ==========================================
// 5D. NOTIFIKASI WHATSAPP PERUBAHAN STATUS KE PEMOHON
// ==========================================
function kirimNotifikasiWaPerubahanStatus(info) {
  if (!info || !info.noHp) {
    return { sent: false, error: "Nomor HP pemohon tidak tersedia di data pengajuan." };
  }

  const tahapLabel = (info.jenisVerif === "ULT") ? "Verifikasi ULT" : "Validasi KAUR";
  let judulStatus = `PEMBARUAN STATUS PEMINJAMAN RUANGAN`;
  let arahanTindakLanjut = `Silakan pantau perkembangan pengajuan Anda melalui aplikasi Jadwal Peminjaman Ruangan FIA UB.`;

  switch (info.statusBaru) {
    case "Disetujui":
      judulStatus = `✅ PENGAJUAN PEMINJAMAN RUANGAN DISETUJUI`;
      arahanTindakLanjut = `Pengajuan Anda telah *resmi disetujui*. Ruangan siap digunakan sesuai jadwal. Harap menaati tata tertib peminjaman ruangan FIA UB.`;
      break;
    case "Dalam Pengajuan":
      judulStatus = `📄 BERKAS LOLOS VERIFIKASI ULT`;
      arahanTindakLanjut = `Pengajuan Anda telah lolos pemeriksaan Verifikator ULT dan saat ini diteruskan untuk menunggu persetujuan *Validator KAUR*.`;
      break;
    case "Ditangguhkan":
      judulStatus = `⚠️ PENGAJUAN PEMINJAMAN DITANGGUHKAN`;
      arahanTindakLanjut = `Pengajuan Anda memerlukan perbaikan atau kelengkapan data/berkas tambahan sesuai catatan di atas. Silakan segera menghubungi Unit Layanan Terpadu (ULT) FIA UB.`;
      break;
    case "Ditolak":
      judulStatus = `❌ PENGAJUAN PEMINJAMAN DITOLAK`;
      arahanTindakLanjut = `Mohon maaf, pengajuan peminjaman ruangan Anda tidak disetujui oleh Validator KAUR. Silakan mengajukan ulang dengan jadwal atau ruangan lain bila diperlukan.`;
      break;
    case "Dibatalkan":
      judulStatus = `❌ PENGAJUAN DIBATALKAN (VERIFIKASI ULT)`;
      arahanTindakLanjut = `Pengajuan Anda dibatalkan pada tahap Verifikasi ULT sesuai keterangan di atas. Hubungi ULT FIA UB jika membutuhkan informasi lebih lanjut.`;
      break;
    case "Batal":
      judulStatus = `🚫 KEGIATAN DIBATALKAN`;
      arahanTindakLanjut = `Peminjaman ruangan yang sebelumnya telah disetujui kini berstatus *Batal* sesuai keterangan di atas.`;
      break;
    case "Dalam Proses":
      judulStatus = `⏳ STATUS KEMBALI DALAM PROSES`;
      arahanTindakLanjut = `Pengajuan Anda sedang dalam pemeriksaan kembali oleh Verifikator ULT.`;
      break;
  }

  const blokCatatan = info.catatanBaru
    ? `\n📝 *Catatan Petugas:*\n${info.catatanBaru}\n`
    : "";

  const blokPdf = (info.statusBaru === "Disetujui" && info.linkPdf)
    ? `\n📄 *Formulir PDF:*\n${info.linkPdf}\n`
    : "";

  const pesan =
    `*${judulStatus}*\n` +
    `*FIA - Universitas Brawijaya*\n\n` +
    `Yth. *${info.pemohon}*,\n` +
    `Terdapat pembaruan status pada pengajuan peminjaman ruangan Anda:\n\n` +
    `• No. Surat : *${info.uuid}*\n` +
    `• Kegiatan  : ${info.namaKegiatan}\n` +
    `• Ruangan   : ${info.ruanganLengkap}\n` +
    `• Tanggal   : ${info.tglKegiatan}\n` +
    `• Waktu     : ${info.jamKegiatan}\n` +
    `• Tahap     : ${tahapLabel}\n` +
    `• Status    : *${info.statusBaru}*\n` +
    blokCatatan +
    blokPdf +
    `\n${arahanTindakLanjut}\n\n` +
    `_Pesan otomatis Sistem Peminjaman Ruangan FIA UB._`;

  return kirimPesanFonnte(info.noHp, pesan);
}

// ==========================================
// 5E. NOTIFIKASI WHATSAPP KE KAUR (SAAT ULT -> 'Dalam Pengajuan')
// ==========================================
function kirimNotifikasiWaKeKaur(info) {
  const noWaKaur = getConfig("NOMOR_WA_KAUR").trim();
  if (!noWaKaur) {
    return { sent: false, error: "Properti skrip NOMOR_WA_KAUR belum diisi." };
  }

  const blokCatatan = info.catatanBaru
    ? `• Catatan ULT : ${info.catatanBaru}\n`
    : "";

  const pesanKaur =
    `*PERMOHONAN VALIDASI PEMINJAMAN RUANGAN*\n` +
    `_Telah Lolos Verifikasi ULT - Menunggu Validasi KAUR_\n\n` +
    `• No. Surat   : *${info.uuid}*\n` +
    `• Pemohon     : ${info.pemohon}\n` +
    `• Organisasi  : ${info.organisasi}\n` +
    `• Jenis Keg.  : ${info.jenisKegiatan} (${info.jumlahPeserta} peserta)\n` +
    `• Kegiatan    : *${info.namaKegiatan}*\n` +
    `• Ruangan     : ${info.ruanganLengkap}\n` +
    `• Tanggal     : ${info.tglKegiatan}\n` +
    `• Waktu       : ${info.jamKegiatan}\n` +
    `• Sarpras     : ${info.saranaPrasarana}\n` +
    `• Verifikator : ${info.verifikatorNama}\n` +
    blokCatatan +
    (info.buktiUrl ? `• Bukti Dukung: ${info.buktiUrl}\n` : "") +
    (info.linkPdf ? `• Formulir PDF: ${info.linkPdf}\n` : "") +
    `\nMohon berkenan membuka aplikasi Jadwal Peminjaman Ruangan FIA UB untuk melakukan *Validasi KAUR* (Disetujui / Ditolak).\n\n` +
    `_Pesan otomatis Sistem Peminjaman Ruangan FIA UB._`;

  return kirimPesanFonnte(noWaKaur, pesanKaur);
}

// Opsional: jalankan 1x di Editor Apps Script untuk tes kirim WA ke NOMOR_WA_KAUR
function tesKoneksiFonnteKaur() {
  const noKaur = getConfig("NOMOR_WA_KAUR");
  const res = kirimPesanFonnte(noKaur, "✅ Tes koneksi notifikasi WhatsApp Validator KAUR Sistem Peminjaman Ruangan FIA UB berhasil.");
  Logger.log("Hasil Tes Fonnte KAUR ke " + noKaur + ": " + JSON.stringify(res));
}


// ==========================================
// 6. HELPER TANGGAL, JAM, & INCLUDE HTML
// ==========================================
function parseDateToStartOfDay(val) {
  if (!val || val === "-") return null;

  // 1. Jika sudah berupa objek Date dari Google Sheets
  if (val instanceof Date && !isNaN(val.getTime())) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  }

  const str = String(val).trim();

  // 2. Format "dd Mmm yyyy", "dd-Mmm-yyyy", "dd/Mmm/yyyy", atau nama bulan penuh (ID & EN)
  // Contoh: "26 Nov 2026", "01 Agu 2026", "5 Mei 2026", "12-Okt-2026", "10 May 2026"
  const bulanMap = {
    'jan': 0, 'januari': 0, 'january': 0,
    'feb': 1, 'peb': 1, 'februari': 1, 'pebruari': 1, 'february': 1,
    'mar': 2, 'maret': 2, 'march': 2,
    'apr': 3, 'april': 3,
    'mei': 4, 'may': 4,
    'jun': 5, 'juni': 5, 'june': 5,
    'jul': 6, 'juli': 6, 'july': 6,
    'agu': 7, 'ags': 7, 'aug': 7, 'agustus': 7, 'august': 7,
    'sep': 8, 'sept': 8, 'september': 8,
    'okt': 9, 'oct': 9, 'oktober': 9, 'october': 9,
    'nov': 10, 'nop': 10, 'november': 10, 'nopember': 10,
    'des': 11, 'dec': 11, 'desember': 11, 'december': 11
  };

  const matchTextDate = str.match(/^(\d{1,2})[\s\-\/]+([A-Za-z]+)[\s\-\/]+(\d{2,4})/);
  if (matchTextDate) {
    const day = parseInt(matchTextDate[1], 10);
    const monthKey = matchTextDate[2].toLowerCase();
    let year = parseInt(matchTextDate[3], 10);
    if (year < 100) year += 2000;

    if (bulanMap.hasOwnProperty(monthKey)) {
      const d = new Date(year, bulanMap[monthKey], day);
      if (!isNaN(d.getTime())) return d;
    }
  }

  // 3. Format dd/MM/yyyy
  let parts = str.split('/');
  if (parts.length === 3 && !isNaN(parts[1])) {
    let d = new Date(parseInt(parts[2], 10), parseInt(parts[1], 10) - 1, parseInt(parts[0], 10));
    if (!isNaN(d.getTime())) return d;
  }

  // 4. Format yyyy-MM-dd (input type="date" dari formulir web)
  parts = str.split('-');
  if (parts.length === 3 && !isNaN(parts[1])) {
    if (parts[0].length === 4) {
      let d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
      if (!isNaN(d.getTime())) return d;
    } else {
      // Format dd-MM-yyyy
      let d = new Date(parseInt(parts[2], 10), parseInt(parts[1], 10) - 1, parseInt(parts[0], 10));
      if (!isNaN(d.getTime())) return d;
    }
  }

  // 5. Fallback parsing standar JavaScript
  const fallback = new Date(str);
  if (!isNaN(fallback.getTime())) {
    return new Date(fallback.getFullYear(), fallback.getMonth(), fallback.getDate());
  }

  return null;
}

function parseTimeToMinutes(rawVal, dispVal) {
  // Prioritaskan teks tampilan ("HH:MM" seperti "08:00") agar terhindar dari bug offset zona waktu tahun 1899 di Google Sheets
  const strDisp = String(dispVal || "").trim();
  const matchDisp = strDisp.match(/(\d{1,2})[:.](\d{2})(?::\d{2})?\s*(AM|PM)?/i);
  if (matchDisp) {
    let hours = parseInt(matchDisp[1], 10);
    const minutes = parseInt(matchDisp[2], 10);
    const ampm = matchDisp[3] ? matchDisp[3].toUpperCase() : null;
    if (ampm === "PM" && hours < 12) hours += 12;
    if (ampm === "AM" && hours === 12) hours = 0;
    return hours * 60 + minutes;
  }

  // Jika rawVal berupa objek Date dari Sheets
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    const tz = Session.getScriptTimeZone();
    const h = parseInt(Utilities.formatDate(rawVal, tz, "HH"), 10);
    const m = parseInt(Utilities.formatDate(rawVal, tz, "mm"), 10);
    return h * 60 + m;
  }

  // Fallback jika rawVal berupa string ("08:00")
  const strRaw = String(rawVal || "").trim();
  const matchRaw = strRaw.match(/(\d{1,2})[:.](\d{2})(?::\d{2})?\s*(AM|PM)?/i);
  if (matchRaw) {
    let hours = parseInt(matchRaw[1], 10);
    const minutes = parseInt(matchRaw[2], 10);
    const ampm = matchRaw[3] ? matchRaw[3].toUpperCase() : null;
    if (ampm === "PM" && hours < 12) hours += 12;
    if (ampm === "AM" && hours === 12) hours = 0;
    return hours * 60 + minutes;
  }

  return null;
}


function formatJamDisplay(jamStr) {
  if (!jamStr || jamStr === "-") return "-";
  const mins = parseTimeToMinutes(null, jamStr);
  if (mins === null) return String(jamStr);
  const h = String(Math.floor(mins / 60)).padStart(2, '0');
  const m = String(mins % 60).padStart(2, '0');
  return `${h}:${m}`;
}

function formatTglIndo(tgl, isTimestamp) {
  if (!tgl || tgl === "-") return "-";
  let dObj = (tgl instanceof Date) ? tgl : parseDateToStartOfDay(tgl);
  if (!dObj || isNaN(dObj.getTime())) return String(tgl);
  const namaBulan = ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"];
  const d = String(dObj.getDate()).padStart(2, '0');
  const m = namaBulan[dObj.getMonth()];
  const y = dObj.getFullYear();
  if (isTimestamp) {
    const hr = String(dObj.getHours()).padStart(2, '0');
    const mn = String(dObj.getMinutes()).padStart(2, '0');
    return `${d} ${m} ${y} ${hr}:${mn}`;
  }
  return `${d} ${m} ${y}`;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
// Mencegah eksekusi formula (=, +, -, @) & menjaga angka 0 di depan / digit panjang tetap utuh
function amankanTeksSheet(val, paksaTeks) {
  const s = String(val || "").trim();
  if (!s) return "";
  if (paksaTeks || /^[=+\-@\t\r]/.test(s)) {
    return "'" + s;
  }
  return s;
}

// ==========================================
// 7. SUBMIT FORMULIR PENGAJUAN DARI HALAMAN WEB (+ AUTO PDF)
// ==========================================
function submitFormulirWeb(formData) {
  formData = formData || {};

  // --- 1. VALIDASI INPUT DI SISI SERVER (di luar lock agar lock tetap singkat) ---
  const pemohon = String(formData.pemohon || "").trim();
  const nimNikNip = String(formData.nimNikNip || "").trim();
  const noHp = String(formData.noHp || "").trim();
  const jumlahPeserta = parseInt(formData.jumlahPeserta, 10);
  const jenisKegiatan = String(formData.jenisKegiatan || "").trim();
  const organisasi = String(formData.organisasi || "").trim(); // Opsional
  const namaKegiatan = String(formData.namaKegiatan || "").trim();
  const ruanganAsli = String(formData.ruangan || "").trim();
  const noKelas = String(formData.noRuangKelas || "").trim();

  if (!pemohon || pemohon.length > 100) {
    return { success: false, message: "Nama pemohon wajib diisi (maksimal 100 karakter)." };
  }
  if (!/^\d{10,18}$/.test(nimNikNip)) {
    return { success: false, message: "Format NIM/NIK/NIP tidak valid. Harus berupa angka 10 hingga 18 digit." };
  }
  if (!/^\d{10,13}$/.test(noHp)) {
    return { success: false, message: "Format No HP tidak valid. Harus berupa angka 10 hingga 13 digit." };
  }
  if (isNaN(jumlahPeserta) || jumlahPeserta < 1) {
    return { success: false, message: "Jumlah peserta harus berupa angka minimal 1." };
  }
  if (!jenisKegiatan) {
    return { success: false, message: "Jenis kegiatan wajib dipilih." };
  }
  if (!namaKegiatan || namaKegiatan.length > 200) {
    return { success: false, message: "Nama kegiatan wajib diisi (maksimal 200 karakter)." };
  }
  if (!ruanganAsli) {
    return { success: false, message: "Ruangan wajib dipilih." };
  }
  if (noKelas.length > 100) {
    return { success: false, message: "Nomor ruang kelas terlalu panjang (maksimal 100 karakter)." };
  }

  const reJam = /^([01]?\d|2[0-3]):([0-5]\d)$/;
  const jamMulaiIn = String(formData.jamMulai || "").trim();
  const jamSelesaiIn = String(formData.jamSelesai || "").trim();
  if (!reJam.test(jamMulaiIn) || !reJam.test(jamSelesaiIn)) {
    return { success: false, message: "Format jam tidak valid. Gunakan format HH:MM (00:00 - 23:59)." };
  }
  if (!isoTanggalValid(formData.tglMulai) || (formData.tglAkhir && !isoTanggalValid(formData.tglAkhir))) {
    return { success: false, message: "Format tanggal tidak valid." };
  }

  const tglMulaiObj = parseDateToStartOfDay(formData.tglMulai);
  const tglAkhirObj = parseDateToStartOfDay(formData.tglAkhir) || tglMulaiObj;
  const jamMulaiMin = parseTimeToMinutes(null, jamMulaiIn);
  const jamSelesaiMin = parseTimeToMinutes(null, jamSelesaiIn);
  const jamMulaiStr = formatJamDisplay(jamMulaiIn);     // dinormalkan ke HH:MM
  const jamSelesaiStr = formatJamDisplay(jamSelesaiIn);

  if (!tglMulaiObj || jamMulaiMin === null || jamSelesaiMin === null) {
    return { success: false, message: "Format tanggal atau jam tidak valid." };
  }
  if (tglAkhirObj.getTime() < tglMulaiObj.getTime()) {
    return { success: false, message: "Tanggal selesai tidak boleh lebih awal dari tanggal mulai." };
  }
  if (jamSelesaiMin <= jamMulaiMin) {
    return { success: false, message: "Jam selesai harus lebih akhir dari jam mulai." };
  }

  // Validasi file bukti (ukuran, ekstensi, & isi file) di server
  const fileInfo = validasiFileBukti(formData);
  if (!fileInfo.ok) {
    return { success: false, message: fileInfo.message };
  }

  // Ambil email dari sesi login Google (SSO UB); jika kosong (akun Gmail lintas domain), ambil dari input formulir
  const emailSesi = (Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  const emailInput = String(formData.emailPemohon || "").trim().toLowerCase();
  const emailPengaju = emailSesi || emailInput;
  const saranaPrasarana = String(formData.saranaPrasarana || "").trim();

  if (!emailPengaju || !/^[^\s@]+@(ub\.ac\.id|student\.ub\.ac\.id|gmail\.com)$/i.test(emailPengaju)) {
  return {
    success: false,
    message: "Wajib menggunakan alamat email @ub.ac.id, @student.ub.ac.id, atau @gmail.com yang valid untuk mengajukan peminjaman."
    };
  }
  if (saranaPrasarana.length > 500) {
    return { success: false, message: "Isian Sarana dan Prasarana maksimal 500 karakter." };
  }

  // --- 2. LOCK SINGKAT: CEK BENTROK + NOMOR SURAT + TULIS BARIS ---
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getDataSheet(ss);

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return { success: false, message: "Server sedang sibuk. Silakan klik kirim sekali lagi." };
  }

  const tglPengajuanObj = new Date();
  let uuid = "";

  try {
    // Otomatis buat kolom jika belum ada di header sheet
    const headerAwal = bacaHeader(sheet);
    const mapAwal = buildColMap(headerAwal);
    if (mapAwal.emailAddress === -1) pastikanKolomAda(sheet, "EMAIL ADDRESS");
    if (mapAwal.saranaPrasarana === -1) pastikanKolomAda(sheet, "SARANA DAN PRASARANA");
    
    const lastCol = sheet.getLastColumn();
    const c = buildColMap(bacaHeader(sheet));

    const hilang = kolomWajibHilang(c);
    if (hilang.length > 0) {
      return { success: false, message: "Kolom wajib tidak ditemukan di sheet: " + hilang.join(", ") + "." };
    }

    // Bentrok: ruangan + nomor ruang kelas + rentang tanggal + irisan jam
    const kandidat = {
      ruangan: normKunci(ruanganAsli),
      kelas: parseDaftarKelas(noKelas),
      tglMulai: tglMulaiObj,
      tglAkhir: tglAkhirObj,
      jamMulaiMin: jamMulaiMin,
      jamSelesaiMin: jamSelesaiMin
    };
    const b = cekBentrokJadwal(sheet, c, kandidat, -1);
    if (b) {
      const labelKelas = noKelas ? ` (Ruang Kelas ${noKelas})` : "";
      return {
        success: false,
        message: `Jadwal bentrok! Ruangan "${ruanganAsli}"${labelKelas} sudah digunakan oleh kegiatan "${b.nama}" pada jam ${b.jam}. Silakan pilih ruangan atau waktu lain.`
      };
    }

    // Nomor surat (reset per tahun, sinkron dengan isi sheet)
    const nomor = ambilNomorBerikut(sheet, c, tglPengajuanObj.getFullYear());
    uuid = buatNomorSurat(nomor, tglPengajuanObj);

    // Susun baris. Link bukti & PDF diisi belakangan (di luar lock).
    const newRow = new Array(lastCol).fill("");
    const isi = (i, v) => { if (i !== -1) newRow[i] = v; };
    isi(c.timestamp, tglPengajuanObj);
    isi(c.emailAddress, amankanTeksSheet(emailPengaju, false));
    isi(c.pemohon, amankanTeksSheet(pemohon, false));
    isi(c.nimNikNip, amankanTeksSheet(nimNikNip, true));
    isi(c.noHp, amankanTeksSheet(noHp, true));
    isi(c.organisasi, amankanTeksSheet(organisasi, false));
    isi(c.jenisKegiatan, amankanTeksSheet(jenisKegiatan, false));
    isi(c.jumlahPeserta, jumlahPeserta);
    isi(c.nama, amankanTeksSheet(namaKegiatan, false));
    isi(c.ruangan, amankanTeksSheet(ruanganAsli, false));
    isi(c.noRuangKelas, amankanTeksSheet(noKelas, true));
    isi(c.tglMulai, tglMulaiObj);
    isi(c.tglAkhir, tglAkhirObj);
    isi(c.jamMulai, jamMulaiStr);
    isi(c.jamSelesai, jamSelesaiStr);
    isi(c.saranaPrasarana, amankanTeksSheet(saranaPrasarana, false));
    isi(c.verifULT, "Dalam Proses");
    isi(c.verifKAUR, "Menunggu Validasi");
    isi(c.uuid, uuid);
    isi(c.catatan, "");

    const barisBaru = sheet.getLastRow() + 1;
    if (barisBaru > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 1);

    // Langsung tulis nilai tanpa setNumberFormat("@") agar kompatibel dengan Typed Columns Google Sheets
    sheet.getRange(barisBaru, 1, 1, lastCol).setValues([newRow]);
    SpreadsheetApp.flush();
    clearEventsCache();

  } catch (err) {
    return { success: false, message: "Terjadi kesalahan saat menyimpan: " + err.message };
  } finally {
    lock.releaseLock();
  }

  // --- 3. DI LUAR LOCK: SIMPAN BUKTI & BUAT PDF (proses lambat tidak menahan pengguna lain) ---
  const peringatan = [];

  let buktiUrl = "";
  if (fileInfo.bytes) {
    const hasilBukti = simpanBuktiDukung(fileInfo, uuid);
    buktiUrl = hasilBukti.url;
    if (hasilBukti.warning) peringatan.push(hasilBukti.warning);
  }

  let ruanganLengkap = ruanganAsli;
  if (noKelas !== "" && noKelas !== "-") {
    const labelKelas = noKelas.toLowerCase().startsWith("ruang kelas") ? noKelas : `Ruang Kelas ${noKelas}`;
    ruanganLengkap = `${ruanganAsli} - (${labelKelas})`;
  }
  const fMulai = formatTglIndo(tglMulaiObj);
  const fAkhir = formatTglIndo(tglAkhirObj);
  const tglKegiatanStr = (fAkhir !== fMulai) ? `${fMulai} s.d. ${fAkhir}` : fMulai;

  const dataPdf = {
    noSurat: uuid,
    tglPengajuan: formatTglIndo(tglPengajuanObj, false),
    pemohon: pemohon,
    nimNikNip: nimNikNip,
    noHp: noHp,
    organisasi: organisasi || "-",
    jenisKegiatan: jenisKegiatan,
    jumlahPeserta: String(jumlahPeserta),
    namaKegiatan: namaKegiatan,
    ruanganLengkap: ruanganLengkap,
    tglKegiatan: tglKegiatanStr,
    jamKegiatan: `${jamMulaiStr} s.d. ${jamSelesaiStr} WIB`,
    saranaPrasarana: saranaPrasarana || "-"
  };

  const pdfResult = generatePdfDariBaris(dataPdf);
  const pdfUrl = pdfResult.url || "";
  if (!pdfUrl) {
    peringatan.push("Formulir PDF belum berhasil dibuat" + (pdfResult.error ? " (" + pdfResult.error + ")" : "."));
  }

// Kirim Email Konfirmasi + Lampiran PDF ke Email Pemohon
  const hasilEmail = kirimEmailKonfirmasiPdf(emailPengaju, dataPdf, pdfResult);
  if (!hasilEmail.sent) {
    peringatan.push("Email konfirmasi gagal dikirim ke " + emailPengaju + (hasilEmail.error ? " (" + hasilEmail.error + ")" : "."));
  }

  // Kirim Notifikasi WhatsApp ke Pemohon & Admin ULT via Fonnte
  const hasilWa = kirimNotifikasiWaPengajuan(dataPdf, noHp, pdfUrl, buktiUrl);
  if (!hasilWa.pemohon.sent) {
    peringatan.push("Notifikasi WhatsApp ke pemohon gagal dikirim" + (hasilWa.pemohon.error ? " (" + hasilWa.pemohon.error + ")" : "."));
  }
  if (!hasilWa.admin.sent) {
    Logger.log("Notifikasi WA Admin ULT gagal: " + hasilWa.admin.error);
  }

  // Tulis link ke baris yang tepat (dicari lewat UUID, aman jika baris bergeser)
  if (buktiUrl || pdfUrl) {
    try {
      const lock2 = LockService.getScriptLock();
      lock2.waitLock(10000);
      try {
        tulisLinkByUuid(sheet, uuid, { bukti: buktiUrl, pdf: pdfUrl });
      } finally {
        lock2.releaseLock();
      }
      clearEventsCache();
    } catch (err) {
      Logger.log("Gagal menulis link untuk " + uuid + ": " + err.message);
      peringatan.push("Tautan file belum tercatat di sheet (server sibuk). Hubungi petugas ULT.");
    }
  }

  return {
    success: true,
    message: `Pengajuan berhasil dikirim dengan No. Surat ${uuid}.`,
    noSurat: uuid,
    pdfUrl: pdfUrl,
    emailTujuan: emailPengaju,
    emailTerkirim: hasilEmail.sent,
    waPemohonTerkirim: hasilWa.pemohon.sent,
    waAdminTerkirim: hasilWa.admin.sent,
    tglMulai: formData.tglMulai,
    peringatan: peringatan
  };
}

// ==========================================
// 8. INFORMASI RUANGAN (KAPASITAS & FASILITAS - EDIT KHUSUS SUPERADMIN)
// ==========================================
function getRoomInfoMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("ruang");
  const infoMap = {};

  if (!sheet) return infoMap;

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return infoMap;

  const lastCol = Math.max(sheet.getLastColumn(), 3);
  const data = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = data[0].map(h => String(h).trim().toUpperCase());

  // Deteksi indeks kolom berdasarkan header, dengan fallback Kolom A, B, C
  let idxNama = headers.indexOf("NAMA RUANG");
  if (idxNama === -1) idxNama = headers.indexOf("RUANGAN");
  if (idxNama === -1) idxNama = 0; // Kolom A

  let idxKapasitas = headers.indexOf("KAPASITAS");
  if (idxKapasitas === -1) idxKapasitas = 1; // Kolom B

  let idxFasilitas = headers.indexOf("FASILITAS");
  if (idxFasilitas === -1) idxFasilitas = 2; // Kolom C

  for (let i = 1; i < data.length; i++) {
    const namaRuang = String(data[i][idxNama] || "").trim();
    if (namaRuang && namaRuang !== "-") {
      infoMap[namaRuang] = {
        kapasitas: String(data[i][idxKapasitas] || "").trim(),
        fasilitas: String(data[i][idxFasilitas] || "").trim()
      };
    }
  }
  return infoMap;
}

function saveRoomInfo(ruangan, kapasitas, fasilitas) {
  // Validasi Keamanan Sisi Server: Hanya SUPERADMIN yang diizinkan
  const user = getUserContext();
  if (user.role !== ROLE_SUPERADMIN) {
    return { success: false, message: "Akses ditolak. Hanya SUPERADMIN yang dapat mengubah informasi ruangan." };
  }

  const namaRuang = String(ruangan || "").trim();
  if (!namaRuang || namaRuang === "semua") {
    return { success: false, message: "Nama ruangan tidak valid." };
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: "Server sedang sibuk. Silakan coba lagi." };
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("ruang");

    // Buat sheet 'ruang' otomatis jika belum ada
    if (!sheet) {
      sheet = ss.insertSheet("ruang");
      sheet.appendRow(["NAMA RUANG", "KAPASITAS", "FASILITAS"]);
      sheet.getRange(1, 1, 1, 3).setFontWeight("bold");
    }

    // Pastikan minimal memiliki 3 kolom (NAMA RUANG, KAPASITAS, FASILITAS)
    if (sheet.getMaxColumns() < 3) {
      sheet.insertColumnsAfter(sheet.getMaxColumns(), 3 - sheet.getMaxColumns());
    }

    const lastCol = Math.max(sheet.getLastColumn(), 3);
    const headerRow = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0]
      .map(h => String(h).trim().toUpperCase());

    let idxNama = headerRow.indexOf("NAMA RUANG");
    if (idxNama === -1) idxNama = headerRow.indexOf("RUANGAN");
    if (idxNama === -1) idxNama = 0;

    let idxKapasitas = headerRow.indexOf("KAPASITAS");
    if (idxKapasitas === -1) {
      idxKapasitas = 1;
      if (!headerRow[1]) sheet.getRange(1, 2).setValue("KAPASITAS").setFontWeight("bold");
    }

    let idxFasilitas = headerRow.indexOf("FASILITAS");
    if (idxFasilitas === -1) {
      idxFasilitas = 2;
      if (!headerRow[2]) sheet.getRange(1, 3).setValue("FASILITAS").setFontWeight("bold");
    }

    const kapBersih = String(kapasitas || "").trim().substring(0, 100);
    const fasBersih = String(fasilitas || "").trim().substring(0, 500);

    const lastRow = sheet.getLastRow();
    let foundRow = -1;
    if (lastRow >= 2) {
      const colNamaVals = sheet.getRange(2, idxNama + 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < colNamaVals.length; i++) {
        if (String(colNamaVals[i][0] || "").trim() === namaRuang) {
          foundRow = i + 2;
          break;
        }
      }
    }

    if (foundRow !== -1) {
      // Update langsung pada baris ruangan yang ditemukan di sheet 'ruang'
      sheet.getRange(foundRow, idxKapasitas + 1).setValue(amankanTeksSheet(kapBersih, false));
      sheet.getRange(foundRow, idxFasilitas + 1).setValue(amankanTeksSheet(fasBersih, false));
    } else {
      // Tambahkan baris baru jika ruangan belum ada di sheet 'ruang'
      const barisBaru = lastRow + 1;
      sheet.getRange(barisBaru, idxNama + 1).setValue(amankanTeksSheet(namaRuang, false));
      sheet.getRange(barisBaru, idxKapasitas + 1).setValue(amankanTeksSheet(kapBersih, false));
      sheet.getRange(barisBaru, idxFasilitas + 1).setValue(amankanTeksSheet(fasBersih, false));
    }

    return {
      success: true,
      message: `Informasi ruangan "${namaRuang}" berhasil diperbarui di sheet ruang.`,
      data: { kapasitas: kapBersih, fasilitas: fasBersih }
    };
  } catch (err) {
    return { success: false, message: "Gagal menyimpan informasi ruangan: " + err.message };
  } finally {
    lock.releaseLock();
  }
}


