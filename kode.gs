/**
 * SMART-GS PORTAL BACKEND (PT UNITED TRACTORS PANDU ENGINEERING)
 * Complete Edition: Auth, TMS, Scrubber Kärcher, Daily SLA (5 Tim), Approval & Executive Analytics
 */

const FOLDER_FOTO_NAMA = "SMART_GS_FOTO_BUKTI";

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('SMART-GS Portal | PT UTPE')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length > 0) {
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#1E293B").setFontColor("#FDB813");
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

function inisialisasiDatabase() {
  const sUser = getOrCreateSheet("Master_User", ["Username", "PIN", "Nama", "Role", "Divisi", "Status"]);
  if (sUser.getLastRow() <= 1) {
    sUser.appendRow(["admin", "2026", "Admin CSGS UTPE", "SUPER_ADMIN", "ALL", "AKTIF"]);
    sUser.appendRow(["joko", "1234", "Joko Sukoco", "USER", "TMS", "AKTIF"]);
    sUser.appendRow(["scrubber", "1234", "Operator Scrubber UCKR", "USER", "FACILITY", "AKTIF"]);
    sUser.appendRow(["cs", "1234", "Tim Facility CSGS", "USER", "FACILITY", "AKTIF"]);
  }

  const sArmada = getOrCreateSheet("Master_Armada", ["ID_Unit", "No_Pol", "Merk", "KM_Terakhir", "Next_Servis_KM", "Exp_STNK", "Exp_KIR", "Exp_Asuransi", "Status"]);
  if (sArmada.getLastRow() <= 1) {
    sArmada.appendRow(["UNT-01", "B 2516 FKK", "Daihatsu Xenia", 45000, 50000, "2027-06-15", "2027-03-10", "2027-08-01", "AKTIF"]);
    sArmada.appendRow(["UNT-02", "B 2981 FKK", "Daihatsu Xenia", 38200, 40000, "2027-05-20", "2027-04-12", "2027-07-15", "AKTIF"]);
    sArmada.appendRow(["UNT-03", "B 2983 FKK", "Daihatsu Xenia", 41500, 45000, "2027-09-10", "2027-05-01", "2027-10-20", "AKTIF"]);
  }

  getOrCreateSheet("Log_P2H_TMS", ["ID_Trx", "Timestamp", "Tanggal", "Shift", "Driver", "No_Pol", "KM_Awal", "Mesin", "Rem", "Lampu", "Bodi", "Surat", "Status_Unit", "Catatan", "Foto_URL", "Status_Tindak_Lanjut"]);
  getOrCreateSheet("Log_Trip_Lembur", ["ID_Trx", "Timestamp", "Tanggal", "Jenis_Hari", "Driver", "No_Pol", "Tujuan", "Jam_Mulai", "Jam_Selesai", "KM_Awal", "KM_Akhir", "Total_KM", "Total_Jam", "Jam_Lembur", "Uang_Makan", "Approval"]);
  getOrCreateSheet("Log_Biaya_TMS", ["ID_Trx", "Timestamp", "Tanggal", "Driver", "No_Pol", "Kategori", "Nominal", "Liter", "KM_Isi", "Keterangan", "Foto_URL"]);
  getOrCreateSheet("Log_Maintenance_TMS", ["ID_Trx", "Timestamp", "Tanggal", "No_Pol", "Jenis_Servis", "Vendor", "KM_Servis", "Next_KM", "Biaya", "Keterangan", "Input_By"]);
  getOrCreateSheet("Log_P2H_Scrubber", ["ID_Trx", "Timestamp", "Tanggal", "Shift", "Operator", "Unit_Area", "Hour_Meter", "Baterai", "Sikat", "Squeegee", "Tangki", "Vakum", "Rem", "Status_Mesin", "Catatan", "Foto_URL", "Status_Tindak_Lanjut"]);
  getOrCreateSheet("Log_Gangguan_Scrubber", ["ID_Trx", "Timestamp", "Tanggal", "Operator", "Unit_Area", "Hour_Meter", "Status_Unit", "Gejala", "Tindakan_Awal", "Foto_URL", "Status_Tiket"]);
  getOrCreateSheet("Log_Daily_SLA", ["ID_Trx", "Timestamp", "Tanggal", "Shift", "Kategori_Tim", "Personil", "Area", "Item_Selesai", "Total_Item", "Skor_SLA", "Status_SLA", "Param_Khusus", "Catatan", "Foto_Before", "Foto_After", "Approval"]);
}

function simpanFotoKeDrive(base64Data, prefixNama) {
  if (!base64Data || base64Data.indexOf("base64,") === -1) return "-";
  try {
    const folders = DriveApp.getFoldersByName(FOLDER_FOTO_NAMA);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_FOTO_NAMA);
    const parts = base64Data.split("base64,");
    const mimeType = parts[0].replace("data:", "").replace(";", "");
    const blob = Utilities.newBlob(Utilities.base64Decode(parts[1]), mimeType, prefixNama + "_" + Date.now() + ".jpg");
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (e) {
    return "Gagal_Upload: " + e.message;
  }
}

function formatTglStr(val) {
  if (!val) return "";
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Jakarta", "yyyy-MM-dd");
  return String(val).slice(0, 10);
}

// ==================== 1. AUTHENTICATION ====================
function prosesLogin(username, pin) {
  try {
    inisialisasiDatabase();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_User");
    const rows = sheet.getDataRange().getValues();
    const uInput = String(username).trim().toLowerCase();
    const pInput = String(pin).trim();

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toLowerCase() === uInput && String(rows[i][1]).trim() === pInput && String(rows[i][5]).toUpperCase() === "AKTIF") {
        return {
          status: true,
          user: { username: rows[i][0], nama: rows[i][2], role: rows[i][3], divisi: rows[i][4] }
        };
      }
    }
    return { status: false, message: "Username atau PIN salah / akun nonaktif." };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

// ==================== 2. MODUL TMS TRACKER ====================
function getMasterArmada() {
  try {
    inisialisasiDatabase();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Armada");
    const rows = sheet.getDataRange().getValues();
    const today = new Date();
    const data = [];

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][8]).toUpperCase() !== "AKTIF") continue;
      const kmSkrg = Number(rows[i][3]) || 0;
      const nextServis = Number(rows[i][4]) || 0;
      const expStnk = formatTglStr(rows[i][5]);
      const expKir = formatTglStr(rows[i][6]);
      const expAsuransi = formatTglStr(rows[i][7]);
      const hitungHari = (tglStr) => tglStr ? Math.ceil((new Date(tglStr) - today) / 86400000) : 999;

      data.push({
        idUnit: rows[i][0],
        noPol: rows[i][1],
        merk: rows[i][2],
        kmTerakhir: kmSkrg,
        nextServisKm: nextServis,
        sisaKmServis: nextServis - kmSkrg,
        expStnk: expStnk,
        hariStnk: hitungHari(expStnk),
        expKir: expKir,
        hariKir: hitungHari(expKir),
        expAsuransi: expAsuransi,
        hariAsuransi: hitungHari(expAsuransi)
      });
    }
    return { status: true, data: data };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function updateKmArmada(noPol, kmBaru) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Armada");
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1]).trim() === String(noPol).trim()) {
      if (Number(kmBaru) > Number(rows[i][3])) {
        sheet.getRange(i + 1, 4).setValue(Number(kmBaru));
      }
      break;
    }
  }
}

function simpanP2HUnit(p) {
  try {
    const sheet = getOrCreateSheet("Log_P2H_TMS");
    const idTrx = "P2H-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    const adaRusak = [p.cekMesin, p.cekRem, p.cekLampu, p.cekBodi, p.cekSurat].includes("RUSAK");
    const statusUnit = adaRusak ? "PERLU PERBAIKAN" : "LAYAK OPERASI";
    const statusTiket = adaRusak ? "OPEN" : "CLOSED";
    const fotoUrl = simpanFotoKeDrive(p.fotoBase64, idTrx);

    sheet.appendRow([idTrx, new Date(), p.tanggal, p.shift, p.driver, p.noPol, p.kmAwal, p.cekMesin, p.cekRem, p.cekLampu, p.cekBodi, p.cekSurat, statusUnit, p.catatan, fotoUrl, statusTiket]);
    updateKmArmada(p.noPol, p.kmAwal);
    return { status: true, idTrx: idTrx, statusKeseluruhan: statusUnit };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanTripLembur(p) {
  try {
    const sheet = getOrCreateSheet("Log_Trip_Lembur");
    const idTrx = "TRP-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    const totalKm = Number(p.kmAkhir) - Number(p.kmAwal);
    sheet.appendRow([idTrx, new Date(), p.tanggal, p.jenisHari, p.driver, p.noPol, p.tujuan, p.jamMulai, p.jamSelesai, p.kmAwal, p.kmAkhir, totalKm, p.totalJam, p.jamLembur, p.uangMakan, "PENDING"]);
    updateKmArmada(p.noPol, p.kmAkhir);
    return { status: true, idTrx: idTrx };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanBiayaOps(p) {
  try {
    const sheet = getOrCreateSheet("Log_Biaya_TMS");
    const idTrx = "BYA-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    const fotoUrl = simpanFotoKeDrive(p.fotoBase64, idTrx);
    sheet.appendRow([idTrx, new Date(), p.tanggal, p.driver, p.noPol, p.kategori, p.nominal, p.liter, p.kmIsi, p.keterangan, fotoUrl]);
    if (p.kmIsi > 0) updateKmArmada(p.noPol, p.kmIsi);
    return { status: true, idTrx: idTrx };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanMaintenance(p) {
  try {
    const sheet = getOrCreateSheet("Log_Maintenance_TMS");
    const idTrx = "MNT-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    sheet.appendRow([idTrx, new Date(), p.tanggal, p.noPol, p.jenisServis, p.vendor, p.kmServis, p.nextKmServis, p.biaya, p.keterangan, p.inputBy]);
    updateKmArmada(p.noPol, p.kmServis);
    if (p.nextKmServis > 0) {
      const sArm = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_Armada");
      const rows = sArm.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][1]).trim() === String(p.noPol).trim()) {
          sArm.getRange(i + 1, 5).setValue(Number(p.nextKmServis));
          break;
        }
      }
    }
    return { status: true, idTrx: idTrx };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

// ==================== 3. MODUL SCRUBBER KÄRCHER ====================
function getInfoScrubber() {
  try {
    const sheet = getOrCreateSheet("Log_P2H_Scrubber");
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { status: true, hmTerakhir: 0, tglTerakhir: "-", statusTerakhir: "Belum ada data" };
    const row = sheet.getRange(lastRow, 1, 1, 14).getValues()[0];
    return { status: true, hmTerakhir: Number(row[6]) || 0, tglTerakhir: formatTglStr(row[2]), statusTerakhir: row[13] };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanP2HScrubber(p) {
  try {
    const sheet = getOrCreateSheet("Log_P2H_Scrubber");
    const idTrx = "SCR-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    const adaRusak = [p.cekBaterai, p.cekSikat, p.cekSqueegee, p.cekTangki, p.cekVakum, p.cekRem].includes("RUSAK");
    const statusMesin = adaRusak ? "PERLU PERBAIKAN" : "SIAP OPERASI";
    const statusTiket = adaRusak ? "OPEN" : "CLOSED";
    const fotoUrl = simpanFotoKeDrive(p.fotoBase64, idTrx);

    sheet.appendRow([idTrx, new Date(), p.tanggal, p.shift, p.operator, p.unitArea, p.hourMeter, p.cekBaterai, p.cekSikat, p.cekSqueegee, p.cekTangki, p.cekVakum, p.cekRem, statusMesin, p.catatan, fotoUrl, statusTiket]);
    return { status: true, idTrx: idTrx, statusMesin: statusMesin };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanGangguanScrubber(p) {
  try {
    const sheet = getOrCreateSheet("Log_Gangguan_Scrubber");
    const idTrx = "TSH-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    const fotoUrl = simpanFotoKeDrive(p.fotoBase64, idTrx);
    sheet.appendRow([idTrx, new Date(), p.tanggal, p.operator, p.unitArea, p.hourMeter, p.statusUnit, p.gejala, p.tindakanAwal, fotoUrl, "OPEN"]);
    return { status: true, idTrx: idTrx };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

// ==================== 4. MODUL DAILY ACTIVITY & SLA ====================
function simpanDailyActivitySLA(p) {
  try {
    const sheet = getOrCreateSheet("Log_Daily_SLA");
    const idTrx = "SLA-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    const skor = p.totalItem > 0 ? Math.round((p.itemSelesai / p.totalItem) * 100) : 0;
    const statusSla = skor >= 90 ? "TERCAPAI (≥90%)" : "KURANG (<90%)";
    const fBefore = simpanFotoKeDrive(p.fotoBeforeBase64, idTrx + "_BEF");
    const fAfter = simpanFotoKeDrive(p.fotoAfterBase64, idTrx + "_AFT");

    sheet.appendRow([idTrx, new Date(), p.tanggal, p.shift, p.kategoriTim, p.personil, p.areaKerja, p.itemSelesai, p.totalItem, skor, statusSla, p.parameterKhusus, p.catatan, fBefore, fAfter, "PENDING_REVIEW"]);
    return { status: true, idTrx: idTrx, skorSla: skor, statusSla: statusSla };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function getRingkasanSLAToday() {
  try {
    const sheet = getOrCreateSheet("Log_Daily_SLA");
    const rows = sheet.getDataRange().getValues();
    const logs = [];
    for (let i = rows.length - 1; i >= 1 && logs.length < 15; i--) {
      logs.push({
        tanggal: formatTglStr(rows[i][2]),
        tim: rows[i][4],
        personil: rows[i][5],
        area: rows[i][6],
        skor: rows[i][9] + "%",
        statusSla: rows[i][10]
      });
    }
    return { status: true, logs: logs };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

// ==================== 5A. MONITORING & APPROVAL ====================
function getAdminMonitoringData() {
  try {
    inisialisasiDatabase();
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. SLA List
    const sSla = ss.getSheetByName("Log_Daily_SLA").getDataRange().getValues();
    const slaList = [];
    for (let i = sSla.length - 1; i >= 1 && slaList.length < 25; i--) {
      slaList.push({
        idTrx: sSla[i][0],
        tanggal: formatTglStr(sSla[i][2]),
        tim: sSla[i][4],
        personil: sSla[i][5],
        area: sSla[i][6],
        skor: sSla[i][9] + "%",
        catatan: sSla[i][12] || "-",
        fotoBefore: sSla[i][13] || "-",
        fotoAfter: sSla[i][14] || "-",
        approval: sSla[i][15] || "PENDING_REVIEW"
      });
    }

    // 2. Tiket Kerusakan OPEN (P2H TMS + P2H Scrubber + Gangguan Scrubber)
    const tiketOpen = [];
    const sP2h = ss.getSheetByName("Log_P2H_TMS").getDataRange().getValues();
    for (let i = 1; i < sP2h.length; i++) {
      if (String(sP2h[i][15]).toUpperCase() === "OPEN") {
        tiketOpen.push({ sumber: "Log_P2H_TMS", idTrx: sP2h[i][0], kategori: "P2H ARMADA", tanggal: formatTglStr(sP2h[i][2]), objek: sP2h[i][5], pelapor: sP2h[i][4], detail: sP2h[i][13] || sP2h[i][12], foto: sP2h[i][14] || "-" });
      }
    }
    const sScr = ss.getSheetByName("Log_P2H_Scrubber").getDataRange().getValues();
    for (let i = 1; i < sScr.length; i++) {
      if (String(sScr[i][16]).toUpperCase() === "OPEN") {
        tiketOpen.push({ sumber: "Log_P2H_Scrubber", idTrx: sScr[i][0], kategori: "P2H SCRUBBER", tanggal: formatTglStr(sScr[i][2]), objek: sScr[i][5], pelapor: sScr[i][4], detail: sScr[i][14] || sScr[i][13], foto: sScr[i][15] || "-" });
      }
    }
    const sGgn = ss.getSheetByName("Log_Gangguan_Scrubber").getDataRange().getValues();
    for (let i = 1; i < sGgn.length; i++) {
      if (String(sGgn[i][10]).toUpperCase() === "OPEN") {
        tiketOpen.push({ sumber: "Log_Gangguan_Scrubber", idTrx: sGgn[i][0], kategori: "GANGGUAN SCRUBBER", tanggal: formatTglStr(sGgn[i][2]), objek: sGgn[i][4], pelapor: sGgn[i][3], detail: sGgn[i][7], foto: sGgn[i][9] || "-" });
      }
    }

    // 3. Trip & Lembur Driver
    const sTrip = ss.getSheetByName("Log_Trip_Lembur").getDataRange().getValues();
    const tripList = [];
    for (let i = sTrip.length - 1; i >= 1 && tripList.length < 25; i--) {
      tripList.push({
        idTrx: sTrip[i][0],
        tanggal: formatTglStr(sTrip[i][2]),
        driver: sTrip[i][4],
        noPol: sTrip[i][5],
        tujuan: sTrip[i][6],
        jam: sTrip[i][7] + " - " + sTrip[i][8],
        totalKm: Number(sTrip[i][11]) || 0,
        jamLembur: Number(sTrip[i][13]) || 0,
        uangMakan: Number(sTrip[i][14]) || 0,
        approval: sTrip[i][15] || "PENDING"
      });
    }

    return { status: true, slaList: slaList, tiketOpen: tiketOpen, tripList: tripList };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function updateApprovalSLA(idTrx, statusBaru, approver) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Log_Daily_SLA");
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === idTrx) {
        sheet.getRange(i + 1, 16).setValue(statusBaru + " (" + approver + ")");
        return { status: true };
      }
    }
    return { status: false, message: "ID tidak ditemukan" };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function updateApprovalTrip(idTrx, statusBaru, approver) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Log_Trip_Lembur");
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === idTrx) {
        sheet.getRange(i + 1, 16).setValue(statusBaru + " (" + approver + ")");
        return { status: true };
      }
    }
    return { status: false, message: "ID tidak ditemukan" };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function tutupTiketKerusakan(sumberSheet, idTrx, approver) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sumberSheet);
    const colStatus = sumberSheet === "Log_P2H_TMS" ? 16 : (sumberSheet === "Log_P2H_Scrubber" ? 17 : 11);
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === idTrx) {
        sheet.getRange(i + 1, colStatus).setValue("CLOSED (" + approver + ")");
        return { status: true };
      }
    }
    return { status: false, message: "Tiket tidak ditemukan" };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

// ==================== 5B. EXECUTIVE ANALYTICS & MASTER DATA ====================
function getExecutiveAnalytics(filter) {
  try {
    inisialisasiDatabase();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const startD = filter && filter.startDate ? filter.startDate : "";
    const endD = filter && filter.endDate ? filter.endDate : "";
    const unitFlt = filter && filter.unit && filter.unit !== "ALL" ? filter.unit : "";
    const timFlt = filter && filter.tim && filter.tim !== "ALL" ? filter.tim : "";

    const masukRentang = (tglStr) => {
      if (!tglStr) return true;
      if (startD && tglStr < startD) return false;
      if (endD && tglStr > endD) return false;
      return true;
    };

    let totalBbm = 0, totalLiter = 0, totalTolParkir = 0, totalMaintenance = 0, totalUangMakan = 0, totalJamLembur = 0, totalKmArmada = 0;
    const unitMap = {};
    const driverMap = {};
    const pastikanDriver = (nama) => {
      const key = String(nama || "Unknown").trim();
      if (!driverMap[key]) driverMap[key] = { driver: key, trip: 0, km: 0, lembur: 0, uangMakan: 0, bbmLiter: 0, bbmRp: 0 };
      return driverMap[key];
    };

    // 1. Biaya TMS (BBM, Tol, Parkir, Cuci)
    const sBiaya = ss.getSheetByName("Log_Biaya_TMS").getDataRange().getValues();
    const exportBiaya = [["ID_Trx", "Tanggal", "Driver", "No_Pol", "Kategori", "Nominal", "Liter", "KM_Isi", "Keterangan"]];
    for (let i = 1; i < sBiaya.length; i++) {
      const tgl = formatTglStr(sBiaya[i][2]);
      const noPol = String(sBiaya[i][4]);
      if (!masukRentang(tgl)) continue;
      if (unitFlt && noPol !== unitFlt) continue;

      const kat = String(sBiaya[i][5]);
      const nom = Number(sBiaya[i][6]) || 0;
      const ltr = Number(sBiaya[i][7]) || 0;
      if (!unitMap[noPol]) unitMap[noPol] = { noPol: noPol, biaya: 0, bbmRp: 0 };
      unitMap[noPol].biaya += nom;

      const drv = pastikanDriver(sBiaya[i][3]);
      if (kat === "BBM") {
        totalBbm += nom;
        totalLiter += ltr;
        unitMap[noPol].bbmRp += nom;
        drv.bbmLiter = Number((drv.bbmLiter + ltr).toFixed(2));
        drv.bbmRp += nom;
      } else {
        totalTolParkir += nom;
      }
      exportBiaya.push([sBiaya[i][0], tgl, sBiaya[i][3], noPol, kat, nom, ltr, sBiaya[i][8], sBiaya[i][9]]);
    }

    // 2. Maintenance TMS
    const sMnt = ss.getSheetByName("Log_Maintenance_TMS").getDataRange().getValues();
    for (let i = 1; i < sMnt.length; i++) {
      const tgl = formatTglStr(sMnt[i][2]);
      const noPol = String(sMnt[i][3]);
      if (!masukRentang(tgl)) continue;
      if (unitFlt && noPol !== unitFlt) continue;
      const nom = Number(sMnt[i][8]) || 0;
      totalMaintenance += nom;
      if (!unitMap[noPol]) unitMap[noPol] = { noPol: noPol, biaya: 0, bbmRp: 0 };
      unitMap[noPol].biaya += nom;
    }

    // 3. Trip & Lembur Driver
    const sTrip = ss.getSheetByName("Log_Trip_Lembur").getDataRange().getValues();
    const exportTrip = [["ID_Trx", "Tanggal", "Jenis_Hari", "Driver", "No_Pol", "Tujuan", "Jam_Mulai", "Jam_Selesai", "Total_KM", "Jam_Lembur", "Uang_Makan", "Approval"]];
    for (let i = 1; i < sTrip.length; i++) {
      const tgl = formatTglStr(sTrip[i][2]);
      const noPol = String(sTrip[i][5]);
      if (!masukRentang(tgl)) continue;
      if (unitFlt && noPol !== unitFlt) continue;

      const km = Number(sTrip[i][11]) || 0;
      const lembur = Number(sTrip[i][13]) || 0;
      const makan = Number(sTrip[i][14]) || 0;
      totalKmArmada += km;
      totalJamLembur = Number((totalJamLembur + lembur).toFixed(1));
      totalUangMakan += makan;

      const drv = pastikanDriver(sTrip[i][4]);
      drv.trip += 1;
      drv.km += km;
      drv.lembur = Number((drv.lembur + lembur).toFixed(1));
      drv.uangMakan += makan;

      exportTrip.push([sTrip[i][0], tgl, sTrip[i][3], sTrip[i][4], noPol, sTrip[i][6], sTrip[i][7], sTrip[i][8], km, lembur, makan, sTrip[i][15]]);
    }

    // 4. P2H Armada & Temuan
    let unitLayak = 0, unitPerbaikan = 0;
    const temuanP2HList = [];
    const sP2h = ss.getSheetByName("Log_P2H_TMS").getDataRange().getValues();
    for (let i = 1; i < sP2h.length; i++) {
      const tgl = formatTglStr(sP2h[i][2]);
      const noPol = String(sP2h[i][5]);
      if (!masukRentang(tgl)) continue;
      if (unitFlt && noPol !== unitFlt) continue;
      if (String(sP2h[i][12]).indexOf("LAYAK") !== -1) {
        unitLayak++;
      } else {
        unitPerbaikan++;
        temuanP2HList.push({ tanggal: tgl, noPol: noPol, driver: sP2h[i][4], catatan: sP2h[i][13] || "Item fisik rusak", statusTindakLanjut: sP2h[i][15] || "OPEN" });
      }
    }

    // 5. P2H Scrubber
    let scrSiap = 0, scrPerbaikan = 0, hmTerakhir = 0;
    const sScr = ss.getSheetByName("Log_P2H_Scrubber").getDataRange().getValues();
    for (let i = 1; i < sScr.length; i++) {
      const tgl = formatTglStr(sScr[i][2]);
      if (Number(sScr[i][6]) > hmTerakhir) hmTerakhir = Number(sScr[i][6]);
      if (!masukRentang(tgl)) continue;
      if (String(sScr[i][13]).indexOf("SIAP") !== -1) scrSiap++;
      else scrPerbaikan++;
    }

    // 6. Daily SLA per Tim
    const sSla = ss.getSheetByName("Log_Daily_SLA").getDataRange().getValues();
    const slaMap = {};
    const exportSla = [["ID_Trx", "Tanggal", "Shift", "Tim", "Personil", "Area", "Skor_SLA", "Status_SLA", "Catatan", "Approval"]];
    for (let i = 1; i < sSla.length; i++) {
      const tgl = formatTglStr(sSla[i][2]);
      const tim = String(sSla[i][4]);
      if (!masukRentang(tgl)) continue;
      if (timFlt && tim !== timFlt) continue;
      const skor = Number(sSla[i][9]) || 0;
      if (!slaMap[tim]) slaMap[tim] = { tim: tim, totalSkor: 0, jumlahLaporan: 0 };
      slaMap[tim].totalSkor += skor;
      slaMap[tim].jumlahLaporan += 1;
      exportSla.push([sSla[i][0], tgl, sSla[i][3], tim, sSla[i][5], sSla[i][6], skor + "%", sSla[i][10], sSla[i][12], sSla[i][15]]);
    }
    const slaSummary = Object.values(slaMap).map(s => ({
      tim: s.tim,
      jumlahLaporan: s.jumlahLaporan,
      rataRata: Math.round(s.totalSkor / s.jumlahLaporan)
    }));

    // 7. Master Users & Armada
    const sUsr = ss.getSheetByName("Master_User").getDataRange().getValues();
    const usersList = [];
    for (let i = 1; i < sUsr.length; i++) {
      usersList.push({ username: sUsr[i][0], pin: sUsr[i][1], nama: sUsr[i][2], role: sUsr[i][3], divisi: sUsr[i][4] });
    }
    const armRes = getMasterArmada();

    return {
      status: true,
      tco: {
        totalBbm: totalBbm,
        totalLiter: Number(totalLiter.toFixed(2)),
        totalTolParkir: totalTolParkir,
        totalMaintenance: totalMaintenance,
        totalUangMakan: totalUangMakan,
        totalJamLembur: totalJamLembur,
        totalKmArmada: totalKmArmada,
        grandTotalTco: totalBbm + totalTolParkir + totalMaintenance + totalUangMakan
      },
      kesiapanChart: { unitLayak: unitLayak, unitPerbaikan: unitPerbaikan, scrSiap: scrSiap, scrPerbaikan: scrPerbaikan, hmTerakhir: hmTerakhir },
      unitChart: Object.values(unitMap),
      driverSummary: Object.values(driverMap).sort((a, b) => b.lembur - a.lembur),
      temuanP2HList: temuanP2HList,
      slaSummary: slaSummary,
      exportBiaya: exportBiaya,
      exportTrip: exportTrip,
      exportSla: exportSla,
      usersList: usersList,
      armadaList: armRes.data || []
    };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function tambahMasterUser(p) {
  try {
    const sheet = getOrCreateSheet("Master_User");
    sheet.appendRow([p.username.trim().toLowerCase(), p.pin.trim(), p.nama.trim(), p.role, p.divisi, "AKTIF"]);
    return { status: true };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function tambahMasterArmada(p) {
  try {
    const sheet = getOrCreateSheet("Master_Armada");
    const idUnit = "UNT-" + String(sheet.getLastRow()).padStart(2, "0");
    sheet.appendRow([idUnit, p.noPol.toUpperCase().trim(), p.merk.trim(), Number(p.kmAwal), Number(p.nextServisKm), p.expStnk, p.expKir, p.expAsuransi, "AKTIF"]);
    return { status: true };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
