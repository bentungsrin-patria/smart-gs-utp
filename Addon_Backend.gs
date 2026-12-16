/**
 * ADD-ON BACKEND SMART-GS:
 * 1. Ganti & Reset PIN User
 * 2. Master Lokasi & Activity Dinamis (Daily SLA)
 * 3. Gate Security / Satpam (Log Keluar-Masuk Kendaraan)
 */

function initAddonDatabase() {
  // 1. Master Lokasi Dinamis
  const sArea = getOrCreateSheet("Master_Area_SLA", ["ID_Area", "Kategori_Tim", "Nama_Area", "Status"]);
  if (sArea.getLastRow() <= 1) {
    const defaultAreas = [
      ["AR-01", "ALL", "HO (Head Office)", "AKTIF"],
      ["AR-02", "ALL", "Gd. Serbaguna", "AKTIF"],
      ["AR-03", "ALL", "Engineering Center", "AKTIF"],
      ["AR-04", "ALL", "Plant A", "AKTIF"],
      ["AR-05", "ALL", "Office Manuf Lt. 1", "AKTIF"],
      ["AR-06", "ALL", "Plant C", "AKTIF"],
      ["AR-07", "ALL", "Area UCKR & Warehouse", "AKTIF"]
    ];
    defaultAreas.forEach(r => sArea.appendRow(r));
  }

  // 2. Master Activity Dinamis
  const sAct = getOrCreateSheet("Master_Activity_SLA", ["ID_Act", "Kategori_Tim", "Nama_Activity", "Status"]);
  if (sAct.getLastRow() <= 1) {
    const defaultActs = [
      ["AC-01", "CLEANING_SERVICE", "Sweeping & Mopping lantai bersih bebas debu/genangan", "AKTIF"],
      ["AC-02", "CLEANING_SERVICE", "Dusting kaca pintu, partisi & meja kerja", "AKTIF"],
      ["AC-03", "CLEANING_SERVICE", "Sanitasi toilet, wastafel & refill sabun/tisu", "AKTIF"],
      ["AC-04", "CLEANING_SERVICE", "Pengosongan tempat sampah & penggantian plastik", "AKTIF"],
      ["AC-05", "OFFICE_BOY", "Persiapan minuman & kebersihan pantry pagi hari", "AKTIF"],
      ["AC-06", "OFFICE_BOY", "Setup & sanitasi ruang meeting sebelum/sesudah rapat", "AKTIF"],
      ["AC-07", "OFFICE_BOY", "Pelayanan jamuan tamu & distribusi dokumen internal", "AKTIF"],
      ["AC-08", "GARDENER", "Penyiraman tanaman hias, rumput & pohon pelindung", "AKTIF"],
      ["AC-09", "GARDENER", "Pemangkasan rumput (mowing) & pembersihan daun kering", "AKTIF"],
      ["AC-10", "PEST_CONTROL", "Inspeksi umpan Rodent Bait Station & Insect Light Trap", "AKTIF"],
      ["AC-11", "PEST_CONTROL", "Spraying / Mist Blowing area sarang nyamuk & kecoa", "AKTIF"],
      ["AC-12", "GONDOLA", "Pre-use inspection wire rope, safety lock & Full Body Harness", "AKTIF"],
      ["AC-13", "GONDOLA", "Pemasangan barikade bawah & pembersihan kaca/ACP fasad", "AKTIF"]
    ];
    defaultActs.forEach(r => sAct.appendRow(r));
  }

  // 3. Log Gate Security
  getOrCreateSheet("Log_Gate_Security", [
    "ID_Gate", "Tanggal", "Driver", "Jenis_Kendaraan", "No_Pol",
    "KM_Keluar", "Penumpang", "Tujuan", "Keperluan",
    "Jam_Berangkat", "Satpam_Out", "KM_Masuk", "Jam_Pulang",
    "Satpam_In", "Total_KM", "Status_Gate"
  ]);
}

// ==================== 1. SETTING: GANTI & RESET PIN ====================
function gantiPinSendiri(username, pinLama, pinBaru) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_User");
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toLowerCase() === String(username).trim().toLowerCase()) {
        if (String(rows[i][1]).trim() !== String(pinLama).trim()) {
          return { status: false, message: "PIN Lama yang Anda masukkan salah!" };
        }
        sheet.getRange(i + 1, 2).setValue(String(pinBaru).trim());
        return { status: true, message: "PIN berhasil diperbarui! Gunakan PIN baru saat login berikutnya." };
      }
    }
    return { status: false, message: "User tidak ditemukan." };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function adminResetPinUser(targetUsername, pinBaru) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Master_User");
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toLowerCase() === String(targetUsername).trim().toLowerCase()) {
        sheet.getRange(i + 1, 2).setValue(String(pinBaru).trim());
        return { status: true, message: "PIN untuk user " + rows[i][2] + " berhasil di-reset!" };
      }
    }
    return { status: false, message: "Username tidak ditemukan." };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

// ==================== 2. MASTER LOKASI & ACTIVITY DINAMIS ====================
function getMasterSlaDinamis() {
  try {
    initAddonDatabase();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rArea = ss.getSheetByName("Master_Area_SLA").getDataRange().getValues();
    const rAct = ss.getSheetByName("Master_Activity_SLA").getDataRange().getValues();

    const areas = [];
    for (let i = 1; i < rArea.length; i++) {
      areas.push({ id: rArea[i][0], tim: rArea[i][1], nama: rArea[i][2], status: rArea[i][3] });
    }
    const activities = [];
    for (let i = 1; i < rAct.length; i++) {
      activities.push({ id: rAct[i][0], tim: rAct[i][1], nama: rAct[i][2], status: rAct[i][3] });
    }
    return { status: true, areas: areas, activities: activities };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanAreaSla(p) {
  try {
    const sheet = getOrCreateSheet("Master_Area_SLA");
    if (p.id) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === p.id) {
          sheet.getRange(i + 1, 2, 1, 3).setValues([[p.tim, p.nama, p.status]]);
          return { status: true };
        }
      }
    }
    const newId = "AR-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "mmss");
    sheet.appendRow([newId, p.tim, p.nama, "AKTIF"]);
    return { status: true };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanActivitySla(p) {
  try {
    const sheet = getOrCreateSheet("Master_Activity_SLA");
    if (p.id) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (rows[i][0] === p.id) {
          sheet.getRange(i + 1, 2, 1, 3).setValues([[p.tim, p.nama, p.status]]);
          return { status: true };
        }
      }
    }
    const newId = "AC-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "mmss");
    sheet.appendRow([newId, p.tim, p.nama, "AKTIF"]);
    return { status: true };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

// ==================== 3. GATE SECURITY / SATPAM ====================
function getGateSecurityData() {
  try {
    initAddonDatabase();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rows = ss.getSheetByName("Log_Gate_Security").getDataRange().getValues();
    const list = [];
    for (let i = rows.length - 1; i >= 1 && list.length < 40; i--) {
      list.push({
        idGate: rows[i][0],
        tanggal: formatTglStr(rows[i][1]),
        driver: rows[i][2],
        jenisKendaraan: rows[i][3],
        noPol: rows[i][4],
        kmKeluar: Number(rows[i][5]) || 0,
        penumpang: rows[i][6],
        tujuan: rows[i][7],
        keperluan: rows[i][8],
        jamBerangkat: rows[i][9],
        satpamOut: rows[i][10],
        kmMasuk: rows[i][11] || "-",
        jamPulang: rows[i][12] || "-",
        satpamIn: rows[i][13] || "-",
        totalKm: rows[i][14] || 0,
        statusGate: rows[i][15]
      });
    }
    const arm = getMasterArmada();
    return { status: true, logs: list, armada: arm.data || [] };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanGateKeluar(p) {
  try {
    const sheet = getOrCreateSheet("Log_Gate_Security");
    const idGate = "GT-" + Utilities.formatDate(new Date(), "Asia/Jakarta", "yyMMddHHmmss");
    sheet.appendRow([
      idGate, p.tanggal, p.driver, p.jenisKendaraan, p.noPol,
      Number(p.kmKeluar), p.penumpang, p.tujuan, p.keperluan,
      p.jamBerangkat, p.satpamOut, "", "", "", 0, "DI LUAR"
    ]);
    updateKmArmada(p.noPol, p.kmKeluar);
    return { status: true, idGate: idGate };
  } catch (e) {
    return { status: false, message: e.message };
  }
}

function simpanGateMasuk(p) {
  try {
    const sheet = getOrCreateSheet("Log_Gate_Security");
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === p.idGate) {
        const kmOut = Number(rows[i][5]) || 0;
        const kmIn = Number(p.kmMasuk) || 0;
        if (kmIn < kmOut) {
          return { status: false, message: "KM Masuk (" + kmIn + ") tidak boleh lebih kecil dari KM Keluar (" + kmOut + ")!" };
        }
        const totKm = kmIn - kmOut;
        sheet.getRange(i + 1, 12, 1, 5).setValues([[kmIn, p.jamPulang, p.satpamIn, totKm, "SELESAI"]]);
        updateKmArmada(rows[i][4], kmIn);
        return { status: true, totalKm: totKm };
      }
    }
    return { status: false, message: "ID Gate tidak ditemukan." };
  } catch (e) {
    return { status: false, message: e.message };
  }
}
