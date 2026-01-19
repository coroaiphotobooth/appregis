
// KONFIGURASI
const SPREADSHEET_ID = ""; // <-- WAJIB: MASUKKAN ID SPREADSHEET ANDA DI SINI
const FOLDER_NAME = "Konfrensi Wanita Bijak Indonesia - Bukti Bayar";

// Helper: Get Spreadsheet
function getDb() {
  if (!SPREADSHEET_ID) throw new Error("SPREADSHEET_ID belum diisi di Code.gs");
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// Helper: Response JSON
function responseJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// Helper: Handle CORS & Options
function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000); // Wait up to 10s

  try {
    const params = e.parameter;
    const action = params.action;
    
    // Parse body for POST if available
    let body = {};
    if (e.postData && e.postData.contents) {
      try {
        body = JSON.parse(e.postData.contents);
      } catch (err) {
        // body kosong
      }
    }

    if (action === "register") return registerUser(body);
    if (action === "ticket") return getTicket(params.id, params.token);
    if (action === "admin_checkin") return adminCheckin(body);
    if (action === "admin_meal") return adminMeal(body);
    if (action === "admin_lookup") return adminLookup(params.id, params.token);
    if (action === "admin_list") return adminList(params.search);
    
    return responseJSON({ status: "error", message: "Unknown action" });

  } catch (error) {
    return responseJSON({ status: "error", message: error.toString() });
  } finally {
    lock.releaseLock();
  }
}

// --- LOGIC: REGISTER ---
function registerUser(data) {
  const db = getDb();
  const regSheet = db.getSheetByName("Registrations");
  const coupSheet = db.getSheetByName("Coupons");
  
  // 1. Validasi Tanggal & Harga
  const now = new Date();
  const earlyBirdEnd = new Date("2026-05-31T23:59:59");
  const normalEnd = new Date("2026-08-05T23:59:59");
  
  if (now > normalEnd) {
    return responseJSON({ status: "error", message: "Pendaftaran sudah ditutup." });
  }

  let hargaTiket = 450000;
  if (now <= earlyBirdEnd) {
    hargaTiket = 300000;
  }

  // 2. Cek Quota
  const workshop = data.workshop;
  const quotaSheet = db.getSheetByName("Quota");
  const quotas = quotaSheet.getDataRange().getValues(); // [Workshop, Total]
  
  let limit = 0;
  for(let i=1; i<quotas.length; i++) {
    if(quotas[i][0] === workshop) limit = quotas[i][1];
  }

  // Hitung yang sudah daftar
  const registrations = regSheet.getDataRange().getValues();
  let count = 0;
  for(let i=1; i<registrations.length; i++) {
    if(registrations[i][6] === workshop) count++; // Col G is index 6
  }

  if (count >= limit) {
    return responseJSON({ status: "error", message: "Quota Workshop Penuh!" });
  }

  // 3. Upload File
  let fileUrl = "";
  if (data.fileBase64) {
    const folders = DriveApp.getFoldersByName(FOLDER_NAME);
    let folder;
    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder(FOLDER_NAME);
    }
    
    const decoded = Utilities.base64Decode(data.fileBase64.split(',')[1]);
    const blob = Utilities.newBlob(decoded, data.fileMimeType, "Proof_" + data.nama + "_" + Date.now());
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileUrl = file.getUrl();
  } else {
    return responseJSON({ status: "error", message: "Bukti pembayaran wajib diupload." });
  }

  // 4. Generate ID & Token
  const id = Utilities.getUuid();
  const token = Math.random().toString(36).substring(2, 15) + Math.random().toString(36).substring(2, 15);
  const nominalBayar = data.tipe_pembayaran === "DP" ? (hargaTiket * 0.5) : hargaTiket;

  // 5. Save to Registrations
  // Cols: id, token, nama, tgl_lahir, telp, area, workshop, harga, tipe, nominal, url, status_bayar, tgl_reg, status_masuk, checkin_at
  regSheet.appendRow([
    id, 
    token, 
    data.nama, 
    data.tanggal_lahir, 
    "'" + data.nomor_telp, // force string
    data.area,
    workshop,
    hargaTiket,
    data.tipe_pembayaran,
    nominalBayar,
    fileUrl,
    "Terkirim",
    new Date(),
    "Belum",
    ""
  ]);

  // 6. Init Coupons
  // Cols: reg_id, snack_noon, time, lunch, time, snack_night, time, dinner, time
  coupSheet.appendRow([id, false, "", false, "", false, "", false, ""]);

  const qrPayload = `REG:${id}:${token}`;

  return responseJSON({
    status: "success",
    data: {
      id: id,
      token: token,
      nama: data.nama,
      qr_payload: qrPayload,
      harga_tiket: hargaTiket,
      nominal_bayar: nominalBayar,
      tanggal_registrasi: new Date()
    }
  });
}

// --- LOGIC: GET TICKET ---
function getTicket(id, token) {
  const db = getDb();
  const sheet = db.getSheetByName("Registrations");
  const data = sheet.getDataRange().getValues();
  
  for(let i=1; i<data.length; i++) {
    if(data[i][0] == id && data[i][1] == token) {
      const row = data[i];
      return responseJSON({
        status: "success",
        data: {
          nama: row[2],
          nomor_telp: row[4],
          area: row[5],
          workshop: row[6],
          tipe_pembayaran: row[8],
          nominal_bayar: row[9],
          tanggal_registrasi: row[12],
          qr_payload: `REG:${id}:${token}`
        }
      });
    }
  }
  return responseJSON({ status: "error", message: "Tiket tidak ditemukan" });
}

// --- ADMIN: CHECKIN ---
function adminCheckin(body) {
  const { id, token } = body;
  const db = getDb();
  const sheet = db.getSheetByName("Registrations");
  const data = sheet.getDataRange().getValues();

  for(let i=1; i<data.length; i++) {
    if(data[i][0] == id && data[i][1] == token) {
      if(data[i][13] === "Sudah") {
         return responseJSON({ status: "error", message: "Peserta sudah check-in sebelumnya." });
      }
      
      // Update Status Masuk & Checkin Time
      sheet.getRange(i+1, 14).setValue("Sudah"); // Col N
      sheet.getRange(i+1, 15).setValue(new Date()); // Col O
      
      return responseJSON({ status: "success", message: "Check-in Berhasil!", nama: data[i][2] });
    }
  }
  return responseJSON({ status: "error", message: "Data tidak valid" });
}

// --- ADMIN: MEAL ---
function adminMeal(body) {
  const { id, token, item } = body; // item: snack_noon, lunch, snack_night, dinner
  const db = getDb();
  
  // Validasi user dulu
  const regSheet = db.getSheetByName("Registrations");
  const regData = regSheet.getDataRange().getValues();
  let valid = false;
  for(let i=1; i<regData.length; i++){
    if(regData[i][0] == id && regData[i][1] == token) {
      valid = true;
      break;
    }
  }
  if(!valid) return responseJSON({ status: "error", message: "QR Token Invalid" });

  const coupSheet = db.getSheetByName("Coupons");
  const coupData = coupSheet.getDataRange().getValues();
  
  // Mapping kolom
  // B=SnackNoon(1), C=Time(2), D=Lunch(3), E=Time(4), F=SnackNight(5), G=Time(6), H=Dinner(7), I=Time(8)
  const map = {
    "snack_noon": [2, 3],
    "lunch": [4, 5],
    "snack_night": [6, 7],
    "dinner": [8, 9]
  };
  
  const targetCols = map[item];
  if(!targetCols) return responseJSON({ status: "error", message: "Item tidak dikenal" });

  for(let i=1; i<coupData.length; i++) {
    if(coupData[i][0] == id) {
      if(coupData[i][targetCols[0]-1] === true) {
        return responseJSON({ status: "error", message: "Kupon ini sudah diambil!" });
      }
      
      coupSheet.getRange(i+1, targetCols[0]).setValue(true);
      coupSheet.getRange(i+1, targetCols[1]).setValue(new Date());
      
      return responseJSON({ status: "success", message: "Pengambilan Berhasil" });
    }
  }
  return responseJSON({ status: "error", message: "Data Kupon tidak ditemukan" });
}

// --- ADMIN: LOOKUP ---
function adminLookup(id, token) {
  const db = getDb();
  const regSheet = db.getSheetByName("Registrations");
  const regData = regSheet.getDataRange().getValues();
  
  let user = null;
  for(let i=1; i<regData.length; i++) {
    if(regData[i][0] == id && regData[i][1] == token) {
      user = {
        nama: regData[i][2],
        telp: regData[i][4],
        area: regData[i][5],
        workshop: regData[i][6],
        tipe_bayar: regData[i][8],
        nominal: regData[i][9],
        bukti_url: regData[i][10],
        status_bayar: regData[i][11],
        status_masuk: regData[i][13]
      };
      break;
    }
  }
  
  if(!user) return responseJSON({ status: "error", message: "User not found" });

  // Get Coupons
  const coupSheet = db.getSheetByName("Coupons");
  const coupData = coupSheet.getDataRange().getValues();
  let coupons = {};
  
  for(let i=1; i<coupData.length; i++) {
    if(coupData[i][0] == id) {
      coupons = {
        snack_noon: coupData[i][1],
        lunch: coupData[i][3],
        snack_night: coupData[i][5],
        dinner: coupData[i][7]
      };
      break;
    }
  }
  
  return responseJSON({ status: "success", data: { user, coupons } });
}

// --- ADMIN: LIST ---
function adminList(search) {
  const db = getDb();
  const regSheet = db.getSheetByName("Registrations");
  const regData = regSheet.getDataRange().getValues();
  
  // Join dengan coupons untuk status lengkap
  const coupSheet = db.getSheetByName("Coupons");
  const coupData = coupSheet.getDataRange().getValues();
  
  // Helper map coupon by ID
  let coupMap = {};
  for(let i=1; i<coupData.length; i++) {
    coupMap[coupData[i][0]] = {
      l: coupData[i][3],
      d: coupData[i][7],
      sn: coupData[i][1],
      sng: coupData[i][5]
    };
  }
  
  let result = [];
  const term = search ? search.toLowerCase() : "";
  
  for(let i=1; i<regData.length; i++) {
    const row = regData[i];
    const nama = String(row[2]).toLowerCase();
    
    if(term === "" || nama.includes(term)) {
      const cid = row[0];
      const c = coupMap[cid] || {l:false, d:false, sn:false, sng:false};
      
      result.push({
        nama: row[2],
        telp: row[4],
        area: row[5],
        workshop: row[6],
        tgl_reg: row[12],
        tipe_bayar: row[8],
        nominal: row[9],
        status_bayar: row[11],
        status_masuk: row[13],
        coupons: c
      });
    }
  }
  
  // Sort desc by date (assumption) - newest first
  result.reverse();
  
  return responseJSON({ status: "success", data: result });
}
