// Konfigurasi
const SHEET_NAME = "SILSILAH BANI JARI";
const DRIVE_FOLDER_NAME = "Foto_Silsilah_Keluarga"; // Folder untuk menyimpan foto

/**
 * 1. HTTP GET HANDLER
 * Melayani file HTML ke browser
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Silsilah Keluarga PRO')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setFaviconUrl('https://png.pngtree.com/png-clipart/20221224/original/pngtree-family-tree-genealogy-members-png-image_8803776.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * 2. MENU ADMIN & SETUP
 * Menambahkan menu khusus di Spreadsheet
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Admin Silsilah')
    .addItem('⚡ Reset & Isi Data Sampel (10 Gen + Foto Support)', 'initializeSheets')
    .addToUi();
}

/**
 * HELPER: Dapatkan atau Buat Folder di Google Drive
 */
function getDriveFolder() {
  const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  } else {
    return DriveApp.createFolder(DRIVE_FOLDER_NAME);
  }
}

/**
 * UPLOAD FILE KE GOOGLE DRIVE
 * Mengubah base64 string menjadi file gambar
 */
function uploadPhoto(data) {
  try {
    const folder = getDriveFolder();
    // Decode Base64
    const contentType = data.substring(5, data.indexOf(';'));
    const bytes = Utilities.base64Decode(data.substring(data.indexOf(',') + 1));
    const blob = Utilities.newBlob(bytes, contentType, "foto_" + Utilities.getUuid());
    
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // Return URL yang bisa diakses langsung (thumbnail/view mode)
    return "https://drive.google.com/uc?export=view&id=" + file.getId();
  } catch (e) {
    throw new Error("Gagal upload foto: " + e.toString());
  }
}

/**
 * FUNGSI SETUP: Membuat Sheet dan Mengisi Data Dummy 10 Generasi
 * PERINGATAN: Ini akan menghapus data lama di sheet 'Data Silsilah'
 */
function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Cek jika sheet sudah ada, hapus untuk reset
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (sheet) {
    ss.deleteSheet(sheet);
  }
  
  // 2. Buat Sheet Baru
  sheet = ss.insertSheet(SHEET_NAME);
  
  // 3. Buat Header (UPDATE: Tambah Kolom Foto URL di Index 9)
  const headers = [
    "ID",             // 0
    "Timestamp",      // 1
    "Generasi",       // 2
    "Parent ID",      // 3
    "Nama",           // 4
    "Status",         // 5
    "Pasangan",       // 6
    "Gender",         // 7
    "Anak",           // 8
    "Foto URL",       // 9 (BARU)
    "Alamat",         // 10
    "No HP",          // 11
    "Tgl Meninggal"   // 12
  ];

  // Styling Header
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers]);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#4f46e5");
  headerRange.setFontColor("#ffffff");
  headerRange.setHorizontalAlignment("center");
  sheet.setFrozenRows(1);
  
  // 4. GENERATE DATA SAMPEL (10 GENERASI)
  const timestamp = new Date();
  const dummyData = [];

  // Helper: buat tanggal meninggal acak realistis berdasarkan generasi
  function makeTglMeninggal(gen) {
    // Gen 1 wafat ~1920-1940, setiap generasi +20-30 tahun
    const baseYear = 1920 + (gen - 1) * 25;
    const year  = baseYear + Math.floor(Math.random() * 10);
    const month = String(Math.floor(Math.random() * 12) + 1).padStart(2, '0');
    const day   = String(Math.floor(Math.random() * 28) + 1).padStart(2, '0');
    return `${year}-${month}-${day}`;
  }
  
  // A. Buat ROOT (Generasi 1)
  const rootId = Utilities.getUuid();
  dummyData.push([
    rootId,
    timestamp,
    "Generasi 1",
    "ROOT",
    "Leluhur Agung (Gen 1)",
    "Almarhum",
    "Istri Leluhur",
    "L",
    "-",
    "",  // Foto URL kosong
    "",  // Alamat kosong
    "",  // No HP kosong
    makeTglMeninggal(1)
  ]);

  // B. Loop Generasi 2 sampai 10
  let currentParentId = rootId; 

  for (let gen = 2; gen <= 10; gen++) {
    const genString = `Generasi ${gen}`;
    const status = gen < 8 ? "Almarhum" : "Hidup"; 
    const tglMeninggal = status === "Almarhum" ? makeTglMeninggal(gen) : "";
    
    // 1. Buat "Pewaris Utama"
    const heirId = Utilities.getUuid();
    const heirGender = gen % 2 === 0 ? "L" : "P";
    const heirName = `Pewaris Utama Gen ${gen}`;
    const pasangan = status === "Hidup" ? `Pasangan Gen ${gen}` : "-";
    
    dummyData.push([
      heirId,
      timestamp,
      genString,
      currentParentId,
      heirName,
      status,
      pasangan,
      heirGender,
      "-",
      "",  // Foto URL kosong
      "",  // Alamat kosong
      "",  // No HP kosong
      tglMeninggal
    ]);

    // 2. Buat Saudara/Sibling
    for (let i = 1; i <= 2; i++) {
      const sibId = Utilities.getUuid();
      const sibGender = i === 1 ? "P" : "L";
      dummyData.push([
        sibId,
        timestamp,
        genString,
        currentParentId,
        `Saudara Gen ${gen}.${i}`,
        status,
        "-",
        sibGender,
        "-",
        "",  // Foto URL kosong
        "",  // Alamat kosong
        "",  // No HP kosong
        tglMeninggal
      ]);
    }

    currentParentId = heirId;
  }

  // 5. Masukkan Data ke Sheet
  if (dummyData.length > 0) {
    sheet.getRange(2, 1, dummyData.length, headers.length).setValues(dummyData);
  }
  
  // 6. Auto Resize Kolom
  sheet.autoResizeColumns(1, headers.length);
  
  // 7. Beri notifikasi
  SpreadsheetApp.getUi().alert(
    "✅ Berhasil!", 
    "Database direset dengan struktur Foto Support & Sampel 10 Generasi.", 
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 3. HELPER FUNCTION
 */
function checkSpreadsheetAccess() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) { initializeSheets(); }
  return true;
}

/**
 * 4. DASHBOARD STATS
 */
function getDashboardStats() {
  checkSpreadsheetAccess();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    return { generation: 0, parents: 0, members: 0, children: 0 };
  }
  
  const rows = data.slice(1);
  
  const generations = new Set(rows.map(r => r[2]).filter(String));
  const parents = new Set(rows.map(r => r[3]).filter(p => p && p !== "ROOT"));
  const members = rows.length;
  
  let totalChildren = 0;
  rows.forEach(r => {
    const anakCell = r[8];
    if (anakCell && anakCell !== "-") {
      const childList = anakCell.toString().split(",");
      totalChildren += childList.length;
    }
  });

  return {
    generation: generations.size,
    parents: parents.size,
    members: members,
    children: totalChildren
  };
}

/**
 * 5. FORM HELPERS
 */
function getGenerasiList() {
  const list = [];
  for (let i = 1; i <= 10; i++) {
    list.push(`Generasi ${i}`);
  }
  return list;
}

function getParentsList(selectedGen) {
  checkSpreadsheetAccess();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) return [];

  const currentGenNum = parseInt(selectedGen.replace(/\D/g, ''));
  if (currentGenNum === 1) {
    return [{id: "ROOT", name: "- (Akar / Leluhur Utama)"}];
  }

  const targetGenNum = currentGenNum - 1;
  const targetGenString = `Generasi ${targetGenNum}`;
  
  const parents = data.slice(1)
    .filter(row => row[2] === targetGenString)
    .map(row => ({
      id: row[0],
      name: row[4]
    }));
    
  return parents.length > 0 ? parents : [{id: "", name: "Data orang tua belum ada"}];
}

/**
 * 6. PROCESS FORM (CREATE & UPDATE WITH PHOTO)
 */
function processForm(formData, token) {
  try {
    // Cek session & permission
    const session = validateSession(token);
    if (!session) return { success: false, message: 'Session tidak valid. Silakan login ulang.' };

    const isEditMode = formData.id && formData.id.length > 0;

    // User hanya boleh edit (bukan create baru), dan hanya di generasinya
    if (session.role === 'user') {
      if (!isEditMode) return { success: false, message: 'Akses ditolak. User tidak bisa menambah data baru.' };
      if (formData.generasi !== session.generasi) {
        return { success: false, message: `Akses ditolak. Anda hanya bisa mengedit data ${session.generasi}.` };
      }
    }
    checkSpreadsheetAccess();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    // 1. Format Anak
    let anakString = "-";
    if (formData.anak && Array.isArray(formData.anak) && formData.anak.length > 0) {
      anakString = formData.anak.map(a => a.nama).join(", ");
    }

    // 2. Handle Foto
    let finalPhotoUrl = formData.oldPhotoUrl || "";
    if (formData.newPhotoData && formData.newPhotoData.startsWith("data:")) {
      finalPhotoUrl = uploadPhoto(formData.newPhotoData);
    }

    // 3. Tentukan ID
    const finalId = isEditMode ? formData.id : Utilities.getUuid();

    // 4. Susun Baris Data (Sesuai urutan header)
    const rowData = [
      finalId,                        // 0: UUID
      new Date(),                     // 1: Timestamp
      formData.generasi,              // 2: Generasi
      formData.parentId,              // 3: Parent ID
      formData.nama,                  // 4: Nama
      formData.status,                // 5: Status
      formData.pasangan || "-",       // 6: Pasangan
      formData.gender,                // 7: Gender
      anakString,                     // 8: Anak
      finalPhotoUrl,                   // 9: Foto URL
      formData.alamat || "",           // 10: Alamat
      formData.noHp ? "'" + formData.noHp : "",  // 11: No HP
      formData.tglMeninggal || ""                 // 12: Tgl Meninggal
    ];

    if (isEditMode) {
      // --- UPDATE ---
      let found = false;
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] == finalId) {
          sheet.getRange(i + 1, 1, 1, rowData.length).setValues([rowData]);
          found = true;
          break;
        }
      }
      if (!found) return { success: false, message: "Error: Data ID tidak ditemukan." };
      return { success: true, message: "Data berhasil diperbarui!" };

} else {
      // --- CREATE ---
      sheet.appendRow(rowData);

      // === OTOMATIS BUAT BARIS UNTUK SETIAP ANAK ===
      if (formData.anak && Array.isArray(formData.anak) && formData.anak.length > 0) {
        const currentGenNum = parseInt(formData.generasi.replace(/\D/g, ''));
        const childGenNum = currentGenNum + 1;
        const childGenString = "Generasi " + childGenNum;

        formData.anak.forEach(function(anakData) {
          if (anakData.nama && anakData.nama.trim()) {
            const childRow = [
              Utilities.getUuid(),      // 0: ID unik
              new Date(),               // 1: Timestamp
              childGenString,           // 2: Generasi anak (otomatis +1 dari orang tua)
              finalId,                  // 3: Parent ID = ID orang tua
              anakData.nama.trim(),     // 4: Nama anak
              "Hidup",                  // 5: Status default
              "-",                      // 6: Pasangan
              "",                       // 7: Gender (kosong, bisa diedit nanti)
              "-",                      // 8: Anak
              "",                       // 9: Foto URL
              "",                       // 10: Alamat
              "",                       // 11: No HP
              ""                        // 12: Tgl Meninggal
            ];
            sheet.appendRow(childRow);
          }
        });
      }
      // ==============================================

      return { success: true, message: "Data berhasil disimpan!" };
    }

  } catch (e) {
    return { success: false, message: "Error: " + e.toString() };
  }
}

/**
 * HELPER: Format tanggal meninggal ke string yyyy-MM-dd
 * Google Sheets menyimpan tanggal sebagai Date object, bukan string
 */
function formatTglMeninggal(val) {
  if (!val || val === "") return "";
  try {
    const d = (val instanceof Date) ? val : new Date(val);
    if (isNaN(d.getTime())) return "";
    return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
  } catch(e) {
    return "";
  }
}

/**
 * 7. GET MEMBER BY ID (UPDATE WITH PHOTO)
 */
function getMemberById(id) {
  checkSpreadsheetAccess();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == id) {
      const r = data[i];
      return {
        id: r[0],
        generasi: r[2],
        parentId: r[3],
        nama: r[4],
        status: r[5],
        pasangan: r[6],
        gender: r[7],
        anak: r[8],
        foto: r[9],   // Return URL Foto
        alamat: r[10] || "",
        noHp: r[11] || "",
        tglMeninggal: formatTglMeninggal(r[12])
      };
    }
  }
  return null;
}

/**
 * 8. DELETE MEMBER
 */
function deleteMember(id, token) {
  try {
    const session = validateSession(token);
    if (!session) return { success: false, message: "Session tidak valid. Silakan login ulang." };

    checkSpreadsheetAccess();
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == id) {
        // Cek permission user
        if (session.role === 'user' && data[i][2] !== session.generasi) {
          return { success: false, message: `Akses ditolak. Anda hanya bisa menghapus data ${session.generasi}.` };
        }
        sheet.deleteRow(i + 1);
        return { success: true, message: "Data berhasil dihapus." };
      }
    }
    return { success: false, message: "Data tidak ditemukan." };
  } catch (e) {
    return { success: false, message: "Error: " + e.toString() };
  }
}

/**
 * 9. VISUAL TREE DATA GENERATOR (UPDATE WITH PHOTO)
 */
function getFamilyTreeData() {
  checkSpreadsheetAccess();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) return null;

  const rows = data.slice(1);
  const nodes = [];
  const nodeMap = {};

  // A. Buat nodes
  rows.forEach(r => {
    const node = {
      id: r[0],
      name: r[4],
      generation: r[2],
      parentId: r[3],
      status: r[5],
      pasangan: r[6],
      gender: r[7],
      foto: r[9], // Masukkan foto ke node D3
      alamat: r[10] || "",
      noHp: r[11] || "",
      tglMeninggal: formatTglMeninggal(r[12]),
      children: []
    };
    nodes.push(node);
    if (node.id) {
      nodeMap[node.id] = node;
    }
  });

  // B. Bangun Relasi
  const rootNodes = [];
  nodes.forEach(node => {
    if (node.parentId === "ROOT" || !node.parentId || !nodeMap[node.parentId]) {
      rootNodes.push(node);
    } else {
      const parentNode = nodeMap[node.parentId];
      if (parentNode) {
        parentNode.children.push(node);
      }
    }
  });

  if (rootNodes.length === 0) return null;
  
  if (rootNodes.length === 1) {
    return rootNodes[0];
  }

  // Dummy Root jika multiple roots
  return {
    name: "Keluarga Besar",
    status: "Root",
    gender: "L",
    pasangan: "",
    children: rootNodes
  };
}

/**
 * 10. GET SEARCH INDEX
 * Mengambil daftar ringkas untuk fitur pencarian (Auto-complete)
 */
function getSearchIndex() {
  checkSpreadsheetAccess();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) return [];

  // Map data ke object ringan
  // Kolom: 0=ID, 2=Gen, 4=Nama, 9=Foto
  return data.slice(1).map(row => ({
    id: row[0],
    name: row[4],
    gen: row[2],
    foto: row[9] ? row[9] : null // Sertakan URL foto jika ada untuk thumbnail di search
  }));
}

/**
 * CEK PASSWORD & BUAT SESSION TOKEN
 * role: 'admin' | 'user'
 * generasi: string (hanya untuk role 'user')
 *
 * Admin dan User menggunakan PASSWORD yang SAMA (APP_PASSWORD).
 * Hanya Admin yang bisa mengubah password tersebut.
 */
function checkPassword(inputPassword, role, generasi) {
  const props = PropertiesService.getScriptProperties();

  // Satu password berlaku untuk semua role
  if (!props.getProperty('APP_PASSWORD')) {
    props.setProperty('APP_PASSWORD', 'keluarga123');
  }
  const savedPassword = props.getProperty('APP_PASSWORD');

  if (inputPassword !== savedPassword) return { valid: false };

  if (role === 'admin') {
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put(
      'SESSION_' + token,
      JSON.stringify({ role: 'admin', generasi: '' }),
      1800
    );
    return { valid: true, token: token, role: 'admin', generasi: '' };

  } else {
    // User wajib memilih generasi saat login
    if (!generasi) return { valid: false };
    const token = Utilities.getUuid();
    CacheService.getScriptCache().put(
      'SESSION_' + token,
      JSON.stringify({ role: 'user', generasi: generasi }),
      1800
    );
    return { valid: true, token: token, role: 'user', generasi: generasi };
  }
}

/**
 * VALIDASI TOKEN SESSION
 * Return object {role, generasi} jika valid, null jika tidak
 */
function validateSession(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const val = cache.get('SESSION_' + token);
  
  if (val) {
    // Perpanjang session 30 menit
    cache.put('SESSION_' + token, val, 1800);
    return JSON.parse(val); // { role: 'admin'|'user', generasi: string }
  }
  return null;
}

/**
 * LOGOUT — Hapus token dari Cache
 */
function logout(token) {
  if (token) {
    CacheService.getScriptCache().remove('SESSION_' + token);
  }
  return true;
}

/**
 * GANTI PASSWORD (hanya admin)
 * Password ini berlaku untuk semua pengguna (admin & user).
 */
function changePassword(token, oldPassword, newPassword) {
  const session = validateSession(token);
  if (!session || session.role !== 'admin') {
    return { success: false, message: 'Akses ditolak. Hanya admin yang bisa mengganti password.' };
  }
  
  const props = PropertiesService.getScriptProperties();
  const savedPassword = props.getProperty('APP_PASSWORD') || 'keluarga123';
  
  if (oldPassword !== savedPassword) {
    return { success: false, message: 'Password lama salah.' };
  }
  if (!newPassword || newPassword.length < 6) {
    return { success: false, message: 'Password baru minimal 6 karakter.' };
  }
  
  props.setProperty('APP_PASSWORD', newPassword);
  return { success: true, message: 'Password berhasil diubah! Berlaku untuk semua pengguna.' };
}

function resetPassword() {
  PropertiesService.getScriptProperties().setProperty('APP_PASSWORD', 'keluarga123');
  Logger.log('Password berhasil direset ke: keluarga123');
}