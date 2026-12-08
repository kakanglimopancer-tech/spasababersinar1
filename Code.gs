/**
 * 1. INITIALIZATION & SETUP
 */
const SHEET_NAME = 'SIM_BK_DATA'; // ID of the spreadsheet, but we'll use active spreadsheet

// Serve the HTML file
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Sistem Bimbingan & Konseling')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Automatically setup the database (Sheets & Headers) on first run
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const tables = {
    'Pembimbing': ['ID', 'Nama Lengkap', 'NIP', 'No HP'],
    'Kelas': ['ID', 'Nama Kelas', 'Wali Kelas'],
    'Siswa': ['ID', 'NIS', 'Nama Siswa', 'Jenis Kelamin', 'ID Kelas', 'Nama Orang Tua', 'No HP Ortu', 'Alamat'],
    // Menambahkan 'Nomor Surat' pada skema Panggilan
    'Panggilan': ['ID', 'Nomor Surat', 'Tanggal Panggilan', 'ID Siswa', 'Tanggal Menghadap', 'Waktu', 'Keperluan', 'Status', 'ID Pembimbing'],
    'Bimbingan': ['ID', 'Tanggal', 'ID Siswa', 'Jenis Bimbingan', 'Permasalahan', 'Tindak Lanjut', 'Hasil', 'ID Pembimbing'],
    'Pengaturan': ['Key', 'Value']
  };

  for (let sheetName in tables) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(tables[sheetName]);
      // Styling header
      sheet.getRange(1, 1, 1, tables[sheetName].length)
           .setFontWeight('bold')
           .setBackground('#f3f4f6');
      sheet.setFrozenRows(1);
    }
  }

  // Set default settings if empty
  const settingsSheet = ss.getSheetByName('Pengaturan');
  if (settingsSheet.getLastRow() <= 1) {
    const defaultSettings = [
      ['KopInstansi', 'PEMERINTAH PROVINSI DINAS PENDIDIKAN\nSMA NEGERI CONTOH'],
      ['KopAlamat', 'Jl. Pendidikan No. 1, Telp. (021) 123456, Website: www.smancontoh.sch.id'],
      ['IsiSurat', 'Mengharap kehadiran Bapak/Ibu Orang Tua/Wali Murid dari siswa tersebut di atas untuk hadir ke sekolah guna membicarakan perkembangan akademik dan karakter putra/putri Bapak/Ibu.'],
      ['TtdJabatan', 'Kepala Sekolah'],
      ['TtdNama', 'Dr. Budi Santoso, M.Pd'],
      ['TtdNIP', 'NIP. 19800101 200501 1 001']
    ];
    
    defaultSettings.forEach(setting => {
      settingsSheet.appendRow(setting);
    });
  }
  
  return "Setup Berhasil! Silakan refresh halaman.";
}

/**
 * 2. GENERIC CRUD OPERATIONS
 */
 
// FIX: Format Tanggal (Date Object Serialization Bug)
function getSheetData(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return []; // Only headers or empty
  
  const headers = data[0];
  const rows = data.slice(1);
  
  return rows.map(row => {
    let obj = {};
    headers.forEach((header, index) => {
      let cellValue = row[index];
      
      // Mengatasi error saat GAS mengirim Date object ke frontend
      if (cellValue instanceof Date) {
        if (header === 'Waktu') {
          // Format ke HH:mm untuk input type="time"
          let h = String(cellValue.getHours()).padStart(2, '0');
          let m = String(cellValue.getMinutes()).padStart(2, '0');
          cellValue = h + ':' + m;
        } else {
          // Format ke YYYY-MM-DD untuk input type="date"
          let month = String(cellValue.getMonth() + 1).padStart(2, '0');
          let day = String(cellValue.getDate()).padStart(2, '0');
          let year = cellValue.getFullYear();
          cellValue = year + '-' + month + '-' + day;
        }
      }
      
      obj[header] = cellValue;
    });
    return obj;
  });
}

function generateId() {
  return 'ID_' + new Date().getTime();
}

function addData(sheetName, record) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    record['ID'] = generateId(); // Assign new ID
    
    const newRow = headers.map(header => record[header] !== undefined ? record[header] : '');
    sheet.appendRow(newRow);
    
    return { success: true, message: 'Data berhasil ditambahkan', data: record };
  } catch(e) {
    return { success: false, message: 'Gagal menambah data: ' + e.message };
  }
}

function updateData(sheetName, id, record) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) { // ID is always in column A (index 0)
        const rowIndex = i + 1;
        const updatedRow = headers.map(header => {
           return record[header] !== undefined ? record[header] : data[i][headers.indexOf(header)];
        });
        sheet.getRange(rowIndex, 1, 1, updatedRow.length).setValues([updatedRow]);
        return { success: true, message: 'Data berhasil diperbarui' };
      }
    }
    return { success: false, message: 'Data (ID) tidak ditemukan' };
  } catch(e) {
    return { success: false, message: 'Gagal memperbarui data: ' + e.message };
  }
}

function deleteData(sheetName, id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        sheet.deleteRow(i + 1);
        return { success: true, message: 'Data berhasil dihapus' };
      }
    }
    return { success: false, message: 'Data tidak ditemukan' };
  } catch (e) {
    return { success: false, message: 'Gagal menghapus data: ' + e.message };
  }
}

/**
 * 3. SPECIFIC DATA FETCHING (Relationships)
 */

function getDashboardStats() {
  return {
    totalSiswa: getSheetData('Siswa').length,
    totalBimbingan: getSheetData('Bimbingan').length,
    totalPanggilan: getSheetData('Panggilan').length,
    totalPembimbing: getSheetData('Pembimbing').length,
    totalKelas: getSheetData('Kelas').length
  };
}

function getSettings() {
   const data = getSheetData('Pengaturan');
   let settings = {};
   data.forEach(item => {
     settings[item.Key] = item.Value;
   });
   return settings;
}

function saveSettings(settingsObj) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Pengaturan');
    
    if (sheet.getLastRow() > 1) {
       sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).clearContent();
    }
    
    let row = 2;
    for (let key in settingsObj) {
      sheet.getRange(row, 1).setValue(key);
      sheet.getRange(row, 2).setValue(settingsObj[key]);
      row++;
    }
    return { success: true, message: 'Pengaturan format surat berhasil disimpan' };
  } catch(e) {
    return { success: false, message: 'Gagal menyimpan pengaturan: ' + e.message };
  }
}

// Untuk Initial Load (Hanya Master Data)
function getMasterData() {
  return {
    pembimbing: getSheetData('Pembimbing'),
    kelas: getSheetData('Kelas'),
    siswa: getSheetData('Siswa'),
    settings: getSettings()
  };
}

// Untuk Laporan Terpadu
function getLaporanData() {
  return {
    bimbingan: getSheetData('Bimbingan'),
    panggilan: getSheetData('Panggilan')
  };
}
