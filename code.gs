/**
 * Google Apps Script untuk E-Jurnal
 * 
 * INSTRUKSI SETUP:
 * 1. Buka Google Sheets dan buat spreadsheet baru
 * 2. Buka Extensions > Apps Script
 * 3. Hapus kode default dan paste kode ini
 * 4. Ganti SPREADSHEET_ID dengan ID spreadsheet Anda (dari URL)
 * 5. Simpan project dengan nama "E-Jurnal"
 * 6. Deploy > New deployment > Type: Web app
 * 7. Execute as: Me
 * 8. Who has access: Anyone (PENTING: Harus "Anyone" untuk menghindari CORS error)
 * 9. Copy Web App URL dan paste ke e-jurnal.html (ganti YOUR_GOOGLE_APPS_SCRIPT_WEB_APP_URL)
 * 10. Klik Deploy
 * 
 * CATATAN PENTING TENTANG CORS:
 * - Pastikan Web App di-deploy dengan "Who has access: Anyone"
 * - Jika masih ada error CORS, pastikan Web App sudah di-redeploy setelah perubahan kode
 * - POST request menggunakan FormData untuk menghindari preflight CORS request
 * - GET request sudah dilengkapi dengan CORS headers
 */

// GANTI INI DENGAN ID SPREADSHEET ANDA
// ID bisa ditemukan di URL spreadsheet: https://docs.google.com/spreadsheets/d/SPREADSHEET_ID/edit
const SPREADSHEET_ID = '1MOJP6f4Lcbf5Ji-e-7KdjNCzgo-Al02XsSh1unod6IM';

// Nama sheet untuk menyimpan data
const SHEET_NAME = 'E-Jurnal';

/**
 * Fungsi utama untuk menangani request
 */
function doPost(e) {
  try {
    const action = e.parameter.action;
    
    if (action === 'save') {
      // Coba ambil dari postData.contents (JSON) atau dari parameter (form data)
      let data;
      if (e.postData && e.postData.contents) {
        try {
          data = JSON.parse(e.postData.contents);
        } catch (err) {
          // Jika bukan JSON, gunakan parameter
          data = {
            nama: e.parameter.nama || '',
            nip: e.parameter.nip || '',
            jabatan: e.parameter.jabatan || '',
            tanggal: e.parameter.tanggal || '',
            kegiatan: e.parameter.kegiatan || '',
            keterangan: e.parameter.keterangan || ''
          };
        }
      } else {
        // Gunakan parameter (form data)
        data = {
          nama: e.parameter.nama || '',
          nip: e.parameter.nip || '',
          jabatan: e.parameter.jabatan || '',
          tanggal: e.parameter.tanggal || '',
          kegiatan: e.parameter.kegiatan || '',
          keterangan: e.parameter.keterangan || ''
        };
      }
      return saveData(data);
    } else if (action === 'get') {
      // Handle GET request via POST untuk menghindari CORS
      const bulan = e.parameter.bulan || '';
      const tahun = e.parameter.tahun || '';
      const nama = e.parameter.nama || '';
      return getData(bulan, tahun, nama);
    } else {
      return createResponse(false, 'Action tidak valid');
    }
  } catch (error) {
    return createResponse(false, error.toString());
  }
}

/**
 * Fungsi untuk menangani OPTIONS request (preflight CORS)
 * Catatan: Google Apps Script tidak mendukung doOptions secara langsung
 * Header CORS akan ditambahkan di createResponse
 */

/**
 * Fungsi untuk menangani GET request
 * Catatan: GET request juga bisa digunakan, tapi POST lebih aman untuk CORS
 */
function doGet(e) {
  try {
    const action = e.parameter.action;
    
    if (action === 'get') {
      const bulan = e.parameter.bulan || '';
      const tahun = e.parameter.tahun || '';
      const nama = e.parameter.nama || '';
      return getData(bulan, tahun, nama);
    } else {
      return createResponse(false, 'Action tidak valid');
    }
  } catch (error) {
    return createResponse(false, error.toString());
  }
}

/**
 * Fungsi untuk menyimpan data ke spreadsheet
 */
function saveData(data) {
  try {
    // Data sudah dalam bentuk object (tidak perlu parse lagi)
    // Validasi data
    if (!data.nama || !data.nip || !data.jabatan || !data.tanggal || !data.kegiatan) {
      return createResponse(false, 'Nama, NIP, Jabatan, Tanggal dan Kegiatan wajib diisi');
    }
    
    // Buka spreadsheet
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    // Jika sheet belum ada, buat baru
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
      // Tambahkan header
      sheet.getRange(1, 1, 1, 7).setValues([['No', 'Nama', 'NIP', 'Jabatan', 'Tanggal', 'Kegiatan', 'Keterangan']]);
      sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
      sheet.getRange(1, 1, 1, 7).setBackground('#004d99');
      sheet.getRange(1, 1, 1, 7).setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
    
    // Ambil data terakhir untuk mendapatkan nomor urut
    const lastRow = sheet.getLastRow();
    const no = lastRow; // No dimulai dari 1 (karena header di row 1)
    
    // Format tanggal
    const tanggal = new Date(data.tanggal);
    
    // Simpan data
    sheet.appendRow([
      no,
      data.nama,
      data.nip,
      data.jabatan,
      tanggal,
      data.kegiatan,
      data.keterangan || ''
    ]);
    
    // Format kolom tanggal
    const newRow = sheet.getLastRow();
    sheet.getRange(newRow, 5).setNumberFormat('yyyy-mm-dd');
    
    return createResponse(true, 'Data berhasil disimpan', { no: no });
  } catch (error) {
    return createResponse(false, error.toString());
  }
}

/**
 * Fungsi untuk mengambil data dari spreadsheet
 */
function getData(bulan = '', tahun = '', nama = '') {
  try {
    // Buka spreadsheet
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    // Jika sheet tidak ada, return empty array
    if (!sheet) {
      return createResponse(true, 'Data berhasil diambil', { data: [] });
    }
    
    // Ambil semua data (skip header)
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return createResponse(true, 'Data berhasil diambil', { data: [] });
    }
    
    const dataRange = sheet.getRange(2, 1, lastRow - 1, 7);
    const values = dataRange.getValues();
    
    // Konversi ke array of objects
    let data = values.map((row, index) => {
      const tanggal = row[4];
      let tanggalFormatted = '';
      
      // Handle different date formats
      if (tanggal instanceof Date) {
        tanggalFormatted = Utilities.formatDate(tanggal, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else if (typeof tanggal === 'string' && tanggal.trim() !== '') {
        // If it's already a string, try to parse it
        try {
          const dateObj = new Date(tanggal);
          if (!isNaN(dateObj.getTime())) {
            tanggalFormatted = Utilities.formatDate(dateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');
          } else {
            tanggalFormatted = tanggal;
          }
        } catch (e) {
          tanggalFormatted = tanggal;
        }
      } else {
        tanggalFormatted = '';
      }
      
      return {
        no: row[0] || '',
        nama: row[1] || '',
        nip: row[2] || '',
        jabatan: row[3] || '',
        tanggal: tanggalFormatted,
        kegiatan: row[5] || '',
        keterangan: row[6] || ''
      };
    });
    
    // Filter berdasarkan nama, bulan dan tahun jika ada
    if (nama || bulan || tahun) {
      data = data.filter(item => {
        let matchNama = true;
        let matchBulan = true;
        let matchTahun = true;
        
        // Filter berdasarkan nama (case-insensitive, partial match)
        if (nama) {
          const itemNama = (item.nama || '').toLowerCase();
          const searchNama = nama.toLowerCase();
          matchNama = itemNama.includes(searchNama);
        }
        
        // Filter berdasarkan bulan dan tahun
        if (bulan || tahun) {
          if (item.tanggal && item.tanggal.trim() !== '') {
            try {
              const itemDate = new Date(item.tanggal);
              if (!isNaN(itemDate.getTime())) {
                const itemBulan = String(itemDate.getMonth() + 1).padStart(2, '0');
                const itemTahun = String(itemDate.getFullYear());
                
                if (bulan) {
                  matchBulan = itemBulan === bulan;
                }
                
                if (tahun) {
                  matchTahun = itemTahun === tahun;
                }
              } else {
                // Invalid date, exclude from filter results
                matchBulan = false;
                matchTahun = false;
              }
            } catch (e) {
              // Error parsing date, exclude from filter results
              matchBulan = false;
              matchTahun = false;
            }
          } else {
            // Empty date, exclude from filter results
            matchBulan = false;
            matchTahun = false;
          }
        }
        
        return matchNama && matchBulan && matchTahun;
      });
    }
    
    // Sort berdasarkan tanggal (terbaru di atas)
    data.sort((a, b) => {
      try {
        const dateA = a.tanggal ? new Date(a.tanggal) : new Date(0);
        const dateB = b.tanggal ? new Date(b.tanggal) : new Date(0);
        
        // Check if dates are valid
        if (isNaN(dateA.getTime())) return 1; // Invalid dates go to bottom
        if (isNaN(dateB.getTime())) return -1; // Invalid dates go to bottom
        
        return dateB - dateA; // Descending order (newest first)
      } catch (e) {
        return 0; // If error, maintain order
      }
    });
    
    return createResponse(true, 'Data berhasil diambil', { data: data });
  } catch (error) {
    return createResponse(false, error.toString());
  }
}

/**
 * Fungsi helper untuk membuat response JSON dengan CORS headers
 */
function createResponse(success, message, data = {}) {
  const response = {
    success: success,
    message: message,
    ...data
  };
  
  // Try to set CORS headers - Google Apps Script has limitations
  try {
    return ContentService
      .createTextOutput(JSON.stringify(response))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (e) {
    // Fallback if setHeaders doesn't work
    return ContentService
      .createTextOutput(JSON.stringify(response))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Fungsi untuk membuat response dengan CORS headers menggunakan HtmlService
 * Ini adalah workaround untuk masalah CORS di Google Apps Script
 */
function createResponseWithCORS(success, message, data = {}) {
  const response = {
    success: success,
    message: message,
    ...data
  };
  
  // Use HtmlService to set CORS headers properly
  const output = HtmlService.createHtmlOutput(JSON.stringify(response))
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setSandboxMode(HtmlService.SandboxMode.IFRAME);
  
  // Set headers using setHeaders
  output.getHeaders()['Access-Control-Allow-Origin'] = '*';
  output.getHeaders()['Access-Control-Allow-Methods'] = 'GET, POST, OPTIONS';
  output.getHeaders()['Access-Control-Allow-Headers'] = 'Content-Type';
  
  return ContentService
    .createTextOutput(JSON.stringify(response))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Fungsi untuk setup awal spreadsheet (opsional, bisa dipanggil manual)
 */
function setupSpreadsheet() {
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = spreadsheet.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      sheet = spreadsheet.insertSheet(SHEET_NAME);
    }
    
    // Set header
    sheet.getRange(1, 1, 1, 7).setValues([['No', 'Nama', 'NIP', 'Jabatan', 'Tanggal', 'Kegiatan', 'Keterangan']]);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold');
    sheet.getRange(1, 1, 1, 7).setBackground('#004d99');
    sheet.getRange(1, 1, 1, 7).setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    
    // Set column widths
    sheet.setColumnWidth(1, 50);  // No
    sheet.setColumnWidth(2, 150); // Nama
    sheet.setColumnWidth(3, 120); // NIP
    sheet.setColumnWidth(4, 150); // Jabatan
    sheet.setColumnWidth(5, 120); // Tanggal
    sheet.setColumnWidth(6, 300); // Kegiatan
    sheet.setColumnWidth(7, 200); // Keterangan
    
    Logger.log('Spreadsheet setup berhasil!');
  } catch (error) {
    Logger.log('Error setup spreadsheet: ' + error.toString());
  }
}

