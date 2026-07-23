/**
 * SIJF MANGGARAI - Code.gs (FINAL - VERIFIED)
 */

var COL_USER = { 
  UNIT: 0, 
  USERNAME: 1, 
  PASSWORD: 2, 
  ROLE: 3 
};

var COL_USULAN = {
  TIMESTAMP: 0, 
  UNIT: 1, 
  NAMA: 2, 
  NIP: 3, 
  PANGKAT: 4, 
  JABATAN: 5,
  KATEGORI: 6, 
  JENJANG: 7, 
  JENIS: 8,
  USULAN_URL: 9, 
  REKOMENDASI_URL: 10, 
  SPTJM_URL: 11, 
  SERKOM_URL: 12, 
  PETA_URL: 13,
  STATUS: 14, 
  CATATAN: 15, 
  RECEIPT: 16, 
  TANGGAL_VERIFIKASI: 17
};

function sanitizeName(name) {
  if (!name) return '';
  var s = name.toString().trim().replace(/[\\\/\:\*\?\"\<\>\|]/g, '_');
  return s.length > 120 ? s.substring(0, 120) : s;
}

function bytesToHex(bytes) {
  if (!bytes || !Array.isArray(bytes)) return '';
  return bytes.map(b => ((b < 0 ? b + 256 : b).toString(16)).padStart(2, '0')).join('');
}

function hashStringSHA256(str) {
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str || '');
  return bytesToHex(raw);
}

function setupScriptProperties() {
  var props = PropertiesService.getScriptProperties();
  props.setProperty('PARENT_FOLDER_ID', '1vo3Szy1v_dgHgMCzFPsgh1aLs5JnuGY8');
  props.setProperty('ADMIN_USER', 'bkpsdmd');
  props.setProperty('ADMIN_PASS_HASH', hashStringSHA256('pengadaan2026'));
  return { success: true };
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('SIJF MANGGARAI')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function checkLogin(username, password) {
  if (!username || !password) return { success: false };
  
  var props = PropertiesService.getScriptProperties();
  var adminUser = props.getProperty('ADMIN_USER');
  var adminHash = props.getProperty('ADMIN_PASS_HASH');
  
  if (username === adminUser && hashStringSHA256(password) === adminHash) {
    return { success: true, unitKerja: 'ADMIN', role: 'ADMIN' };
  }
  
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DATA USER');
  if (!sheet) return { success: false };
  
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var rowUsername = (data[i][COL_USER.USERNAME] || '').toString().trim();
    var rowPassHash = (data[i][COL_USER.PASSWORD] || '').toString().trim();
    var role = (data[i][COL_USER.ROLE] || 'USER').toString().trim().toUpperCase();
    var unit = (data[i][COL_USER.UNIT] || '').toString();
    
    if (rowUsername === username.trim() && rowPassHash === hashStringSHA256(password)) {
      return { success: true, unitKerja: unit, role: role };
    }
  }
  return { success: false };
}

function isValidNip(nip) { 
  return /^\d{18}$/.test((nip || '').toString().trim()); 
}

function getRiwayatUsulan(unitKerja) {
  if (!unitKerja) return [];
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DATA USULAN');
  if (!sheet) return [];
  
  var data = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  var riwayat = [], tz = Session.getScriptTimeZone();
  
  for (var i = 1; i < data.length; i++) {
    var unit = (data[i][COL_USULAN.UNIT] || '').toString().trim().toUpperCase();
    if (unit === unitKerja.toString().trim().toUpperCase()) {
      riwayat.push({
        row: i + 1,
        tanggal: data[i][COL_USULAN.TIMESTAMP] instanceof Date
          ? Utilities.formatDate(data[i][COL_USULAN.TIMESTAMP], tz, 'dd/MM/yyyy HH:mm')
          : data[i][COL_USULAN.TIMESTAMP],
        nama: data[i][COL_USULAN.NAMA], 
        nip: data[i][COL_USULAN.NIP],
        jenis: data[i][COL_USULAN.JENIS], 
        status: data[i][COL_USULAN.STATUS],
        catatan: data[i][COL_USULAN.CATATAN], 
        receipt: data[i][COL_USULAN.RECEIPT]
      });
    }
  }
  return riwayat;
}

function MimeTypeToExtension(mime) { 
  return mime === 'application/pdf' ? 'pdf' : 'bin'; 
}

function uploadBase64File(fileObj, customName, folder) {
  var parts = (fileObj.data || '').split(',');
  var match = parts[0].match(/data:(.*);base64/);
  var contentType = match ? match[1] : '';
  
  if (contentType !== 'application/pdf') throw new Error('Hanya file PDF diizinkan.');
  
  var bytes = Utilities.base64Decode(parts[1]);
  if (bytes.length > 1024 * 1024) throw new Error('Ukuran file > 1 MB.');
  
  var blob = Utilities.newBlob(bytes, contentType, sanitizeName(customName) + '.' + MimeTypeToExtension(contentType));
  return folder.createFile(blob).getUrl();
}

function submitUsulan(form, files) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DATA USULAN');
    if (!sheet) throw new Error('Sheet DATA USULAN tidak ditemukan.');

    var required = ['nama','nip','pangkat','jabatan','kategori','jenjang','jenisUsulan','unitKerja'];
    required.forEach(r => {
      if (!form[r] || form[r].toString().trim() === '') throw new Error('Field wajib: ' + r);
    });
    if (!isValidNip(form.nip)) throw new Error('NIP harus 18 digit.');

    var shortUuid = Utilities.getUuid().split('-')[0];
    var receiptId = 'SIJF-' + shortUuid;

    var parentFolder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('PARENT_FOLDER_ID'));
    var unitFolderName = sanitizeName(form.unitKerja);
    var unitFolder = parentFolder.getFoldersByName(unitFolderName).hasNext()
      ? parentFolder.getFoldersByName(unitFolderName).next()
      : parentFolder.createFolder(unitFolderName);

    var personFolderName = sanitizeName(form.nama);
    var personFolder = unitFolder.getFoldersByName(personFolderName).hasNext()
      ? unitFolder.getFoldersByName(personFolderName).next()
      : unitFolder.createFolder(personFolderName);

    var fileUrls = { usulan:'', rekomendasi:'', sptjm:'', serkom:'', peta:'' };
    if (files) {
      if (files.usulan?.data) fileUrls.usulan = uploadBase64File(files.usulan, form.nama+'_Surat_Usulan', personFolder);
      if (files.rekomendasi?.data) fileUrls.rekomendasi = uploadBase64File(files.rekomendasi, form.nama+'_Rekomendasi', personFolder);
      if (files.sptjm?.data) fileUrls.sptjm = uploadBase64File(files.sptjm, form.nama+'_SPTJM', personFolder);
      if (files.serkom?.data) fileUrls.serkom = uploadBase64File(files.serkom, form.nama+'_Serkom', personFolder);
      if (files.peta?.data) fileUrls.peta = uploadBase64File(files.peta, form.nama+'_Peta_Jabatan', personFolder);
    }

    sheet.appendRow([
      new Date(),                
      form.unitKerja || '',      
      form.nama || '',           
      "'" + (form.nip || ''),    
      form.pangkat || '',        
      form.jabatan || '',        
      form.kategori || '',       
      form.jenjang || '',        
      form.jenisUsulan || '',    
      fileUrls.usulan,           
      fileUrls.rekomendasi,      
      fileUrls.sptjm,            
      fileUrls.serkom,           
      fileUrls.peta,             
      'PENDING',                 
      '-',                       
      receiptId                  
    ]);

    return { success: true, receiptId: receiptId };
  } catch (err) {
    Logger.log('submitUsulan error: ' + err.toString());
    return { success: false, error: err.toString() };
  }
}

function getPendingUsulan() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DATA USULAN');
  if (!sheet) return [];
  
  var data = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  var list = [], tz = Session.getScriptTimeZone();
  
  for (var i = 1; i < data.length; i++) {
    var status = (data[i][COL_USULAN.STATUS] || '').toString().trim().toUpperCase();
    if (status === 'PENDING') {
      list.push({
        row: i + 1,
        tanggal: data[i][COL_USULAN.TIMESTAMP] instanceof Date
          ? Utilities.formatDate(data[i][COL_USULAN.TIMESTAMP], tz, 'dd/MM/yyyy HH:mm')
          : data[i][COL_USULAN.TIMESTAMP],
        unit: data[i][COL_USULAN.UNIT],
        nama: data[i][COL_USULAN.NAMA],
        nip: data[i][COL_USULAN.NIP],
        jenis: data[i][COL_USULAN.JENIS],
        receipt: data[i][COL_USULAN.RECEIPT]
      });
    }
  }
  return list;
}

function getUsulanDetail(receiptId) {
  try {
    if (!receiptId) throw new Error('Receipt kosong.');
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DATA USULAN');
    if (!sheet) throw new Error('Sheet DATA USULAN tidak ditemukan.');
    
    var data = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
    var row = null;
    
    for (var i = 1; i < data.length; i++) {
      if ((data[i][COL_USULAN.RECEIPT] || '').toString().trim() === receiptId.toString().trim()) {
        row = data[i]; 
        break;
      }
    }
    
    if (!row) throw new Error('Receipt tidak ditemukan: ' + receiptId);
    
    return {
      success: true,
      tanggal: row[COL_USULAN.TIMESTAMP],
      unit: row[COL_USULAN.UNIT],
      nama: row[COL_USULAN.NAMA],
      nip: row[COL_USULAN.NIP],
      pangkat: row[COL_USULAN.PANGKAT],
      jabatan: row[COL_USULAN.JABATAN],
      kategori: row[COL_USULAN.KATEGORI],
      jenjang: row[COL_USULAN.JENJANG],
      jenis: row[COL_USULAN.JENIS],
      usulanUrl: row[COL_USULAN.USULAN_URL],
      rekomUrl: row[COL_USULAN.REKOMENDASI_URL],
      sptjmUrl: row[COL_USULAN.SPTJM_URL],
      serkomUrl: row[COL_USULAN.SERKOM_URL],
      petaUrl: row[COL_USULAN.PETA_URL],
      status: row[COL_USULAN.STATUS],
      catatan: row[COL_USULAN.CATATAN],
      receipt: row[COL_USULAN.RECEIPT]
    };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

function verifyUsulan(receiptId, newStatus, catatan) {
  try {
    if (!receiptId) throw new Error('Receipt kosong.');
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DATA USULAN');
    if (!sheet) throw new Error('Sheet DATA USULAN tidak ditemukan.');
    
    var data = sheet.getDataRange().getValues();
    var rowNumber = -1;
    
    for (var i = 1; i < data.length; i++) {
      if ((data[i][COL_USULAN.RECEIPT] || '').toString().trim() === receiptId.toString().trim()) {
        rowNumber = i + 1; 
        break;
      }
    }
    
    if (rowNumber === -1) throw new Error('Receipt tidak ditemukan: ' + receiptId);

    newStatus = (newStatus || '').toString().trim().toUpperCase();
    if (newStatus === 'DITOLAK' && (!catatan || catatan.toString().trim() === '')) {
      throw new Error('Catatan penolakan wajib diisi.');
    }

    sheet.getRange(rowNumber, COL_USULAN.STATUS + 1).setValue(newStatus);
    sheet.getRange(rowNumber, COL_USULAN.CATATAN + 1).setValue(catatan || '-');
    sheet.getRange(rowNumber, COL_USULAN.TANGGAL_VERIFIKASI + 1).setValue(new Date());

    return { success: true };
  } catch (err) {
    Logger.log('verifyUsulan error: ' + err.toString());
    return { success: false, error: err.toString() };
  }
}

function getRekap(statusFilter, unitFilter) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetUsulan = ss.getSheetByName('DATA USULAN');
  var sheetUsers = ss.getSheetByName('DATA USER');
  
  if (!sheetUsulan) return { summary: { total: 0, pending: 0, diterima: 0, ditolak: 0 }, units: {} };
  
  var dataUsulan = sheetUsulan.getDataRange().getValues();
  var units = {};
  
  if (sheetUsers) {
    var users = sheetUsers.getDataRange().getValues();
    for (var u = 1; u < users.length; u++) {
      var unitName = (users[u][0] || '').toString().trim();
      if (unitName) units[unitName] = { total: 0, pending: 0, diterima: 0, ditolak: 0 };
    }
  }
  
  if (Object.keys(units).length === 0) {
    for (var i = 1; i < dataUsulan.length; i++) {
      var unitName = (dataUsulan[i][COL_USULAN.UNIT] || 'UNKNOWN').toString().trim();
      if (!units[unitName]) units[unitName] = { total: 0, pending: 0, diterima: 0, ditolak: 0 };
    }
  }

  var summary = { total: 0, pending: 0, diterima: 0, ditolak: 0 };
  
  for (var j = 1; j < dataUsulan.length; j++) {
    var unitName = (dataUsulan[j][COL_USULAN.UNIT] || 'UNKNOWN').toString().trim();
    var status = (dataUsulan[j][COL_USULAN.STATUS] || 'UNKNOWN').toString().trim().toUpperCase();
    
    if (unitFilter && unitFilter.toString().trim() !== '' && unitName !== unitFilter) continue;
    if (statusFilter && statusFilter.toString().trim() !== '' && status !== statusFilter.toUpperCase()) continue;
    
    if (!units[unitName]) units[unitName] = { total: 0, pending: 0, diterima: 0, ditolak: 0 };
    
    units[unitName].total++; 
    summary.total++;
    
    if (status === 'PENDING') { 
      units[unitName].pending++; 
      summary.pending++; 
    }
    else if (status === 'DITERIMA' || status === 'APPROVED') { 
      units[unitName].diterima++; 
      summary.diterima++; 
    }
    else if (status === 'DITOLAK' || status === 'REJECTED') { 
      units[unitName].ditolak++; 
      summary.ditolak++; 
    }
  }
  
  return { summary: summary, units: units };
}

function saveRekapSummary() {
  var rekap = getRekap('', '');
  var summary = rekap.summary || { total: 0, pending: 0, diterima: 0, ditolak: 0 };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('REKAP UMUM');
  
  if (!sheet) {
    sheet = ss.insertSheet('REKAP UMUM');
    sheet.appendRow(['Tanggal', 'Total', 'Pending', 'Diterima', 'Ditolak']);
  }
  
  sheet.appendRow([new Date(), summary.total, summary.pending, summary.diterima, summary.ditolak]);
  return { success: true };
}

function exportRekapXlsx(statusFilter, unitFilter) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetUsulan = ss.getSheetByName('DATA USULAN');
    if (!sheetUsulan) throw new Error('Sheet DATA USULAN tidak ditemukan.');
    
    var data = sheetUsulan.getDataRange().getValues();
    
    var tmp = SpreadsheetApp.create('REKAP_SIJF_' + Utilities.getUuid());
    var tmpId = tmp.getId();
    var tmpSheet = tmp.getActiveSheet();
    
    tmpSheet.getRange(1, 1, 1, data[0].length).setValues([data[0]]);
    
    var out = [];
    for (var i = 1; i < data.length; i++) {
      var unit = (data[i][COL_USULAN.UNIT] || '').toString().trim();
      var status = (data[i][COL_USULAN.STATUS] || '').toString().trim().toUpperCase();
      
      if (unitFilter && unitFilter.toString().trim() !== '' && unit !== unitFilter) continue;
      if (statusFilter && statusFilter.toString().trim() !== '' && status !== statusFilter.toUpperCase()) continue;
      
      out.push(data[i]);
    }
    
    if (out.length > 0) tmpSheet.getRange(2, 1, out.length, out[0].length).setValues(out);
    
    var url = 'https://docs.google.com/feeds/download/spreadsheets/Export?key=' + tmpId + '&exportFormat=xlsx';
    var token = ScriptApp.getOAuthToken();
    var response = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token } });
    var blob = response.getBlob().setName('REKAP_SIJF_' + (unitFilter || 'ALL') + '.xlsx');
    
    var parentFolderId = PropertiesService.getScriptProperties().getProperty('PARENT_FOLDER_ID');
    var parentFolder = parentFolderId ? DriveApp.getFolderById(parentFolderId) : DriveApp.getRootFolder();
    var file = parentFolder.createFile(blob);
    
    try { DriveApp.getFileById(tmpId).setTrashed(true); } catch (e) {}
    return { success: true, url: file.getUrl() };
  } catch (err) {
    Logger.log('exportRekapXlsx error: ' + err.toString());
    return { success: false, error: err.toString() };
  }
}

function getInformasiJF() {
  try {
    var jfData = [
      {
        judul: 'Alur Penggunaan SIJF',
        url: 'https://drive.google.com/file/d/YOUR_PDF_ID_1/view'
      },
      {
        judul: 'Informasi JF dan Persyaratan',
        url: 'https://drive.google.com/file/d/YOUR_PDF_ID_2/view'
      }
    ];
    return { success: true, data: jfData };
  } catch (err) {
    return { success: false, error: err.toString() };
  }
}

function getAllUnits() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DATA USER');
  var units = [];
  if (!sheet) return units;
  
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var u = (data[i][COL_USER.UNIT] || '').toString().trim();
    if (u && units.indexOf(u) === -1) units.push(u);
  }
  return units;
}

function checkParentFolderAccess() {
  var id = PropertiesService.getScriptProperties().getProperty('PARENT_FOLDER_ID');
  if (!id) return { ok: false, error: 'PARENT_FOLDER_ID belum diset.' };
  try {
    var f = DriveApp.getFolderById(id);
    return { ok: true, name: f.getName() };
  } catch (e) {
    return { ok: false, error: e.toString() };
  }
}
