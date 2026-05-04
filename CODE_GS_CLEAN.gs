// ============================================
// SATU DATA UMKM BABEL v2.1 - DEBUG VERSION
// ============================================

const SHEET_ID = '1cPwxeJWTJ5wdLdi8EQTRV-kjaLNedywWHGLxcsWv3eU'; // ID Google Sheet database UMKM

const SHEET_UMKM = 'UMKM_Master';
const SHEET_BINAAN = 'Pemetaan_Binaan';
const SHEET_LOG = 'Log_Verifikasi';
const SHEET_ADMIN = 'Admin_Users';
const SHEET_AI_INPUT = 'AI_Scraper_Input';
const SHEET_AI_REVIEW = 'AI_Parsed_Review';
const OPENAI_API_KEY_PROPERTY = 'OPENAI_API_KEY';
const OPENAI_MODEL_PROPERTY = 'OPENAI_MODEL';

// ============================================
// WEB APP ENTRY POINTS
// ============================================

function doGet(e) {
  try {
    e = e || { parameter: {} };
    e.parameter = e.parameter || {};
    const action = e.parameter.action;
    
    if (action === 'getDashboardData') {
      return getDashboardData();
    }
    else if (action === 'getUMKMList') {
      return getUMKMList(e.parameter);
    }
    else if (action === 'getUMKMDetail') {
      return getUMKMDetail(e.parameter.id);
    }
    else if (action === 'getPemetaan') {
      return getPemetaan();
    }
    else if (action === 'getStats') {
      return getStats();
    }
    else if (action === 'getUMKMForMap') {
      return getUMKMForMap(e.parameter);
    }
    else if (action === 'getExportData') {
      return getExportData(e.parameter);
    }
    else if (action === 'getVerifikasiList') {
      return getVerifikasiList(e.parameter);
    }
    else if (action === 'initializeDatabase') {
      return initializeDatabase();
    }
    else if (action === 'getAIReviewList') {
      return getAIReviewList(e.parameter);
    }
    else if (action === 'getAIStatus') {
      return getAIStatus();
    }
    else if (action === 'test') {
      return jsonResponse({status: 'ok', message: 'API UMKM Babel v2.1 aktif'});
    }
    
    // Serve HTML dashboard
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Satu Data UMKM Babel')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
      
  } catch (error) {
    return jsonResponse({status: 'error', message: 'doGet error: ' + error.toString()});
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({status: 'error', message: 'Payload POST kosong'});
    }
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    
    if (action === 'addUMKM') return addUMKM(data);
    if (action === 'addBinaan') return addBinaan(data);
    if (action === 'verifyData') return verifyData(data);
    if (action === 'updateUMKM') return updateUMKM(data);
    if (action === 'updateBinaan') return updateBinaan(data);
    if (action === 'deleteData') return deleteData(data);
    if (action === 'login') return login(data);
    if (action === 'setOpenAIKey') return setOpenAIKey(data);
    if (action === 'addAIInput') return addAIInput(data);
    if (action === 'parseAIInput') return parseAIInput(data);
    if (action === 'approveAIReview') return approveAIReview(data);
    if (action === 'rejectAIReview') return rejectAIReview(data);
    if (action === 'bulkImport') return bulkImport(data);
    if (action === 'bulkImportBinaan') return bulkImportBinaan(data);
    if (action === 'generateReport') return generateReport(data);
    if (action === 'processExcelImport') return processExcelImport(data);
    
    return jsonResponse({status: 'error', message: 'Action tidak dikenal: ' + action});
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'doPost error: ' + error.toString()});
  }
}

// ============================================
// HELPER FUNCTIONS
// ============================================

function getSheet(name) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(name);
    if (!sheet) {
      throw new Error('Sheet "' + name + '" tidak ditemukan di spreadsheet');
    }
    return sheet;
  } catch (error) {
    throw new Error('Gagal akses sheet ' + name + ': ' + error.toString());
  }
}

function ensureSheetHeaders(sheet, headers) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    return;
  }

  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const existing = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const isHeaderEmpty = existing.every(function(value) { return value === ''; });

  if (isHeaderEmpty) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    return;
  }

  const missingHeaders = headers.filter(function(header) {
    return existing.indexOf(header) === -1;
  });

  if (missingHeaders.length > 0) {
    sheet.getRange(1, lastColumn + 1, 1, missingHeaders.length).setValues([missingHeaders]);
  }

  sheet.setFrozenRows(1);
}

function initializeDatabase() {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const schemas = {};

    schemas[SHEET_UMKM] = [
      'ID_UMKM',
      'Nama_Usaha',
      'Nama_Pemilik',
      'No_HP',
      'Sektor',
      'Sub_Sektor',
      'Alamat',
      'Kecamatan',
      'Kabupaten',
      'Koordinat',
      'Skala',
      'Tahun_Berdiri',
      'Status',
      'Verifikasi',
      'Sumber_Data',
      'Latitude',
      'Longitude',
      'Foto',
      'NIB',
      'Produk_Unggulan',
      'Legalitas',
      'Marketplace',
      'Sosmed',
      'URL_Sumber',
      'Confidence_Score',
      'Tanggal_Update',
      'Catatan_Verifikasi'
    ];

    schemas[SHEET_BINAAN] = [
      'ID_Relasi',
      'ID_UMKM',
      'Nama_Pembina',
      'Tipe_Pembina',
      'Nama_Instansi',
      'Peran',
      'Program',
      'Tahun_Mulai',
      'Tahun_Selesai',
      'Status_Binaan',
      'Hasil_Capaian',
      'Kontak_Pembina',
      'Verifikasi',
      'Jenis_Bantuan',
      'Bukti_URL',
      'Confidence_Score',
      'Level_Verifikasi',
      'Tanggal_Update'
    ];

    schemas[SHEET_LOG] = [
      'ID_Log',
      'Tanggal',
      'ID_Data',
      'Tipe',
      'Aksi',
      'Oleh'
    ];

    schemas[SHEET_ADMIN] = [
      'Username',
      'Password',
      'Role'
    ];

    schemas[SHEET_AI_INPUT] = [
      'ID_Input',
      'Timestamp',
      'Input_Teks',
      'URL_Sumber',
      'Status',
      'Processed_At',
      'Error_Message'
    ];

    schemas[SHEET_AI_REVIEW] = [
      'ID_Review',
      'Timestamp',
      'ID_Input',
      'Tipe_Data',
      'Nama_Usaha',
      'Nama_Pemilik',
      'No_HP',
      'Sektor',
      'Sub_Sektor',
      'Alamat',
      'Kecamatan',
      'Kabupaten',
      'Koordinat',
      'Skala',
      'Tahun_Berdiri',
      'Latitude',
      'Longitude',
      'Produk_Unggulan',
      'NIB',
      'Legalitas',
      'Marketplace',
      'Sosmed',
      'Nama_Pembina',
      'Tipe_Pembina',
      'Nama_Instansi',
      'Peran',
      'Program',
      'Tahun_Mulai',
      'Tahun_Selesai',
      'Status_Binaan',
      'Jenis_Bantuan',
      'Bukti_URL',
      'URL_Sumber',
      'Confidence_Score',
      'Level_Verifikasi',
      'Status_Review',
      'Catatan_AI',
      'ID_UMKM_Linked',
      'Created_ID'
    ];

    Object.keys(schemas).forEach(function(sheetName) {
      let sheet = ss.getSheetByName(sheetName);
      if (!sheet) {
        sheet = ss.insertSheet(sheetName);
      }

      const headers = schemas[sheetName];
      ensureSheetHeaders(sheet, headers);
    });

    const adminSheet = ss.getSheetByName(SHEET_ADMIN);
    if (adminSheet.getLastRow() < 2) {
      adminSheet.appendRow(['admin', 'admin123', 'admin']);
    }

    return jsonResponse({
      status: 'success',
      message: 'Database berhasil disiapkan',
      sheets: Object.keys(schemas),
      defaultAdmin: 'admin / admin123'
    });
  } catch (error) {
    return jsonResponse({status: 'error', message: 'initializeDatabase error: ' + error.toString()});
  }
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function generateID(prefix) {
  const now = new Date();
  const timestamp = now.getTime().toString(36).toUpperCase();
  return prefix + '-' + timestamp.slice(-6);
}

function logAction(idData, tipe, aksi, oleh) {
  try {
    const sheet = getSheet(SHEET_LOG);
    const idLog = generateID('LOG');
    const tanggal = new Date();
    sheet.appendRow([idLog, tanggal, idData, tipe, aksi, oleh]);
  } catch (e) {
    // Silent fail untuk log
  }
}

// ============================================
// API: AUTHENTICATION
// ============================================

function login(data) {
  try {
    const sheet = getSheet(SHEET_ADMIN);
    const values = sheet.getDataRange().getValues();
    
    for (let i = 1; i < values.length; i++) {
      if (values[i][0] === data.username && values[i][1] === data.password) {
        return jsonResponse({
          status: 'success',
          message: 'Login berhasil',
          user: {
            username: values[i][0],
            role: values[i][2]
          }
        });
      }
    }
    
    return jsonResponse({status: 'error', message: 'Username atau password salah'});
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'Login error: ' + error.toString()});
  }
}

// ============================================
// API: DASHBOARD DATA
// ============================================

function getDashboardData() {
  try {
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    
    const umkmData = umkmSheet.getDataRange().getValues();
    const binaanData = binaanSheet.getDataRange().getValues();
    
    // Cek apakah ada data
    if (umkmData.length <= 1) {
      return jsonResponse({
        status: 'success',
        stats: {
          totalUMKM: 0,
          verifiedUMKM: 0,
          pendingUMKM: 0,
          totalBinaan: 0,
          verifiedBinaan: 0,
          pendingBinaan: 0,
          totalPembina: 0
        },
        distribusi: {
          sektor: {},
          tipePembina: {},
          peran: {},
          kabupaten: {},
          skala: {}
        },
        trend: [],
        recentUMKM: [],
        quality: buildDataQualitySummary([], []),
        topPembina: []
      });
    }
    
    const umkmRows = umkmData.slice(1);
    const binaanRows = binaanData.slice(1);
    
    const totalUMKM = umkmRows.length;
    const verifiedUMKM = umkmRows.filter(r => r[13] === 'Terverifikasi').length;
    const quality = buildDataQualitySummary(umkmRows, binaanRows);
    const totalBinaan = binaanRows.length;
    const verifiedBinaan = binaanRows.filter(r => r[12] === 'Terverifikasi').length;
    
    // Distribusi Sektor
    const sektorCount = {};
    umkmRows.forEach(r => {
      const sektor = r[4] || 'Lainnya';
      sektorCount[sektor] = (sektorCount[sektor] || 0) + 1;
    });
    
    // Distribusi Tipe Pembina
    const tipeCount = {};
    binaanRows.forEach(r => {
      const tipe = r[3] || 'Lainnya';
      tipeCount[tipe] = (tipeCount[tipe] || 0) + 1;
    });
    
    // Distribusi Peran
    const peranCount = {};
    binaanRows.forEach(r => {
      const peran = r[5] || 'Lainnya';
      peranCount[peran] = (peranCount[peran] || 0) + 1;
    });
    
    // Distribusi Kabupaten
    const kabupatenCount = {};
    umkmRows.forEach(r => {
      const kab = r[8] || 'Unknown';
      kabupatenCount[kab] = (kabupatenCount[kab] || 0) + 1;
    });
    
    // Distribusi Skala
    const skalaCount = {};
    umkmRows.forEach(r => {
      const skala = r[10] || 'Unknown';
      skalaCount[skala] = (skalaCount[skala] || 0) + 1;
    });
    
    // Trend per bulan (6 bulan terakhir) - simulasi
    const trendData = [];
    const now = new Date();
    for (let i = 5; i >= 0; i--) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      const monthName = d.toLocaleString('id-ID', {month: 'short', year: '2-digit'});
      trendData.push({month: monthName, count: Math.floor(Math.random() * 20) + 5});
    }
    
    // Recent UMKM (last 10)
    const recentUMKM = umkmRows.slice(-10).map(r => ({
      id: r[0],
      nama: r[1],
      sektor: r[4] || 'Lainnya',
      kabupaten: r[8] || 'Unknown',
      status: r[13] || 'Belum'
    })).reverse();
    
    // Top Pembina
    const pembinaCount = {};
    binaanRows.forEach(r => {
      const nama = r[2] || 'Unknown';
      pembinaCount[nama] = (pembinaCount[nama] || 0) + 1;
    });
    const topPembina = Object.entries(pembinaCount)
      .sort((a,b) => b[1] - a[1])
      .slice(0, 5)
      .map(([nama, count]) => ({nama, count}));
    
    return jsonResponse({
      status: 'success',
      stats: {
        totalUMKM,
        verifiedUMKM,
        pendingUMKM: totalUMKM - verifiedUMKM,
        totalBinaan,
        verifiedBinaan,
        pendingBinaan: totalBinaan - verifiedBinaan,
        totalPembina: Object.keys(pembinaCount).length
      },
      distribusi: {
        sektor: sektorCount,
        tipePembina: tipeCount,
        peran: peranCount,
        kabupaten: kabupatenCount,
        skala: skalaCount
      },
      trend: trendData,
      recentUMKM,
      quality,
      topPembina
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getDashboardData error: ' + error.toString()});
  }
}

// ============================================
// API: GET UMKM LIST
// ============================================

function getUMKMList(params) {
  try {
    const sheet = getSheet(SHEET_UMKM);
    const data = sheet.getDataRange().getValues();
    const rows = data.slice(1);
    
    let filtered = rows;
    
    if (params.sektor) filtered = filtered.filter(r => r[4] === params.sektor);
    if (params.kabupaten) filtered = filtered.filter(r => r[8] === params.kabupaten);
    if (params.skala) filtered = filtered.filter(r => r[10] === params.skala);
    if (params.sumberData) filtered = filtered.filter(r => r[14] === params.sumberData);
    if (params.status) filtered = filtered.filter(r => r[12] === params.status);
    if (params.verifikasi) filtered = filtered.filter(r => r[13] === params.verifikasi);
    if (params.search) {
      const search = params.search.toLowerCase();
      filtered = filtered.filter(r => 
        (r[1] && r[1].toLowerCase().includes(search)) || 
        (r[2] && r[2].toLowerCase().includes(search))
      );
    }
    
    const result = filtered.map(r => ({
      id: r[0],
      namaUsaha: r[1] || '',
      namaPemilik: r[2] || '',
      noHP: r[3] || '',
      sektor: r[4] || 'Lainnya',
      subSektor: r[5] || '',
      alamat: r[6] || '',
      kecamatan: r[7] || '',
      kabupaten: r[8] || '',
      skala: r[10] || 'Unknown',
      tahunBerdiri: r[11] || '',
      status: r[12] || 'Aktif',
      verifikasi: r[13] || 'Belum',
      sumberData: r[14] || 'Input Manual',
      lat: r[15] ? parseFloat(r[15]) : null,
      lng: r[16] ? parseFloat(r[16]) : null,
      foto: r[17] || '',
      nib: r[18] || '',
      produkUnggulan: r[19] || '',
      legalitas: r[20] || '',
      marketplace: r[21] || '',
      sosmed: r[22] || '',
      urlSumber: r[23] || '',
      confidenceScore: r[24] || '',
      tanggalUpdate: r[25] || '',
      catatanVerifikasi: r[26] || ''
    }));
    
    return jsonResponse({
      status: 'success',
      total: result.length,
      data: result
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getUMKMList error: ' + error.toString()});
  }
}

// ============================================
// API: GET UMKM DETAIL
// ============================================

function getUMKMDetail(id) {
  try {
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    
    const umkmData = umkmSheet.getDataRange().getValues();
    const binaanData = binaanSheet.getDataRange().getValues();
    
    const umkmRow = umkmData.find(r => r[0] === id);
    if (!umkmRow) {
      return jsonResponse({status: 'error', message: 'UMKM tidak ditemukan'});
    }
    
    const binaanList = binaanData.filter(r => r[1] === id).map(r => ({
      idRelasi: r[0],
      namaPembina: r[2] || '',
      tipePembina: r[3] || '',
      namaInstansi: r[4] || '',
      peran: r[5] || '',
      program: r[6] || '',
      tahunMulai: r[7] || '',
      tahunSelesai: r[8] || '',
      statusBinaan: r[9] || '',
      hasilCapaian: r[10] || '',
      kontak: r[11] || '',
      verifikasi: r[12] || 'Belum'
    }));
    
    return jsonResponse({
      status: 'success',
      data: {
        id: umkmRow[0],
        namaUsaha: umkmRow[1] || '',
        namaPemilik: umkmRow[2] || '',
        noHP: umkmRow[3] || '',
        sektor: umkmRow[4] || 'Lainnya',
        subSektor: umkmRow[5] || '',
        alamat: umkmRow[6] || '',
        kecamatan: umkmRow[7] || '',
        kabupaten: umkmRow[8] || '',
        koordinat: umkmRow[9] || '',
        skala: umkmRow[10] || 'Unknown',
        tahunBerdiri: umkmRow[11] || '',
        status: umkmRow[12] || 'Aktif',
        verifikasi: umkmRow[13] || 'Belum',
        sumberData: umkmRow[14] || 'Input Manual',
        lat: umkmRow[15] ? parseFloat(umkmRow[15]) : null,
        lng: umkmRow[16] ? parseFloat(umkmRow[16]) : null,
        foto: umkmRow[17] || '',
        nib: umkmRow[18] || '',
        produkUnggulan: umkmRow[19] || '',
        legalitas: umkmRow[20] || '',
        marketplace: umkmRow[21] || '',
        sosmed: umkmRow[22] || '',
        urlSumber: umkmRow[23] || '',
        confidenceScore: umkmRow[24] || '',
        tanggalUpdate: umkmRow[25] || '',
        catatanVerifikasi: umkmRow[26] || '',
        binaan: binaanList
      }
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getUMKMDetail error: ' + error.toString()});
  }
}

// ============================================
// API: GET PEMETAAN
// ============================================

function getPemetaan() {
  try {
    const binaanSheet = getSheet(SHEET_BINAAN);
    const umkmSheet = getSheet(SHEET_UMKM);
    
    const binaanData = binaanSheet.getDataRange().getValues().slice(1);
    const umkmData = umkmSheet.getDataRange().getValues().slice(1);
    
    const hulu = [], hilir = [], dukungan = [];
    
    binaanData.forEach(r => {
      const umkm = umkmData.find(u => u[0] === r[1]);
      const item = {
        idRelasi: r[0],
        idUMKM: r[1],
        namaUMKM: umkm ? umkm[1] : 'Unknown',
        namaPembina: r[2] || 'Unknown',
        tipePembina: r[3] || 'Unknown',
        namaInstansi: r[4] || '',
        program: r[6] || '',
        status: r[9] || '',
        verifikasi: r[12] || 'Belum'
      };
      
      if (r[5] === 'Hulu') hulu.push(item);
      else if (r[5] === 'Hilir') hilir.push(item);
      else if (r[5] === 'Dukungan') dukungan.push(item);
    });
    
    return jsonResponse({
      status: 'success',
      pemetaan: {hulu, hilir, dukungan},
      totalHulu: hulu.length,
      totalHilir: hilir.length,
      totalDukungan: dukungan.length
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getPemetaan error: ' + error.toString()});
  }
}

// ============================================
// API: GET STATS
// ============================================

function getStats() {
  try {
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    
    const umkmRows = umkmSheet.getDataRange().getValues().slice(1);
    const binaanRows = binaanSheet.getDataRange().getValues().slice(1);
    
    const uniquePembina = [...new Set(binaanRows.map(r => r[2]).filter(Boolean))];
    
    const umkmBinaanCount = {};
    binaanRows.forEach(r => {
      if (r[1]) umkmBinaanCount[r[1]] = (umkmBinaanCount[r[1]] || 0) + 1;
    });
    const multiBinaan = Object.entries(umkmBinaanCount).filter(([k,v]) => v > 1);
    
    const withCoords = umkmRows.filter(r => r[15] && r[16]).length;
    
    return jsonResponse({
      status: 'success',
      stats: {
        totalUMKM: umkmRows.length,
        totalBinaan: binaanRows.length,
        totalPembina: uniquePembina.length,
        avgBinaanPerUMKM: (binaanRows.length / (umkmRows.length || 1)).toFixed(1),
        umkmMultiBinaan: multiBinaan.length,
        umkmTanpaBinaan: umkmRows.length - Object.keys(umkmBinaanCount).length,
        umkmWithCoords: withCoords,
        coveragePercent: ((withCoords / (umkmRows.length || 1)) * 100).toFixed(1)
      }
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getStats error: ' + error.toString()});
  }
}

// ============================================
// API: GET UMKM FOR MAP
// ============================================

function getUMKMForMap(params) {
  try {
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    
    const umkmData = umkmSheet.getDataRange().getValues().slice(1);
    const binaanData = binaanSheet.getDataRange().getValues().slice(1);
    
    let filtered = umkmData.filter(r => {
      const lat = parseFloat(r[15]);
      const lng = parseFloat(r[16]);
      return !isNaN(lat) && !isNaN(lng);
    });
    
    if (params.sektor && params.sektor !== 'all') {
      filtered = filtered.filter(r => r[4] === params.sektor);
    }
    if (params.kabupaten) {
      filtered = filtered.filter(r => r[8] === params.kabupaten);
    }
    if (params.verifikasi) {
      filtered = filtered.filter(r => r[13] === params.verifikasi);
    }
    
    const result = filtered.map(r => {
      const binaanCount = binaanData.filter(b => b[1] === r[0]).length;
      return {
        id: r[0],
        namaUsaha: r[1] || '',
        namaPemilik: r[2] || '',
        sektor: r[4] || 'Lainnya',
        subSektor: r[5] || '',
        kabupaten: r[8] || '',
        skala: r[10] || 'Unknown',
        status: r[12] || 'Aktif',
        verifikasi: r[13] || 'Belum',
        lat: parseFloat(r[15]),
        lng: parseFloat(r[16]),
        foto: r[17] || '',
        binaanCount: binaanCount
      };
    });
    
    return jsonResponse({
      status: 'success',
      total: result.length,
      data: result
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getUMKMForMap error: ' + error.toString()});
  }
}

// ============================================
// API: GET EXPORT DATA
// ============================================

function getExportData(params) {
  try {
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    
    const umkmData = umkmSheet.getDataRange().getValues();
    const binaanData = binaanSheet.getDataRange().getValues();
    
    const umkmRows = umkmData.slice(1);
    const binaanRows = binaanData.slice(1);
    
    let filtered = umkmRows;
    
    if (params.sektor) filtered = filtered.filter(r => r[4] === params.sektor);
    if (params.kabupaten) filtered = filtered.filter(r => r[8] === params.kabupaten);
    if (params.verifikasi) filtered = filtered.filter(r => r[13] === params.verifikasi);
    if (params.skala) filtered = filtered.filter(r => r[10] === params.skala);
    if (params.sumberData) filtered = filtered.filter(r => r[14] === params.sumberData);
    
    const exportData = filtered.map(r => {
      const binaan = binaanRows.filter(b => b[1] === r[0]);
      return {
        ID: r[0],
        Nama_Usaha: r[1] || '',
        Nama_Pemilik: r[2] || '',
        No_HP: r[3] || '',
        Sektor: r[4] || '',
        Sub_Sektor: r[5] || '',
        Alamat: r[6] || '',
        Kecamatan: r[7] || '',
        Kabupaten: r[8] || '',
        Skala: r[10] || '',
        Tahun_Berdiri: r[11] || '',
        Status: r[12] || '',
        Verifikasi: r[13] || 'Belum',
        Sumber_Data: r[14] || 'Input Manual',
        Latitude: r[15] || '',
        Longitude: r[16] || '',
        Foto: r[17] || '',
        NIB: r[18] || '',
        Produk_Unggulan: r[19] || '',
        Legalitas: r[20] || '',
        Marketplace: r[21] || '',
        Sosmed: r[22] || '',
        URL_Sumber: r[23] || '',
        Confidence_Score: r[24] || '',
        Tanggal_Update: r[25] || '',
        Catatan_Verifikasi: r[26] || '',
        Jumlah_Pembina: binaan.length,
        Daftar_Pembina: binaan.map(function(b) {
          return (b[2] || '') + '(' + (b[5] || '') + (b[13] ? ' - ' + b[13] : '') + ')';
        }).join('; '),
        Bukti_Pembinaan: binaan.map(b => b[14] || '').filter(Boolean).join('; ')
      };
    });
    
    return jsonResponse({
      status: 'success',
      total: exportData.length,
      data: exportData,
      generatedAt: new Date().toISOString()
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getExportData error: ' + error.toString()});
  }
}

// ============================================
// API: GET VERIFIKASI LIST
// ============================================

function getVerifikasiList(params) {
  try {
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    
    const umkmData = umkmSheet.getDataRange().getValues().slice(1);
    const binaanData = binaanSheet.getDataRange().getValues().slice(1);
    
    const umkmPending = umkmData
      .filter(r => !r[13] || r[13] === 'Belum')
      .map(r => ({
        id: r[0],
        namaUsaha: r[1] || '',
        namaPemilik: r[2] || '',
        sektor: r[4] || 'Lainnya',
        kabupaten: r[8] || '',
        sumberData: r[14] || 'Input Manual',
        tipe: 'UMKM'
      }));
    
    const binaanPending = binaanData
      .filter(r => !r[12] || r[12] === 'Belum')
      .map(r => {
        const umkm = umkmData.find(u => u[0] === r[1]);
        return {
          id: r[0],
          idUMKM: r[1],
          namaUMKM: umkm ? umkm[1] : 'Unknown',
          namaPembina: r[2] || '',
          tipePembina: r[3] || '',
          peran: r[5] || '',
          program: r[6] || '',
          tipe: 'Binaan'
        };
      });
    
    let allUMKM = umkmData.map(r => ({
      id: r[0],
      namaUsaha: r[1] || '',
      namaPemilik: r[2] || '',
      sektor: r[4] || 'Lainnya',
      kabupaten: r[8] || '',
      verifikasi: r[13] || 'Belum',
      sumberData: r[14] || 'Input Manual',
      tipe: 'UMKM'
    }));
    
    if (params.filter === 'pending') {
      allUMKM = allUMKM.filter(r => r.verifikasi === 'Belum');
    }
    
    return jsonResponse({
      status: 'success',
      pending: {
        umkm: umkmPending,
        binaan: binaanPending,
        total: umkmPending.length + binaanPending.length
      },
      allData: allUMKM
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getVerifikasiList error: ' + error.toString()});
  }
}

// ============================================
// API: ADD UMKM
// ============================================

function addUMKM(data) {
  try {
    const sheet = getSheet(SHEET_UMKM);
    const id = generateID('UMKM');
    
    sheet.appendRow([
      id,
      data.namaUsaha || '',
      data.namaPemilik || '',
      data.noHP || '',
      data.sektor || 'Lainnya',
      data.subSektor || '',
      data.alamat || '',
      data.kecamatan || '',
      data.kabupaten || '',
      data.koordinat || '',
      data.skala || 'Mikro',
      data.tahunBerdiri || new Date().getFullYear(),
      data.status || 'Aktif',
      'Belum',
      data.sumberData || 'Input Manual',
      data.latitude || '',
      data.longitude || '',
      data.foto || '',
      data.nib || '',
      data.produkUnggulan || '',
      data.legalitas || '',
      data.marketplace || '',
      data.sosmed || '',
      data.urlSumber || '',
      data.confidenceScore || '',
      data.tanggalUpdate || new Date(),
      data.catatanVerifikasi || ''
    ]);
    
    logAction(id, 'UMKM', 'Ditambahkan', data.inputBy || 'System');
    
    return jsonResponse({
      status: 'success',
      message: 'UMKM berhasil ditambahkan',
      id: id
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'addUMKM error: ' + error.toString()});
  }
}

// ============================================
// API: ADD BINAAAN
// ============================================

function addBinaan(data) {
  try {
    const sheet = getSheet(SHEET_BINAAN);
    const id = generateID('REL');
    
    sheet.appendRow([
      id,
      data.idUMKM || '',
      data.namaPembina || '',
      data.tipePembina || '',
      data.namaInstansi || '',
      data.peran || '',
      data.program || '',
      data.tahunMulai || '',
      data.tahunSelesai || 'ongoing',
      data.statusBinaan || 'Aktif',
      data.hasilCapaian || '',
      data.kontakPembina || '',
      'Belum',
      data.jenisBantuan || '',
      data.buktiUrl || '',
      data.confidenceScore || '',
      data.levelVerifikasi || 'Belum Terverifikasi',
      data.tanggalUpdate || new Date()
    ]);
    
    logAction(id, 'Binaan', 'Ditambahkan', data.inputBy || 'System');
    
    return jsonResponse({
      status: 'success',
      message: 'Data binaan berhasil ditambahkan',
      id: id
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'addBinaan error: ' + error.toString()});
  }
}

// ============================================
// API: VERIFY DATA
// ============================================

function verifyData(data) {
  try {
    const { id, tipe, verifikasi, oleh } = data;
    
    if (tipe === 'UMKM') {
      const sheet = getSheet(SHEET_UMKM);
      const values = sheet.getDataRange().getValues();
      const rowIndex = values.findIndex(r => r[0] === id);
      
      if (rowIndex === -1) {
        return jsonResponse({status: 'error', message: 'Data tidak ditemukan'});
      }
      
      sheet.getRange(rowIndex + 1, 14).setValue(verifikasi);
      logAction(id, 'UMKM', 'Verifikasi: ' + verifikasi, oleh);
      
    } else if (tipe === 'Binaan') {
      const sheet = getSheet(SHEET_BINAAN);
      const values = sheet.getDataRange().getValues();
      const rowIndex = values.findIndex(r => r[0] === id);
      
      if (rowIndex === -1) {
        return jsonResponse({status: 'error', message: 'Data tidak ditemukan'});
      }
      
      sheet.getRange(rowIndex + 1, 13).setValue(verifikasi);
      logAction(id, 'Binaan', 'Verifikasi: ' + verifikasi, oleh);
    }
    
    return jsonResponse({
      status: 'success',
      message: 'Verifikasi berhasil diperbarui'
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'verifyData error: ' + error.toString()});
  }
}

// ============================================
// API: UPDATE & DELETE
// ============================================

function updateUMKM(data) {
  try {
    const sheet = getSheet(SHEET_UMKM);
    const values = sheet.getDataRange().getValues();
    const rowIndex = values.findIndex(r => r[0] === data.id);
    
    if (rowIndex === -1) {
      return jsonResponse({status: 'error', message: 'UMKM tidak ditemukan'});
    }
    
    const row = rowIndex + 1;
    if (data.namaUsaha) sheet.getRange(row, 2).setValue(data.namaUsaha);
    if (data.namaPemilik) sheet.getRange(row, 3).setValue(data.namaPemilik);
    if (data.noHP) sheet.getRange(row, 4).setValue(data.noHP);
    if (data.sektor) sheet.getRange(row, 5).setValue(data.sektor);
    if (data.subSektor) sheet.getRange(row, 6).setValue(data.subSektor);
    if (data.alamat) sheet.getRange(row, 7).setValue(data.alamat);
    if (data.kecamatan) sheet.getRange(row, 8).setValue(data.kecamatan);
    if (data.kabupaten) sheet.getRange(row, 9).setValue(data.kabupaten);
    if (data.koordinat) sheet.getRange(row, 10).setValue(data.koordinat);
    if (data.skala) sheet.getRange(row, 11).setValue(data.skala);
    if (data.tahunBerdiri) sheet.getRange(row, 12).setValue(data.tahunBerdiri);
    if (data.status) sheet.getRange(row, 13).setValue(data.status);
    if (data.latitude) sheet.getRange(row, 16).setValue(data.latitude);
    if (data.longitude) sheet.getRange(row, 17).setValue(data.longitude);
    
    logAction(data.id, 'UMKM', 'Diperbarui', data.oleh || 'Admin');
    
    return jsonResponse({status: 'success', message: 'UMKM berhasil diperbarui'});
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'updateUMKM error: ' + error.toString()});
  }
}

function updateBinaan(data) {
  try {
    const sheet = getSheet(SHEET_BINAAN);
    const values = sheet.getDataRange().getValues();
    const rowIndex = values.findIndex(r => r[0] === data.id);
    
    if (rowIndex === -1) {
      return jsonResponse({status: 'error', message: 'Data binaan tidak ditemukan'});
    }
    
    const row = rowIndex + 1;
    if (data.namaPembina) sheet.getRange(row, 3).setValue(data.namaPembina);
    if (data.tipePembina) sheet.getRange(row, 4).setValue(data.tipePembina);
    if (data.namaInstansi) sheet.getRange(row, 5).setValue(data.namaInstansi);
    if (data.peran) sheet.getRange(row, 6).setValue(data.peran);
    if (data.program) sheet.getRange(row, 7).setValue(data.program);
    if (data.tahunMulai) sheet.getRange(row, 8).setValue(data.tahunMulai);
    if (data.tahunSelesai) sheet.getRange(row, 9).setValue(data.tahunSelesai);
    if (data.statusBinaan) sheet.getRange(row, 10).setValue(data.statusBinaan);
    if (data.hasilCapaian) sheet.getRange(row, 11).setValue(data.hasilCapaian);
    if (data.kontakPembina) sheet.getRange(row, 12).setValue(data.kontakPembina);
    
    logAction(data.id, 'Binaan', 'Diperbarui', data.oleh || 'Admin');
    
    return jsonResponse({status: 'success', message: 'Binaan berhasil diperbarui'});
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'updateBinaan error: ' + error.toString()});
  }
}

function deleteData(data) {
  try {
    const { id, tipe } = data;
    
    if (tipe === 'UMKM') {
      const sheet = getSheet(SHEET_UMKM);
      const values = sheet.getDataRange().getValues();
      const rowIndex = values.findIndex(r => r[0] === id);
      
      if (rowIndex > 0) {
        sheet.deleteRow(rowIndex + 1);
        const binaanSheet = getSheet(SHEET_BINAAN);
        const binaanValues = binaanSheet.getDataRange().getValues();
        for (let i = binaanValues.length - 1; i > 0; i--) {
          if (binaanValues[i][1] === id) {
            binaanSheet.deleteRow(i + 1);
          }
        }
      }
      
      logAction(id, 'UMKM', 'Dihapus', data.oleh || 'Admin');
      
    } else if (tipe === 'Binaan') {
      const sheet = getSheet(SHEET_BINAAN);
      const values = sheet.getDataRange().getValues();
      const rowIndex = values.findIndex(r => r[0] === id);
      
      if (rowIndex > 0) {
        sheet.deleteRow(rowIndex + 1);
      }
      
      logAction(id, 'Binaan', 'Dihapus', data.oleh || 'Admin');
    }
    
    return jsonResponse({status: 'success', message: 'Data berhasil dihapus'});
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'deleteData error: ' + error.toString()});
  }
}

// ============================================
// API: BULK IMPORT
// ============================================

function bulkImport(data) {
  try {
    const sheet = getSheet(SHEET_UMKM);
    const imported = [];
    const errors = [];
    
    if (!data.items || !Array.isArray(data.items)) {
      return jsonResponse({status: 'error', message: 'Data items harus berupa array'});
    }
    
    data.items.forEach((item, index) => {
      try {
        const id = generateID('UMKM');
        sheet.appendRow([
          id,
          item.namaUsaha || '',
          item.namaPemilik || '',
          item.noHP || '',
          item.sektor || 'Lainnya',
          item.subSektor || '',
          item.alamat || '',
          item.kecamatan || '',
          item.kabupaten || '',
          item.koordinat || '',
          item.skala || 'Mikro',
          item.tahunBerdiri || new Date().getFullYear(),
          'Aktif',
          'Belum',
          'Scraping Google',
          item.latitude || '',
          item.longitude || '',
          item.foto || '',
          item.nib || '',
          item.produkUnggulan || '',
          item.legalitas || '',
          item.marketplace || '',
          item.sosmed || '',
          item.urlSumber || '',
          item.confidenceScore || '',
          item.tanggalUpdate || new Date(),
          item.catatanVerifikasi || 'Import awal dari sumber terbuka'
        ]);
        imported.push(id);
        logAction(id, 'UMKM', 'Import Scraping', data.inputBy || 'System');
      } catch (err) {
        errors.push({index, error: err.toString()});
      }
    });
    
    return jsonResponse({
      status: 'success',
      message: 'Berhasil import ' + imported.length + ' dari ' + data.items.length + ' UMKM',
      imported: imported.length,
      failed: errors.length,
      errors: errors
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'bulkImport error: ' + error.toString()});
  }
}

function bulkImportBinaan(data) {
  try {
    const sheet = getSheet(SHEET_BINAAN);
    const imported = [];
    const errors = [];

    if (!data.items || !Array.isArray(data.items)) {
      return jsonResponse({status: 'error', message: 'Data items harus berupa array'});
    }

    data.items.forEach((item, index) => {
      try {
        const id = generateID('REL');
        sheet.appendRow([
          id,
          item.idUMKM || '',
          item.namaPembina || '',
          item.tipePembina || '',
          item.namaInstansi || '',
          item.peran || '',
          item.program || '',
          item.tahunMulai || '',
          item.tahunSelesai || 'ongoing',
          item.statusBinaan || 'Aktif',
          item.hasilCapaian || '',
          item.kontakPembina || '',
          item.verifikasi || 'Belum',
          item.jenisBantuan || '',
          item.buktiUrl || '',
          item.confidenceScore || '',
          item.levelVerifikasi || 'Belum Terverifikasi',
          item.tanggalUpdate || new Date()
        ]);
        imported.push(id);
        logAction(id, 'Binaan', 'Import relasi pembinaan', data.inputBy || 'System');
      } catch (err) {
        errors.push({index, error: err.toString()});
      }
    });

    return jsonResponse({
      status: 'success',
      message: 'Berhasil import ' + imported.length + ' dari ' + data.items.length + ' relasi pembinaan',
      imported: imported.length,
      failed: errors.length,
      errors: errors
    });

  } catch (error) {
    return jsonResponse({status: 'error', message: 'bulkImportBinaan error: ' + error.toString()});
  }
}

function getHeaderMap(sheet) {
  const lastColumn = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const map = {};
  headers.forEach(function(header, index) {
    if (header) map[header] = index;
  });
  return map;
}

function rowToObject(headers, row) {
  const obj = {};
  headers.forEach(function(header, index) {
    if (header) obj[header] = row[index];
  });
  return obj;
}

function appendObjectRow(sheet, data) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const row = headers.map(function(header) {
    return data[header] !== undefined ? data[header] : '';
  });
  sheet.appendRow(row);
}

function updateRowByHeader(sheet, rowNumber, updates) {
  const map = getHeaderMap(sheet);
  Object.keys(updates).forEach(function(header) {
    if (map[header] !== undefined) {
      sheet.getRange(rowNumber, map[header] + 1).setValue(updates[header]);
    }
  });
}

function normalizeText(value) {
  return String(value || '').trim().toLowerCase();
}

function normalizeHeader(value) {
  return String(value || '').trim().toLowerCase().replace(/[\s_.-]+/g, '');
}
function normalizeLoose(value) {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .replace(/\b(umkm|usaha|toko|warung|kedai|cv|pt)\b/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function buildDataQualitySummary(umkmRows, binaanRows) {
  const total = umkmRows.length || 0;
  const withCoords = umkmRows.filter(function(r) { return r[15] && r[16]; }).length;
  const withContact = umkmRows.filter(function(r) { return r[3] || r[21] || r[22]; }).length;
  const withKabupaten = umkmRows.filter(function(r) { return r[8]; }).length;
  const withBinaan = {};
  (binaanRows || []).forEach(function(r) {
    if (r[1]) withBinaan[r[1]] = true;
  });

  const seen = {};
  let duplicateCandidates = 0;
  umkmRows.forEach(function(r) {
    const name = normalizeLoose(r[1]);
    if (!name) return;
    const key = name + '|' + normalizeLoose(r[8]);
    if (seen[key]) duplicateCandidates++;
    else seen[key] = true;
  });

  let pendingAIReview = 0;
  try {
    const reviewSheet = getSheet(SHEET_AI_REVIEW);
    const values = reviewSheet.getDataRange().getValues();
    const map = getHeaderMap(reviewSheet);
    pendingAIReview = values.slice(1).filter(function(row) {
      return row[map.Status_Review] === 'Pending';
    }).length;
  } catch (err) {
    pendingAIReview = 0;
  }

  return {
    withCoords: withCoords,
    coordinateCoverage: total ? (withCoords / total) * 100 : 0,
    contactCoverage: total ? (withContact / total) * 100 : 0,
    locationCoverage: total ? (withKabupaten / total) * 100 : 0,
    withBinaan: Object.keys(withBinaan).length,
    duplicateCandidates: duplicateCandidates,
    pendingAIReview: pendingAIReview
  };
}

function findExistingUMKM(namaUsaha, kabupaten) {
  const sheet = getSheet(SHEET_UMKM);
  const values = sheet.getDataRange().getValues();
  const targetName = normalizeLoose(namaUsaha);
  const targetKab = normalizeLoose(kabupaten);
  if (!targetName) return null;

  for (let i = 1; i < values.length; i++) {
    const rowName = normalizeLoose(values[i][1]);
    const rowKab = normalizeLoose(values[i][8]);
    if (rowName === targetName && (!targetKab || rowKab === targetKab)) {
      return { id: values[i][0], rowNumber: i + 1, row: values[i] };
    }
  }
  return null;
}

function updateMissingUMKMFields(rowNumber, valuesByIndex) {
  const sheet = getSheet(SHEET_UMKM);
  Object.keys(valuesByIndex).forEach(function(indexText) {
    const index = Number(indexText);
    const value = valuesByIndex[indexText];
    if (value === undefined || value === null || value === '') return;
    const cell = sheet.getRange(rowNumber, index + 1);
    const current = cell.getValue();
    if (current === '' || current === null) {
      cell.setValue(value);
    }
  });
}

function detectColumnMap(headers) {
  const map = {};
  const normalizedHeaders = headers.map((h, i) => ({ original: h, index: i, norm: normalizeHeader(h) }));

  const rules = [
    { keys: ['namausaha', 'namaumkm', 'namausaha', 'usaha', 'namausahapemilik', 'namabadanusaha'], field: 'namaUsaha' },
    { keys: ['namapemilik', 'pemilik', 'pemilikusaha', 'namapemilikusaha', 'pemiliknama'], field: 'namaPemilik' },
    { keys: ['nohp', 'telepon', 'kontak', 'wa', 'whatsapp', 'nomorhp', 'hp', 'notelp', 'telp'], field: 'noHP' },
    { keys: ['sektor', 'bidang', 'kategori', 'jenisusaha', 'kategoriusaha'], field: 'sektor' },
    { keys: ['subsektor', 'subbidang', 'produkutama'], field: 'subSektor' },
    { keys: ['alamat', 'alamatlengkap', 'lokasi', 'alamatusaha'], field: 'alamat' },
    { keys: ['kabupaten', 'kota', 'daerah', 'wilayah', 'kotakab', 'kabkot'], field: 'kabupaten' },
    { keys: ['kecamatan', 'kec', 'kecamatanlokasi'], field: 'kecamatan' },
    { keys: ['latitude', 'lat', 'koordinatlatitude', 'latitud'], field: 'latitude' },
    { keys: ['longitude', 'lng', 'long', 'koordinatlongitude', 'longitud'], field: 'longitude' },
    { keys: ['koordinat', 'titikkoordinat', 'latlong'], field: 'koordinat' },
    { keys: ['skala', 'skalausaha', 'ukuranusaha', 'level'], field: 'skala' },
    { keys: ['tahunberdiri', 'tahun', 'tahunmulai', 'berdiri'], field: 'tahunBerdiri' },
    { keys: ['produk', 'produkunggulan', 'barang', 'jasa', 'produkkhas'], field: 'produkUnggulan' },
    { keys: ['nib', 'nomorizin', 'nibizin', 'nomorindukberusaha'], field: 'nib' },
    { keys: ['legalitas', 'izin', 'sertifikat', 'legalitasusaha'], field: 'legalitas' },
    { keys: ['marketplace', 'tokoonline', 'ecommerce', 'shopee', 'tokopedia'], field: 'marketplace' },
    { keys: ['sosmed', 'sosialmedia', 'instagram', 'facebook', 'ig', 'fb'], field: 'sosmed' },
    { keys: ['namapembina', 'pembina', 'namainstansipembina', 'fasilitator'], field: 'namaPembina' },
    { keys: ['namainstansi', 'instansi', 'instansipembina', 'lembaga', 'institusi'], field: 'namaInstansi' },
    { keys: ['tipepembina', 'jenispembina', 'tipeinstansi'], field: 'tipePembina' },
    { keys: ['peran', 'peranpembina', 'posisi', 'role'], field: 'peran' },
    { keys: ['program', 'kegiatan', 'bantuan', 'programbantuan', 'jenisbantuan'], field: 'program' },
    { keys: ['tahunmulai', 'tahunprogram', 'tahunbantuan', 'periode'], field: 'tahunMulai' },
    { keys: ['tahunselesai', 'tahunakhir', 'selesai'], field: 'tahunSelesai' },
    { keys: ['statusbinaan', 'statuspembinaan'], field: 'statusBinaan' },
    { keys: ['hasilcapaian', 'capaian', 'hasil'], field: 'hasilCapaian' },
    { keys: ['kontakpembina', 'kontakinstansi', 'telppembina'], field: 'kontakPembina' },
    { keys: ['buktiurl', 'urlbukti', 'bukti', 'urlsumber'], field: 'buktiUrl' },
    { keys: ['confidence', 'confidencescore', 'skorkepercayaan', 'score'], field: 'confidenceScore' },
    { keys: ['urlsumber', 'sumberdata', 'sumber', 'link'], field: 'urlSumber' }
  ];

  rules.forEach(rule => {
    for (let i = 0; i < normalizedHeaders.length; i++) {
      if (rule.keys.includes(normalizedHeaders[i].norm)) {
        map[rule.field] = normalizedHeaders[i].index;
        break;
      }
    }
  });

  return map;
}

function processExcelImport(data) {
  try {
    if (!data.items || !Array.isArray(data.items) || data.items.length === 0) {
      return jsonResponse({status: 'error', message: 'Data items kosong atau bukan array'});
    }

    const headers = Object.keys(data.items[0]);
    const colMap = detectColumnMap(headers);
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    const importedUMKM = [];
    const importedBinaan = [];
    const errors = [];
    const now = new Date();
    const inputBy = data.inputBy || 'System';

    data.items.forEach(function(item, index) {
      try {
        const getValue = function(field) {
          const idx = colMap[field];
          return idx !== undefined ? (item[headers[idx]] || '') : '';
        };

        const namaUsaha = String(getValue('namaUsaha') || getValue('namaPemilik') || '').trim();
        if (!namaUsaha) return;

        let kabupaten = getValue('kabupaten');
        const knownKab = ['Bangka', 'Bangka Barat', 'Bangka Selatan', 'Bangka Tengah', 'Belitung', 'Belitung Timur', 'Pangkalpinang'];
        if (!kabupaten) {
          knownKab.forEach(function(k) {
            Object.values(item).forEach(function(v) {
              if (String(v).toLowerCase().includes(k.toLowerCase())) kabupaten = k;
            });
          });
        }

        let latitude = getValue('latitude');
        let longitude = getValue('longitude');
        const koordinat = getValue('koordinat');
        if (!latitude && !longitude && koordinat) {
          const coords = String(koordinat).match(/[-+]?\d*\.?\d+/g);
          if (coords && coords.length >= 2) {
            latitude = coords[0];
            longitude = coords[1];
          }
        }

        let sektor = getValue('sektor') || 'Lainnya';
        const knownSektor = ['Kuliner', 'Kerajinan', 'Pertanian', 'Perikanan', 'Jasa', 'Perdagangan'];
        if (!knownSektor.includes(sektor)) {
          knownSektor.forEach(function(s) {
            if (String(sektor).toLowerCase().includes(s.toLowerCase())) sektor = s;
          });
        }

        const existing = findExistingUMKM(namaUsaha, kabupaten);
        let idUMKM = existing ? existing.id : generateID('UMKM');
        if (existing) {
          updateMissingUMKMFields(existing.rowNumber, {
            2: getValue('namaPemilik'),
            3: getValue('noHP'),
            4: sektor,
            5: getValue('subSektor'),
            6: getValue('alamat'),
            7: getValue('kecamatan'),
            8: kabupaten || '',
            9: koordinat,
            10: getValue('skala') || 'Mikro',
            11: getValue('tahunBerdiri'),
            15: latitude,
            16: longitude,
            18: getValue('nib'),
            19: getValue('produkUnggulan'),
            20: getValue('legalitas'),
            21: getValue('marketplace'),
            22: getValue('sosmed'),
            23: getValue('urlSumber') || '',
            24: getValue('confidenceScore') || '',
            25: now,
            26: 'Diperkaya dari Import Excel Kemenkeu'
          });
          updatedUMKM.push(idUMKM);
          skippedDuplicates.push({index: index, id: idUMKM, namaUsaha: namaUsaha});
          logAction(idUMKM, 'UMKM', 'Update field kosong dari Import Excel', inputBy);
        } else {
          umkmSheet.appendRow([
            idUMKM,
            namaUsaha,
            getValue('namaPemilik'),
            getValue('noHP'),
            sektor,
            getValue('subSektor'),
            getValue('alamat'),
            getValue('kecamatan'),
            kabupaten || '',
            koordinat,
            getValue('skala') || 'Mikro',
            getValue('tahunBerdiri') || now.getFullYear(),
            'Aktif',
            'Belum',
            'Import Excel Kemenkeu',
            latitude,
            longitude,
            '',
            getValue('nib'),
            getValue('produkUnggulan'),
            getValue('legalitas'),
            getValue('marketplace'),
            getValue('sosmed'),
            getValue('urlSumber') || '',
            getValue('confidenceScore') || '',
            now,
            'Import dari Excel UMKM Kemenkeu'
          ]);
          importedUMKM.push(idUMKM);
          logAction(idUMKM, 'UMKM', 'Import Excel', inputBy);
        }

        const namaPembina = getValue('namaPembina');
        const namaInstansi = getValue('namaInstansi');
        const program = getValue('program');
        if (namaPembina || namaInstansi || program) {
          const idRelasi = generateID('REL');
          binaanSheet.appendRow([
            idRelasi,
            idUMKM,
            namaPembina || namaInstansi || 'Pembina',
            getValue('tipePembina') || 'Pemerintah',
            namaInstansi || namaPembina || '',
            getValue('peran') || 'Dukungan',
            program || '',
            getValue('tahunMulai') || now.getFullYear(),
            getValue('tahunSelesai') || 'ongoing',
            getValue('statusBinaan') || 'Aktif',
            getValue('hasilCapaian') || '',
            getValue('kontakPembina') || '',
            'Belum',
            program || '',
            getValue('buktiUrl') || getValue('urlSumber') || '',
            getValue('confidenceScore') || '',
            'Belum Terverifikasi',
            now
          ]);
          importedBinaan.push(idRelasi);
          logAction(idRelasi, 'Binaan', 'Import Excel', inputBy);
        }
      } catch (err) {
        errors.push({index: index, error: err.toString()});
      }
    });

    const mappedFields = Object.keys(colMap).map(function(k) {
      return k + '=' + headers[colMap[k]];
    });

    return jsonResponse({
      status: 'success',
      message: 'Berhasil import ' + importedUMKM.length + ' UMKM dan ' + importedBinaan.length + ' binaan',
      importedUMKM: importedUMKM.length,
      importedBinaan: importedBinaan.length,
      failed: errors.length,
      errors: errors,
      mappedFields: mappedFields
    });
  } catch (error) {
    return jsonResponse({status: 'error', message: 'processExcelImport error: ' + error.toString()});
  }
}

// ============================================
// API: AI SCRAPER REVIEW WORKFLOW
// ============================================

function getAIStatus() {
  try {
    const props = PropertiesService.getScriptProperties();
    const hasKey = !!props.getProperty(OPENAI_API_KEY_PROPERTY);
    const model = props.getProperty(OPENAI_MODEL_PROPERTY) || 'gpt-4o-mini';
    return jsonResponse({status: 'success', hasKey: hasKey, model: model});
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getAIStatus error: ' + error.toString()});
  }
}

function setOpenAIKey(data) {
  try {
    if (!data.apiKey || String(data.apiKey).trim().length < 20) {
      return jsonResponse({status: 'error', message: 'API key tidak valid'});
    }
    const props = PropertiesService.getScriptProperties();
    props.setProperty(OPENAI_API_KEY_PROPERTY, String(data.apiKey).trim());
    props.setProperty(OPENAI_MODEL_PROPERTY, data.model || 'gpt-4o-mini');
    return jsonResponse({status: 'success', message: 'OpenAI API key berhasil disimpan'});
  } catch (error) {
    return jsonResponse({status: 'error', message: 'setOpenAIKey error: ' + error.toString()});
  }
}

function addAIInput(data) {
  try {
    const sheet = getSheet(SHEET_AI_INPUT);
    const id = generateID('AIIN');
    appendObjectRow(sheet, {
      ID_Input: id,
      Timestamp: new Date(),
      Input_Teks: data.text || '',
      URL_Sumber: data.urlSumber || '',
      Status: 'Pending',
      Processed_At: '',
      Error_Message: ''
    });
    return jsonResponse({status: 'success', message: 'Input AI masuk antrian review', idInput: id});
  } catch (error) {
    return jsonResponse({status: 'error', message: 'addAIInput error: ' + error.toString()});
  }
}

function parseAIInput(data) {
  try {
    const inputSheet = getSheet(SHEET_AI_INPUT);
    const values = inputSheet.getDataRange().getValues();
    const headers = values[0];
    const map = getHeaderMap(inputSheet);
    let targetRow = -1;
    let target = null;

    for (let i = 1; i < values.length; i++) {
      const item = rowToObject(headers, values[i]);
      if (data.idInput && item.ID_Input === data.idInput) {
        targetRow = i + 1;
        target = item;
        break;
      }
      if (!data.idInput && item.Status !== 'Processed') {
        targetRow = i + 1;
        target = item;
        break;
      }
    }

    if (!target) {
      return jsonResponse({status: 'error', message: 'Tidak ada input AI yang perlu diproses'});
    }

    if (!target.Input_Teks) {
      updateRowByHeader(inputSheet, targetRow, {Status: 'Error', Error_Message: 'Input teks kosong'});
      return jsonResponse({status: 'error', message: 'Input teks kosong'});
    }

    const parsed = parseUMKMWithOpenAI(target.Input_Teks, target.URL_Sumber, data.template);
    const reviewCount = saveAIParsedToReview(parsed, target.ID_Input, target.URL_Sumber);

    updateRowByHeader(inputSheet, targetRow, {
      Status: 'Processed',
      Processed_At: new Date(),
      Error_Message: ''
    });

    return jsonResponse({
      status: 'success',
      message: 'AI berhasil memproses input ke sheet review',
      idInput: target.ID_Input,
      reviewCount: reviewCount
    });
  } catch (error) {
    return jsonResponse({status: 'error', message: 'parseAIInput error: ' + error.toString()});
  }
}

function getAIPromptByTemplate(template, text, urlSumber) {
  const baseInstructions =
    'Anda adalah parser data UMKM Provinsi Kepulauan Bangka Belitung. ' +
    'Ekstrak kandidat UMKM dan relasi pembinaan dari teks. ' +
    'Jangan mengarang. Jika tidak ada data, gunakan string kosong atau array kosong. ' +
    'Selalu kembalikan JSON valid dengan struktur: {"umkm":[],"relasiPembinaan":[]}. ' +
    'Field umkm: namaUsaha,namaPemilik,noHP,sektor,subSektor,alamat,kecamatan,kabupaten,koordinat,skala,tahunBerdiri,latitude,longitude,produkUnggulan,nib,legalitas,marketplace,sosmed,confidenceScore,catatanAI. ' +
    'Field relasiPembinaan: namaUsaha,namaPembina,tipePembina,namaInstansi,peran,program,tahunMulai,tahunSelesai,statusBinaan,jenisBantuan,buktiUrl,confidenceScore,levelVerifikasi,catatanAI. ' +
    'Sektor hanya salah satu: Kuliner, Kerajinan, Pertanian, Perikanan, Jasa, Perdagangan, Lainnya. ' +
    'Kabupaten/kota hanya salah satu jika diketahui: Bangka, Bangka Barat, Bangka Selatan, Bangka Tengah, Belitung, Belitung Timur, Pangkalpinang. ';

  const templates = {
    website_disperindag: baseInstructions +
      'Teks ini berasal dari website instansi (Disperindag/dinas terkait). ' +
      'Biasanya berupa daftar/tabel UMKM binaan. ' +
      'Ekstrak setiap UMKM beserta detailnya. Jika ada nama instansi pembina dan program, masukkan ke relasiPembinaan. ' +
      'Perhatikan pemisah antar entri (baris baru, tanda "---", nomor urut, dll). ',
    instagram: baseInstructions +
      'Teks ini berasal dari bio Instagram UMKM. ' +
      'Biasanya formatnya: nama usaha, jenis produk, kontak WA, lokasi. ' +
      'Ekstrak nama usaha dari username atau bio. Nomor HP dari angka yang diawali 08/+62. ' +
      'Produk unggulan dari deskripsi barang/jasa. Lokasi/kabupaten jika disebutkan. ' +
      'Confidence score 50-70 karena data dari sosial media terbatas. ',
    googlemaps: baseInstructions +
      'Teks ini berasal dari Google Maps. ' +
      'Biasanya formatnya: nama tempat, alamat lengkap, koordinat lat/lng, rating, kategori. ' +
      'Ekstrak koordinat dari format angka desimal (contoh: -2.1293, 106.1094). ' +
      'Kategori Google Maps bisa dipetakan ke sektor: Toko makanan->Kuliner, Toko kerajinan->Kerajinan, dll. ',
    artikel_media: baseInstructions +
      'Teks ini adalah paragraf artikel media lokal tentang UMKM. ' +
      'Cari semua UMKM yang disebutkan dalam artikel. ' +
      'Ekstrak nama usaha, nama pemilik, lokasi, tahun berdiri, jumlah karyawan, kontak, dan jenis produk. ' +
      'Jika disebutkan instansi pembina atau program pendampingan, masukkan ke relasiPembinaan. ',
    laporan_kementerian: baseInstructions +
      'Teks ini berasal dari laporan/tabel kementerian atau instansi pemerintah. ' +
      'Biasanya format tabel dengan kolom: No, Nama Usaha, Pemilik, Sektor, Kabupaten, Kontak, Pembina, Program. ' +
      'Ekstrak setiap baris sebagai UMKM. Jika ada kolom pembina/instansi/program, masukkan ke relasiPembinaan. ' +
      'Perhatikan delimiter seperti tab, pipe "|", atau format tabel. ',
    generic: baseInstructions
  };

  return (templates[template] || templates.generic) +
    'URL sumber: ' + (urlSumber || '') + '\n\nTeks:\n' + text;
}

function parseUMKMWithOpenAI(text, urlSumber, template) {
  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty(OPENAI_API_KEY_PROPERTY);
  const model = props.getProperty(OPENAI_MODEL_PROPERTY) || 'gpt-4o-mini';

  if (!apiKey) {
    throw new Error('OpenAI API key belum disimpan. Simpan dulu dari tab AI Scraper.');
  }

  const prompt = getAIPromptByTemplate(template, text, urlSumber);

  const response = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post',
    muteHttpExceptions: true,
    headers: {
      Authorization: 'Bearer ' + apiKey,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify({
      model: model,
      messages: [
        {role: 'system', content: 'Anda mengekstrak data menjadi JSON valid tanpa penjelasan.'},
        {role: 'user', content: prompt}
      ],
      temperature: 0.1,
      response_format: {type: 'json_object'}
    })
  });

  const statusCode = response.getResponseCode();
  const body = response.getContentText();
  if (statusCode < 200 || statusCode >= 300) {
    throw new Error('OpenAI API error ' + statusCode + ': ' + body);
  }

  const result = JSON.parse(body);
  const content = result.choices && result.choices[0] && result.choices[0].message
    ? result.choices[0].message.content
    : '';
  if (!content) {
    throw new Error('Respons OpenAI kosong');
  }

  return JSON.parse(content);
}

function saveAIParsedToReview(parsed, idInput, urlSumber) {
  const sheet = getSheet(SHEET_AI_REVIEW);
  let count = 0;
  const now = new Date();
  const umkmItems = Array.isArray(parsed.umkm) ? parsed.umkm : [];
  const relasiItems = Array.isArray(parsed.relasiPembinaan) ? parsed.relasiPembinaan : [];

  umkmItems.forEach(function(item) {
    if (!item.namaUsaha) return;
    appendObjectRow(sheet, {
      ID_Review: generateID('AIRV'),
      Timestamp: now,
      ID_Input: idInput,
      Tipe_Data: 'UMKM',
      Nama_Usaha: item.namaUsaha || '',
      Nama_Pemilik: item.namaPemilik || '',
      No_HP: item.noHP || '',
      Sektor: item.sektor || 'Lainnya',
      Sub_Sektor: item.subSektor || '',
      Alamat: item.alamat || '',
      Kecamatan: item.kecamatan || '',
      Kabupaten: item.kabupaten || '',
      Koordinat: item.koordinat || '',
      Skala: item.skala || 'Mikro',
      Tahun_Berdiri: item.tahunBerdiri || '',
      Latitude: item.latitude || '',
      Longitude: item.longitude || '',
      Produk_Unggulan: item.produkUnggulan || '',
      NIB: item.nib || '',
      Legalitas: item.legalitas || '',
      Marketplace: item.marketplace || '',
      Sosmed: item.sosmed || '',
      URL_Sumber: urlSumber || '',
      Confidence_Score: item.confidenceScore || 50,
      Level_Verifikasi: 'AI Candidate',
      Status_Review: 'Pending',
      Catatan_AI: item.catatanAI || ''
    });
    count++;
  });

  relasiItems.forEach(function(item) {
    if (!item.namaUsaha && !item.namaPembina) return;
    appendObjectRow(sheet, {
      ID_Review: generateID('AIRV'),
      Timestamp: now,
      ID_Input: idInput,
      Tipe_Data: 'Relasi',
      Nama_Usaha: item.namaUsaha || '',
      Nama_Pembina: item.namaPembina || '',
      Tipe_Pembina: item.tipePembina || '',
      Nama_Instansi: item.namaInstansi || '',
      Peran: item.peran || '',
      Program: item.program || '',
      Tahun_Mulai: item.tahunMulai || '',
      Tahun_Selesai: item.tahunSelesai || 'ongoing',
      Status_Binaan: item.statusBinaan || 'Aktif',
      Jenis_Bantuan: item.jenisBantuan || '',
      Bukti_URL: item.buktiUrl || urlSumber || '',
      URL_Sumber: urlSumber || '',
      Confidence_Score: item.confidenceScore || 50,
      Level_Verifikasi: item.levelVerifikasi || 'AI Candidate',
      Status_Review: 'Pending',
      Catatan_AI: item.catatanAI || ''
    });
    count++;
  });

  return count;
}

function getAIReviewList(params) {
  try {
    const sheet = getSheet(SHEET_AI_REVIEW);
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonResponse({status: 'success', total: 0, data: []});
    }

    const headers = values[0];
    const filter = params && params.filter ? params.filter : 'Pending';
    let rows = values.slice(1).map(function(row) {
      const obj = rowToObject(headers, row);
      if (obj.Status_Review === 'Pending' && obj.Nama_Usaha) {
        const existing = findExistingUMKM(obj.Nama_Usaha, obj.Kabupaten);
        if (existing) obj.Potensi_Duplikat_ID = existing.id;
      }
      return obj;
    });

    if (filter && filter !== 'all') {
      rows = rows.filter(function(item) {
        return String(item.Status_Review || '') === filter;
      });
    }

    rows = rows.slice(-100).reverse();
    return jsonResponse({status: 'success', total: rows.length, data: rows});
  } catch (error) {
    return jsonResponse({status: 'error', message: 'getAIReviewList error: ' + error.toString()});
  }
}

function approveAIReview(data) {
  try {
    const sheet = getSheet(SHEET_AI_REVIEW);
    const values = sheet.getDataRange().getValues();
    const headers = values[0];
    let rowNumber = -1;
    let item = null;

    for (let i = 1; i < values.length; i++) {
      const obj = rowToObject(headers, values[i]);
      if (obj.ID_Review === data.idReview) {
        rowNumber = i + 1;
        item = obj;
        break;
      }
    }

    if (!item) {
      return jsonResponse({status: 'error', message: 'Review tidak ditemukan'});
    }
    if (item.Status_Review === 'Approved') {
      return jsonResponse({status: 'error', message: 'Review sudah pernah di-approve'});
    }

    let createdId = '';
    if (item.Tipe_Data === 'UMKM') {
      createdId = createUMKMFromReview(item);
    } else if (item.Tipe_Data === 'Relasi') {
      createdId = createRelasiFromReview(item);
    } else {
      return jsonResponse({status: 'error', message: 'Tipe review tidak dikenal'});
    }

    updateRowByHeader(sheet, rowNumber, {
      Status_Review: 'Approved',
      Created_ID: createdId
    });

    return jsonResponse({status: 'success', message: 'Data review berhasil masuk database', createdId: createdId});
  } catch (error) {
    return jsonResponse({status: 'error', message: 'approveAIReview error: ' + error.toString()});
  }
}

function rejectAIReview(data) {
  try {
    const sheet = getSheet(SHEET_AI_REVIEW);
    const values = sheet.getDataRange().getValues();
    const map = getHeaderMap(sheet);

    for (let i = 1; i < values.length; i++) {
      if (values[i][map.ID_Review] === data.idReview) {
        updateRowByHeader(sheet, i + 1, {
          Status_Review: 'Rejected',
          Catatan_AI: (values[i][map.Catatan_AI] || '') + ' | Rejected: ' + (data.reason || '')
        });
        return jsonResponse({status: 'success', message: 'Review ditolak'});
      }
    }

    return jsonResponse({status: 'error', message: 'Review tidak ditemukan'});
  } catch (error) {
    return jsonResponse({status: 'error', message: 'rejectAIReview error: ' + error.toString()});
  }
}

function findExistingUMKMId(namaUsaha, kabupaten) {
  const sheet = getSheet(SHEET_UMKM);
  const rows = sheet.getDataRange().getValues().slice(1);
  const targetName = normalizeText(namaUsaha);
  const targetKab = normalizeText(kabupaten);

  for (let i = 0; i < rows.length; i++) {
    const sameName = normalizeText(rows[i][1]) === targetName;
    const sameKab = !targetKab || normalizeText(rows[i][8]) === targetKab;
    if (sameName && sameKab) return rows[i][0];
  }
  return '';
}

function createUMKMFromReview(item) {
  const existing = findExistingUMKM(item.Nama_Usaha, item.Kabupaten);
  if (existing) {
    updateMissingUMKMFields(existing.rowNumber, {
      2: item.Nama_Pemilik || '',
      3: item.No_HP || '',
      5: item.Sub_Sektor || '',
      6: item.Alamat || '',
      7: item.Kecamatan || '',
      15: item.Latitude || '',
      16: item.Longitude || '',
      18: item.NIB || '',
      19: item.Produk_Unggulan || '',
      20: item.Legalitas || '',
      21: item.Marketplace || '',
      22: item.Sosmed || '',
      23: item.URL_Sumber || '',
      24: item.Confidence_Score || '',
      25: new Date(),
      26: item.Catatan_AI || 'Diperkaya dari AI Review'
    });
    logAction(existing.id, 'UMKM', 'Update field kosong dari AI Review', 'Admin');
    return existing.id;
  }

  const sheet = getSheet(SHEET_UMKM);
  const id = generateID('UMKM');
  sheet.appendRow([
    id,
    item.Nama_Usaha || '',
    item.Nama_Pemilik || '',
    item.No_HP || '',
    item.Sektor || 'Lainnya',
    item.Sub_Sektor || '',
    item.Alamat || '',
    item.Kecamatan || '',
    item.Kabupaten || '',
    item.Koordinat || '',
    item.Skala || 'Mikro',
    item.Tahun_Berdiri || '',
    'Aktif',
    'Belum',
    'AI Review',
    item.Latitude || '',
    item.Longitude || '',
    '',
    item.NIB || '',
    item.Produk_Unggulan || '',
    item.Legalitas || '',
    item.Marketplace || '',
    item.Sosmed || '',
    item.URL_Sumber || '',
    item.Confidence_Score || '',
    new Date(),
    item.Catatan_AI || ''
  ]);
  logAction(id, 'UMKM', 'Approved dari AI Review', 'Admin');
  return id;
}

function createRelasiFromReview(item) {
  const existing = findExistingUMKM(item.Nama_Usaha, item.Kabupaten);
  let idUMKM = item.ID_UMKM_Linked || (existing ? existing.id : '');
  if (!idUMKM && item.Nama_Usaha) {
    idUMKM = createUMKMFromReview(item);
  }
  if (!idUMKM) {
    throw new Error('Relasi tidak punya UMKM terkait. Isi Nama_Usaha atau ID_UMKM_Linked.');
  }

  const sheet = getSheet(SHEET_BINAAN);
  const id = generateID('REL');
  sheet.appendRow([
    id,
    idUMKM,
    item.Nama_Pembina || '',
    item.Tipe_Pembina || '',
    item.Nama_Instansi || '',
    item.Peran || '',
    item.Program || '',
    item.Tahun_Mulai || '',
    item.Tahun_Selesai || 'ongoing',
    item.Status_Binaan || 'Aktif',
    '',
    '',
    'Belum',
    item.Jenis_Bantuan || '',
    item.Bukti_URL || item.URL_Sumber || '',
    item.Confidence_Score || '',
    item.Level_Verifikasi || 'AI Candidate',
    new Date()
  ]);
  logAction(id, 'Binaan', 'Approved dari AI Review', 'Admin');
  return id;
}

// ============================================
// API: GENERATE REPORT
// ============================================

function generateReport(data) {
  try {
    const umkmSheet = getSheet(SHEET_UMKM);
    const binaanSheet = getSheet(SHEET_BINAAN);
    
    const umkmData = umkmSheet.getDataRange().getValues().slice(1);
    const binaanData = binaanSheet.getDataRange().getValues().slice(1);
    
    const summary = {
      generatedAt: new Date().toLocaleString('id-ID'),
      totalUMKM: umkmData.length,
      totalBinaan: binaanData.length,
      bySektor: {},
      byKabupaten: {},
      bySkala: {},
      byTipePembina: {},
      byPeran: {},
      verificationStatus: {
        terverifikasi: umkmData.filter(r => r[13] === 'Terverifikasi').length,
        belum: umkmData.filter(r => !r[13] || r[13] === 'Belum').length
      }
    };
    
    umkmData.forEach(r => {
      const sektor = r[4] || 'Lainnya';
      summary.bySektor[sektor] = (summary.bySektor[sektor] || 0) + 1;
      
      const kab = r[8] || 'Unknown';
      summary.byKabupaten[kab] = (summary.byKabupaten[kab] || 0) + 1;
      
      const skala = r[10] || 'Unknown';
      summary.bySkala[skala] = (summary.bySkala[skala] || 0) + 1;
    });
    
    binaanData.forEach(r => {
      const tipe = r[3] || 'Unknown';
      summary.byTipePembina[tipe] = (summary.byTipePembina[tipe] || 0) + 1;
      
      const peran = r[5] || 'Unknown';
      summary.byPeran[peran] = (summary.byPeran[peran] || 0) + 1;
    });
    
    return jsonResponse({
      status: 'success',
      report: summary
    });
    
  } catch (error) {
    return jsonResponse({status: 'error', message: 'generateReport error: ' + error.toString()});
  }
}




