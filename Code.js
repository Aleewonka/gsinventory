// === [KODE SUPER LENGKAP V10.6 - PAGE_SIZE FIX - CODE.GS] ===

// --- KONSTANTA GLOBAL ---
const SS_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
const MASTER_SHEET = "Master Barang";
const STOCK_IN_LOG_SHEET = "Stok Masuk";
const STOCK_OUT_LOG_SHEET = "Stok Keluar";
const TRANSAKSI_MASUK_SHEET = "Transaksi Masuk";
const TRANSAKSI_KELUAR_SHEET = "Transaksi Keluar";
const REKAP_SHEET = "Rekap Stok";
const OPNAME_SHEET = "Stok Opname";
const LAPORAN_SHEET = "Laporan Penyesuaian";
const SETUP_SHEET = "Setup";
const SUPPLIER_SHEET = "Supplier";
const PENERIMA_SHEET = "Penerima";
const LOKASI_SHEET = "Lokasi";
const PAGE_SIZE = 50000;

// --- FUNGSI UTAMA & UTILITY ---
function doGet(e) {
  let template = HtmlService.createTemplateFromFile('index');
  return template.evaluate()
    .setTitle('Aplikasi Stok Gudang Pro')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, user-scalable=no');
}

function include(filename) { return HtmlService.createHtmlOutputFromFile(filename).getContent(); }

// ===================================================================
// === FUNGSI OPTIMASI: MENGAMBIL SEMUA DATA AWAL DALAM 1 PANGGILAN ===
// ===================================================================
function getInitialSetupData() {
  const cache = CacheService.getScriptCache();
  const cachedData = cache.get('initial_setup_data_light'); // Menggunakan key cache baru yang lebih ringan
  if (cachedData != null) {
    return JSON.parse(cachedData);
  }

  const data = {
    // products: getProductsWithDetails(), // *** DIPERBAIKI: Dihapus agar tidak memuat semua produk di awal ***
    companyInfo: getCompanyInfo(),
    unitList: getListFromSheet(SETUP_SHEET, "C"),
    supplierList: getListFromSheet(SUPPLIER_SHEET, "A"),
    recipientList: getListFromSheet(PENERIMA_SHEET, "A"),
    locationList: getListFromSheet(LOKASI_SHEET, "A")
  };

  cache.put('initial_setup_data_light', JSON.stringify(data), 600);
  return data;
}

/**
 * *** FUNGSI BARU ***
 * Mencari produk berdasarkan kata kunci untuk digunakan oleh Select2 AJAX.
 * Mengembalikan hasil dalam jumlah terbatas agar respons tetap cepat dan kecil.
 */
function searchProducts(searchTerm) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(MASTER_SHEET);
    if (sheet.getLastRow() < 2) return { results: [] };
    
    const allProducts = sheet.getRange("B2:J" + sheet.getLastRow()).getValues();
    let filteredProducts = [];
    const term = searchTerm ? searchTerm.toString().toLowerCase() : '';

    for (let i = 0; i < allProducts.length; i++) {
        const r = allProducts[i];
        const id = r[0] ? r[0].toString() : '';
        const nama = r[1] ? r[1].toString() : '';

        if (id && nama && (term === '' || id.toLowerCase().includes(term) || nama.toLowerCase().includes(term))) {
            filteredProducts.push({
                id: r[0],
                text: `${r[0]} - ${r[1]}`,
                nama: r[1],
                satuan: r[2],
                stok: r[6] || 0,
                hargaBeli: r[7] || 0,
                hargaJual: r[8] || 0
            });
        }
        // Batasi hasil pencarian hingga 100 untuk memastikan respons selalu cepat
        if (filteredProducts.length >= 100) {
            break;
        }
    }
    return { results: filteredProducts };
  } catch (e) {
    // Kembalikan hasil kosong jika terjadi error
    return { results: [] };
  }
}


function getCompanyInfo() {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(SETUP_SHEET);
    const info = sheet.getRange("B1:B4").getValues();
    return {
      title: info[0][0] || "Nama Usaha Anda",
      address: info[1][0] || "Alamat Perusahaan Anda",
      phone: info[2][0] || "No. Telepon Anda",
      email: info[3][0] || "Email Anda"
    };
  } catch (e) {
    return { title: "Nama Usaha", address: "Alamat", phone: "Telepon", email: "Email" };
  }
}

function getListFromSheet(sheetName, column = "A") {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return [];
    const rangeAddress = `${column}2:${column}${sheet.getLastRow()}`;
    return sheet.getRange(rangeAddress).getValues().flat().filter(String);
  } catch (e) {
    return [];
  }
}

function clearAllCaches() {
  CacheService.getScriptCache().removeAll(['initial_setup_data_light']);
}
// ===================================================================

function readData(sheetName, page = 1, searchTerm = null) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    if (!sheet) throw new Error(`Sheet dengan nama "${sheetName}" tidak ditemukan.`);
    if (sheet.getLastRow() <= 1) return {
      data: [],
      totalPages: 0,
      currentPage: 1
    };

    let allValues;
    if (sheetName === LAPORAN_SHEET && sheet.getLastRow() > 1) {
      const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
      range.sort({ column: 2, ascending: false });
      allValues = range.getValues();
    } else {
      allValues = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    }

    if (sheetName === MASTER_SHEET && searchTerm && searchTerm.trim() !== '') {
      const term = searchTerm.toLowerCase();
      allValues = allValues.filter(row => {
        const kodeBarang = (row[1] || '').toString().toLowerCase();
        const namaBarang = (row[2] || '').toString().toLowerCase();
        const lokasi = (row[4] || '').toString().toLowerCase();
        return kodeBarang.includes(term) || namaBarang.includes(term) || lokasi.includes(term);
      });
    }

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const totalRows = allValues.length;
    const totalPages = Math.ceil(totalRows / PAGE_SIZE) || 1;
    const startIndex = (page - 1) * PAGE_SIZE;
    const pageValues = allValues.slice(startIndex, startIndex + PAGE_SIZE);

    const data = pageValues.map(row => {
      let obj = {};
      headers.forEach((header, i) => {
        let value = row[i];
        if (header.toLowerCase().includes('tanggal') && value instanceof Date) {
          obj[header] = Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
        } else {
          obj[header] = value;
        }
      });
      return obj;
    });
    return {
      data: data,
      totalPages: totalPages,
      currentPage: page
    };
  } catch (e) {
    return { error: e.toString() };
  }
}

function refreshAllCalculations() {
  const ss = SpreadsheetApp.openById(SS_ID);
  const masterSheet = ss.getSheetByName(MASTER_SHEET);
  const inSheet = ss.getSheetByName(STOCK_IN_LOG_SHEET);
  const outSheet = ss.getSheetByName(STOCK_OUT_LOG_SHEET);
  const rekapSheet = ss.getSheetByName(REKAP_SHEET);
  if (!masterSheet || !inSheet || !outSheet || !rekapSheet) throw new Error("Satu atau lebih sheet utama tidak ditemukan.");

  const masterData = masterSheet.getLastRow() > 1 ? masterSheet.getRange("A2:J" + masterSheet.getLastRow()).getValues() : [];
  const inData = inSheet.getLastRow() > 1 ? inSheet.getRange("C2:E" + inSheet.getLastRow()).getValues() : [];
  const outData = outSheet.getLastRow() > 1 ? outSheet.getRange("C2:E" + outSheet.getLastRow()).getValues() : [];

  const rekapMap = new Map();
  masterData.forEach(row => {
    if (row[1]) rekapMap.set(row[1], {
      id: row[0],
      namaBarang: row[2],
      stokMinimum: row[5] || 0,
      stokAwal: Number(row[6]) || 0,
      totalMasuk: 0,
      totalKeluar: 0
    });
  });

  inData.forEach(row => { if (rekapMap.has(row[0])) rekapMap.get(row[0]).totalMasuk += (Number(row[2]) || 0); });
  outData.forEach(row => { if (rekapMap.has(row[0])) rekapMap.get(row[0]).totalKeluar += (Number(row[2]) || 0); });

  const rekapDataForSheet = [];
  for (const [kodeBarang, data] of rekapMap.entries()) {
    data.stokAkhir = data.stokAwal + data.totalMasuk - data.totalKeluar;
    if (data.stokAkhir <= 0) data.status = "Habis";
    else if (data.stokAkhir <= data.stokMinimum) data.status = "Minimum";
    else data.status = "Normal";
    rekapDataForSheet.push([data.id, kodeBarang, data.namaBarang, data.stokAwal, data.totalMasuk, data.totalKeluar, data.stokAkhir, data.status]);
  }

  if (rekapSheet.getLastRow() > 1) rekapSheet.getRange(2, 1, rekapSheet.getLastRow() - 1, rekapSheet.getLastColumn()).clearContent();
  if (rekapDataForSheet.length > 0) rekapSheet.getRange(2, 1, rekapDataForSheet.length, rekapDataForSheet[0].length).setValues(rekapDataForSheet);

  if (rekapDataForSheet.length > 0 && masterData.length > 0) {
    const masterRange = masterSheet.getRange(2, 1, masterData.length, masterData[0].length);
    const masterValues = masterRange.getValues();
    const masterMap = new Map(masterValues.map((row, index) => [row[1], index]));
    rekapDataForSheet.forEach((rekapRow) => {
      const kodeBarang = rekapRow[1];
      if (masterMap.has(kodeBarang)) masterValues[masterMap.get(kodeBarang)][7] = rekapRow[6];
    });
    masterRange.setValues(masterValues);
  }

  updateStokOpnameSheet();
  clearAllCaches();
  return { status: "success", message: "Semua data berhasil di-refresh." };
}

function updateStokOpnameSheet() {
  const ss = SpreadsheetApp.openById(SS_ID);
  const opnameSheet = ss.getSheetByName(OPNAME_SHEET);
  const masterSheet = ss.getSheetByName(MASTER_SHEET);
  if (!opnameSheet || !masterSheet || masterSheet.getLastRow() < 2) {
    if (opnameSheet && opnameSheet.getLastRow() > 1) opnameSheet.getRange(2, 1, opnameSheet.getLastRow() - 1, opnameSheet.getLastColumn()).clearContent();
    return;
  }
  const masterData = masterSheet.getRange("B2:H" + masterSheet.getLastRow()).getValues();
  const opnameDataForSheet = masterData.map((row, index) => [index + 1, '', row[0], row[1], row[6]]);
  if (opnameSheet.getLastRow() > 1) opnameSheet.getRange(2, 1, opnameSheet.getLastRow() - 1, opnameSheet.getLastColumn()).clearContent();
  if (opnameDataForSheet.length > 0) {
    opnameSheet.getRange(2, 1, opnameDataForSheet.length, 1).setValues(opnameDataForSheet.map(r => [r[0]]));
    opnameSheet.getRange(2, 3, opnameDataForSheet.length, 3).setValues(opnameDataForSheet.map(r => [r[2], r[3], r[4]]));
  }
}

function saveStokOpnameData(opnameSubmission) {
  try {
    const { tanggal, petugas, data } = opnameSubmission;
    if (!tanggal || !petugas || !data) throw new Error("Data tidak lengkap.");
    const ss = SpreadsheetApp.openById(SS_ID);
    const inSheet = ss.getSheetByName(STOCK_IN_LOG_SHEET);
    const outSheet = ss.getSheetByName(STOCK_OUT_LOG_SHEET);
    const laporanSheet = ss.getSheetByName(LAPORAN_SHEET);
    const masterSheet = ss.getSheetByName(MASTER_SHEET);
    if (!masterSheet || !inSheet || !outSheet || !laporanSheet) throw new Error("Satu atau lebih sheet tidak ditemukan.");
    const laporanEntries = [];
    const masterValues = masterSheet.getLastRow() > 1 ? masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 4).getValues() : [];
    data.forEach(item => {
      const stokSistem = Number(item.sistem) || 0;
      const stokFisik = Number(item.fisik) || 0;
      const selisih = stokFisik - stokSistem;
      if (selisih !== 0) {
        laporanEntries.push(["RPT-" + new Date().getTime() + "-" + item.kode, new Date(tanggal), petugas, item.kode, item.nama, stokSistem, stokFisik, selisih, item.keterangan]);
        const masterItem = masterValues.find(row => row[1] === item.kode);
        if (masterItem) {
          const trxId = "ADJ-" + new Date().getTime() + "-" + item.kode;
          const tgl = new Date(tanggal);
          const keterangan = `Penyesuaian Opname oleh ${petugas}`;
          if (selisih > 0) {
            inSheet.appendRow([trxId, tgl, item.kode, masterItem[2], selisih, masterItem[3], "Sistem", keterangan]);
          } else {
            outSheet.appendRow([trxId, tgl, item.kode, masterItem[2], Math.abs(selisih), masterItem[3], "Sistem", keterangan]);
          }
        }
      }
    });
    if (laporanEntries.length > 0) laporanSheet.getRange(laporanSheet.getLastRow() + 1, 1, laporanEntries.length, laporanEntries[0].length).setValues(laporanEntries);
    refreshAllCalculations();
    return { status: "success", message: "Stok Opname disimpan & stok telah disesuaikan." };
  } catch (e) {
    return { status: "error", message: `Terjadi kesalahan: ${e.toString()}` };
  }
}

function saveCompanyInfo(companyInfo) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(SETUP_SHEET);
    const values = [
      [companyInfo.title],
      [companyInfo.address],
      [companyInfo.phone],
      [companyInfo.email]
    ];
    sheet.getRange("B1:B4").setValues(values);
    clearAllCaches();
    return { status: "success", message: "Info usaha berhasil diperbarui." };
  } catch (e) { return { status: "error", message: e.toString() }; }
}

function addData(sheetName, data) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    if (sheetName === MASTER_SHEET) {
      const newId = "ID-" + new Date().getTime();
      const stokAwal = Number(data.stokAwal) || 0;
      const rowData = [
          newId, data.kodeBarang, data.namaBarang, data.satuan, data.lokasi, 
          data.stokMinimum, stokAwal, stokAwal, data.hargaBeli, data.hargaJual
      ];
      sheet.appendRow(rowData);
    } else {
      throw new Error("Fungsi addData hanya untuk Master Barang.");
    }
    refreshAllCalculations();
    return { status: "success", message: "Data berhasil ditambah." };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function updateData(sheetName, data) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    const values = sheet.getDataRange().getValues();
    let rowToUpdate = values.findIndex(row => row[0] == data.ID);
    if (rowToUpdate === -1) return { status: "error", message: "Data tidak ditemukan." };
    if (sheetName === MASTER_SHEET) {
      const newRow = [
          data.ID, data.kodeBarang, data.namaBarang, data.satuan, data.lokasi, 
          data.stokMinimum, data.stokAwal, values[rowToUpdate][7], data.hargaBeli, data.hargaJual
      ]; 
      sheet.getRange(rowToUpdate + 1, 1, 1, newRow.length).setValues([newRow]);
    } else {
      throw new Error("Fungsi updateData hanya untuk Master Barang.");
    }
    refreshAllCalculations();
    return { status: "success", message: "Data berhasil diperbarui." };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function deleteData(sheetName, id) {
  try {
    if (sheetName !== MASTER_SHEET) throw new Error("Fungsi ini hanya untuk menghapus Master Barang.");
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    const data = sheet.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][0] == id) {
        sheet.deleteRow(i + 1);
        refreshAllCalculations();
        return { status: "success", message: "Data berhasil dihapus." };
      }
    }
    return { status: "error", message: "Data tidak ditemukan." };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function addSetupItem(sheetName, itemName) {
  try {
    if (!itemName || itemName.trim() === '') throw new Error("Nama item kosong.");
    const column = sheetName === "Setup" ? "C" : "A";
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    const range = sheet.getRange(`${column}1:${column}${sheet.getLastRow() + 1}`);
    const existing = range.getValues().flat();
    if (existing.some(item => item.toString().toLowerCase() === itemName.toString().toLowerCase())) {
      return { status: "error", message: `Item "${itemName}" sudah ada.` };
    }
    sheet.getRange(sheet.getLastRow() + 1, column.charCodeAt(0) - 64).setValue(itemName);
    clearAllCaches();
    return { status: "success", message: `"${itemName}" berhasil ditambahkan.` };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function updateSetupItem(sheetName, oldName, newName) {
  try {
    if (!newName || newName.trim() === '') throw new Error("Nama baru kosong.");
    const column = sheetName === "Setup" ? "C" : "A";
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    const range = sheet.getRange(`${column}2:${column}${sheet.getLastRow()}`);
    const values = range.getValues();
    const existing = values.flat();
    if (existing.some(item => item.toString().toLowerCase() === newName.toString().toLowerCase() && oldName.toLowerCase() !== newName.toLowerCase())) {
      return { status: "error", message: `Nama "${newName}" sudah ada.` };
    }
    let found = false;
    for (let i = 0; i < values.length; i++) {
      if (values[i][0].toString() === oldName.toString()) {
        sheet.getRange(i + 2, column.charCodeAt(0) - 64).setValue(newName);
        found = true;
        break;
      }
    }
    if (!found) return { status: "error", message: "Item tidak ditemukan." };
    clearAllCaches();
    return { status: "success", message: `"${oldName}" diubah menjadi "${newName}".` };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function deleteSetupItem(sheetName, itemName) {
  try {
    const column = sheetName === "Setup" ? "C" : "A";
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    const range = sheet.getRange(`${column}1:${column}${sheet.getLastRow()}`);
    const data = range.getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][0] == itemName) {
        sheet.deleteRows(i + 1);
        clearAllCaches();
        return { status: "success", message: `"${itemName}" berhasil dihapus.` };
      }
    }
    return { status: "error", message: "Item tidak ditemukan." };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function deleteAllTransactionalData(sheetName) {
  try {
    const allowedSheets = [STOCK_IN_LOG_SHEET, STOCK_OUT_LOG_SHEET, LAPORAN_SHEET, TRANSAKSI_MASUK_SHEET, TRANSAKSI_KELUAR_SHEET];
    if (!allowedSheets.includes(sheetName)) throw new Error("Operasi ini hanya diizinkan untuk sheet log dan transaksi.");
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
    refreshAllCalculations();
    return { status: "success", message: `Semua data di sheet ${sheetName} berhasil dihapus.` };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function deleteAllMasterData() {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(MASTER_SHEET);
    if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
    refreshAllCalculations();
    return { status: "success", message: `Semua data di sheet ${MASTER_SHEET} berhasil direset.` };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function getTransactionDetails(sheetName, transactionId) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    if (!sheet) return { error: "Sheet tidak ditemukan." };
    const allData = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    const transactionItems = allData.filter(row => row[0] === transactionId);
    if (transactionItems.length === 0) return { error: "Transaksi tidak ditemukan." };
    const header = { id: transactionItems[0][0], tanggal: Utilities.formatDate(new Date(transactionItems[0][1]), Session.getScriptTimeZone(), "yyyy-MM-dd"), pihak: transactionItems[0][2], keterangan: transactionItems[0][3] };
    const items = transactionItems.map(item => ({ kode: item[4], nama: item[5], jumlah: item[6], satuan: item[7], harga: item[8] }));
    return { header, items };
  } catch (e) {
    return { error: e.toString() };
  }
}

function deleteTransaction(sheetName, transactionId) {
  try {
    const ss = SpreadsheetApp.openById(SS_ID);
    const trxSheet = ss.getSheetByName(sheetName);
    const logSheetName = sheetName === TRANSAKSI_MASUK_SHEET ? STOCK_IN_LOG_SHEET : STOCK_OUT_LOG_SHEET;
    const logSheet = ss.getSheetByName(logSheetName);
    deleteRowsById(trxSheet, transactionId, 0);
    const logId = transactionId.replace('TRX', 'LOG');
    deleteRowsById(logSheet, logId, 0, true);
    refreshAllCalculations();
    return { status: "success", message: "Transaksi berhasil dihapus." };
  } catch (e) {
    return { status: "error", message: e.toString() };
  }
}

function saveOrUpdateTransaction(type, transactionData) {
  try {
    const { id, tanggal, pihak, keterangan, items } = transactionData;
    if (!tanggal || !pihak || !items || items.length === 0) throw new Error("Data transaksi tidak lengkap.");
    const isUpdate = id !== null;
    const ss = SpreadsheetApp.openById(SS_ID);
    const tgl = new Date(tanggal);
    if (type === 'out') {
      const masterSheet = ss.getSheetByName(MASTER_SHEET);
      if (masterSheet.getLastRow() > 1) {
        const masterData = masterSheet.getRange('B2:H' + masterSheet.getLastRow()).getValues();
        const masterMap = new Map(masterData.map(row => [row[0], row[6]]));
        for (const item of items) {
          const stokSaatIni = masterMap.get(item.kode) || 0;
          let stokTersedia = stokSaatIni;
          if(isUpdate) {
              const logSheet = ss.getSheetByName(STOCK_OUT_LOG_SHEET);
              if (logSheet.getLastRow() > 1) {
                  const logData = logSheet.getRange(2, 1, logSheet.getLastRow()-1, logSheet.getLastColumn()).getValues();
                  const logId = id.replace('TRX', 'LOG');
                  const oldItem = logData.find(row => row[0].startsWith(logId) && row[2] === item.kode);
                  if(oldItem) { stokTersedia += Number(oldItem[4] || 0); }
              }
          }
          if(item.jumlah > stokTersedia) {
              throw new Error(`Stok untuk ${item.nama} tidak mencukupi. Sisa stok: ${stokSaatIni}. Silakan refresh dan coba lagi.`);
          }
        }
      }
    }
    const trxSheetName = type === 'in' ? TRANSAKSI_MASUK_SHEET : TRANSAKSI_KELUAR_SHEET;
    const logSheetName = type === 'in' ? STOCK_IN_LOG_SHEET : STOCK_OUT_LOG_SHEET;
    const trxSheet = ss.getSheetByName(trxSheetName);
    const logSheet = ss.getSheetByName(logSheetName);
    const trxId = isUpdate ? id : `TRX-${type.toUpperCase()}-${new Date().getTime()}`;
    const logId = trxId.replace('TRX', 'LOG');
    if (isUpdate) {
      deleteRowsById(trxSheet, trxId, 0);
      deleteRowsById(logSheet, logId, 0, true);
    }
    const trxRows = items.map(item => [trxId, tgl, pihak, keterangan, item.kode, item.nama, item.jumlah, item.satuan, item.harga, item.total]);
    const logRows = items.map(item => [`${logId}-${item.kode}`, tgl, item.kode, item.nama, item.jumlah, item.satuan, pihak, keterangan]);
    if (trxRows.length > 0) trxSheet.getRange(trxSheet.getLastRow() + 1, 1, trxRows.length, trxRows[0].length).setValues(trxRows);
    if (logRows.length > 0) logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, logRows[0].length).setValues(logRows);
    refreshAllCalculations();
    return { status: "success", message: isUpdate ? "Transaksi berhasil diperbarui." : "Transaksi berhasil disimpan." };
  } catch (e) {
    return { status: "error", message: `Gagal menyimpan: ${e.toString()}` };
  }
}

function deleteRowsById(sheet, id, column, startsWith = false) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const rowsToDelete = [];
  data.forEach((row, index) => {
    const cellValue = row[column].toString();
    const match = startsWith ? cellValue.startsWith(id) : cellValue === id;
    if (match) rowsToDelete.push(index + 2);
  });
  for (let i = rowsToDelete.length - 1; i >= 0; i--) {
    sheet.deleteRow(rowsToDelete[i]);
  }
}

function readGroupedTransactions(sheetName, page = 1) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return { data: [], totalPages: 0, currentPage: 1 };
    const allData = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    const trxMap = new Map();
    allData.forEach(row => {
      const trxId = row[0];
      if (!trxMap.has(trxId)) {
        trxMap.set(trxId, { id: trxId, tanggal: row[1], pihak: row[2], total: 0 });
      }
      trxMap.get(trxId).total += Number(row[9]) || 0;
    });
    const groupedData = [...trxMap.values()].sort((a, b) => new Date(b.tanggal) - new Date(a.tanggal));
    const totalRows = groupedData.length;
    const totalPages = Math.ceil(totalRows / PAGE_SIZE) || 1;
    const startIndex = (page - 1) * PAGE_SIZE;
    const pageValues = groupedData.slice(startIndex, startIndex + PAGE_SIZE);
    const data = pageValues.map(trx => {
      trx.tanggal = Utilities.formatDate(new Date(trx.tanggal), Session.getScriptTimeZone(), "yyyy-MM-dd");
      return trx;
    });
    return { data, totalPages, currentPage: page };
  } catch (e) {
    return { error: e.toString() };
  }
}

function generateTransactionReport(options) {
  try {
    const { sheetName, startDate, endDate } = options;
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() < 2) return { data: [], headers: [] };
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
    const dateColumnIndex = 1; 
    const start = new Date(startDate); start.setHours(0, 0, 0, 0);
    const end = new Date(endDate); end.setHours(23, 59, 59, 999);
    const filteredData = values
      .filter(row => {
          const rowDate = row[dateColumnIndex] instanceof Date ? row[dateColumnIndex] : new Date(row[dateColumnIndex]);
          return rowDate >= start && rowDate <= end; 
      })
      .map(row => { 
        let newRow = [...row];
        newRow[dateColumnIndex] = Utilities.formatDate(new Date(row[dateColumnIndex]), Session.getScriptTimeZone(), "yyyy-MM-dd"); 
        return newRow; 
      });
    return { data: filteredData, headers: headers };
  } catch (e) { return { error: e.toString() }; }
}

function createPdfBlob(spreadsheetId, sheetId) {
  const url = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=pdf&size=A4&portrait=true&fitw=true&top_margin=0.75&bottom_margin=0.75&left_margin=0.7&right_margin=0.7&gridlines=false&printtitle=false&sheetnames=false&gid=${sheetId}`;
  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, { headers: { 'Authorization': 'Bearer ' + token } });
  return response.getBlob();
}

function exportTransactionToPdf(sheetName, transactionId) {
    try {
        const ss = SpreadsheetApp.openById(SS_ID);
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
        const allData = sheet.getDataRange().getValues();
        const transactionItems = allData.filter((row, index) => index > 0 && row[0] === transactionId);
        if (transactionItems.length === 0) throw new Error("Data transaksi tidak ditemukan.");
        const companyInfo = getCompanyInfo();
        const headerInfo = { id: transactionItems[0][0], tanggal: new Date(transactionItems[0][1]), pihak: transactionItems[0][2], keterangan: transactionItems[0][3] };
        const isStockIn = sheetName === TRANSAKSI_MASUK_SHEET;
        const pihakLabel = isStockIn ? "Supplier" : "Penerima";
        const title = isStockIn ? "Bukti Pembelian Barang" : "INVOICE";
        const itemHeaders = ["No", "Kode Barang", "Nama Barang", "Jumlah", "Satuan", "Harga Satuan", "Total Harga"];
        const grandTotal = transactionItems.reduce((sum, item) => sum + (Number(item[9]) || 0), 0);
        const itemData = transactionItems.map((item, index) => [ index + 1, item[4], item[5], item[6], item[7], item[8], item[9] ]);
        const tempSheet = ss.insertSheet(`Invoice_${transactionId}_${new Date().getTime()}`);
        SpreadsheetApp.flush();
        let currentRow = 1;
        tempSheet.getRange(currentRow, 1, 1, 7).merge().setValue(companyInfo.title).setFontWeight("bold").setFontSize(16).setHorizontalAlignment("center");
        currentRow++;
        tempSheet.getRange(currentRow, 1, 1, 7).merge().setValue(companyInfo.address).setFontSize(10).setHorizontalAlignment("center");
        currentRow++;
        const contactInfo = `Telp: ${companyInfo.phone || '-'} | Email: ${companyInfo.email || '-'}`;
        tempSheet.getRange(currentRow, 1, 1, 7).merge().setValue(contactInfo).setFontSize(10).setHorizontalAlignment("center");
        currentRow++;
        const lineRow = tempSheet.getRange(currentRow, 1, 1, 7).merge();
        lineRow.setBorder(null, null, true, null, false, false, "#000000", SpreadsheetApp.BorderStyle.SOLID_THICK);
        currentRow += 2;
        tempSheet.getRange(currentRow, 1).setValue(title).setFontWeight("bold").setFontSize(12);
        tempSheet.getRange(currentRow, 5, 1, 3).merge().setValue(`No. Transaksi: ${headerInfo.id}`).setHorizontalAlignment("right");
        currentRow++;
        tempSheet.getRange(currentRow, 5, 1, 3).merge().setValue(`Tanggal: ${Utilities.formatDate(headerInfo.tanggal, Session.getScriptTimeZone(), "dd MMMM yyyy")}`).setHorizontalAlignment("right");
        currentRow += 2;
        tempSheet.getRange(currentRow, 1, 1, 2).merge().setValue(pihakLabel).setFontWeight("bold");
        tempSheet.getRange(currentRow, 3).setValue(`: ${headerInfo.pihak}`);
        currentRow++;
        tempSheet.getRange(currentRow, 1, 1, 2).merge().setValue("Keterangan").setFontWeight("bold");
        tempSheet.getRange(currentRow, 3).setValue(`: ${headerInfo.keterangan || '-'}`);
        currentRow += 2;
        const tableStartRow = currentRow;
        tempSheet.getRange(tableStartRow, 1, 1, 7).setValues([itemHeaders]);
        if(itemData.length > 0) tempSheet.getRange(tableStartRow + 1, 1, itemData.length, 7).setValues(itemData);
        tempSheet.setColumnWidth(1, 40).setColumnWidth(2, 100).setColumnWidth(3, 220).setColumnWidth(4, 70).setColumnWidth(5, 80).setColumnWidth(6, 120).setColumnWidth(7, 120);
        const tableRange = tempSheet.getRange(tableStartRow, 1, itemData.length + 1, 7);
        tableRange.setBorder(true, true, true, true, true, true, "#cccccc", SpreadsheetApp.BorderStyle.SOLID).setVerticalAlignment("middle");
        tempSheet.getRange(tableStartRow, 1, 1, 7).setBackground("#e9ecef").setFontWeight("bold").setHorizontalAlignment("center");
        tempSheet.getRange(tableStartRow + 1, 1, itemData.length, 1).setHorizontalAlignment("center");
        tempSheet.getRange(tableStartRow + 1, 2, itemData.length, 2).setHorizontalAlignment("left");
        tempSheet.getRange(tableStartRow + 1, 4, itemData.length, 2).setHorizontalAlignment("center");
        tempSheet.getRange(tableStartRow + 1, 6, itemData.length, 2).setHorizontalAlignment("right").setNumberFormat("Rp #,##0");
        let totalRow = tableStartRow + itemData.length + 1;
        tempSheet.getRange(totalRow, 1, 1, 6).merge().setValue("GRAND TOTAL").setHorizontalAlignment("right").setFontWeight("bold");
        tempSheet.getRange(totalRow, 7).setValue(grandTotal).setNumberFormat("Rp #,##0").setFontWeight("bold").setHorizontalAlignment("right");
        let signatureRow = totalRow + 3;
        tempSheet.getRange(signatureRow, 1, 1, 3).merge().setValue("Hormat kami,").setHorizontalAlignment("center");
        tempSheet.getRange(signatureRow + 4, 1, 1, 3).merge().setValue(`( .......................... )`).setFontWeight("bold").setHorizontalAlignment("center");
        tempSheet.getRange(signatureRow, 5, 1, 3).merge().setValue(pihakLabel).setHorizontalAlignment("center");
        tempSheet.getRange(signatureRow + 4, 5, 1, 3).merge().setValue(`( ${headerInfo.pihak} )`).setFontWeight("bold").setHorizontalAlignment("center");
        SpreadsheetApp.flush();
        const blob = createPdfBlob(ss.getId(), tempSheet.getSheetId());
        const fileName = `${title.replace(/ /g, '_')}_${headerInfo.id}.pdf`;
        ss.deleteSheet(tempSheet);
        return { fileName: fileName, mimeType: "application/pdf", fileContent: Utilities.base64Encode(blob.getBytes()) };
    } catch(e) {
        const ss = SpreadsheetApp.openById(SS_ID);
        ss.getSheets().forEach(sheet => { if (sheet.getName().startsWith("Invoice_")) ss.deleteSheet(sheet); });
        return { error: e.toString() };
    }
}

function createTemporaryReportSheet(ss, companyInfo, subtitle, data, summaryData = null, dateRange = null) {
    const tempSheet = ss.insertSheet(`Temp_${new Date().getTime()}`);
    SpreadsheetApp.flush();
    const headers = data[0];
    const numColumns = headers.length > 2 ? headers.length : 7;
    const numRows = data.length;
    const dateNow = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd MMMM yyyy, HH:mm");
    let currentRow = 1;
    let textStartColumn = 1;
    let textColumnCount = numColumns;
    if (companyInfo.logoUrl) {
      try {
        tempSheet.setColumnWidth(1, 100);
        tempSheet.getRange(currentRow, 1, 3, 1).merge().setVerticalAlignment("middle").setHorizontalAlignment("center");
        tempSheet.getRange(currentRow, 1).setFormula(`=IMAGE("${companyInfo.logoUrl}", 2)`);
        textStartColumn = 2;
        textColumnCount = numColumns - 1;
      } catch (e) { /* Abaikan jika logo gagal */ }
    }
    tempSheet.setRowHeight(currentRow, 25);
    tempSheet.setRowHeight(currentRow + 1, 20);
    tempSheet.setRowHeight(currentRow + 2, 20);
    tempSheet.getRange(currentRow, textStartColumn, 1, textColumnCount).merge().setValue(companyInfo.title).setFontWeight("bold").setFontSize(16).setHorizontalAlignment("center").setVerticalAlignment("middle");
    currentRow++;
    tempSheet.getRange(currentRow, textStartColumn, 1, textColumnCount).merge().setValue(companyInfo.address).setFontSize(10).setHorizontalAlignment("center").setVerticalAlignment("middle");
    currentRow++;
    const contactInfo = `Telp: ${companyInfo.phone || '-'} | Email: ${companyInfo.email || '-'}`;
    tempSheet.getRange(currentRow, textStartColumn, 1, textColumnCount).merge().setValue(contactInfo).setFontSize(10).setHorizontalAlignment("center").setVerticalAlignment("middle");
    currentRow++;
    const lineRow = tempSheet.getRange(currentRow, 1, 1, numColumns).merge();
    lineRow.setBorder(null, null, true, null, false, false, "#000000", SpreadsheetApp.BorderStyle.SOLID_THICK);
    currentRow += 2; 
    tempSheet.getRange(currentRow, 1, 1, numColumns).merge().setValue(subtitle).setFontStyle("italic").setFontSize(12).setHorizontalAlignment("center");
    currentRow++;
    if (dateRange) {
        tempSheet.getRange(currentRow, 1, 1, numColumns).merge().setValue(dateRange).setFontSize(10).setHorizontalAlignment("center");
        currentRow++;
    }
    tempSheet.getRange(currentRow, 1, 1, numColumns).merge().setValue(`Dicetak pada: ${dateNow}`).setFontSize(9).setHorizontalAlignment("center");
    currentRow += 2; 
    if (numRows > 1) { 
      const dataRange = tempSheet.getRange(currentRow, 1, numRows, numColumns);
      dataRange.setValues(data).setVerticalAlignment("middle").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
      dataRange.setHorizontalAlignment("center");
      const namaBarangIndex = headers.findIndex(h => h.toLowerCase().includes('nama barang'));
      const keteranganIndex = headers.findIndex(h => h.toLowerCase().includes('keterangan'));
      if (namaBarangIndex !== -1) tempSheet.getRange(currentRow + 1, namaBarangIndex + 1, numRows - 1, 1).setHorizontalAlignment("left");
      if (keteranganIndex !== -1) tempSheet.getRange(currentRow + 1, keteranganIndex + 1, numRows - 1, 1).setHorizontalAlignment("left");
      tempSheet.getRange(currentRow, 1, 1, numColumns).setBackground("#e9ecef").setFontWeight("bold");
      dataRange.setBorder(true, true, true, true, true, true, "#cccccc", SpreadsheetApp.BorderStyle.SOLID);
      for (let i = 1; i <= numColumns; i++) {
        const headerText = (headers[i-1] || '').toString().toLowerCase().trim();
        if (headerText.includes('harga')) {
             tempSheet.getRange(currentRow + 1, i, numRows - 1, 1).setNumberFormat("Rp #,##0");
             tempSheet.setColumnWidth(i, 130);
        }
        else if (headerText === 'no') { tempSheet.setColumnWidth(i, 40); } 
        else if (headerText.includes('stok') || headerText === 'selisih' || headerText === 'jumlah') { tempSheet.setColumnWidth(i, 80); } 
        else if (headerText === 'kode barang' || headerText.includes('tanggal')) { tempSheet.setColumnWidth(i, 110); } 
        else if (headerText === 'satuan' || headerText === 'status' || headerText === 'penerima' || headerText === 'petugas') { tempSheet.setColumnWidth(i, 100); } 
        else if (headerText.includes('nama barang') || headerText.includes('supplier') || headerText.includes('lokasi')) { tempSheet.setColumnWidth(i, 180); } 
        else if (headerText.includes('keterangan')) { tempSheet.setColumnWidth(i, 200); } 
        else if (i > 1) { tempSheet.autoResizeColumn(i); }
      }
      if (summaryData) {
        const summaryRow = currentRow + numRows;
        tempSheet.getRange(summaryRow, 1, 1, numColumns - 1).merge().setValue(summaryData.label).setHorizontalAlignment('right').setFontWeight('bold');
        tempSheet.getRange(summaryRow, numColumns).setValue(summaryData.value).setNumberFormat("Rp #,##0").setFontWeight('bold');
      }
    }
    SpreadsheetApp.flush();
    return tempSheet;
}

function exportSheetToPdf(sheetName) {
  try {
    const ss = SpreadsheetApp.openById(SS_ID);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error(`Sheet "${sheetName}" tidak ditemukan.`);
    const companyInfo = getCompanyInfo();
    let data = sheet.getDataRange().getValues();
    if (data.length <= 1) throw new Error("Tidak ada data untuk diekspor.");
    let summaryData = null;
    if (sheetName === TRANSAKSI_MASUK_SHEET || sheetName === TRANSAKSI_KELUAR_SHEET) {
        const total = data.slice(1).reduce((acc, row) => acc + (Number(row[9]) || 0), 0);
        summaryData = { label: `Total Transaksi :`, value: total };
    }
    data = data.map(row => row.slice(1));
    let subtitle = sheetName.replace("Laporan ", ""); 
    if (!subtitle.toLowerCase().includes("laporan")) subtitle = `Laporan ${subtitle}`;
    const tempSheet = createTemporaryReportSheet(ss, companyInfo, subtitle, data, summaryData);
    const blob = createPdfBlob(ss.getId(), tempSheet.getSheetId());
    const fileName = `${subtitle} - ${new Date().toLocaleDateString('id-ID')}.pdf`;
    ss.deleteSheet(tempSheet);
    return { fileName: fileName, mimeType: "application/pdf", fileContent: Utilities.base64Encode(blob.getBytes()) };
  } catch (e) { return { error: e.toString() }; }
}

function exportReportToPdf(reportDetails) {
  try {
    const { title, headers, data, dateRange } = reportDetails;
    if (!data || data.length === 0) throw new Error("Tidak ada data.");
    const companyInfo = getCompanyInfo();
    let summaryData = null;
    if (title.includes("Transaksi Masuk") || title.includes("Transaksi Keluar")) {
        const total = data.reduce((acc, row) => acc + (Number(row[9]) || 0), 0);
        summaryData = { label: `Total Transaksi :`, value: total };
    }
    const newHeaders = headers.slice(1);
    const newData = data.map(row => row.slice(1));
    const fullData = [newHeaders, ...newData];
    const ss = SpreadsheetApp.openById(SS_ID);
    const tempSheet = createTemporaryReportSheet(ss, companyInfo, title, fullData, summaryData, dateRange);
    const blob = createPdfBlob(ss.getId(), tempSheet.getSheetId());
    const fileName = `${title} - ${new Date().toLocaleDateString('id-ID')}.pdf`;
    ss.deleteSheet(tempSheet);
    return { fileName: fileName, mimeType: "application/pdf", fileContent: Utilities.base64Encode(blob.getBytes()) };
  } catch(e) {
    return { error: e.toString() };
  }
}

function exportStokOpnameToPdf(opnameDetails) {
  try {
    const { tanggal, petugas, data } = opnameDetails;
    if (!data || data.length === 0) throw new Error("Tidak ada data opname untuk diekspor.");
    const companyInfo = getCompanyInfo();
    const ss = SpreadsheetApp.openById(SS_ID);
    const headers = ['No', 'Kode Barang', 'Nama Barang', 'Stok Sistem', 'Stok Fisik', 'Selisih', 'Keterangan'];
    const dataForSheet = data.map((item, index) => [ index + 1, item.kode, item.nama, item.sistem, item.fisik, item.selisih, item.keterangan ]);
    const fullData = [headers, ...dataForSheet];
    const dateRange = `Tanggal Opname: ${new Date(tanggal).toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' })} | Petugas: ${petugas}`;
    const tempSheet = createTemporaryReportSheet(ss, companyInfo, "Laporan Hasil Stok Opname", fullData, null, dateRange);
    const blob = createPdfBlob(ss.getId(), tempSheet.getSheetId());
    const fileName = `Laporan Stok Opname - ${new Date(tanggal).toLocaleDateString('id-ID')}.pdf`;
    ss.deleteSheet(tempSheet);
    return { fileName: fileName, mimeType: "application/pdf", fileContent: Utilities.base64Encode(blob.getBytes()) };
  } catch(e) {
    return { error: e.toString() };
  }
}

function onEdit(e) {
  if (!e) return;
  const sheetName = e.range.getSheet().getName();
  if (sheetName !== REKAP_SHEET) {
    clearAllCaches();
  }
}