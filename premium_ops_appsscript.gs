const CONFIG = {
  sheets: {
    dashboard: 'DASHBOARD',
    stock: 'MASTER_STOK',
    sales: 'PENJUALAN',
    weekly: 'REKAP_MINGGUAN',
    monthly: 'REKAP_BULANAN',
    audit: 'AUDIT_STOK',
    setting: 'SETTING',
    log: 'LOG_AKTIVITAS',
  },
  salesType: {
    DIRECT: 'Direct',
    RESELLER: 'Reseller',
  },
  stockStatus: {
    READY: 'Ready',
    RESERVED: 'Reserved',
    SOLD: 'Sold',
    IN_USE: 'In Use',
    EXPIRED: 'Expired',
    HOLD: 'Hold',
  },
  paymentStatus: {
    PAID: 'Paid',
    PENDING: 'Pending',
    CANCELLED: 'Cancelled',
    REFUNDED: 'Refunded',
  },
  reservedMaxDays: 3,
  headerRow: 1,
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Premium Ops')
    .addItem('Generate ID missing', 'generateMissingIds')
    .addItem('Sync sold status', 'syncSoldStatus')
    .addItem('Update expired status', 'updateExpiredStatus')
    .addItem('Refresh dashboard', 'refreshDashboard')
    .addItem('Audit data', 'runAuditChecks')
    .addSeparator()
    .addItem('Add new stock', 'showAddStockPrompt')
    .addItem('Add new transaction', 'showAddTransactionPrompt')
    .addToUi();
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  if (row <= CONFIG.headerRow) return;

  try {
    if (sheet.getName() === CONFIG.sheets.stock) handleStockEdit_(sheet, row);
    if (sheet.getName() === CONFIG.sheets.sales) handleSalesEdit_(sheet, row);
  } catch (err) {
    logActivity_('ERROR', sheet.getName(), row, '', err.message);
  }
}

function handleStockEdit_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 17).getValues()[0];
  const idStok = values[0];
  const produk = values[1];
  const durasiPaket = values[6];
  const tanggalMulaiAktif = values[12];
  const tanggalExpired = values[13];

  if (!idStok && produk) {
    const newId = generateNextId_('STK', CONFIG.sheets.stock, 1);
    sheet.getRange(row, 1).setValue(newId);
    logActivity_('GENERATE_ID_STOK', CONFIG.sheets.stock, row, newId, 'ID stok dibuat otomatis');
  }

  if (tanggalMulaiAktif && durasiPaket && !tanggalExpired) {
    const calculatedExpired = getExpiredDateFromDuration_(durasiPaket, tanggalMulaiAktif);
    if (calculatedExpired) {
      sheet.getRange(row, 14).setValue(calculatedExpired);
      logActivity_('AUTO_EXPIRED_DATE', CONFIG.sheets.stock, row, sheet.getRange(row, 1).getValue(), 'Tanggal expired dihitung otomatis');
    }
  }

  validateStockRow_(sheet, row);
}

function handleSalesEdit_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 17).getValues()[0];
  const idTransaksi = values[0];
  const tanggalTransaksi = values[1];
  const idStok = values[6];
  const statusPembayaran = values[13];

  if (!idTransaksi && tanggalTransaksi) {
    const newId = generateNextId_('TRX', CONFIG.sheets.sales, 1);
    sheet.getRange(row, 1).setValue(newId);
    logActivity_('GENERATE_ID_TRX', CONFIG.sheets.sales, row, newId, 'ID transaksi dibuat otomatis');
  }

  if (idStok) {
    pullStockDataToSales_(sheet, row, idStok);
  }

  validateSalesRow_(sheet, row);

  if (idStok && statusPembayaran === CONFIG.paymentStatus.PAID) {
    syncSingleSoldStatus_(idStok, tanggalTransaksi);
  }
}

function generateMissingIds() {
  const ss = SpreadsheetApp.getActive();
  generateMissingStockIds_(ss);
  generateMissingSalesIds_(ss);
  SpreadsheetApp.getUi().alert('Generate ID selesai.');
}

function generateMissingStockIds_(ss) {
  const sh = ss.getSheetByName(CONFIG.sheets.stock);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return;
  const data = sh.getRange(2, 1, lastRow - 1, 2).getValues();
  data.forEach((row, i) => {
    if (!row[0] && row[1]) {
      const id = generateNextId_('STK', CONFIG.sheets.stock, 1);
      sh.getRange(i + 2, 1).setValue(id);
      logActivity_('GENERATE_ID_STOK', CONFIG.sheets.stock, i + 2, id, 'Generate missing ID stok');
    }
  });
}

function generateMissingSalesIds_(ss) {
  const sh = ss.getSheetByName(CONFIG.sheets.sales);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return;
  const data = sh.getRange(2, 1, lastRow - 1, 2).getValues();
  data.forEach((row, i) => {
    if (!row[0] && row[1]) {
      const id = generateNextId_('TRX', CONFIG.sheets.sales, 1);
      sh.getRange(i + 2, 1).setValue(id);
      logActivity_('GENERATE_ID_TRX', CONFIG.sheets.sales, i + 2, id, 'Generate missing ID transaksi');
    }
  });
}

function syncSoldStatus() {
  const ss = SpreadsheetApp.getActive();
  const salesSheet = ss.getSheetByName(CONFIG.sheets.sales);
  const lastRow = salesSheet.getLastRow();
  if (lastRow <= 1) return;

  const salesData = salesSheet.getRange(2, 1, lastRow - 1, 17).getValues();
  salesData.forEach(row => {
    const tanggal = row[1];
    const idStok = row[6];
    const statusPembayaran = row[13];
    if (idStok && statusPembayaran === CONFIG.paymentStatus.PAID) {
      syncSingleSoldStatus_(idStok, tanggal);
    }
  });

  SpreadsheetApp.getUi().alert('Sync sold status selesai.');
}

function syncSingleSoldStatus_(idStok, tanggalTransaksi) {
  const ss = SpreadsheetApp.getActive();
  const stockSheet = ss.getSheetByName(CONFIG.sheets.stock);
  const lastRow = stockSheet.getLastRow();
  if (lastRow <= 1) return;

  const ids = stockSheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
  const matchIndex = ids.indexOf(idStok);

  if (matchIndex === -1) {
    logActivity_('WARNING_STOCK_NOT_FOUND', CONFIG.sheets.stock, '', idStok, 'ID stok dari transaksi tidak ditemukan');
    return;
  }

  const row = matchIndex + 2;
  stockSheet.getRange(row, 11).setValue(CONFIG.stockStatus.SOLD);
  if (!stockSheet.getRange(row, 12).getValue()) {
    stockSheet.getRange(row, 12).setValue(tanggalTransaksi || new Date());
  }
  logActivity_('SYNC_SOLD', CONFIG.sheets.stock, row, idStok, 'Status stok diubah menjadi Sold');
}

function updateExpiredStatus() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CONFIG.sheets.stock);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return;

  const data = sh.getRange(2, 1, lastRow - 1, 17).getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  data.forEach((row, idx) => {
    const idStok = row[0];
    const status = row[10];
    const expiredDate = row[13];
    if (!expiredDate) return;
    const exp = new Date(expiredDate);
    exp.setHours(0, 0, 0, 0);
    if (exp < today && [CONFIG.stockStatus.READY, CONFIG.stockStatus.RESERVED, CONFIG.stockStatus.IN_USE].includes(status)) {
      sh.getRange(idx + 2, 11).setValue(CONFIG.stockStatus.EXPIRED);
      logActivity_('AUTO_EXPIRED', CONFIG.sheets.stock, idx + 2, idStok, 'Status otomatis diubah ke Expired');
    }
  });

  SpreadsheetApp.getUi().alert('Update expired status selesai.');
}

function refreshDashboard() {
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert('Dashboard direfresh.');
}

function runAuditChecks() {
  const ss = SpreadsheetApp.getActive();
  auditDuplicateEmails_(ss);
  auditMissingStockMatches_(ss);
  auditNegativeProfit_(ss);
  auditSalesTypeRules_(ss);
  SpreadsheetApp.getUi().alert('Audit dasar selesai. Cek AUDIT_STOK dan LOG_AKTIVITAS.');
}

function auditDuplicateEmails_(ss) {
  const sh = ss.getSheetByName(CONFIG.sheets.stock);
  const lastRow = sh.getLastRow();
  if (lastRow <= 1) return;
  const data = sh.getRange(2, 1, lastRow - 1, 11).getValues();
  const emailMap = {};

  data.forEach((row, idx) => {
    const idStok = row[0];
    const email = row[3];
    const status = row[10];
    if (!email) return;
    if ([CONFIG.stockStatus.SOLD, CONFIG.stockStatus.EXPIRED].includes(status)) return;
    if (!emailMap[email]) emailMap[email] = [];
    emailMap[email].push({ row: idx + 2, idStok });
  });

  Object.keys(emailMap).forEach(email => {
    if (emailMap[email].length > 1) {
      emailMap[email].forEach(item => {
        logActivity_('WARNING_DUPLICATE_EMAIL', CONFIG.sheets.stock, item.row, item.idStok, `Duplikasi email aktif: ${email}`);
      });
    }
  });
}

function auditMissingStockMatches_(ss) {
  const salesSheet = ss.getSheetByName(CONFIG.sheets.sales);
  const stockSheet = ss.getSheetByName(CONFIG.sheets.stock);
  const salesLastRow = salesSheet.getLastRow();
  const stockLastRow = stockSheet.getLastRow();
  if (salesLastRow <= 1 || stockLastRow <= 1) return;

  const salesData = salesSheet.getRange(2, 1, salesLastRow - 1, 7).getValues();
  const stockIds = stockSheet.getRange(2, 1, stockLastRow - 1, 1).getValues().flat();
  const stockSet = new Set(stockIds);

  salesData.forEach((row, idx) => {
    const trxId = row[0];
    const idStok = row[6];
    if (idStok && !stockSet.has(idStok)) {
      logActivity_('WARNING_MISSING_STOCK', CONFIG.sheets.sales, idx + 2, trxId, `ID stok tidak ditemukan: ${idStok}`);
    }
  });
}

function auditNegativeProfit_(ss) {
  const salesSheet = ss.getSheetByName(CONFIG.sheets.sales);
  const lastRow = salesSheet.getLastRow();
  if (lastRow <= 1) return;
  const data = salesSheet.getRange(2, 1, lastRow - 1, 12).getValues();
  data.forEach((row, idx) => {
    const trxId = row[0];
    const profit = row[11];
    if (typeof profit === 'number' && profit < 0) {
      logActivity_('WARNING_NEGATIVE_PROFIT', CONFIG.sheets.sales, idx + 2, trxId, 'Profit negatif terdeteksi');
    }
  });
}

function auditSalesTypeRules_(ss) {
  const salesSheet = ss.getSheetByName(CONFIG.sheets.sales);
  const lastRow = salesSheet.getLastRow();
  if (lastRow <= 1) return;
  const data = salesSheet.getRange(2, 1, lastRow - 1, 17).getValues();

  data.forEach((row, idx) => {
    const trxId = row[0];
    const tipe = row[2];
    const reseller = row[3];

    if (tipe === CONFIG.salesType.RESELLER && !reseller) {
      logActivity_('WARNING_RESELLER_NAME_REQUIRED', CONFIG.sheets.sales, idx + 2, trxId, 'Reseller tanpa Nama_Reseller');
    }

    if (tipe === CONFIG.salesType.DIRECT && reseller) {
      logActivity_('WARNING_DIRECT_HAS_RESELLER_NAME', CONFIG.sheets.sales, idx + 2, trxId, 'Direct tapi Nama_Reseller terisi');
    }
  });
}

function pullStockDataToSales_(salesSheet, row, idStok) {
  const ss = SpreadsheetApp.getActive();
  const stockSheet = ss.getSheetByName(CONFIG.sheets.stock);
  const stockData = stockSheet.getDataRange().getValues().slice(1);
  const stockRow = stockData.find(r => r[0] === idStok);
  if (!stockRow) {
    logActivity_('WARNING_STOCK_NOT_FOUND', CONFIG.sheets.sales, row, idStok, 'Lookup stok gagal');
    return;
  }
  salesSheet.getRange(row, 6).setValue(stockRow[1]);
  salesSheet.getRange(row, 8).setValue(stockRow[3]);
  salesSheet.getRange(row, 9).setValue(stockRow[6]);
  salesSheet.getRange(row, 11).setValue(stockRow[8]);
}

function getExpiredDateFromDuration_(durationCode, startDate) {
  const ss = SpreadsheetApp.getActive();
  const settingSheet = ss.getSheetByName(CONFIG.sheets.setting);
  const lastRow = settingSheet.getLastRow();
  if (lastRow <= 1) return null;
  const data = settingSheet.getRange(2, 8, lastRow - 1, 2).getValues();
  const map = {};
  data.forEach(r => {
    if (r[0]) map[r[0]] = r[1];
  });
  const days = map[durationCode];
  if (!days || !startDate) return null;
  const date = new Date(startDate);
  date.setDate(date.getDate() + Number(days));
  return date;
}

function validateStockRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 17).getValues()[0];
  const idStok = values[0];
  const produk = values[1];
  const email = values[3];
  const hargaModal = values[8];

  if (!produk) logActivity_('WARNING_EMPTY_PRODUCT', CONFIG.sheets.stock, row, idStok, 'Produk kosong');
  if (!hargaModal || isNaN(hargaModal)) logActivity_('WARNING_INVALID_MODAL', CONFIG.sheets.stock, row, idStok, 'Harga modal kosong / invalid');
  if (!email) logActivity_('WARNING_EMPTY_EMAIL', CONFIG.sheets.stock, row, idStok, 'Email akun kosong');
}

function validateSalesRow_(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 17).getValues()[0];
  const idTransaksi = values[0];
  const tipePenjualan = values[2];
  const namaReseller = values[3];
  const produk = values[5];
  const idStok = values[6];
  const hargaJual = values[9];
  const hargaModal = values[10];

  if (!tipePenjualan) logActivity_('WARNING_EMPTY_SALES_TYPE', CONFIG.sheets.sales, row, idTransaksi, 'Tipe_Penjualan kosong');
  if (tipePenjualan === CONFIG.salesType.RESELLER && !namaReseller) logActivity_('WARNING_RESELLER_NAME_REQUIRED', CONFIG.sheets.sales, row, idTransaksi, 'Nama_Reseller wajib diisi untuk transaksi reseller');
  if (tipePenjualan === CONFIG.salesType.DIRECT && namaReseller) logActivity_('WARNING_DIRECT_HAS_RESELLER_NAME', CONFIG.sheets.sales, row, idTransaksi, 'Transaksi direct tidak perlu Nama_Reseller');
  if (!produk) logActivity_('WARNING_EMPTY_PRODUCT', CONFIG.sheets.sales, row, idTransaksi, 'Produk kosong');
  if (!idStok) logActivity_('WARNING_EMPTY_STOCK_ID', CONFIG.sheets.sales, row, idTransaksi, 'ID stok kosong');
  if (!hargaJual || isNaN(hargaJual)) logActivity_('WARNING_INVALID_SELLING_PRICE', CONFIG.sheets.sales, row, idTransaksi, 'Harga jual kosong / invalid');
  if (!hargaModal || isNaN(hargaModal)) logActivity_('WARNING_INVALID_COST_PRICE', CONFIG.sheets.sales, row, idTransaksi, 'Harga modal kosong / invalid');
}

function generateNextId_(prefix, sheetName, idColumn) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(sheetName);
  const lastRow = sh.getLastRow();
  const ym = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMM');

  if (lastRow <= 1) return `${prefix}-${ym}-0001`;

  const ids = sh.getRange(2, idColumn, lastRow - 1, 1).getValues().flat().filter(Boolean);
  const filtered = ids.filter(id => String(id).startsWith(`${prefix}-${ym}-`));
  const maxSeq = filtered.reduce((max, id) => {
    const seq = parseInt(String(id).split('-').pop(), 10);
    return Math.max(max, isNaN(seq) ? 0 : seq);
  }, 0);

  return `${prefix}-${ym}-${Utilities.formatString('%04d', maxSeq + 1)}`;
}

function logActivity_(action, sheetName, row, referenceId, notes) {
  const ss = SpreadsheetApp.getActive();
  const logSheet = ss.getSheetByName(CONFIG.sheets.log);
  if (!logSheet) return;
  const userEmail = Session.getActiveUser().getEmail() || 'unknown';
  logSheet.appendRow([new Date(), action, sheetName, row || '', referenceId || '', userEmail, notes || '']);
}

function showAddStockPrompt() {
  SpreadsheetApp.getUi().alert('Tambah stok langsung di sheet MASTER_STOK. Script akan bantu generate ID dan log.');
}

function showAddTransactionPrompt() {
  SpreadsheetApp.getUi().alert('Tambah transaksi langsung di sheet PENJUALAN. Script akan bantu lookup data stok dan sync sold.');
}
