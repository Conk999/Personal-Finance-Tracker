/**
 * Personal Finance Tracker — Gmail, Google Sheets, Apps Script & Telegram Bot
 *
 * Script Properties required (Project Settings -> Script Properties):
 * - BOT_TOKEN    : Telegram Bot Token from @BotFather
 * - CHAT_ID      : Your Telegram Chat ID
 * - SECRET_TOKEN : Random secret string (for optional shortcut endpoint)
 * - WEB_APP_URL  : Deployed Web App URL
 */

const CONFIG = {
  SHEET_TRANSAKSI: 'Transaksi',
  SHEET_BUDGET: 'Budget',
  SHEET_DOMPET: 'Dompet',
  SHEET_PAYLATER: 'Paylater',
  DAILY_ALLOWANCE: 100000,         // Example daily allowance (Mon-Sat projection)
  DUPLICATE_WINDOW_MINUTES: 120,
  GOPAY_MERCHANT_MIN_SETTLE: 10000,
  STATE_TTL_SECONDS: 600,
  TIMEZONE: 'Asia/Jakarta'
};

const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];

// Example categories and default monthly budgets (customize as needed)
const CATEGORIES = [
  { label: '🍽️ Makan', value: 'Makan', budget: 800000 },
  { label: '🏦 Nabung', value: 'Nabung', budget: 500000 },
  { label: '💳 Paylater', value: 'Paylater', budget: 400000 },
  { label: '🚬 Rokok', value: 'Rokok', budget: 250000 },
  { label: '⛽ Bensin', value: 'Bensin', budget: 200000 },
  { label: '🧋 Jajan', value: 'Jajan', budget: 200000 },
  { label: '🛍️ Beli Barang', value: 'Beli Barang', budget: 150000 },
  { label: '📶 Kuota', value: 'Kuota', budget: 100000 },
  { label: '📦 Lainnya', value: 'Lainnya', budget: 150000 }
];

const WALLETS = [
  'BCA',
  'SeaBank',
  'DANA',
  'GoPay',
  'GoPay Merchant',
  'ShopeePay',
  'Tunai'
];

// ==================== SETTINGS & HELPERS ====================

function getSetting(key) {
  const val = PropertiesService.getScriptProperties().getProperty(key);
  if (!val) throw new Error('Properti skrip belum diisi: ' + key);
  return val.trim();
}

function formatRp(num) {
  const n = Math.round(Number(num) || 0);
  const sign = n < 0 ? '-' : '';
  return sign + 'Rp' + Math.abs(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function getMonthlySheetName(date) {
  const d = date || new Date();
  return 'Transaksi ' + MONTH_NAMES[d.getMonth()] + ' ' + d.getFullYear();
}

function getMonthlyTxSheet(date) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = getMonthlySheetName(date);
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Timestamp', 'Tanggal', 'Judul', 'Nominal', 'Kategori', 'Sumber', 'MessageID', 'Dompet']);
    sheet.getRange(1, 1, 1, 8).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getAllTxSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheets().filter(sh => {
    const n = sh.getName();
    return n === CONFIG.SHEET_TRANSAKSI || n.indexOf('Transaksi ') === 0;
  });
}

// ==================== SETUP SHEETS ====================

function setupSheets() {
  getMonthlyTxSheet(new Date());
  updateBudgetCategories();
  setupBudgetDashboard();
  setupWalletSheet();
  setupPaylaterSheet();
}

function setupPaylaterSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_PAYLATER);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEET_PAYLATER);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Platform', 'Nominal', 'Jatuh Tempo (Tgl)', 'Dompet Bayar', 'Status Bulan Ini', 'Tipe']);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else if (sheet.getRange(1, 6).getValue() !== 'Tipe') {
    sheet.getRange(1, 6).setValue('Tipe').setFontWeight('bold');
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const types = sheet.getRange(2, 6, lastRow - 1, 1).getValues().map(([t]) => [t ? String(t).trim() : 'Rutin']);
      sheet.getRange(2, 6, lastRow - 1, 1).setValues(types);
    }
  }
  return sheet;
}

function updateBudgetCategories() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let budget = ss.getSheetByName(CONFIG.SHEET_BUDGET);
  if (!budget) budget = ss.insertSheet(CONFIG.SHEET_BUDGET);

  const existingBudgets = {};
  if (budget.getLastRow() > 1) {
    const vals = budget.getRange(2, 1, budget.getLastRow() - 1, 2).getValues();
    vals.forEach(([cat, amt]) => {
      if (cat && amt) existingBudgets[String(cat).trim()] = Number(amt);
    });
  }

  budget.clearContents();
  budget.getRange(1, 1, 1, 5).setValues([['Kategori', 'Budget Bulanan', 'Terpakai', 'Sisa', '% Terpakai']]);
  budget.getRange(1, 1, 1, 5).setFontWeight('bold');
  budget.setFrozenRows(1);

  const rows = CATEGORIES.map((c, idx) => {
    const r = idx + 2;
    const bVal = existingBudgets[c.value] || c.budget;
    return [c.value, bVal, 0, '=IFERROR(B' + r + '-C' + r + '; B' + r + ')', '=IFERROR(C' + r + '/B' + r + '; 0)'];
  });
  budget.getRange(2, 1, rows.length, 5).setValues(rows);
  budget.getRange(2, 2, rows.length, 3).setNumberFormat('"Rp"#,##0');
  budget.getRange(2, 5, rows.length, 1).setNumberFormat('0.0%');
}

function setupBudgetDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const budget = ss.getSheetByName(CONFIG.SHEET_BUDGET);
  if (!budget) throw new Error('Tab Budget belum ada. Jalankan setupSheets.');
  const count = budget.getLastRow() - 1;
  if (count < 1) return;

  // Use ';' for Indonesian locale (id_ID); change to ',' for English locale (en_US)
  const sep = ';';
  const names = MONTH_NAMES.map(month => '"' + month + '"').join(sep);
  const tab = '"Transaksi "&CHOOSE(MONTH(TODAY())' + sep + names + ')&" "&YEAR(TODAY())';
  const legacyTab = "'" + CONFIG.SHEET_TRANSAKSI + "'";
  const start = 'DATE(YEAR(TODAY())' + sep + 'MONTH(TODAY())' + sep + '1)';
  const end = 'EDATE(' + start + sep + '1)';

  budget.getRange(2, 1, count, 1).getValues().forEach(([category], index) => {
    if (!CATEGORIES.some(entry => entry.value === category)) return;
    const row = index + 2;
    const current = `IFERROR(SUMIFS(INDIRECT("'"&${tab}&"'!D2:D")${sep}INDIRECT("'"&${tab}&"'!E2:E")${sep}$A${row}${sep}INDIRECT("'"&${tab}&"'!A2:A")${sep}">="&${start}${sep}INDIRECT("'"&${tab}&"'!A2:A")${sep}"<"&${end})${sep}0)`;
    const previous = `IFERROR(SUMIFS(INDIRECT("${legacyTab}!D2:D")${sep}INDIRECT("${legacyTab}!E2:E")${sep}$A${row}${sep}INDIRECT("${legacyTab}!A2:A")${sep}">="&${start}${sep}INDIRECT("${legacyTab}!A2:A")${sep}"<"&${end})${sep}0)`;
    budget.getRange(row, 3).setFormula('=' + current + '+' + previous);
  });
}

function setupWalletSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_DOMPET);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEET_DOMPET);

  const existing = {};
  if (sheet.getLastRow() > 1) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
    data.forEach(([w, bal]) => {
      if (w) existing[String(w).trim()] = Number(bal) || 0;
    });
  }

  sheet.clearContents();
  sheet.getRange(1, 1, 1, 3).setValues([['Dompet', 'Saldo Awal', 'Saldo Saat Ini']]);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  sheet.setFrozenRows(1);

  const rows = WALLETS.map(w => [w, existing[w] !== undefined ? existing[w] : 0, 0]);
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  sheet.getRange(2, 2, rows.length, 2).setNumberFormat('"Rp"#,##0');

  syncDompetLiveSheet();
}

function syncDompetLiveSheet(precomputedBalances) {
  const balances = precomputedBalances || calculateWalletBalances();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_DOMPET);
  if (!sheet || sheet.getLastRow() < 2) return;

  if (sheet.getRange(1, 3).getValue() !== 'Saldo Saat Ini') {
    sheet.getRange(1, 3).setValue('Saldo Saat Ini').setFontWeight('bold');
  }
  const names = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  const liveCol = names.map(([w]) => [balances[String(w).trim()] || 0]);
  sheet.getRange(2, 3, liveCol.length, 1).setValues(liveCol).setNumberFormat('"Rp"#,##0');
}

// ==================== WALLET & PARSING HELPERS ====================

function normalizeWalletName(raw) {
  if (!raw) return null;
  const s = String(raw).toLowerCase().trim();
  if (/gopay\s*merchant|gopaymerchant|\bgpm\b|\bmerchant\b/.test(s)) return 'GoPay Merchant';
  if (/\bbca\b|mybca|m-bca/.test(s)) return 'BCA';
  if (/seabank|sea\s*bank|\bsea\b/.test(s)) return 'SeaBank';
  if (/\bdana\b/.test(s)) return 'DANA';
  if (/gopay|go-pay/.test(s)) return 'GoPay';
  if (/shopeepay|shoppepay|shopee\s*pay|shopee|spay/.test(s)) return 'ShopeePay';
  if (/tunai|cash/.test(s)) return 'Tunai';
  return null;
}

function detectWallet(text, fallback) {
  return normalizeWalletName(text) || fallback || 'BCA';
}

function detectEmailWallet(from, subject, body) {
  const header = String(from + ' ' + subject).toLowerCase();
  const full = (header + ' ' + String(body || '')).toLowerCase();
  if (/bca\.co\.id|mybca|bank central asia|internet transaction journal|tahapan xpresi/.test(full)) return 'BCA';
  if (/seabank|sea\s*bank/.test(full)) return 'SeaBank';
  if (/dana\.id|\bdana\b/.test(header)) return 'DANA';
  if (/shopee/.test(header)) return 'ShopeePay';
  if (/gopay|go-pay/.test(header)) return 'GoPay';
  return 'BCA';
}

function parseManualAmount(token) {
  if (!token) return 0;
  let s = String(token).toLowerCase().replace(/^rp\.?\s*/i, '').trim();
  let mult = 1;
  if (/(jt|juta)$/.test(s)) {
    mult = 1000000;
    s = s.replace(/(jt|juta)$/, '');
  } else if (/(k|rb|ribu)$/.test(s)) {
    mult = 1000;
    s = s.replace(/(k|rb|ribu)$/, '');
  }
  if (mult > 1) {
    s = s.replace(',', '.');
    const num = parseFloat(s);
    return isNaN(num) ? 0 : Math.round(num * mult);
  }
  const clean = s.replace(/[^\d]/g, '');
  return clean ? parseInt(clean, 10) : 0;
}

function parseCurrencyFromEmail(text) {
  if (!text) return 0;
  const patterns = [
    /(?:Total\s*Payment|Total\s*Pembayaran|Amount|Nominal|Jumlah|Total)[\s\r\n]*[:\-]?[\s\r\n]*(?:IDR|Rp\.?)[\s\r\n]*([\d.,]+)/i,
    /(?:IDR|Rp\.?)[\s\r\n]*([\d.,]+)/i
  ];
  for (let i = 0; i < patterns.length; i++) {
    const m = text.match(patterns[i]);
    if (m && m[1]) {
      let raw = m[1].trim();
      if (/\.\d{2}$/.test(raw)) raw = raw.replace(/\.\d{2}$/, '');
      else if (/,\d{2}$/.test(raw)) raw = raw.replace(/,\d{2}$/, '');
      const val = parseInt(raw.replace(/[^\d]/g, ''), 10);
      if (val > 0) return val;
    }
  }
  return 0;
}

function isIncomeEmail(text) {
  const s = String(text || '').toLowerCase();
  const outKeywords = /(you just made a transaction|qris payment|payment to|pembayaran|purchase|pembelian|berhasil dikirim|transfer ke|debit|bayar ke|tarik tunai)/i;
  const inKeywords = /(uang masuk|dana masuk|transfer masuk|received|credited|kredit|menerima dana|berhasil diterima|incoming transfer)/i;
  if (inKeywords.test(s) && !outKeywords.test(s)) return true;
  if (/transfer\s*masuk|dana\s*masuk|uang\s*masuk/.test(s)) return true;
  return false;
}

function extractEmailTitle(subject, body, wallet) {
  const mMerchant = body.match(/(?:Payment\s*to|Merchant\s*Name|Beneficiary\s*Name|Nama\s*Penerima|Tujuan)[\s\r\n]*[:\-][\s\r\n]*([^\r\n]+)/i);
  if (mMerchant && mMerchant[1]) {
    const clean = mMerchant[1].trim().replace(/\s+/g, ' ').slice(0, 50);
    if (clean) return clean;
  }
  if (/qris/i.test(body)) return wallet + ' QRIS';
  if (/transfer/i.test(body)) return 'Transfer ' + wallet;
  return (subject || ('Transaksi ' + wallet)).slice(0, 50);
}

// ==================== DUPLICATE & LOGGING ====================

function findRecentDuplicate(amount, isIncome, ignoreSource) {
  const sheet = getMonthlyTxSheet(new Date());
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;

  const now = Date.now();
  const windowMs = CONFIG.DUPLICATE_WINDOW_MINUTES * 60 * 1000;
  const startRow = Math.max(2, lastRow - 30);
  const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, 6).getValues();

  for (let i = rows.length - 1; i >= 0; i--) {
    const [ts, , , nom, kat, src] = rows[i];
    if (kat === 'Skip' || kat === 'Transfer' || kat === 'Menunggu Pencairan') continue;
    if (ignoreSource && src === ignoreSource) continue;
    const rowTime = ts instanceof Date ? ts.getTime() : new Date(ts).getTime();
    if (isNaN(rowTime) || now - rowTime > windowMs) continue;
    const rowIsIncome = (kat === 'Pemasukan');
    if (Number(nom) === Number(amount) && rowIsIncome === Boolean(isIncome)) return true;
  }
  return false;
}

function appendTransaction(title, amount, category, source, messageId, wallet, dateObj) {
  const d = dateObj || new Date();
  const sheet = getMonthlyTxSheet(d);
  const tanggal = Utilities.formatDate(d, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
  sheet.appendRow([d, tanggal, title, Number(amount), category, source, messageId || '', wallet || 'BCA']);
  const row = sheet.getLastRow();
  syncDompetLiveSheet();
  return row;
}

// ==================== WALLET BALANCES ====================

function calculateWalletBalances() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dompetSheet = ss.getSheetByName(CONFIG.SHEET_DOMPET);
  if (!dompetSheet) {
    setupWalletSheet();
    dompetSheet = ss.getSheetByName(CONFIG.SHEET_DOMPET);
  }

  const balances = {};
  WALLETS.forEach(w => { balances[w] = 0; });

  if (dompetSheet.getLastRow() > 1) {
    const initRows = dompetSheet.getRange(2, 1, dompetSheet.getLastRow() - 1, 2).getValues();
    initRows.forEach(([w, bal]) => {
      if (w) balances[String(w).trim()] = Number(bal) || 0;
    });
  }

  getAllTxSheets().forEach(sheet => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
    rows.forEach(r => {
      const nom = Number(r[3]) || 0;
      const kat = String(r[4] || '').trim();
      const dompetRaw = String(r[7] || 'BCA').trim();
      if (!nom || kat === 'Skip') return;

      if (kat === 'Pemasukan') {
        const w = normalizeWalletName(dompetRaw) || dompetRaw || 'BCA';
        balances[w] = (balances[w] || 0) + nom;
      } else if (kat === 'Menunggu Pencairan') {
        const parts = dompetRaw.split('->').map(p => p.trim());
        const fromW = normalizeWalletName(parts[0]) || parts[0] || 'GoPay Merchant';
        balances[fromW] = (balances[fromW] || 0) - nom;
      } else if (kat === 'Transfer' || dompetRaw.indexOf('->') !== -1) {
        const parts = dompetRaw.split('->').map(p => p.trim());
        if (parts.length === 2) {
          const fromW = normalizeWalletName(parts[0]) || parts[0];
          const toW = normalizeWalletName(parts[1]) || parts[1];
          balances[fromW] = (balances[fromW] || 0) - nom;
          balances[toW] = (balances[toW] || 0) + nom;
        }
      } else if (kat === 'Nabung') {
        const fromW = normalizeWalletName(dompetRaw) || dompetRaw || 'BCA';
        if (fromW !== 'SeaBank') {
          balances[fromW] = (balances[fromW] || 0) - nom;
          balances['SeaBank'] = (balances['SeaBank'] || 0) + nom;
        }
      } else {
        const w = normalizeWalletName(dompetRaw) || dompetRaw || 'BCA';
        balances[w] = (balances[w] || 0) - nom;
      }
    });
  });

  return balances;
}

function getPendingSettlementTotal() {
  let total = 0;
  getAllTxSheets().forEach(sheet => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const rows = sheet.getRange(2, 4, lastRow - 1, 2).getValues();
    rows.forEach(([nom, kat]) => {
      if (String(kat).trim() === 'Menunggu Pencairan') total += (Number(nom) || 0);
    });
  });
  return total;
}

function sendWalletBalances(chatId) {
  const balances = calculateWalletBalances();
  syncDompetLiveSheet(balances);

  let total = 0;
  const lines = WALLETS.map(w => {
    const val = balances[w] || 0;
    total += val;
    return '• <b>' + w + ':</b> ' + formatRp(val);
  });

  const inTransit = getPendingSettlementTotal();
  const transitLine = inTransit > 0
    ? ('\n\n⏳ <b>Menunggu Pencairan (GPM → BCA):</b> ' + formatRp(inTransit))
    : '';

  const msg = '💳 <b>Saldo Tiap Dompet</b>\n\n'
    + lines.join('\n')
    + transitLine
    + '\n\n💰 <b>Total Semua Dompet: ' + formatRp(total) + '</b>\n'
    + '<i>Kalibrasi: /set bca 76k | Cairkan QRIS: cair 50k atau cair semua</i>';

  sendTelegramMessage(chatId, msg);
}

function handleSetWalletCommand(chatId, text) {
  const tokens = text.trim().split(/\s+/);
  if (tokens.length < 3) {
    sendTelegramMessage(chatId, 'Format: <code>/set bca 76k</code> atau <code>/set gpm 50k</code>');
    return;
  }

  const amountToken = tokens[tokens.length - 1];
  const walletRaw = tokens.slice(1, tokens.length - 1).join(' ');
  const wallet = normalizeWalletName(walletRaw);
  const target = parseManualAmount(amountToken);

  if (!wallet) {
    sendTelegramMessage(chatId, 'Dompet tidak dikenal. Pilihan: ' + WALLETS.join(', '));
    return;
  }

  const currentBalances = calculateWalletBalances();
  const current = currentBalances[wallet] || 0;
  const diff = target - current;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_DOMPET);
  if (!sheet) {
    setupWalletSheet();
    sheet = ss.getSheetByName(CONFIG.SHEET_DOMPET);
  }

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  let updated = false;
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === wallet) {
      const oldInit = Number(rows[i][1]) || 0;
      sheet.getRange(i + 2, 2).setValue(oldInit + diff);
      updated = true;
      break;
    }
  }
  if (!updated) sheet.appendRow([wallet, target, target]);
  syncDompetLiveSheet();

  sendTelegramMessage(chatId, '✅ Saldo <b>' + wallet + '</b> diatur ke <b>' + formatRp(target) + '</b>.\nKetik /dompet untuk melihat semua saldo.');
}

// ==================== GOPAY MERCHANT SETTLEMENT ====================

function handleCairCommand(chatId, text) {
  const balances = calculateWalletBalances();
  const saldoGpm = balances['GoPay Merchant'] || 0;
  const parts = text.trim().split(/\s+/);

  let amount = 0;
  if (parts.length === 1 || /^(semua|all|full)$/i.test(parts[1])) {
    amount = saldoGpm;
  } else {
    amount = parseManualAmount(parts[1]);
  }
  executeCair(chatId, amount, balances);
}

function executeCair(chatId, amount, precomputedBalances) {
  const balances = precomputedBalances || calculateWalletBalances();
  const saldoGpm = balances['GoPay Merchant'] || 0;

  if (amount < CONFIG.GOPAY_MERCHANT_MIN_SETTLE) {
    sendTelegramMessage(
      chatId,
      'ℹ️ Minimal pencairan GoPay Merchant adalah <b>' + formatRp(CONFIG.GOPAY_MERCHANT_MIN_SETTLE) + '</b> (saldo saat ini: ' + formatRp(saldoGpm) + ').'
    );
    return;
  }
  if (amount > saldoGpm) {
    sendTelegramMessage(chatId, '⚠️ Nominal melebihi saldo GoPay Merchant (' + formatRp(saldoGpm) + ').');
    return;
  }

  const now = new Date();
  const sheetName = getMonthlySheetName(now);
  const row = appendTransaction('Pencairan Manual GoPay Merchant', amount, 'Menunggu Pencairan', 'Manual', '', 'GoPay Merchant -> BCA', now);
  sendSettlementPrompt(chatId, '⏳ <b>Menunggu Pencairan Manual (GoPay Merchant → BCA)</b>', amount, sheetName, row);
}

function autoSettleGoPayMerchant() {
  const balances = calculateWalletBalances();
  const saldoGpm = balances['GoPay Merchant'] || 0;
  if (saldoGpm < CONFIG.GOPAY_MERCHANT_MIN_SETTLE) return;

  const now = new Date();
  const sheetName = getMonthlySheetName(now);
  const row = appendTransaction('Pencairan Otomatis GoPay Merchant', saldoGpm, 'Menunggu Pencairan', 'Auto 22:00', '', 'GoPay Merchant -> BCA', now);
  sendSettlementPrompt(getSetting('CHAT_ID'), '🕙 <b>Menunggu Pencairan 22:00 (GoPay Merchant → BCA)</b>', saldoGpm, sheetName, row);
}

function sendSettlementPrompt(chatId, header, amount, sheetName, row) {
  const after = calculateWalletBalances();
  const msg = header + '\n'
    + 'Nominal: <b>' + formatRp(amount) + '</b> (Admin Rp0)\n'
    + '• Sisa GoPay Merchant: ' + formatRp(after['GoPay Merchant'] || 0) + '\n'
    + '• Saldo BCA saat ini: ' + formatRp(after['BCA'] || 0) + ' <i>(belum ditambah)</i>\n\n'
    + 'Klik tombol di bawah setelah dana masuk ke BCA:';

  sendTelegramMessage(chatId, msg, {
    inline_keyboard: [[
      { text: '✅ Dana Masuk BCA', callback_data: 'settle|' + sheetName + '|' + row + '|confirm' },
      { text: '❌ Batal', callback_data: 'settle|' + sheetName + '|' + row + '|cancel' }
    ]]
  });
}

function matchPendingSettlement(amount) {
  const sheet = getMonthlyTxSheet(new Date());
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    const nom = Number(rows[i][3]) || 0;
    const kat = String(rows[i][4] || '').trim();
    const dompet = String(rows[i][7] || '').trim();
    if (kat === 'Menunggu Pencairan' && nom === Number(amount) && dompet.indexOf('GoPay Merchant') !== -1) {
      sheet.getRange(i + 2, 5).setValue('Transfer');
      syncDompetLiveSheet();
      return true;
    }
  }
  return false;
}

// ==================== GMAIL AUTO-READER (PER MESSAGE ID) ====================

function checkBankEmails() {
  const props = PropertiesService.getScriptProperties();
  let processedIds = [];
  try {
    processedIds = JSON.parse(props.getProperty('PROCESSED_GMAIL_IDS') || '[]');
  } catch (e) {
    processedIds = [];
  }
  const processedSet = new Set(processedIds);

  const query = '(subject:"Internet Transaction Journal" OR from:bca.co.id OR from:seabank.co.id OR from:dana.id OR from:gopay.co.id OR from:shopee.co.id) newer_than:2d';
  const threads = GmailApp.search(query, 0, 20);
  if (!threads.length) return;

  const now = Date.now();
  const maxAgeMs = 24 * 60 * 60 * 1000;
  const chatId = getSetting('CHAT_ID');
  let changed = false;

  threads.reverse().forEach(thread => {
    thread.getMessages().forEach(msg => {
      const msgId = msg.getId();
      if (processedSet.has(msgId)) return;

      const msgDate = msg.getDate();
      if (now - msgDate.getTime() > maxAgeMs) {
        processedSet.add(msgId);
        processedIds.push(msgId);
        changed = true;
        return;
      }

      const subject = msg.getSubject() || '';
      const from = msg.getFrom() || '';
      const plain = msg.getPlainBody() || '';
      const htmlText = (msg.getBody() || '').replace(/<[^>]+>/g, ' ');
      const body = plain.trim() ? plain : htmlText;
      const combined = from + '\n' + subject + '\n' + body;

      const amount = parseCurrencyFromEmail(body) || parseCurrencyFromEmail(htmlText) || parseCurrencyFromEmail(subject);
      processedSet.add(msgId);
      processedIds.push(msgId);
      changed = true;
      if (!amount) return;

      const wallet = detectEmailWallet(from, subject, body);
      const income = isIncomeEmail(combined);
      const title = extractEmailTitle(subject, body, wallet);

      if (findRecentDuplicate(amount, income, 'Gmail Auto')) {
        sendTelegramMessage(chatId, '⚠️ Duplikat dilewati (Gmail): ' + title + ' ' + formatRp(amount));
        return;
      }

      if (income) {
        if (wallet === 'BCA' && matchPendingSettlement(amount)) {
          sendTelegramMessage(chatId, '✅ <b>Pencairan GoPay Merchant Terkonfirmasi (Gmail)</b>\n• Nominal: <b>' + formatRp(amount) + '</b> masuk ke BCA');
          return;
        }
        appendTransaction(title, amount, 'Pemasukan', 'Gmail Auto', '', wallet, msgDate);
        sendTelegramMessage(
          chatId,
          '📥 <b>Pemasukan Otomatis (Gmail)</b>\n'
          + '• ' + title + '\n'
          + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
          + '• Dompet: ' + wallet
        );
      } else {
        const row = appendTransaction(title, amount, 'Pending', 'Gmail Auto', '', wallet, msgDate);
        const sent = sendCategoryPrompt(chatId, title, amount, wallet, 'Gmail Auto', row, msgDate);
        if (sent && sent.result && sent.result.message_id) {
          getMonthlyTxSheet(msgDate).getRange(row, 7).setValue(sent.result.message_id);
        }
      }
    });
  });

  if (changed) {
    if (processedIds.length > 200) {
      processedIds = processedIds.slice(processedIds.length - 200);
    }
    props.setProperty('PROCESSED_GMAIL_IDS', JSON.stringify(processedIds));
  }
}

// ==================== WEBHOOK & SHORTCUTS ====================

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    if (data.source === 'shortcut') {
      if (data.secret !== getSetting('SECRET_TOKEN')) {
        return ContentService.createTextOutput('Unauthorized');
      }
      handleShortcutTrigger(data.text || '');
      return ContentService.createTextOutput('OK');
    }

    if (data.update_id) {
      const cache = CacheService.getScriptCache();
      const key = 'tg_' + data.update_id;
      if (cache.get(key)) return HtmlService.createHtmlOutput('OK');
      cache.put(key, '1', 300);
      handleTelegramUpdate(data);
    }
    return HtmlService.createHtmlOutput('OK');
  } catch (err) {
    console.error('doPost error:', err);
    return HtmlService.createHtmlOutput('OK');
  }
}

function handleShortcutTrigger(rawText) {
  const chatId = getSetting('CHAT_ID');
  const amount = parseCurrencyFromEmail(rawText);
  if (!amount) return;

  const wallet = detectEmailWallet('', '', rawText);
  const income = isIncomeEmail(rawText);
  const title = extractEmailTitle('', rawText, wallet);

  if (findRecentDuplicate(amount, income)) {
    sendTelegramMessage(chatId, '⚠️ Duplikat dilewati: ' + title + ' ' + formatRp(amount));
    return;
  }

  if (income) {
    appendTransaction(title, amount, 'Pemasukan', 'Email Shortcut', '', wallet, new Date());
    sendTelegramMessage(chatId, '📥 <b>Pemasukan Tercatat</b>\n• ' + title + '\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Dompet: ' + wallet);
  } else {
    const row = appendTransaction(title, amount, 'Pending', 'Email Shortcut', '', wallet, new Date());
    const sent = sendCategoryPrompt(chatId, title, amount, wallet, 'Email Shortcut', row);
    if (sent && sent.result && sent.result.message_id) {
      getMonthlyTxSheet(new Date()).getRange(row, 7).setValue(sent.result.message_id);
    }
  }
}

// ==================== STATE MACHINE & INTERACTIVE MENU ====================

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function getUserState(chatId) {
  const raw = CacheService.getScriptCache().get('state_' + chatId);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

function setUserState(chatId, stateObj) {
  CacheService.getScriptCache().put('state_' + chatId, JSON.stringify(stateObj), CONFIG.STATE_TTL_SECONDS);
}

function clearUserState(chatId) {
  CacheService.getScriptCache().remove('state_' + chatId);
}

function buildWalletKeyboard(callbackPrefix, excludeWallet, extraRows) {
  const filtered = WALLETS.filter(w => w !== excludeWallet);
  const keyboard = [];
  for (let i = 0; i < filtered.length; i += 2) {
    const pair = [
      { text: '💳 ' + filtered[i], callback_data: callbackPrefix + '|' + filtered[i] }
    ];
    if (filtered[i + 1]) {
      pair.push({ text: '💳 ' + filtered[i + 1], callback_data: callbackPrefix + '|' + filtered[i + 1] });
    }
    keyboard.push(pair);
  }
  if (extraRows && extraRows.length) {
    extraRows.forEach(r => keyboard.push(r));
  }
  return keyboard;
}

function sendOrEditMessage(chatId, text, replyMarkup, editMsgId) {
  if (editMsgId) {
    return editTelegramMessage(chatId, editMsgId, text, replyMarkup);
  }
  return sendTelegramMessage(chatId, text, replyMarkup);
}

function sendMainMenu(chatId, editMsgId) {
  clearUserState(chatId);
  const text = '🏠 <b>Personal Finance Tracker</b>\n\n'
    + 'Pilih aksi di bawah ini — kamu cukup tap menu & dompet, lalu ketik nominalnya saja:';
  const markup = {
    inline_keyboard: [
      [
        { text: '💸 Catat Keluar', callback_data: 'menu|keluar' },
        { text: '📥 Catat Masuk', callback_data: 'menu|masuk' }
      ],
      [
        { text: '🔄 Transfer Dompet', callback_data: 'menu|transfer' },
        { text: '🏦 Cairkan GPM', callback_data: 'menu|cair' }
      ],
      [
        { text: '💳 Dompet', callback_data: 'menu|dompet' },
        { text: '📊 Saldo', callback_data: 'menu|saldo' },
        { text: '📋 Budget', callback_data: 'menu|budget' }
      ],
      [
        { text: '📅 Paylater', callback_data: 'menu|paylater' },
        { text: '📈 Rekap Bulan Lalu', callback_data: 'menu|rekap' }
      ]
    ]
  };
  sendOrEditMessage(chatId, text, markup, editMsgId);
}

function startKeluarFlow(chatId, editMsgId) {
  clearUserState(chatId);
  const markup = {
    inline_keyboard: buildWalletKeyboard('flow|keluar', null, [
      [{ text: '🏠 Menu Utama', callback_data: 'menu|home' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]
    ])
  };
  sendOrEditMessage(chatId, '💸 <b>Catat Pengeluaran</b>\nPilih dompet yang dipakai:', markup, editMsgId);
}

function startMasukFlow(chatId, editMsgId) {
  clearUserState(chatId);
  const markup = {
    inline_keyboard: buildWalletKeyboard('flow|masuk', null, [
      [{ text: '🏠 Menu Utama', callback_data: 'menu|home' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]
    ])
  };
  sendOrEditMessage(chatId, '📥 <b>Catat Pemasukan</b>\nPilih dompet tujuan:', markup, editMsgId);
}

function startTransferFlow(chatId, editMsgId) {
  clearUserState(chatId);
  const markup = {
    inline_keyboard: buildWalletKeyboard('flow|xferfrom', null, [
      [{ text: '🏠 Menu Utama', callback_data: 'menu|home' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]
    ])
  };
  sendOrEditMessage(chatId, '🔄 <b>Transfer Antar-Dompet</b>\nLangkah 1/3 — Pilih dompet <b>ASAL</b>:', markup, editMsgId);
}

function startCairFlow(chatId, editMsgId) {
  clearUserState(chatId);
  const balances = calculateWalletBalances();
  const saldoGpm = balances['GoPay Merchant'] || 0;
  if (saldoGpm < CONFIG.GOPAY_MERCHANT_MIN_SETTLE) {
    sendOrEditMessage(
      chatId,
      'ℹ️ <b>Cairkan GoPay Merchant</b>\nSaldo saat ini: <b>' + formatRp(saldoGpm) + '</b>\nMinimal pencairan adalah <b>' + formatRp(CONFIG.GOPAY_MERCHANT_MIN_SETTLE) + '</b>.',
      { inline_keyboard: [[{ text: '🏠 Menu Utama', callback_data: 'menu|home' }]] },
      editMsgId
    );
    return;
  }
  const markup = {
    inline_keyboard: [
      [{ text: '💸 Cairkan Semua (' + formatRp(saldoGpm) + ')', callback_data: 'flow|cairall' }],
      [{ text: '✏️ Nominal Lain', callback_data: 'flow|caircustom' }],
      [{ text: '🏠 Menu Utama', callback_data: 'menu|home' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]
    ]
  };
  sendOrEditMessage(
    chatId,
    '🏦 <b>Cairkan GoPay Merchant → BCA</b>\nSaldo GoPay Merchant saat ini: <b>' + formatRp(saldoGpm) + '</b>\nPilih nominal pencairan:',
    markup,
    editMsgId
  );
}

function recordDetailedTransfer(chatId, fromW, toW, amount, note, messageId) {
  const title = note ? ('Transfer ' + fromW + ' → ' + toW + ' (' + note + ')') : ('Transfer ' + fromW + ' ke ' + toW);
  appendTransaction(title, amount, 'Transfer', 'Manual', messageId || '', fromW + ' -> ' + toW, new Date());
  const after = calculateWalletBalances();
  const msg = '🔄 <b>Transfer Antar-Dompet Tercatat</b>\n'
    + '• Dari: <b>' + fromW + '</b> (sisa: ' + formatRp(after[fromW] || 0) + ')\n'
    + '• Ke: <b>' + toW + '</b> (saldo: ' + formatRp(after[toW] || 0) + ')\n'
    + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
    + (note ? '• Catatan: ' + escapeHtml(note) + '\n' : '')
    + '<i>(Tidak dihitung sebagai pengeluaran)</i>';
  sendTelegramMessage(chatId, msg);
}

function parseAmountAndNote(text) {
  const parts = text.trim().split(/\s+/);
  let amount = 0;
  let amountIdx = -1;
  for (let i = 0; i < parts.length; i++) {
    const val = parseManualAmount(parts[i]);
    if (val > 0) { amount = val; amountIdx = i; break; }
  }
  const note = parts.filter((_, idx) => idx !== amountIdx).join(' ').trim();
  return { amount: amount, note: note };
}

function handleUserStateInput(chatId, msg, state) {
  const text = msg.text.trim();

  if (state.step === 'keluar_amount') {
    const parsed = parseAmountAndNote(text);
    if (!parsed.amount) {
      sendTelegramMessage(chatId, '⚠️ Nominal belum terbaca. Ketik nominalnya saja, misal <code>25k</code> atau <code>25k kopi</code> (atau /batal):');
      return;
    }
    clearUserState(chatId);
    const title = parsed.note || ('Pengeluaran ' + state.wallet);
    const now = new Date();
    const row = appendTransaction(title, parsed.amount, 'Pending', 'Manual', '', state.wallet, now);
    const sent = sendCategoryPrompt(chatId, title, parsed.amount, state.wallet, 'Manual', row, now);
    if (sent && sent.result && sent.result.message_id) {
      getMonthlyTxSheet(now).getRange(row, 7).setValue(sent.result.message_id);
    }
    return;
  }

  if (state.step === 'masuk_amount') {
    const parsed = parseAmountAndNote(text);
    if (!parsed.amount) {
      sendTelegramMessage(chatId, '⚠️ Nominal belum terbaca. Ketik nominalnya, misal <code>100k</code> atau <code>100k gaji</code> (atau /batal):');
      return;
    }
    clearUserState(chatId);
    const title = parsed.note || ('Pemasukan ' + state.wallet);
    appendTransaction(title, parsed.amount, 'Pemasukan', 'Manual', msg.message_id, state.wallet, new Date());
    const after = calculateWalletBalances();
    sendTelegramMessage(
      chatId,
      '📥 <b>Pemasukan Tercatat</b>\n'
      + '• Keterangan: ' + escapeHtml(title) + '\n'
      + '• Nominal: <b>' + formatRp(parsed.amount) + '</b>\n'
      + '• Dompet: <b>' + state.wallet + '</b> (saldo: ' + formatRp(after[state.wallet] || 0) + ')'
    );
    return;
  }

  if (state.step === 'transfer_amount') {
    const parsed = parseAmountAndNote(text);
    if (!parsed.amount) {
      sendTelegramMessage(chatId, '⚠️ Nominal belum terbaca. Ketik nominal transfer, misal <code>500k</code> atau <code>500k nabung</code> (atau /batal):');
      return;
    }
    clearUserState(chatId);
    recordDetailedTransfer(chatId, state.fromWallet, state.toWallet, parsed.amount, parsed.note, msg.message_id);
    return;
  }

  if (state.step === 'cair_amount') {
    const parsed = parseAmountAndNote(text);
    if (!parsed.amount) {
      sendTelegramMessage(chatId, '⚠️ Nominal belum terbaca. Ketik nominal pencairan, misal <code>50k</code> (atau /batal):');
      return;
    }
    clearUserState(chatId);
    executeCair(chatId, parsed.amount);
    return;
  }

  if (state.step === 'paylater_add_name') {
    const platform = text.slice(0, 60);
    const tipe = state.tipe || 'Rutin';
    setUserState(chatId, { step: 'paylater_add_amount', tipe: tipe, platform: platform });
    sendTelegramMessage(
      chatId,
      '📅 <b>Tambah Tagihan (' + tipe + '): ' + escapeHtml(platform) + '</b>\nLangkah 3/5 — Ketik <b>nominal tagihan</b> (mis. <code>55k</code> atau <code>123k</code>):',
      { inline_keyboard: [[{ text: '❌ Batal', callback_data: 'menu|cancel' }]] }
    );
    return;
  }

  if (state.step === 'paylater_add_amount') {
    const amount = parseManualAmount(text);
    if (!amount) {
      sendTelegramMessage(chatId, '⚠️ Nominal belum terbaca. Ketik nominal tagihan, misal <code>55k</code> (atau /batal):');
      return;
    }
    const tipe = state.tipe || 'Rutin';
    setUserState(chatId, { step: 'paylater_add_day', tipe: tipe, platform: state.platform, amount: amount });
    sendTelegramMessage(
      chatId,
      '📅 <b>Tambah Tagihan (' + tipe + '): ' + escapeHtml(state.platform) + '</b> (' + formatRp(amount) + ')\nLangkah 4/5 — Ketik <b>tanggal jatuh tempo</b> (angka <code>1</code>–<code>31</code>, mis. <code>19</code>):',
      { inline_keyboard: [[{ text: '❌ Batal', callback_data: 'menu|cancel' }]] }
    );
    return;
  }

  if (state.step === 'paylater_add_day') {
    const day = parseInt(text.replace(/[^\d]/g, ''), 10);
    if (isNaN(day) || day < 1 || day > 31) {
      sendTelegramMessage(chatId, '⚠️ Tanggal tidak valid. Ketik angka antara <code>1</code> sampai <code>31</code>:');
      return;
    }
    const tipe = state.tipe || 'Rutin';
    setUserState(chatId, { step: 'paylater_add_wallet', tipe: tipe, platform: state.platform, amount: state.amount, dueDay: day });
    const markup = {
      inline_keyboard: buildWalletKeyboard('pladdw', null, [
        [{ text: '💳 SPayLater (Auto-Debit)', callback_data: 'pladdw|SPayLater (Auto)' }],
        [{ text: '❌ Batal', callback_data: 'menu|cancel' }]
      ])
    };
    sendTelegramMessage(
      chatId,
      '📅 <b>Tambah Tagihan (' + tipe + '): ' + escapeHtml(state.platform) + '</b>\n• Nominal: <b>' + formatRp(state.amount) + '</b>\n• Jatuh Tempo: <b>Tgl ' + day + '</b>\n\nLangkah 5/5 — Pilih <b>dompet bayar</b> (pilih <i>SPayLater (Auto-Debit)</i> jika tagihan otomatis masuk ke SPayLater):',
      markup
    );
    return;
  }

  if (state.step === 'paylater_edit_amount') {
    const raw = text.trim();
    const signMatch = raw.match(/^([+-])\s*(.+)$/);
    const sheet = getPaylaterSheet();
    if (state.row < 2 || state.row > sheet.getLastRow()) {
      clearUserState(chatId);
      sendTelegramMessage(chatId, '⚠️ Baris tagihan tidak ditemukan lagi. Buka /paylater.');
      return;
    }
    const oldVal = Number(sheet.getRange(state.row, 2).getValue()) || 0;
    let newVal = 0;
    if (signMatch) {
      const delta = parseManualAmount(signMatch[2]);
      if (!delta) {
        sendTelegramMessage(chatId, '⚠️ Nominal belum terbaca. Contoh: <code>+50k</code>, <code>-20k</code>, atau <code>300k</code> (atau /batal):');
        return;
      }
      newVal = signMatch[1] === '+' ? (oldVal + delta) : Math.max(0, oldVal - delta);
    } else {
      newVal = parseManualAmount(raw);
      if (!newVal) {
        sendTelegramMessage(chatId, '⚠️ Nominal belum terbaca. Contoh: <code>+50k</code>, <code>-20k</code>, atau <code>300k</code> (atau /batal):');
        return;
      }
    }
    clearUserState(chatId);
    sheet.getRange(state.row, 2).setValue(newVal).setNumberFormat('"Rp"#,##0');
    sendTelegramMessage(
      chatId,
      '✅ <b>Nominal Tagihan Diperbarui</b>\n'
      + '• Platform: <b>' + escapeHtml(state.platform) + '</b>\n'
      + '• Sebelumnya: ' + formatRp(oldVal) + '\n'
      + '• Sekarang: <b>' + formatRp(newVal) + '</b>',
      { inline_keyboard: [[{ text: '📅 Lihat Daftar Paylater', callback_data: 'menu|paylater' }]] }
    );
    return;
  }

  clearUserState(chatId);
}

// ==================== PAYLATER & AUTO REMINDERS ====================

function getPaylaterSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_PAYLATER);
  if (!sheet) sheet = setupPaylaterSheet();
  return sheet;
}

function isAutoPaylaterWallet(wallet) {
  return /spaylater|paylater/i.test(String(wallet || ''));
}

function resetPaylaterStatusIfNewMonth(forceReset) {
  const props = PropertiesService.getScriptProperties();
  const currentYm = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM');
  const lastYm = props.getProperty('PAYLATER_LAST_RESET_YM') || '';
  if (!forceReset && lastYm === currentYm) return false;

  const sheet = getPaylaterSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const rowNum = i + 2;
      const status = String(rows[i][4] || 'Belum').trim();
      const tipe = String(rows[i][5] || 'Rutin').trim();
      if (/^sekali$/i.test(tipe) && /^lunas$/i.test(status)) {
        sheet.deleteRow(rowNum);
      } else if (!/^sekali$/i.test(tipe)) {
        sheet.getRange(rowNum, 5).setValue('Belum');
      }
    }
  }
  props.setProperty('PAYLATER_LAST_RESET_YM', currentYm);
  return true;
}

function addPaylaterEntry(platform, amount, dueDay, wallet, tipe) {
  const sheet = getPaylaterSheet();
  const finalTipe = /^sekali$/i.test(String(tipe || '')) ? 'Sekali' : 'Rutin';
  sheet.appendRow([platform, Number(amount), Number(dueDay), wallet, 'Belum', finalTipe]);
  const row = sheet.getLastRow();
  sheet.getRange(row, 2).setNumberFormat('"Rp"#,##0');
  sheet.getRange(row, 3).setNumberFormat('0');
  return row;
}

function sendPaylaterMenu(chatId, editMsgId) {
  resetPaylaterStatusIfNewMonth(false);
  const sheet = getPaylaterSheet();
  const lastRow = sheet.getLastRow();

  const lines = [];
  const unpaidButtons = [];
  let totalUnpaidDirect = 0;
  let totalUnpaidAuto = 0;

  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    rows.forEach((r, idx) => {
      const platform = String(r[0] || '').trim();
      const nominal = Number(r[1]) || 0;
      const dueDay = Number(r[2]) || 1;
      const wallet = String(r[3] || 'BCA').trim();
      const status = String(r[4] || 'Belum').trim();
      const tipe = String(r[5] || 'Rutin').trim();
      if (!platform) return;

      const isPaid = /^lunas$/i.test(status);
      const isAuto = isAutoPaylaterWallet(wallet);
      const statusIcon = isPaid ? '✅' : '⏳';
      const typeTag = /^sekali$/i.test(tipe) ? '1️⃣' : '🔁';
      lines.push(statusIcon + ' ' + typeTag + ' <b>' + escapeHtml(platform) + '</b> — ' + formatRp(nominal) + ' | Tgl ' + dueDay + ' | ' + wallet + (isPaid ? ' <i>(Lunas)</i>' : ''));
      if (!isPaid) {
        if (isAuto) totalUnpaidAuto += nominal;
        else totalUnpaidDirect += nominal;
        unpaidButtons.push({ text: '✅ Lunas: ' + platform.slice(0, 18), callback_data: 'plpick|' + (idx + 2) });
      }
    });
  }

  const keyboard = [];
  for (let i = 0; i < unpaidButtons.length; i += 2) {
    const pair = [unpaidButtons[i]];
    if (unpaidButtons[i + 1]) pair.push(unpaidButtons[i + 1]);
    keyboard.push(pair);
  }
  keyboard.push([
    { text: '➕ Tambah Tagihan', callback_data: 'pl|add' },
    { text: '✏️ Ubah Nominal', callback_data: 'pl|editmenu' }
  ]);
  keyboard.push([
    { text: '🗑️ Hapus Tagihan', callback_data: 'pl|delmenu' },
    { text: '🏠 Menu Utama', callback_data: 'menu|home' }
  ]);

  const summaryLines = [];
  if (totalUnpaidDirect > 0 || totalUnpaidAuto === 0) {
    summaryLines.push('💰 <b>Total Belum Lunas (Potong Dompet): ' + formatRp(totalUnpaidDirect) + '</b>');
  }
  if (totalUnpaidAuto > 0) {
    summaryLines.push('💳 <b>Auto-Debit Masuk SPayLater: ' + formatRp(totalUnpaidAuto) + '</b> <i>(dibayar via tagihan SPayLater)</i>');
  }

  const body = lines.length
    ? (lines.join('\n') + '\n\n' + summaryLines.join('\n') + '\n<i>🔁 = Rutin bulanan | 1️⃣ = Bulan ini saja</i>')
    : '<i>Belum ada tagihan terdaftar. Klik "➕ Tambah Tagihan" atau ketik:\n<code>paylater Spotify 55k 19 spaylater rutin</code>\n<code>paylater SPayLater 123k 25 bca sekali</code></i>';

  sendOrEditMessage(chatId, '📅 <b>Daftar Tagihan & Paylater Bulan Ini</b>\n\n' + body, { inline_keyboard: keyboard }, editMsgId);
}

function handleQuickPaylaterCommand(chatId, text) {
  // Format: paylater <platform> <nominal> <tgl> [dompet/spaylater] [rutin|sekali]
  const tokens = text.trim().split(/\s+/).slice(1);
  if (tokens.length < 3) {
    sendTelegramMessage(
      chatId,
      'Format cepat:\n• <code>paylater Spotify 55k 19 spaylater rutin</code>\n• <code>paylater SPayLater 123k 25 bca sekali</code>\n\nAtau ketik /paylater untuk menu tombol.'
    );
    return;
  }

  let tipe = 'Rutin';
  let tipeIdx = -1;
  for (let i = tokens.length - 1; i >= 0; i--) {
    if (/^(rutin|subs|bulanan)$/i.test(tokens[i])) { tipe = 'Rutin'; tipeIdx = i; break; }
    if (/^(sekali|once|bulanini)$/i.test(tokens[i])) { tipe = 'Sekali'; tipeIdx = i; break; }
  }
  const afterTipe = tokens.filter((_, idx) => idx !== tipeIdx);

  let wallet = null;
  let walletIdx = -1;
  for (let i = afterTipe.length - 1; i >= 0; i--) {
    if (/^(spaylater|paylater)$/i.test(afterTipe[i])) { wallet = 'SPayLater (Auto)'; walletIdx = i; break; }
    const w = normalizeWalletName(afterTipe[i]);
    if (w) { wallet = w; walletIdx = i; break; }
  }
  const restTokens = afterTipe.filter((_, idx) => idx !== walletIdx);

  let amount = 0;
  let amountIdx = -1;
  let dueDay = 0;
  let dayIdx = -1;

  for (let i = 0; i < restTokens.length; i++) {
    const tok = restTokens[i];
    if (/^\d{1,2}$/.test(tok)) {
      const n = parseInt(tok, 10);
      if (n >= 1 && n <= 31 && dayIdx === -1) {
        dueDay = n;
        dayIdx = i;
        continue;
      }
    }
    const val = parseManualAmount(tok);
    if (val > 0 && amountIdx === -1) {
      amount = val;
      amountIdx = i;
    }
  }

  const platform = restTokens.filter((_, idx) => idx !== amountIdx && idx !== dayIdx).join(' ').trim();
  if (!platform || !amount || !dueDay) {
    sendTelegramMessage(chatId, 'Format belum lengkap. Contoh:\n• <code>paylater Spotify 55k 19 spaylater rutin</code>\n• <code>paylater SPayLater 123k 25 bca sekali</code>');
    return;
  }

  const finalWallet = wallet || 'BCA';
  addPaylaterEntry(platform, amount, dueDay, finalWallet, tipe);
  sendTelegramMessage(
    chatId,
    '✅ <b>Tagihan Paylater Ditambahkan</b>\n'
    + '• Platform: <b>' + escapeHtml(platform) + '</b>\n'
    + '• Tipe: <b>' + (tipe === 'Sekali' ? '1️⃣ Bulan Ini Saja' : '🔁 Rutin Bulanan') + '</b>\n'
    + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
    + '• Jatuh Tempo: <b>Tgl ' + dueDay + '</b>\n'
    + '• Dompet Bayar: <b>' + finalWallet + '</b>\n\n'
    + 'Ketik /paylater untuk melihat semua tagihan.'
  );
}

function getClampedDueDate(year, month, dueDay) {
  const maxDay = new Date(year, month + 1, 0).getDate();
  return new Date(year, month, Math.min(dueDay, maxDay));
}

function checkPaylaterReminders() {
  resetPaylaterStatusIfNewMonth(false);
  const sheet = getPaylaterSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const nowStr = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const [y, m, d] = nowStr.split('-').map(Number);
  const today = new Date(y, m - 1, d);
  const msPerDay = 24 * 60 * 60 * 1000;
  const chatId = getSetting('CHAT_ID');

  const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  rows.forEach((r, idx) => {
    const platform = String(r[0] || '').trim();
    const nominal = Number(r[1]) || 0;
    const dueDay = Number(r[2]) || 1;
    const wallet = String(r[3] || 'BCA').trim();
    const status = String(r[4] || 'Belum').trim();
    const tipe = String(r[5] || 'Rutin').trim();
    if (!platform || !nominal) return;

    const isPaid = /^lunas$/i.test(status);
    const isAuto = isAutoPaylaterWallet(wallet);
    const dueThisMonth = getClampedDueDate(y, m - 1, dueDay);
    const diffThisMonth = Math.round((dueThisMonth.getTime() - today.getTime()) / msPerDay);

    let triggerDiff = null;
    let targetDueDate = dueThisMonth;

    if (!isPaid && (diffThisMonth === 3 || diffThisMonth === 1 || diffThisMonth === 0)) {
      triggerDiff = diffThisMonth;
    } else if (diffThisMonth < 0 && dueDay <= 3 && (!isPaid || !/^sekali$/i.test(tipe))) {
      const dueNextMonth = getClampedDueDate(y, m, dueDay);
      const diffNextMonth = Math.round((dueNextMonth.getTime() - today.getTime()) / msPerDay);
      if (diffNextMonth === 3 || diffNextMonth === 1) {
        triggerDiff = diffNextMonth;
        targetDueDate = dueNextMonth;
      }
    }

    if (triggerDiff === null) return;

    const badge = triggerDiff === 0
      ? '🚨 <b>HARI INI JATUH TEMPO (H-0)</b>'
      : (triggerDiff === 1 ? '⚠️ <b>PENGINGAT BESOK (H-1)</b>' : '⏰ <b>PENGINGAT 3 HARI LAGI (H-3)</b>');
    const dueStr = Utilities.formatDate(targetDueDate, CONFIG.TIMEZONE, 'dd MMM yyyy');
    const rowNum = idx + 2;

    const msg = badge + '\n\n'
      + '• Tagihan: <b>' + escapeHtml(platform) + '</b> (' + (/^sekali$/i.test(tipe) ? '1️⃣ Bulan Ini' : '🔁 Rutin') + ')\n'
      + '• Nominal: <b>' + formatRp(nominal) + '</b>\n'
      + '• Jatuh Tempo: <b>' + dueStr + '</b>\n'
      + '• Dompet Bayar: <b>' + wallet + '</b>\n'
      + (isAuto ? '\n<i>Info auto-debit masuk ke SPayLater — saldo bank tidak dipotong langsung.</i>' : '\nSudah dibayar? Klik tombol di bawah:');

    const buttons = isAuto
      ? [[{ text: '✅ Tandai Sudah Auto-Debit (Lunas)', callback_data: 'plpay|' + rowNum + '|only' }]]
      : [
        [{ text: '✅ Lunas & Catat Pengeluaran', callback_data: 'plpay|' + rowNum + '|log' }],
        [{ text: '☑️ Lunas Saja (Sudah Tercatat)', callback_data: 'plpay|' + rowNum + '|only' }]
      ];

    sendTelegramMessage(chatId, msg, { inline_keyboard: buttons });
  });
}

// ==================== TELEGRAM HANDLERS ====================

function handleTelegramUpdate(data) {
  const allowedChat = String(getSetting('CHAT_ID'));

  if (data.callback_query) {
    const cb = data.callback_query;
    if (String(cb.message.chat.id) !== allowedChat) return;
    handleCallbackQuery(cb);
    return;
  }

  const msg = data.message;
  if (!msg || !msg.text) return;
  const chatId = String(msg.chat.id);
  if (chatId !== allowedChat) return;

  const text = msg.text.trim();

  if (msg.reply_to_message && msg.reply_to_message.message_id) {
    handleReplyRename(chatId, msg.reply_to_message, text);
    return;
  }

  // Slash commands always reset any active guided state
  if (text.indexOf('/') === 0) {
    clearUserState(chatId);
    const cmd = text.split(/\s+/)[0].toLowerCase().replace(/@.*$/, '');
    if (cmd === '/start' || cmd === '/menu') { sendMainMenu(chatId); return; }
    if (cmd === '/batal' || cmd === '/cancel') { sendTelegramMessage(chatId, '❌ Dibatalkan. Ketik /start untuk membuka menu utama.'); return; }
    if (cmd === '/keluar') { startKeluarFlow(chatId); return; }
    if (cmd === '/masuk') { startMasukFlow(chatId); return; }
    if (cmd === '/transfer') { startTransferFlow(chatId); return; }
    if (cmd === '/cair') { startCairFlow(chatId); return; }
    if (cmd === '/saldo') { sendMonthlySaldo(chatId); return; }
    if (cmd === '/budget') { sendBudgetSummary(chatId); return; }
    if (cmd === '/dompet') { sendWalletBalances(chatId); return; }
    if (cmd === '/paylater') { sendPaylaterMenu(chatId); return; }
    if (cmd === '/rekap') { sendMonthlyClosingRecap(chatId); return; }
    if (cmd === '/set') { handleSetWalletCommand(chatId, text); return; }
  }

  // Active state machine (guided input — user only types nominal / value)
  const activeState = getUserState(chatId);
  if (activeState) {
    handleUserStateInput(chatId, msg, activeState);
    return;
  }

  if (/^cair\b/i.test(text)) { handleCairCommand(chatId, text); return; }
  if (/^paylater\b/i.test(text)) { handleQuickPaylaterCommand(chatId, text); return; }

  // Income (order-agnostic: "masuk 10k gpm" or "masuk gpm 10k")
  if (/^masuk\b/i.test(text)) {
    const tokens = text.split(/\s+/).slice(1);
    let amount = 0;
    let amountIdx = -1;
    for (let i = 0; i < tokens.length; i++) {
      const val = parseManualAmount(tokens[i]);
      if (val > 0) { amount = val; amountIdx = i; break; }
    }
    if (!amount) {
      sendTelegramMessage(chatId, 'Format: <code>masuk 100k bca</code> atau <code>masuk gpm 10k</code>\nAtau gunakan /masuk lewat tombol.');
      return;
    }
    const rest = tokens.filter((_, idx) => idx !== amountIdx).join(' ');
    const wallet = detectWallet(rest, 'BCA');
    const title = rest ? ('Masuk ' + rest) : ('Pemasukan ' + wallet);
    appendTransaction(title, amount, 'Pemasukan', 'Manual', msg.message_id, wallet, new Date());
    const after = calculateWalletBalances();
    sendTelegramMessage(
      chatId,
      '📥 <b>Pemasukan Tercatat</b>\n• ' + escapeHtml(title)
      + '\n• Nominal: <b>' + formatRp(amount) + '</b>'
      + '\n• Dompet: <b>' + wallet + '</b> (saldo: ' + formatRp(after[wallet] || 0) + ')'
    );
    return;
  }

  // Inter-wallet transfer: "pindah 500k bca seabank [catatan]"
  if (/^(pindah|transfer)\b/i.test(text)) {
    const tokens = text.split(/\s+/).slice(1);
    const amount = parseManualAmount(tokens[0]);
    if (!amount || tokens.length < 3) {
      sendTelegramMessage(chatId, 'Format: <code>pindah 500k bca seabank</code> atau <code>pindah 50k gpm bca</code>\nAtau gunakan /transfer lewat tombol.');
      return;
    }
    const fromW = normalizeWalletName(tokens[1]);
    let toW = normalizeWalletName(tokens[2]);
    let noteTokens = tokens.slice(3);
    if (!toW && tokens.length >= 4) {
      toW = normalizeWalletName(tokens[2] + ' ' + tokens[3]);
      noteTokens = tokens.slice(4);
    }
    if (!fromW || !toW) {
      sendTelegramMessage(chatId, 'Nama dompet tidak dikenali. Pilihan: ' + WALLETS.join(', '));
      return;
    }
    if (fromW === toW) {
      sendTelegramMessage(chatId, '⚠️ Dompet asal dan tujuan tidak boleh sama.');
      return;
    }
    recordDetailedTransfer(chatId, fromW, toW, amount, noteTokens.join(' ').trim(), msg.message_id);
    return;
  }

  // Manual expense: "makan 20k" / "kuota 50k gopay"
  const parts = text.split(/\s+/);
  let amount = 0;
  let amountIdx = -1;
  for (let i = 0; i < parts.length; i++) {
    const val = parseManualAmount(parts[i]);
    if (val > 0) { amount = val; amountIdx = i; break; }
  }
  if (!amount) {
    sendMainMenu(chatId);
    return;
  }

  const otherTokens = parts.filter((_, idx) => idx !== amountIdx);
  const wallet = detectWallet(otherTokens.join(' '), 'BCA');
  const title = otherTokens.join(' ') || 'Pengeluaran';

  const now = new Date();
  const row = appendTransaction(title, amount, 'Pending', 'Manual', '', wallet, now);
  const sent = sendCategoryPrompt(chatId, title, amount, wallet, 'Manual', row, now);
  if (sent && sent.result && sent.result.message_id) {
    getMonthlyTxSheet(now).getRange(row, 7).setValue(sent.result.message_id);
  }
}

function buildCategoryKeyboard(sheetName, row) {
  const keyboard = [];
  for (let i = 0; i < CATEGORIES.length; i += 2) {
    const pair = [
      { text: CATEGORIES[i].label, callback_data: 'cat|' + sheetName + '|' + row + '|' + CATEGORIES[i].value }
    ];
    if (CATEGORIES[i + 1]) {
      pair.push({ text: CATEGORIES[i + 1].label, callback_data: 'cat|' + sheetName + '|' + row + '|' + CATEGORIES[i + 1].value });
    }
    keyboard.push(pair);
  }
  keyboard.push([
    { text: '🔄 Transfer', callback_data: 'cat|' + sheetName + '|' + row + '|Transfer' },
    { text: '🚫 Skip', callback_data: 'cat|' + sheetName + '|' + row + '|Skip' }
  ]);
  return { inline_keyboard: keyboard };
}

function sendCategoryPrompt(chatId, title, amount, wallet, source, row, dateObj) {
  const sheetName = getMonthlySheetName(dateObj || new Date());
  const text = '💸 <b>Pengeluaran Baru (' + source + ')</b>\n'
    + '• Judul: ' + escapeHtml(title) + '\n'
    + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
    + '• Dompet: ' + wallet + '\n\n'
    + 'Pilih kategori (balas pesan ini untuk ubah judul):';

  return sendTelegramMessage(chatId, text, buildCategoryKeyboard(sheetName, row));
}

function handleCallbackQuery(cb) {
  const data = cb.data || '';
  const parts = data.split('|');
  const chatId = cb.message.chat.id;
  const msgId = cb.message.message_id;

  // 1. Main menu & cancel callbacks
  if (parts[0] === 'menu') {
    const action = parts[1];
    answerCallbackQuery(cb.id, '');
    if (action === 'home') { sendMainMenu(chatId, msgId); return; }
    if (action === 'cancel') {
      clearUserState(chatId);
      editTelegramMessage(chatId, msgId, '❌ Aksi dibatalkan. Ketik /start untuk membuka menu utama.');
      return;
    }
    if (action === 'keluar') { startKeluarFlow(chatId, msgId); return; }
    if (action === 'masuk') { startMasukFlow(chatId, msgId); return; }
    if (action === 'transfer') { startTransferFlow(chatId, msgId); return; }
    if (action === 'cair') { startCairFlow(chatId, msgId); return; }
    if (action === 'dompet') { sendWalletBalances(chatId); return; }
    if (action === 'saldo') { sendMonthlySaldo(chatId); return; }
    if (action === 'budget') { sendBudgetSummary(chatId); return; }
    if (action === 'paylater') { sendPaylaterMenu(chatId, msgId); return; }
    if (action === 'rekap') { sendMonthlyClosingRecap(chatId); return; }
    return;
  }

  // 2. Guided flow callbacks (state machine)
  if (parts[0] === 'flow') {
    const kind = parts[1];
    answerCallbackQuery(cb.id, '');
    if (kind === 'keluar' && parts[2]) {
      const wallet = parts[2];
      setUserState(chatId, { step: 'keluar_amount', wallet: wallet });
      editTelegramMessage(
        chatId,
        msgId,
        '💸 <b>Catat Pengeluaran (' + wallet + ')</b>\nKetik <b>nominal</b> (opsional tambah judul), contoh:\n• <code>25k</code>\n• <code>25k kopi</code>',
        { inline_keyboard: [[{ text: '⬅️ Ganti Dompet', callback_data: 'menu|keluar' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]] }
      );
      return;
    }
    if (kind === 'masuk' && parts[2]) {
      const wallet = parts[2];
      setUserState(chatId, { step: 'masuk_amount', wallet: wallet });
      editTelegramMessage(
        chatId,
        msgId,
        '📥 <b>Catat Pemasukan (' + wallet + ')</b>\nKetik <b>nominal</b> (opsional tambah keterangan), contoh:\n• <code>100k</code>\n• <code>100k bonus</code>',
        { inline_keyboard: [[{ text: '⬅️ Ganti Dompet', callback_data: 'menu|masuk' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]] }
      );
      return;
    }
    if (kind === 'xferfrom' && parts[2]) {
      const fromW = parts[2];
      const markup = {
        inline_keyboard: buildWalletKeyboard('flow|xferto|' + fromW, fromW, [
          [{ text: '⬅️ Ganti Asal', callback_data: 'menu|transfer' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]
        ])
      };
      editTelegramMessage(
        chatId,
        msgId,
        '🔄 <b>Transfer Antar-Dompet</b>\nDari: <b>' + fromW + '</b>\nLangkah 2/3 — Pilih dompet <b>TUJUAN</b>:',
        markup
      );
      return;
    }
    if (kind === 'xferto' && parts[2] && parts[3]) {
      const fromW = parts[2];
      const toW = parts[3];
      setUserState(chatId, { step: 'transfer_amount', fromWallet: fromW, toWallet: toW });
      editTelegramMessage(
        chatId,
        msgId,
        '🔄 <b>Transfer: ' + fromW + ' → ' + toW + '</b>\nLangkah 3/3 — Ketik <b>nominal</b> (opsional tambah catatan), contoh:\n• <code>500k</code>\n• <code>500k tabungan</code>',
        { inline_keyboard: [[{ text: '⬅️ Ganti Tujuan', callback_data: 'flow|xferfrom|' + fromW }, { text: '❌ Batal', callback_data: 'menu|cancel' }]] }
      );
      return;
    }
    if (kind === 'cairall') {
      const balances = calculateWalletBalances();
      const saldoGpm = balances['GoPay Merchant'] || 0;
      editTelegramMessage(chatId, msgId, '⏳ Memproses pencairan semua saldo GoPay Merchant (' + formatRp(saldoGpm) + ')...');
      executeCair(chatId, saldoGpm, balances);
      return;
    }
    if (kind === 'caircustom') {
      setUserState(chatId, { step: 'cair_amount' });
      editTelegramMessage(
        chatId,
        msgId,
        '🏦 <b>Cairkan GoPay Merchant → BCA</b>\nKetik <b>nominal</b> pencairan (minimal ' + formatRp(CONFIG.GOPAY_MERCHANT_MIN_SETTLE) + '), contoh: <code>50k</code>',
        { inline_keyboard: [[{ text: '❌ Batal', callback_data: 'menu|cancel' }]] }
      );
      return;
    }
    return;
  }

  // 3. Paylater callbacks
  if (parts[0] === 'pl') {
    answerCallbackQuery(cb.id, '');
    if (parts[1] === 'add') {
      clearUserState(chatId);
      editTelegramMessage(
        chatId,
        msgId,
        '➕ <b>Tambah Tagihan Paylater</b>\nLangkah 1/5 — Pilih <b>tipe tagihan</b>:\n\n'
        + '• <b>🔁 Rutin Bulanan:</b> langganan / auto-potong (Spotify, WiFi, dll) — otomatis reset tiap tanggal 1.\n'
        + '• <b>1️⃣ Bulan Ini Saja:</b> tagihan sekali bayar (SPayLater bulan ini) — otomatis bersih bulan depan setelah Lunas.',
        {
          inline_keyboard: [
            [{ text: '🔁 Rutin Bulanan', callback_data: 'pltype|Rutin' }, { text: '1️⃣ Bulan Ini Saja', callback_data: 'pltype|Sekali' }],
            [{ text: '⬅️ Kembali', callback_data: 'menu|paylater' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]
          ]
        }
      );
      return;
    }
    if (parts[1] === 'editmenu') {
      const sheet = getPaylaterSheet();
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) {
        sendPaylaterMenu(chatId, msgId);
        return;
      }
      const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      const kb = [];
      rows.forEach((r, idx) => {
        if (!r[0]) return;
        kb.push([{ text: '✏️ ' + r[0] + ' (' + formatRp(r[1]) + ')', callback_data: 'pledit|' + (idx + 2) }]);
      });
      kb.push([{ text: '⬅️ Kembali', callback_data: 'menu|paylater' }]);
      editTelegramMessage(chatId, msgId, '✏️ <b>Ubah / Tambah Nominal Tagihan</b>\nPilih tagihan yang ingin diubah nominalnya:', { inline_keyboard: kb });
      return;
    }
    if (parts[1] === 'delmenu') {
      const sheet = getPaylaterSheet();
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) {
        sendPaylaterMenu(chatId, msgId);
        return;
      }
      const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
      const kb = [];
      rows.forEach((r, idx) => {
        if (!r[0]) return;
        kb.push([{ text: '🗑️ ' + r[0] + ' (' + formatRp(r[1]) + ')', callback_data: 'pldel|' + (idx + 2) }]);
      });
      kb.push([{ text: '⬅️ Kembali', callback_data: 'menu|paylater' }]);
      editTelegramMessage(chatId, msgId, '🗑️ <b>Hapus Tagihan Paylater</b>\nPilih tagihan yang ingin dihapus:', { inline_keyboard: kb });
      return;
    }
    return;
  }

  if (parts[0] === 'pltype' && parts[1]) {
    const tipe = parts[1];
    answerCallbackQuery(cb.id, '');
    setUserState(chatId, { step: 'paylater_add_name', tipe: tipe });
    editTelegramMessage(
      chatId,
      msgId,
      '➕ <b>Tambah Tagihan (' + (tipe === 'Sekali' ? '1️⃣ Bulan Ini Saja' : '🔁 Rutin Bulanan') + ')</b>\nLangkah 2/5 — Ketik <b>nama platform / tagihan</b> (mis. <code>Spotify</code> atau <code>SPayLater</code>):',
      { inline_keyboard: [[{ text: '⬅️ Ganti Tipe', callback_data: 'pl|add' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]] }
    );
    return;
  }

  if (parts[0] === 'pladdw' && parts[1]) {
    const state = getUserState(chatId);
    if (!state || state.step !== 'paylater_add_wallet') {
      answerCallbackQuery(cb.id, 'Sesi habis, silakan mulai lagi dari /paylater');
      return;
    }
    const wallet = parts[1];
    const tipe = state.tipe || 'Rutin';
    clearUserState(chatId);
    addPaylaterEntry(state.platform, state.amount, state.dueDay, wallet, tipe);
    editTelegramMessage(
      chatId,
      msgId,
      '✅ <b>Tagihan Paylater Tersimpan</b>\n'
      + '• Platform: <b>' + escapeHtml(state.platform) + '</b>\n'
      + '• Tipe: <b>' + (tipe === 'Sekali' ? '1️⃣ Bulan Ini Saja' : '🔁 Rutin Bulanan') + '</b>\n'
      + '• Nominal: <b>' + formatRp(state.amount) + '</b>\n'
      + '• Jatuh Tempo: <b>Tgl ' + state.dueDay + '</b>\n'
      + '• Dompet Bayar: <b>' + wallet + '</b>',
      { inline_keyboard: [[{ text: '📅 Lihat Daftar Paylater', callback_data: 'menu|paylater' }]] }
    );
    answerCallbackQuery(cb.id, 'Tagihan ditambahkan!');
    return;
  }

  if (parts[0] === 'pledit' && parts[1]) {
    const row = parseInt(parts[1], 10);
    const sheet = getPaylaterSheet();
    if (row >= 2 && row <= sheet.getLastRow()) {
      const platform = String(sheet.getRange(row, 1).getValue() || '').trim();
      const currentAmount = Number(sheet.getRange(row, 2).getValue()) || 0;
      setUserState(chatId, { step: 'paylater_edit_amount', row: row, platform: platform, currentAmount: currentAmount });
      editTelegramMessage(
        chatId,
        msgId,
        '✏️ <b>Ubah Nominal: ' + escapeHtml(platform) + '</b>\n'
        + 'Nominal saat ini: <b>' + formatRp(currentAmount) + '</b>\n\n'
        + 'Ketik perubahan nominal:\n'
        + '• Tambah: <code>+50k</code>\n'
        + '• Kurangi: <code>-20k</code>\n'
        + '• Ganti total: <code>300k</code>',
        { inline_keyboard: [[{ text: '⬅️ Kembali', callback_data: 'pl|editmenu' }, { text: '❌ Batal', callback_data: 'menu|cancel' }]] }
      );
    }
    answerCallbackQuery(cb.id, '');
    return;
  }

  if (parts[0] === 'pldel' && parts[1]) {
    const row = parseInt(parts[1], 10);
    const sheet = getPaylaterSheet();
    if (row >= 2 && row <= sheet.getLastRow()) {
      const name = sheet.getRange(row, 1).getValue();
      sheet.deleteRow(row);
      answerCallbackQuery(cb.id, 'Dihapus: ' + name);
    } else {
      answerCallbackQuery(cb.id, 'Baris tidak ditemukan');
    }
    sendPaylaterMenu(chatId, msgId);
    return;
  }

  if (parts[0] === 'plpick' && parts[1]) {
    const row = parseInt(parts[1], 10);
    const sheet = getPaylaterSheet();
    if (row >= 2 && row <= sheet.getLastRow()) {
      const [platform, nominal, dueDay, wallet, , tipe] = sheet.getRange(row, 1, 1, 6).getValues()[0];
      const isAuto = isAutoPaylaterWallet(wallet);
      const kb = isAuto
        ? [
          [{ text: '✅ Tandai Sudah Auto-Debit (Lunas)', callback_data: 'plpay|' + row + '|only' }],
          [{ text: '⬅️ Kembali', callback_data: 'menu|paylater' }]
        ]
        : [
          [{ text: '✅ Lunas & Catat Pengeluaran', callback_data: 'plpay|' + row + '|log' }],
          [{ text: '☑️ Lunas Saja (Sudah Tercatat)', callback_data: 'plpay|' + row + '|only' }],
          [{ text: '⬅️ Kembali', callback_data: 'menu|paylater' }]
        ];
      editTelegramMessage(
        chatId,
        msgId,
        '💳 <b>Konfirmasi Bayar Tagihan</b>\n'
        + '• Platform: <b>' + escapeHtml(platform) + '</b> (' + (/^sekali$/i.test(String(tipe || '')) ? '1️⃣ Bulan Ini' : '🔁 Rutin') + ')\n'
        + '• Nominal: <b>' + formatRp(nominal) + '</b>\n'
        + '• Jatuh Tempo: Tgl ' + dueDay + '\n'
        + '• Dompet Bayar: <b>' + wallet + '</b>\n\n'
        + (isAuto ? '<i>Auto-debit masuk ke SPayLater — tidak memotong saldo bank langsung.</i>' : 'Pilih cara menandai lunas:'),
        { inline_keyboard: kb }
      );
    }
    answerCallbackQuery(cb.id, '');
    return;
  }

  if (parts[0] === 'plpay' && parts.length >= 3) {
    const row = parseInt(parts[1], 10);
    const mode = parts[2];
    const sheet = getPaylaterSheet();
    if (row >= 2 && row <= sheet.getLastRow()) {
      const [platform, nominal, , wallet, , tipe] = sheet.getRange(row, 1, 1, 6).getValues()[0];
      sheet.getRange(row, 5).setValue('Lunas');

      let extraNote = isAutoPaylaterWallet(wallet)
        ? '\n<i>(Auto-debit SPayLater ditandai Lunas — saldo bank tidak terpotong dobel)</i>'
        : '\n<i>(Status ditandai Lunas tanpa membuat baris pengeluaran baru)</i>';
      if (mode === 'log' && !isAutoPaylaterWallet(wallet)) {
        const payWallet = normalizeWalletName(wallet) || wallet || 'BCA';
        appendTransaction('Bayar ' + platform, nominal, 'Paylater', 'Paylater Bot', '', payWallet, new Date());
        const after = calculateWalletBalances();
        extraNote = '\n• Dicatat ke kategori <b>Paylater</b> (' + payWallet + ', sisa saldo: ' + formatRp(after[payWallet] || 0) + ')';
      }
      if (/^sekali$/i.test(String(tipe || ''))) {
        extraNote += '\n<i>(Tagihan bulan ini saja — otomatis dibersihkan saat ganti bulan)</i>';
      }

      editTelegramMessage(
        chatId,
        msgId,
        '✅ <b>Tagihan Lunas: ' + escapeHtml(platform) + '</b>\n'
        + '• Nominal: <b>' + formatRp(nominal) + '</b>'
        + extraNote,
        { inline_keyboard: [[{ text: '📅 Daftar Paylater', callback_data: 'menu|paylater' }]] }
      );
      answerCallbackQuery(cb.id, 'Tagihan ditandai Lunas!');
    }
    return;
  }

  // 4. GoPay Merchant settlement callbacks
  if (parts[0] === 'settle' && parts.length >= 4) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(parts[1]);
    const row = parseInt(parts[2], 10);
    const action = parts[3];
    if (sheet && row >= 2 && row <= sheet.getLastRow()) {
      const amount = sheet.getRange(row, 4).getValue();
      if (action === 'confirm') {
        sheet.getRange(row, 5).setValue('Transfer');
        const after = calculateWalletBalances();
        syncDompetLiveSheet(after);
        editTelegramMessage(chatId, msgId, '✅ <b>Pencairan Masuk BCA</b>\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Saldo BCA sekarang: <b>' + formatRp(after['BCA'] || 0) + '</b>');
        answerCallbackQuery(cb.id, 'Saldo BCA diperbarui!');
      } else {
        sheet.getRange(row, 5).setValue('Skip');
        const after = calculateWalletBalances();
        syncDompetLiveSheet(after);
        editTelegramMessage(chatId, msgId, '❌ <b>Pencairan Dibatalkan</b>\n• Saldo GoPay Merchant kembali ke <b>' + formatRp(after['GoPay Merchant'] || 0) + '</b>');
        answerCallbackQuery(cb.id, 'Pencairan dibatalkan');
      }
    }
    return;
  }

  // 5. 2x Tap Transfer sub-menu callbacks (from Pending expense)
  if (parts[0] === 'catback' && parts.length >= 3) {
    const sheetName = parts[1];
    const row = parseInt(parts[2], 10);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (sheet && row >= 2 && row <= sheet.getLastRow()) {
      const [, , title, amount, , source, , wallet] = sheet.getRange(row, 1, 1, 8).getValues()[0];
      const text = '💸 <b>Pengeluaran Baru (' + source + ')</b>\n'
        + '• Judul: ' + escapeHtml(title) + '\n'
        + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
        + '• Dompet: ' + wallet + '\n\n'
        + 'Pilih kategori (balas pesan ini untuk ubah judul):';
      editTelegramMessage(chatId, msgId, text, buildCategoryKeyboard(sheetName, row));
    }
    answerCallbackQuery(cb.id, 'Kembali ke kategori');
    return;
  }

  if (parts[0] === 'xfer' && parts.length >= 4) {
    const sheetName = parts[1];
    const row = parseInt(parts[2], 10);
    const toWallet = parts[3];
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (sheet && row >= 2 && row <= sheet.getLastRow()) {
      const title = sheet.getRange(row, 3).getValue();
      const amount = sheet.getRange(row, 4).getValue();
      const rawFrom = String(sheet.getRange(row, 8).getValue() || 'BCA').split('->')[0].trim();
      const fromWallet = normalizeWalletName(rawFrom) || rawFrom || 'BCA';

      sheet.getRange(row, 5).setValue('Transfer');
      sheet.getRange(row, 8).setValue(fromWallet + ' -> ' + toWallet);
      const after = calculateWalletBalances();
      syncDompetLiveSheet(after);

      editTelegramMessage(
        chatId,
        msgId,
        '🔄 <b>Transfer Antar-Dompet Tercatat</b>\n'
        + '• Dari: <b>' + fromWallet + '</b> (sisa: ' + formatRp(after[fromWallet] || 0) + ')\n'
        + '• Ke: <b>' + toWallet + '</b> (saldo: ' + formatRp(after[toWallet] || 0) + ')\n'
        + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
        + '• Keterangan: ' + escapeHtml(title) + '\n'
        + '<i>(Tidak dihitung sebagai pengeluaran)</i>'
      );
      answerCallbackQuery(cb.id, 'Dipindah ke ' + toWallet + '!');
    }
    return;
  }

  // 6. Category selection callbacks
  if (parts[0] !== 'cat' || parts.length < 4) return;

  const sheetName = parts[1];
  const row = parseInt(parts[2], 10);
  const category = parts[3];

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (sheet && row >= 2 && row <= sheet.getLastRow()) {
    const title = sheet.getRange(row, 3).getValue();
    const amount = sheet.getRange(row, 4).getValue();
    const rawWallet = String(sheet.getRange(row, 8).getValue() || 'BCA').trim();

    // Tap 1 on 🔄 Transfer -> show destination wallet sub-buttons (exclude source wallet)
    if (category === 'Transfer') {
      const fromWallet = normalizeWalletName(rawWallet.split('->')[0]) || rawWallet.split('->')[0].trim() || 'BCA';
      const markup = {
        inline_keyboard: buildWalletKeyboard('xfer|' + sheetName + '|' + row, fromWallet, [
          [{ text: '⬅️ Kembali ke Kategori', callback_data: 'catback|' + sheetName + '|' + row }]
        ])
      };
      editTelegramMessage(
        chatId,
        msgId,
        '🔄 <b>Pilih Dompet Tujuan Transfer</b>\n'
        + '• Keterangan: ' + escapeHtml(title) + '\n'
        + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
        + '• Dari: <b>' + fromWallet + '</b>\n\n'
        + 'Tap dompet tujuan (saldo kedua dompet langsung berpindah tanpa dihitung pengeluaran):',
        markup
      );
      answerCallbackQuery(cb.id, 'Pilih dompet tujuan');
      return;
    }

    sheet.getRange(row, 5).setValue(category);
    const after = calculateWalletBalances();
    syncDompetLiveSheet(after);

    const extra = (category === 'Nabung' && rawWallet !== 'SeaBank')
      ? ('\n<i>(Saldo otomatis dipindah ke SeaBank: ' + formatRp(after['SeaBank'] || 0) + ')</i>')
      : '';
    editTelegramMessage(
      chatId,
      msgId,
      '✅ <b>Tercatat: ' + category + '</b>\n• ' + escapeHtml(title) + '\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Dompet: ' + rawWallet + extra
    );
  }
  answerCallbackQuery(cb.id, 'Disimpan: ' + category);
}

function handleReplyRename(chatId, repliedMsg, newTitle) {
  const targetId = String(repliedMsg.message_id);
  const sheets = getAllTxSheets();
  for (let s = 0; s < sheets.length; s++) {
    const sh = sheets[s];
    const lastRow = sh.getLastRow();
    if (lastRow < 2) continue;
    const ids = sh.getRange(2, 7, lastRow - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === targetId) {
        const row = i + 2;
        sh.getRange(row, 3).setValue(newTitle);
        const amount = sh.getRange(row, 4).getValue();
        const kat = String(sh.getRange(row, 5).getValue() || '').trim();
        const wallet = sh.getRange(row, 8).getValue();
        const markup = kat === 'Pending' ? buildCategoryKeyboard(sh.getName(), row) : null;
        editTelegramMessage(
          chatId,
          repliedMsg.message_id,
          '✏️ <b>Judul Diubah (' + kat + ')</b>\n• ' + escapeHtml(newTitle) + '\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Dompet: ' + wallet
          + (kat === 'Pending' ? '\n\nPilih kategori:' : ''),
          markup
        );
        return;
      }
    }
  }
}

// ==================== REPORTS (/saldo, /budget, Daily) ====================

function sendMonthlySaldo(chatId) {
  const now = new Date();
  const sheet = getMonthlyTxSheet(now);
  const lastRow = sheet.getLastRow();

  let masuk = 0, keluar = 0, pending = 0, pendingCount = 0;
  const perWallet = {};

  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
    rows.forEach(r => {
      const nom = Number(r[3]) || 0;
      const kat = String(r[4] || '').trim();
      const w = String(r[7] || 'BCA').trim();
      if (!nom || kat === 'Skip' || kat === 'Transfer' || kat === 'Menunggu Pencairan') return;
      if (kat === 'Pemasukan') {
        masuk += nom;
      } else {
        keluar += nom;
        perWallet[w] = (perWallet[w] || 0) + nom;
        if (kat === 'Pending') { pending += nom; pendingCount++; }
      }
    });
  }

  const year = now.getFullYear();
  const month = now.getMonth();
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  let monSatDays = 0;
  for (let d = 1; d <= daysInMonth; d++) {
    if (new Date(year, month, d).getDay() !== 0) monSatDays++;
  }
  const proyeksiMin = monSatDays * CONFIG.DAILY_ALLOWANCE;

  const walletLines = Object.keys(perWallet).map(w => '  • ' + w + ': ' + formatRp(perWallet[w]));
  const msg = '📊 <b>Ringkasan ' + MONTH_NAMES[month] + ' ' + year + '</b>\n\n'
    + '• Masuk: <b>' + formatRp(masuk) + '</b>\n'
    + '• Keluar: <b>' + formatRp(keluar) + '</b>\n'
    + '• Saldo Bulan Ini: <b>' + formatRp(masuk - keluar) + '</b>\n'
    + '• Proyeksi Uang Harian (Sen–Sab): ' + formatRp(proyeksiMin) + '\n'
    + (pendingCount > 0 ? '• Pending: ' + pendingCount + ' transaksi (' + formatRp(pending) + ')\n' : '')
    + (walletLines.length ? '\n<b>Pengeluaran per Dompet:</b>\n' + walletLines.join('\n') : '');

  sendTelegramMessage(chatId, msg);
}

function sendBudgetSummary(chatId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const budget = ss.getSheetByName(CONFIG.SHEET_BUDGET);
  if (!budget || budget.getLastRow() < 2) {
    sendTelegramMessage(chatId, 'Tab Budget belum siap. Jalankan setupSheets dulu.');
    return;
  }

  const rows = budget.getRange(2, 1, budget.getLastRow() - 1, 5).getValues();
  const lines = rows.map(([kat, limit, used, rem, pct]) => {
    const p = Math.round((Number(pct) || 0) * 100);
    const icon = p >= 100 ? '🔴' : (p >= 80 ? '🟡' : '🟢');
    return icon + ' <b>' + kat + ':</b> sisa ' + formatRp(rem) + ' (' + p + '% dari ' + formatRp(limit) + ')';
  });

  sendTelegramMessage(chatId, '📋 <b>Sisa Budget Bulan Ini</b>\n\n' + lines.join('\n'));
}

function sendDailyBudgetSummary() {
  sendBudgetSummary(getSetting('CHAT_ID'));
}

function getMonthlyStats(dateObj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(getMonthlySheetName(dateObj));
  const stats = {
    exists: Boolean(sheet),
    masuk: 0,
    keluar: 0,
    nabung: 0,
    transferToSeaBank: 0,
    byCategory: {}
  };
  if (!sheet || sheet.getLastRow() < 2) return stats;

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  rows.forEach(r => {
    const nom = Number(r[3]) || 0;
    const kat = String(r[4] || '').trim();
    const dompetRaw = String(r[7] || 'BCA').trim();
    if (!nom || kat === 'Skip' || kat === 'Menunggu Pencairan') return;

    if (kat === 'Transfer' || dompetRaw.indexOf('->') !== -1) {
      const parts = dompetRaw.split('->').map(p => p.trim());
      if (parts.length === 2) {
        const toW = normalizeWalletName(parts[1]) || parts[1];
        if (toW === 'SeaBank') stats.transferToSeaBank += nom;
      }
      return;
    }

    if (kat === 'Pemasukan') {
      stats.masuk += nom;
      return;
    }

    stats.keluar += nom;
    if (kat === 'Nabung') stats.nabung += nom;
    const label = kat || 'Lainnya';
    stats.byCategory[label] = (stats.byCategory[label] || 0) + nom;
  });
  return stats;
}

function sendMonthlyClosingRecap(chatIdOverride) {
  const chatId = chatIdOverride || getSetting('CHAT_ID');
  const now = new Date();
  const prevDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const prev2Date = new Date(now.getFullYear(), now.getMonth() - 2, 1);

  const prevLabel = MONTH_NAMES[prevDate.getMonth()] + ' ' + prevDate.getFullYear();
  const prev2Label = MONTH_NAMES[prev2Date.getMonth()] + ' ' + prev2Date.getFullYear();

  const curr = getMonthlyStats(prevDate);
  if (!curr.exists || (curr.masuk === 0 && curr.keluar === 0 && curr.transferToSeaBank === 0)) {
    sendTelegramMessage(chatId, '📈 <b>Rekap Penutupan Bulan ' + prevLabel + '</b>\n\n<i>Belum ada data transaksi pada bulan ' + prevLabel + '.</i>');
    return;
  }

  const prev2 = getMonthlyStats(prev2Date);
  const net = curr.masuk - curr.keluar;

  // Top 3 expense categories
  const topCats = Object.keys(curr.byCategory)
    .map(k => ({ name: k, total: curr.byCategory[k] }))
    .sort((a, b) => b.total - a.total)
    .slice(0, 3);

  const topLines = topCats.map((c, idx) => {
    const pct = curr.keluar > 0 ? Math.round((c.total / curr.keluar) * 100) : 0;
    return '  ' + (idx + 1) + '. <b>' + c.name + ':</b> ' + formatRp(c.total) + ' (' + pct + '%)';
  });

  // Comparison vs 2 months ago
  let compareLine = 'ℹ️ Belum ada data ' + prev2Label + ' untuk perbandingan.';
  if (prev2.keluar > 0) {
    const diff = curr.keluar - prev2.keluar;
    const pct = Math.round((Math.abs(diff) / prev2.keluar) * 100);
    if (diff < 0) {
      compareLine = '🟢 <b>Lebih hemat ' + pct + '%</b> (' + formatRp(Math.abs(diff)) + ' lebih rendah dari ' + prev2Label + ')';
    } else if (diff > 0) {
      compareLine = '🔴 <b>Lebih boros ' + pct + '%</b> (+' + formatRp(diff) + ' dibanding ' + prev2Label + ')';
    } else {
      compareLine = '⚪ Pengeluaran sama persis dengan ' + prev2Label + '.';
    }
  }

  const totalSeaBankSaved = curr.nabung + curr.transferToSeaBank;
  const savingDetail = curr.transferToSeaBank > 0
    ? (' (Kategori Nabung: ' + formatRp(curr.nabung) + ' + Transfer ke SeaBank: ' + formatRp(curr.transferToSeaBank) + ')')
    : '';

  const msg = '📈 <b>Rekap Penutupan Bulan ' + prevLabel + '</b>\n\n'
    + '• Total Masuk: <b>' + formatRp(curr.masuk) + '</b>\n'
    + '• Total Keluar: <b>' + formatRp(curr.keluar) + '</b>\n'
    + '• Selisih Bersih: <b>' + (net >= 0 ? '+' : '') + formatRp(net) + '</b>\n'
    + '• Ditabung ke SeaBank: <b>' + formatRp(totalSeaBankSaved) + '</b>' + savingDetail + '\n\n'
    + (topLines.length ? '<b>🏆 Top 3 Kategori Terbesar:</b>\n' + topLines.join('\n') + '\n\n' : '')
    + '<b>📊 Perbandingan vs ' + prev2Label + ':</b>\n' + compareLine;

  sendTelegramMessage(chatId, msg);
}

// ==================== TELEGRAM API & WEBHOOK SETUP ====================

function sendTelegramMessage(chatId, text, replyMarkup) {
  const url = 'https://api.telegram.org/bot' + getSetting('BOT_TOKEN') + '/sendMessage';
  const payload = { chat_id: String(chatId), text: text, parse_mode: 'HTML' };
  if (replyMarkup) payload.reply_markup = replyMarkup;
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  return JSON.parse(res.getContentText());
}

function editTelegramMessage(chatId, messageId, text, replyMarkup) {
  const url = 'https://api.telegram.org/bot' + getSetting('BOT_TOKEN') + '/editMessageText';
  const payload = { chat_id: String(chatId), message_id: messageId, text: text, parse_mode: 'HTML' };
  if (replyMarkup) payload.reply_markup = replyMarkup;
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
}

function answerCallbackQuery(callbackQueryId, text) {
  const url = 'https://api.telegram.org/bot' + getSetting('BOT_TOKEN') + '/answerCallbackQuery';
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ callback_query_id: callbackQueryId, text: text }),
    muteHttpExceptions: true
  });
}

function setBotCommands() {
  const url = 'https://api.telegram.org/bot' + getSetting('BOT_TOKEN') + '/setMyCommands';
  const commands = [
    { command: 'start', description: 'Buka menu interaktif utama' },
    { command: 'keluar', description: 'Catat pengeluaran (pilih dompet, ketik nominal)' },
    { command: 'masuk', description: 'Catat pemasukan (pilih dompet, ketik nominal)' },
    { command: 'transfer', description: 'Transfer saldo antar-dompet' },
    { command: 'cair', description: 'Cairkan saldo GoPay Merchant ke BCA' },
    { command: 'dompet', description: 'Lihat saldo semua dompet' },
    { command: 'budget', description: 'Lihat sisa budget bulan ini' },
    { command: 'saldo', description: 'Ringkasan pemasukan & pengeluaran bulan ini' },
    { command: 'paylater', description: 'Kelola daftar tagihan & jatuh tempo Paylater' },
    { command: 'rekap', description: 'Lihat rekap penutupan bulan sebelumnya' },
    { command: 'batal', description: 'Batalkan input yang sedang berjalan' }
  ];
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ commands: commands }),
    muteHttpExceptions: true
  });
  console.log(res.getContentText());
}

function setWebhook() {
  const url = 'https://api.telegram.org/bot' + getSetting('BOT_TOKEN')
    + '/setWebhook?url=' + encodeURIComponent(getSetting('WEB_APP_URL'))
    + '&drop_pending_updates=true';
  console.log(UrlFetchApp.fetch(url).getContentText());
  setBotCommands();
}
