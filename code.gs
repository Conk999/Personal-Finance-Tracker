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
  DAILY_ALLOWANCE: 100000,         // Example daily allowance (Mon-Sat projection)
  DUPLICATE_WINDOW_MINUTES: 120,
  GOPAY_MERCHANT_MIN_SETTLE: 10000,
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
  { label: '📶 Kuota', value: 'Kuota', budget: 100000 }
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
        const sent = sendCategoryPrompt(chatId, title, amount, wallet, 'Gmail Auto', row);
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

  if (text === '/saldo') { sendMonthlySaldo(chatId); return; }
  if (text === '/budget') { sendBudgetSummary(chatId); return; }
  if (text === '/dompet') { sendWalletBalances(chatId); return; }
  if (/^\/set\b/i.test(text)) { handleSetWalletCommand(chatId, text); return; }
  if (/^cair\b/i.test(text)) { handleCairCommand(chatId, text); return; }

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
      sendTelegramMessage(chatId, 'Format: <code>masuk 100k bca</code> atau <code>masuk gpm 10k</code>');
      return;
    }
    const rest = tokens.filter((_, idx) => idx !== amountIdx).join(' ');
    const wallet = detectWallet(rest, 'BCA');
    const title = rest ? ('Masuk ' + rest) : ('Pemasukan ' + wallet);
    appendTransaction(title, amount, 'Pemasukan', 'Manual', msg.message_id, wallet, new Date());
    sendTelegramMessage(chatId, '📥 <b>Pemasukan Tercatat</b>\n• ' + title + '\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Dompet: ' + wallet);
    return;
  }

  // Inter-wallet transfer: "pindah 500k bca seabank"
  if (/^(pindah|transfer)\b/i.test(text)) {
    const tokens = text.split(/\s+/).slice(1);
    const amount = parseManualAmount(tokens[0]);
    if (!amount || tokens.length < 3) {
      sendTelegramMessage(chatId, 'Format: <code>pindah 500k bca seabank</code> atau <code>pindah 50k gpm bca</code>');
      return;
    }
    const fromW = normalizeWalletName(tokens[1]);
    const toW = normalizeWalletName(tokens.slice(2).join(' '));
    if (!fromW || !toW) {
      sendTelegramMessage(chatId, 'Nama dompet tidak dikenali. Pilihan: ' + WALLETS.join(', '));
      return;
    }
    appendTransaction('Transfer ' + fromW + ' ke ' + toW, amount, 'Transfer', 'Manual', msg.message_id, fromW + ' -> ' + toW, new Date());
    sendTelegramMessage(chatId, '🔄 <b>Transfer Tercatat</b>\n• ' + fromW + ' → ' + toW + '\n• Nominal: <b>' + formatRp(amount) + '</b>');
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
    sendTelegramMessage(chatId, 'Format contoh:\n• <code>makan 20k</code>\n• <code>masuk 100k bca</code> / <code>masuk gpm 10k</code>\n• <code>cair 50k</code> / <code>cair semua</code>\n• <code>pindah 500k bca seabank</code>\n• <code>/dompet</code> | <code>/saldo</code> | <code>/budget</code>');
    return;
  }

  const otherTokens = parts.filter((_, idx) => idx !== amountIdx);
  const wallet = detectWallet(otherTokens.join(' '), 'BCA');
  const title = otherTokens.join(' ') || 'Pengeluaran';

  const row = appendTransaction(title, amount, 'Pending', 'Manual', '', wallet, new Date());
  const sent = sendCategoryPrompt(chatId, title, amount, wallet, 'Manual', row);
  if (sent && sent.result && sent.result.message_id) {
    getMonthlyTxSheet(new Date()).getRange(row, 7).setValue(sent.result.message_id);
  }
}

function sendCategoryPrompt(chatId, title, amount, wallet, source, row) {
  const sheetName = getMonthlySheetName(new Date());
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

  const text = '💸 <b>Pengeluaran Baru (' + source + ')</b>\n'
    + '• Judul: ' + title + '\n'
    + '• Nominal: <b>' + formatRp(amount) + '</b>\n'
    + '• Dompet: ' + wallet + '\n\n'
    + 'Pilih kategori (balas pesan ini untuk ubah judul):';

  return sendTelegramMessage(chatId, text, { inline_keyboard: keyboard });
}

function handleCallbackQuery(cb) {
  const data = cb.data || '';
  const parts = data.split('|');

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
        editTelegramMessage(cb.message.chat.id, cb.message.message_id, '✅ <b>Pencairan Masuk BCA</b>\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Saldo BCA sekarang: <b>' + formatRp(after['BCA'] || 0) + '</b>');
        answerCallbackQuery(cb.id, 'Saldo BCA diperbarui!');
      } else {
        sheet.getRange(row, 5).setValue('Skip');
        const after = calculateWalletBalances();
        syncDompetLiveSheet(after);
        editTelegramMessage(cb.message.chat.id, cb.message.message_id, '❌ <b>Pencairan Dibatalkan</b>\n• Saldo GoPay Merchant kembali ke <b>' + formatRp(after['GoPay Merchant'] || 0) + '</b>');
        answerCallbackQuery(cb.id, 'Pencairan dibatalkan');
      }
    }
    return;
  }

  if (parts[0] !== 'cat' || parts.length < 4) return;

  const sheetName = parts[1];
  const row = parseInt(parts[2], 10);
  const category = parts[3];

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (sheet && row >= 2 && row <= sheet.getLastRow()) {
    sheet.getRange(row, 5).setValue(category);
    const title = sheet.getRange(row, 3).getValue();
    const amount = sheet.getRange(row, 4).getValue();
    const wallet = sheet.getRange(row, 8).getValue();
    syncDompetLiveSheet();

    const extra = (category === 'Nabung' && wallet !== 'SeaBank') ? '\n<i>(Saldo otomatis dipindah ke SeaBank)</i>' : '';
    editTelegramMessage(
      cb.message.chat.id,
      cb.message.message_id,
      '✅ <b>Tercatat: ' + category + '</b>\n• ' + title + '\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Dompet: ' + wallet + extra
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
        const kat = sh.getRange(row, 5).getValue();
        const wallet = sh.getRange(row, 8).getValue();
        editTelegramMessage(chatId, repliedMsg.message_id, '✏️ <b>Judul Diubah (' + kat + ')</b>\n• ' + newTitle + '\n• Nominal: <b>' + formatRp(amount) + '</b>\n• Dompet: ' + wallet);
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

function editTelegramMessage(chatId, messageId, text) {
  const url = 'https://api.telegram.org/bot' + getSetting('BOT_TOKEN') + '/editMessageText';
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: String(chatId), message_id: messageId, text: text, parse_mode: 'HTML' }),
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

function setWebhook() {
  const url = 'https://api.telegram.org/bot' + getSetting('BOT_TOKEN')
    + '/setWebhook?url=' + encodeURIComponent(getSetting('WEB_APP_URL'))
    + '&drop_pending_updates=true';
  console.log(UrlFetchApp.fetch(url).getContentText());
}
