/**
 * ============================================================================
 * ផ្ទះសំណាក់ និស្ស័យប៊ូទិក (Nissay Boutique) — Cloud POS + Google Sheets API
 * ============================================================================
 * របៀបដំឡើង (Deploy ត្រឹម ៣០ វិនាទី):
 *   1. បើក Google Sheet -> ចុច Extensions -> Apps Script
 *   2. លុបកូដចាស់ទាំងអស់ ហើយ Paste កូដនេះចូល -> ចុច Save (Ctrl+S)
 *   3. ចុច Deploy -> New deployment -> ជ្រើស Type: Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 *   4. ចុច Deploy -> Authorize -> ចម្លង Web app URL យកទៅដាក់ក្នុង Cloud POS ឬ Local POS!
 *
 * មុខងារដែលមានស្រាប់:
 *   - Cloud Database 100% លើ Google Sheets (ប្រើ Font: Kantumruy Pro ស្អាតដូចគ្នាទាំងអស់)
 *   - រក្សាទុករូប ABA / ACLEDA Slip ដោយស្វ័យប្រវត្តិក្នុង Google Drive (Folder: Nissay_Boutique_Slips)
 *   - ដំណើរការជាមួយ GitHub Pages Cloud POS (cloud-github/index.html) ២៤/៧ ដោយមិនបាច់បើកកុំព្យូទ័រ
 *   - ដំណើរការ Two-Way Sync ជាមួយ Local Windows POS (server.ps1)
 *   - អាចបើក 24/7 Telegram Bot Webhook បានផងដែរ (មើលអនុគមន៍ setupTelegramWebhook ខាងក្រោម)
 */

var FONT_NAME = 'Kantumruy Pro';
var SUMMARY_SHEET = 'សង្ខេបប្រចាំខែ';
var DEPOSIT_SHEET = 'ប្រាក់ដាក់ចូល';
var SLIP_FOLDER_NAME = 'Nissay_Boutique_Slips';

var EXPENSE_HEADERS = [
  'លេខវិក្កយបត្រ',
  'កាលបរិច្ឆេទ',
  'ប្រភព',
  'អ្នកផ្ញើ (Sender)',
  'ផ្ញើទៅឈ្មោះ (Recipient)',
  'ធនាគារ (ABA/ACLEDA)',
  'Remark ធនាគារ',
  'ប្រភេទចំណាយ',
  'បរិយាយស្តង់ដារ',
  'ចំណាយ (USD)',
  'ចំណាយ (KHR)',
  'ថវិកាសរុប (USD)',
  'សមតុល្យសល់ (USD)',
  'លេខយោង ABA/AC',
  'រូបវិក្កយបត្រ (Drive)'
];

var DEPOSIT_HEADERS = [
  'លេខវិក្កយបត្រទទួលប្រាក់',
  'កាលបរិច្ឆេទ',
  'ទទួលពី (Funder)',
  'ធនាគារ',
  'លេខយោង ABA/AC',
  'ទឹកប្រាក់ (USD)',
  'ទឹកប្រាក់ (KHR)',
  'កំណត់ចំណាំ / Remark',
  'រូបវិក្កយបត្រ (Drive)'
];

var DEFAULT_CATEGORIES = [
  { id: 'food_kitchen', label: 'ម្ហូបអាហារ & ផ្ទះបាយ' },
  { id: 'drinks_minibar', label: 'ភេសជ្ជៈ & ទំនិញក្នុងបន្ទប់' },
  { id: 'room_cleaning', label: 'សម្ភារៈបន្ទប់ & សំអាត' },
  { id: 'laundry', label: 'សេវាបោកអ៊ុត (Laundry)' },
  { id: 'delivery', label: 'ថ្លៃដឹកជញ្ជូន' },
  { id: 'maintenance', label: 'ជួសជុល & ជាង (AC/MEP)' },
  { id: 'utilities_it', label: 'ទឹកភ្លើង & Wi-Fi / IT' },
  { id: 'staff_payroll', label: 'ប្រាក់ខែ & ខ្ចីប្រាក់ខែ' },
  { id: 'marketing_print', label: 'ទីផ្សារ & បោះពុម្ព' },
  { id: 'furniture_other', label: 'គ្រឿងសង្ហារិម & ផ្សេងៗ' }
];

// ============================================================================
// Helpers: Config, Formatting & Sheets
// ============================================================================

function getNowStr_() {
  return Utilities.formatDate(new Date(), 'Asia/Phnom_Penh', 'yyyy-MM-dd HH:mm');
}

function getCurrentMonthKey_() {
  return Utilities.formatDate(new Date(), 'Asia/Phnom_Penh', 'yyyy-MM');
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getCloudConfig_() {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('NISSAY_CONFIG');
  var cfg = raw ? JSON.parse(raw) : {};
  return {
    businessName: cfg.businessName || 'ផ្ទះសំណាក់ និស្ស័យប៊ូទិក',
    exchangeRate: Number(cfg.exchangeRate || 4000),
    lowBalancePct: Number(cfg.lowBalancePct || 20),
    funderUsernames: cfg.funderUsernames || 'Tysamann',
    ownerAccountNames: cfg.ownerAccountNames || 'VOEURN SEAKHUY,SEAKHUY,089 404 204,089404204',
    themePreset: cfg.themePreset || 'royal_gold',
    accentColor: cfg.accentColor || '#d4af37',
    fontPreference: cfg.fontPreference || 'Khmer OS Siemreap',
    chatId: cfg.chatId || '-1002818404012',
    hasBotToken: Boolean(props.getProperty('TG_BOT_TOKEN')),
    spreadsheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
    customCategories: Array.isArray(cfg.customCategories) ? cfg.customCategories : [],
    monthMeta: cfg.monthMeta || {}
  };
}

function saveCloudConfig_(patch) {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('NISSAY_CONFIG');
  var cfg = raw ? JSON.parse(raw) : {};
  var keys = ['businessName', 'exchangeRate', 'lowBalancePct', 'funderUsernames', 'ownerAccountNames', 'themePreset', 'accentColor', 'fontPreference', 'chatId', 'customCategories', 'monthMeta'];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (patch[k] !== undefined) cfg[k] = patch[k];
  }
  if (patch.botToken && String(patch.botToken).trim().length > 20) {
    props.setProperty('TG_BOT_TOKEN', String(patch.botToken).trim());
  }
  props.setProperty('NISSAY_CONFIG', JSON.stringify(cfg));
  return getCloudConfig_();
}

function getAllCategories_(cfg) {
  var list = DEFAULT_CATEGORIES.slice();
  var custom = (cfg && cfg.customCategories) || [];
  for (var i = 0; i < custom.length; i++) {
    if (custom[i] && custom[i].id && custom[i].label) list.push(custom[i]);
  }
  return list;
}

function findCategoryLabel_(catIdOrLabel, cats) {
  for (var i = 0; i < cats.length; i++) {
    if (cats[i].id === catIdOrLabel || cats[i].label === catIdOrLabel) return cats[i].label;
  }
  return catIdOrLabel || 'គ្រឿងសង្ហារិម & ផ្សេងៗ';
}

function findCategoryId_(catIdOrLabel, cats) {
  for (var i = 0; i < cats.length; i++) {
    if (cats[i].id === catIdOrLabel || cats[i].label === catIdOrLabel) return cats[i].id;
  }
  return autoClassifyCategory_(catIdOrLabel || '');
}

function autoClassifyCategory_(text) {
  var s = String(text || '').toLowerCase();
  if (/បោក|អ៊ុត|laundry|cj\s*laundry/.test(s)) return 'laundry';
  if (/ទឹកសុទ្ធ|hi-?tech|omachi|ភេសជ្ជ|កូកា|sting|ស្រា|បៀ|កាហ្វេ|okamoto|ស្រោម|001|មី/.test(s)) return 'drinks_minibar';
  if (/ត្រី|សាច់|បន្លែ|ម្ហូប|ផ្សារ|អង្ករ|ប្រេងឆា|គ្រឿងទេស|ហ្គាស|ផ្ទះបាយ|ពងទា|ពងមាន់|ទឹកត្រី/.test(s)) return 'food_kitchen';
  if (/សាប៊ូ|ក្រដាស|ថ្នាំដុសធ្មេញ|ច្រាស|ក្រាស|អនាម័យ|សំអាត|សម្អាត|ទឹកលាង|កន្សែង|ភួយ|ស្រោមពូក|បន្ទប់/.test(s)) return 'room_cleaning';
  if (/ដឹក|delivery|grab|passapp|សាំង|ប្រេង|tl\s*express|virak|j&t|ដឹកជញ្ជូន/.test(s)) return 'delivery';
  if (/ជាង|ជួសជុល|ម៉ាស៊ីនត្រជាក់|ម៉ាស៊ីន|ទុយោ|ក្បាលរ៉ូប៊ីណេ|អំពូល|ខ្សែភ្លើង|សោរ|ទ្វារ|mep|sokret|ac/.test(s)) return 'maintenance';
  if (/ទឹកភ្លើង|អគ្គិសនី|edc|ppwsa|wifi|wi-fi|អ៊ីនធឺណិត|internet|metfone|smart|cellcard|camera|កាមេរ៉ា|it/.test(s)) return 'utilities_it';
  if (/ប្រាក់ខែ|បើកលុយ|ខ្ចី|salary|payroll|បុគ្គលិក|ot|ថែមម៉ោង/.test(s)) return 'staff_payroll';
  if (/tiktok|facebook|boost|promote|ផ្សព្វផ្សាយ|ទីផ្សារ|បោះពុម្ព|print|កាត|card|ប័ណ្ណ|ស្លាក/.test(s)) return 'marketing_print';
  return 'furniture_other';
}

function standardizeKhmerRemark_(note) {
  var s = String(note || '').trim();
  if (!s) return 'ចំណាយប្រតិបត្តិការទូទៅ';
  var map = [
    [/សំអាត/g, 'សម្អាត'],
    [/វិក័យប័ត្រ|វិក័យបត្រ/g, 'វិក្កយបត្រ'],
    [/ប្រាក់ខែរ/g, 'ប្រាក់ខែ'],
    [/ដឹកជញ្ជួន/g, 'ដឹកជញ្ជូន'],
    [/ម៉ាសីន/g, 'ម៉ាស៊ីន']
  ];
  for (var i = 0; i < map.length; i++) s = s.replace(map[i][0], map[i][1]);
  return s;
}

function getOrCreateMonthSheet_(monthKey) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var name = monthKey || getCurrentMonthKey_();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(EXPENSE_HEADERS);
    var hdr = sheet.getRange(1, 1, 1, EXPENSE_HEADERS.length);
    hdr.setFontFamily(FONT_NAME).setFontSize(10).setFontWeight('bold')
       .setBackground('#0f172a').setFontColor('#ffffff').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.getRange('J:J').setNumberFormat('$#,##0.00');
    sheet.getRange('K:K').setNumberFormat('#,##0" ៛"');
    sheet.getRange('L:M').setNumberFormat('$#,##0.00');
  } else {
    // Ensure Col 15 header exists if older 14-col tab
    if (sheet.getLastColumn() < EXPENSE_HEADERS.length) {
      sheet.getRange(1, 15).setValue(EXPENSE_HEADERS[14])
        .setFontFamily(FONT_NAME).setFontSize(10).setFontWeight('bold')
        .setBackground('#0f172a').setFontColor('#ffffff').setHorizontalAlignment('center');
    }
  }
  return sheet;
}

function getOrCreateDepositSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(DEPOSIT_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(DEPOSIT_SHEET);
    sheet.appendRow(DEPOSIT_HEADERS);
    var hdr = sheet.getRange(1, 1, 1, DEPOSIT_HEADERS.length);
    hdr.setFontFamily(FONT_NAME).setFontSize(10).setFontWeight('bold')
       .setBackground('#065f46').setFontColor('#ffffff').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.getRange('F:F').setNumberFormat('$#,##0.00');
    sheet.getRange('G:G').setNumberFormat('#,##0" ៛"');
  } else if (sheet.getLastColumn() < DEPOSIT_HEADERS.length) {
    sheet.getRange(1, 9).setValue(DEPOSIT_HEADERS[8])
      .setFontFamily(FONT_NAME).setFontSize(10).setFontWeight('bold')
      .setBackground('#065f46').setFontColor('#ffffff').setHorizontalAlignment('center');
  }
  return sheet;
}

function getStartingBalance_(monthKey, cfg) {
  var meta = (cfg.monthMeta && cfg.monthMeta[monthKey]) || {};
  if (typeof meta.startingBalance === 'number') return meta.startingBalance;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sumSheet = ss.getSheetByName(SUMMARY_SHEET);
  if (sumSheet) {
    var val = Number(sumSheet.getRange('B5').getValue());
    if (!isNaN(val)) return val;
  }
  return 0;
}

function setStartingBalance_(monthKey, amount) {
  var cfg = getCloudConfig_();
  var meta = cfg.monthMeta || {};
  if (!meta[monthKey]) meta[monthKey] = {};
  meta[monthKey].startingBalance = Number(amount) || 0;
  saveCloudConfig_({ monthMeta: meta });
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sumSheet = ss.getSheetByName(SUMMARY_SHEET);
  if (sumSheet) {
    sumSheet.getRange('B5').setValue(Number(amount) || 0).setFontFamily(FONT_NAME);
  }
}

function saveSlipToDrive_(base64Data, filePrefix) {
  if (!base64Data || String(base64Data).indexOf('base64,') === -1) return '';
  try {
    var parts = String(base64Data).split('base64,');
    var mimeMatch = parts[0].match(/data:([^;]+);/);
    var mime = mimeMatch ? mimeMatch[1] : 'image/png';
    var ext = mime.indexOf('jpeg') !== -1 || mime.indexOf('jpg') !== -1 ? 'jpg' : 'png';
    var bytes = Utilities.base64Decode(parts[1]);
    var blob = Utilities.newBlob(bytes, mime, (filePrefix || 'slip') + '_' + Date.now() + '.' + ext);

    var folders = DriveApp.getFoldersByName(SLIP_FOLDER_NAME);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(SLIP_FOLDER_NAME);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    return '';
  }
}

// ============================================================================
// Core State Reader & Balance Recalculator
// ============================================================================

function listAvailableMonths_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var months = [];
  for (var i = 0; i < sheets.length; i++) {
    var n = sheets[i].getName();
    if (/^\d{4}-\d{2}$/.test(n)) months.push(n);
  }
  var cur = getCurrentMonthKey_();
  if (months.indexOf(cur) === -1) months.push(cur);
  months.sort().reverse();
  return months;
}

function readMonthDeposits_(monthKey) {
  var sheet = getOrCreateDepositSheet_();
  var lastRow = sheet.getLastRow();
  var list = [];
  if (lastRow <= 1) return list;
  var cols = Math.max(sheet.getLastColumn(), 8);
  var vals = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (!r[0] && !r[5] && !r[7]) continue;
    var tsStr = formatCellDate_(r[1]);
    var rMonth = tsStr.slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(rMonth)) {
      var vm = String(r[0] || '').match(/^DEP-(\d{4})(\d{2})-/);
      if (vm) rMonth = vm[1] + '-' + vm[2];
    }
    if (monthKey && rMonth && rMonth !== monthKey) continue;
    // Support exact 9-col schema (Col F = USD) plus legacy shifted rows (Col H = USD)
    var usdVal = Number(r[5]);
    var isLegacy = (isNaN(usdVal) || usdVal === 0) && !isNaN(Number(r[7])) && Number(r[7]) > 0;
    list.push({
      rowIndex: i + 2,
      id: String(r[0] || ('DEP-' + (i + 1))),
      receiptNo: String(r[0] || ''),
      timestamp: tsStr,
      monthKey: rMonth || monthKey,
      sender: isLegacy ? String(r[3] || '') : String(r[2] || ''),
      bankName: isLegacy ? String(r[4] || 'ABA Bank') : String(r[3] || 'ABA Bank'),
      abaRef: isLegacy ? String(r[5] || '') : String(r[4] || ''),
      amountUsd: Math.abs(isLegacy ? Number(r[7]) : (usdVal || 0)),
      note: isLegacy ? String(r[6] || '') : String(r[7] || ''),
      slipUrl: cols >= 9 ? String(r[8] || '') : ''
    });
  }
  return list;
}

function formatCellDate_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, 'Asia/Phnom_Penh', 'yyyy-MM-dd HH:mm');
  }
  return String(v || '');
}

function readMonthExpenses_(monthKey, cats) {
  var sheet = getOrCreateMonthSheet_(monthKey);
  var lastRow = sheet.getLastRow();
  var list = [];
  if (lastRow <= 1) return list;
  var cols = Math.max(sheet.getLastColumn(), 14);
  var vals = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (!r[0] && !r[8] && !r[9]) continue;
    var ts = formatCellDate_(r[1]);
    var dayNum = 1;
    var dm = ts.match(/^\d{4}-\d{2}-(\d{2})/);
    if (dm) dayNum = Number(dm[1]) || 1;
    var catLabel = String(r[7] || '');
    list.push({
      rowIndex: i + 2,
      id: String(r[0] || ('TX-' + (i + 1))),
      voucherNo: String(r[0] || ''),
      timestamp: ts,
      day: dayNum,
      source: String(r[2] || 'Cloud POS'),
      fromName: String(r[3] || ''),
      sender: String(r[3] || ''),
      recipientName: String(r[4] || ''),
      bankName: String(r[5] || 'ABA Bank'),
      bankRemark: String(r[6] || ''),
      categoryLabel: catLabel,
      category: findCategoryId_(catLabel, cats),
      note: String(r[8] || ''),
      amountUsd: Math.abs(Number(r[9]) || 0),
      amountKhr: Math.abs(Number(r[10]) || 0),
      abaRef: String(r[13] || ''),
      slipUrl: cols >= 15 ? String(r[14] || '') : ''
    });
  }
  return list;
}

function recalcMonthRunningBalances_(monthKey) {
  var cfg = getCloudConfig_();
  var startBal = getStartingBalance_(monthKey, cfg);
  var deposits = readMonthDeposits_(monthKey);
  var topupSum = 0;
  for (var d = 0; d < deposits.length; d++) topupSum += deposits[d].amountUsd;
  var pool = Number((startBal + topupSum).toFixed(2));

  var sheet = getOrCreateMonthSheet_(monthKey);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var vals = sheet.getRange(2, 1, lastRow - 1, 14).getValues();
    var run = pool;
    var outPoolRem = [];
    for (var i = 0; i < vals.length; i++) {
      var amt = Math.abs(Number(vals[i][9]) || 0);
      run = Number((run - amt).toFixed(2));
      outPoolRem.push([pool, run]);
    }
    var rng = sheet.getRange(2, 12, outPoolRem.length, 2);
    rng.setValues(outPoolRem);
    rng.setFontFamily(FONT_NAME).setFontSize(10).setNumberFormat('$#,##0.00');
  }
  return pool;
}

function buildState_(monthKey) {
  var mk = monthKey || getCurrentMonthKey_();
  var cfg = getCloudConfig_();
  var cats = getAllCategories_(cfg);
  var topups = readMonthDeposits_(mk);
  var txs = readMonthExpenses_(mk, cats);
  var startBal = getStartingBalance_(mk, cfg);
  var topupsTotal = 0;
  for (var i = 0; i < topups.length; i++) topupsTotal += topups[i].amountUsd;
  var totalPool = Number((startBal + topupsTotal).toFixed(2));
  var totalSpent = 0;
  for (var j = 0; j < txs.length; j++) totalSpent += txs[j].amountUsd;
  totalSpent = Number(totalSpent.toFixed(2));
  var remaining = Number((totalPool - totalSpent).toFixed(2));

  var parts = mk.split('-');
  var yr = Number(parts[0]) || new Date().getFullYear();
  var mo = Number(parts[1]) || (new Date().getMonth() + 1);
  var daysInMonth = new Date(yr, mo, 0).getDate();
  var now = new Date();
  var isCur = (yr === now.getFullYear() && mo === (now.getMonth() + 1));
  var elapsedDays = isCur ? Math.max(1, now.getDate()) : daysInMonth;
  var dailyBurn = elapsedDays > 0 ? Number((totalSpent / elapsedDays).toFixed(2)) : 0;
  var projectedEnd = Number((totalPool - (dailyBurn * daysInMonth)).toFixed(2));
  var runwayDays = dailyBurn > 0 ? Math.max(0, Math.floor(remaining / dailyBurn)) : 99;
  var pctRemain = totalPool > 0 ? (remaining / totalPool) * 100 : 100;
  var meta = (cfg.monthMeta && cfg.monthMeta[mk]) || {};

  return {
    ok: true,
    cloudMode: true,
    monthKey: mk,
    months: listAvailableMonths_(),
    config: cfg,
    categories: cats,
    topups: topups,
    transactions: txs,
    summary: {
      monthKey: mk,
      startingBalance: startBal,
      topupsTotal: Number(topupsTotal.toFixed(2)),
      totalPool: totalPool,
      totalSpent: totalSpent,
      remaining: remaining,
      txCount: txs.length,
      daysInMonth: daysInMonth,
      elapsedDays: elapsedDays,
      dailyBurn: dailyBurn,
      projectedEnd: projectedEnd,
      runwayDays: runwayDays,
      lowAlert: totalPool > 0 && remaining >= 0 && pctRemain <= cfg.lowBalancePct,
      status: meta.status || 'open',
      closedAt: meta.closedAt || '',
      closedBy: meta.closedBy || '',
      closingNote: meta.closingNote || ''
    }
  };
}

function nextVoucherNo_(prefix, monthKey, existingList, fieldName) {
  var ym = String(monthKey || getCurrentMonthKey_()).replace('-', '');
  var maxSeq = 0;
  var re = new RegExp('^' + prefix + '-' + ym + '-(\\d+)$');
  for (var i = 0; i < existingList.length; i++) {
    var m = String(existingList[i][fieldName] || '').match(re);
    if (m) maxSeq = Math.max(maxSeq, Number(m[1]) || 0);
  }
  var next = String(maxSeq + 1);
  while (next.length < 3) next = '0' + next;
  return prefix + '-' + ym + '-' + next;
}

// ============================================================================
// Telegram Notification Helper (Uses Script Property TG_BOT_TOKEN)
// ============================================================================

function sendTelegramMsg_(chatId, text, replyMarkup) {
  var token = PropertiesService.getScriptProperties().getProperty('TG_BOT_TOKEN');
  if (!token || !chatId) return false;
  var payload = {
    chat_id: String(chatId),
    text: String(text),
    parse_mode: 'HTML'
  };
  if (replyMarkup) payload.reply_markup = replyMarkup;
  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    return true;
  } catch (e) {
    return false;
  }
}

// ============================================================================
// HTTP GET Handler (Supports Cloud POS State + Local POS Two-Way Pull)
// ============================================================================

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    var monthKey = params.month || getCurrentMonthKey_();
    var action = params.action || '';

    if (action === 'state') {
      return jsonOut_(buildState_(monthKey));
    }

    // Default / Backward-compatible Local POS Pull
    var cfg = getCloudConfig_();
    var cats = getAllCategories_(cfg);
    var txs = readMonthExpenses_(monthKey, cats);
    return jsonOut_({
      ok: true,
      monthKey: monthKey,
      rows: txs
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

// ============================================================================
// HTTP POST Handler (Cloud POS Actions + Local Sync + 24/7 Telegram Webhook)
// ============================================================================

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var data = JSON.parse(e.postData.contents || '{}');

    // 1. Incoming Telegram Bot Webhook Update (24/7 Serverless Mode)
    if (data.update_id !== undefined) {
      handleTelegramUpdate_(data);
      return jsonOut_({ ok: true });
    }

    var monthKey = data.monthKey || getCurrentMonthKey_();
    var cfg = getCloudConfig_();
    var cats = getAllCategories_(cfg);
    var action = data.action || data.event || '';

    // 2. Local Windows POS Full-Table Sync (sync_all)
    if (action === 'sync_all' && Array.isArray(data.rows)) {
      var sheet = getOrCreateMonthSheet_(monthKey);
      if (sheet.getLastRow() > 1) {
        sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.min(14, sheet.getLastColumn())).clearContent();
      }
      if (data.rows.length > 0) {
        var rng = sheet.getRange(2, 1, data.rows.length, data.rows[0].length);
        rng.setValues(data.rows);
        rng.setFontFamily(FONT_NAME).setFontSize(10);
      }
      if (typeof data.startingBalance === 'number') {
        setStartingBalance_(monthKey, data.startingBalance);
      }
      if (Array.isArray(data.topups)) {
        var depSheet = getOrCreateDepositSheet_();
        if (depSheet.getLastRow() > 1) depSheet.getRange(2, 1, depSheet.getLastRow() - 1, 8).clearContent();
        if (data.topups.length > 0) {
          var dRng = depSheet.getRange(2, 1, data.topups.length, data.topups[0].length);
          dRng.setValues(data.topups);
          dRng.setFontFamily(FONT_NAME).setFontSize(10);
        }
      }
      return jsonOut_({ ok: true, syncedRows: data.rows.length });
    }

    // 3. Cloud POS: Add Expense
    if (action === 'addExpense' || !action) {
      var stBefore = buildState_(monthKey);
      if (stBefore.summary.status === 'closed') {
        return jsonOut_({ ok: false, error: 'បញ្ជីខែ ' + monthKey + ' ត្រូវបានបិទហើយ! សូមបើកឡើងវិញជាមុន។' });
      }
      var amtUsd = Math.abs(Number(data.amountUsd) || 0);
      if (amtUsd <= 0) return jsonOut_({ ok: false, error: 'សូមបញ្ចូលទឹកប្រាក់ចំណាយឱ្យត្រឹមត្រូវ' });
      var rate = Number(cfg.exchangeRate || 4000);
      var amtKhr = Math.round(amtUsd * rate);
      var noteStd = standardizeKhmerRemark_(data.note || data.bankRemark || '');
      var catLabel = findCategoryLabel_(data.category || autoClassifyCategory_(noteStd + ' ' + (data.bankRemark || '')), cats);
      var voucherNo = data.voucherNo || nextVoucherNo_('NB', monthKey, stBefore.transactions, 'voucherNo');
      var slipUrl = data.slipBase64 ? saveSlipToDrive_(data.slipBase64, voucherNo) : (data.slipUrl || '');
      var ts = data.timestamp || getNowStr_();
      var pool = stBefore.summary.totalPool;
      var remAfter = Number((stBefore.summary.remaining - amtUsd).toFixed(2));

      var expSheet = getOrCreateMonthSheet_(monthKey);
      expSheet.appendRow([
        voucherNo, ts, data.source || 'Cloud POS',
        data.fromName || data.sender || 'POS Admin',
        data.recipientName || '',
        data.bankName || 'ABA Bank',
        data.bankRemark || '',
        catLabel, noteStd,
        -amtUsd, -amtKhr, pool, remAfter,
        data.abaRef || '', slipUrl
      ]);
      var lr = expSheet.getLastRow();
      expSheet.getRange(lr, 1, 1, EXPENSE_HEADERS.length).setFontFamily(FONT_NAME).setFontSize(10);
      expSheet.getRange(lr, 10).setNumberFormat('$#,##0.00');
      expSheet.getRange(lr, 11).setNumberFormat('#,##0" ៛"');
      expSheet.getRange(lr, 12, 1, 2).setNumberFormat('$#,##0.00');

      if (data.notifyTelegram !== false && cfg.chatId) {
        sendTelegramMsg_(cfg.chatId,
          '🧾 <b>[Cloud POS] កត់ត្រាចំណាយថ្មី</b>\n' +
          '• លេខវិក្កយបត្រ៖ <b>' + voucherNo + '</b>\n' +
          '• ប្រភេទ៖ ' + catLabel + '\n' +
          '• បរិយាយ៖ ' + noteStd + '\n' +
          '• ដកចំណាយ៖ <b>-$' + amtUsd.toFixed(2) + '</b>\n' +
          '• សមតុល្យសល់៖ <b>$' + remAfter.toFixed(2) + '</b>' +
          (slipUrl ? '\n• 📎 <a href="' + slipUrl + '">មើលរូបវិក្កយបត្រ</a>' : '')
        );
      }
      return jsonOut_({ ok: true, voucherNo: voucherNo, slipUrl: slipUrl, state: buildState_(monthKey) });
    }

    // 4. Cloud POS: Edit Expense
    if (action === 'editExpense') {
      var targetId = String(data.id || data.voucherNo || '');
      var expSheetE = getOrCreateMonthSheet_(monthKey);
      var rowsE = readMonthExpenses_(monthKey, cats);
      for (var ei = 0; ei < rowsE.length; ei++) {
        if (rowsE[ei].id === targetId || rowsE[ei].voucherNo === targetId) {
          var rIdx = rowsE[ei].rowIndex;
          var newAmt = Math.abs(Number(data.amountUsd) || rowsE[ei].amountUsd);
          var newKhr = Math.round(newAmt * Number(cfg.exchangeRate || 4000));
          var newNote = standardizeKhmerRemark_(data.note !== undefined ? data.note : rowsE[ei].note);
          var newCatLabel = findCategoryLabel_(data.category || rowsE[ei].categoryLabel, cats);
          expSheetE.getRange(rIdx, 4, 1, 8).setValues([[
            data.fromName !== undefined ? data.fromName : rowsE[ei].fromName,
            data.recipientName !== undefined ? data.recipientName : rowsE[ei].recipientName,
            data.bankName !== undefined ? data.bankName : rowsE[ei].bankName,
            data.bankRemark !== undefined ? data.bankRemark : rowsE[ei].bankRemark,
            newCatLabel, newNote, -newAmt, -newKhr
          ]]).setFontFamily(FONT_NAME).setFontSize(10);
          recalcMonthRunningBalances_(monthKey);
          return jsonOut_({ ok: true, state: buildState_(monthKey) });
        }
      }
      return jsonOut_({ ok: false, error: 'រកមិនឃើញវិក្កយបត្រនេះទេ' });
    }

    // 5. Cloud POS: Delete Expense
    if (action === 'deleteExpense') {
      var delId = String(data.id || data.voucherNo || '');
      var expSheetD = getOrCreateMonthSheet_(monthKey);
      var rowsD = readMonthExpenses_(monthKey, cats);
      for (var di = 0; di < rowsD.length; di++) {
        if (rowsD[di].id === delId || rowsD[di].voucherNo === delId) {
          var removed = rowsD[di];
          expSheetD.deleteRow(removed.rowIndex);
          recalcMonthRunningBalances_(monthKey);
          var stAfter = buildState_(monthKey);
          if (cfg.chatId) {
            sendTelegramMsg_(cfg.chatId,
              '🗑️ <b>[Cloud POS Alert] បានលុបវិក្កយបត្រចំណាយ</b>\n' +
              '• លេខវិក្កយបត្រ៖ <b>' + removed.voucherNo + '</b>\n' +
              '• បរិយាយ៖ ' + removed.note + '\n' +
              '• បូកសងវិញ៖ <b>+$' + removed.amountUsd.toFixed(2) + '</b>\n' +
              '• សមតុល្យថ្មី៖ <b>$' + stAfter.summary.remaining.toFixed(2) + '</b>'
            );
          }
          return jsonOut_({ ok: true, state: stAfter });
        }
      }
      return jsonOut_({ ok: false, error: 'រកមិនឃើញវិក្កយបត្រសម្រាប់លុបទេ' });
    }

    // 6. Cloud POS: Set Starting Budget or Add Manual Deposit / Top-Up
    if (action === 'addDeposit' || action === 'setBudget') {
      var amtD = Math.abs(Number(data.amountUsd) || 0);
      if (amtD < 0) return jsonOut_({ ok: false, error: 'ទឹកប្រាក់មិនត្រឹមត្រូវ' });
      var mode = data.mode || (action === 'setBudget' ? 'set' : 'topup');
      if (mode === 'set') {
        setStartingBalance_(monthKey, amtD);
        recalcMonthRunningBalances_(monthKey);
        var stSet = buildState_(monthKey);
        if (cfg.chatId) {
          sendTelegramMsg_(cfg.chatId,
            '💰 <b>[Cloud POS] កំណត់ថវិកាដើមខែថ្មី (' + monthKey + ')</b>\n' +
            '• ថវិកាដើមខែ៖ <b>$' + amtD.toFixed(2) + '</b> (' + Math.round(amtD * Number(cfg.exchangeRate || 4000)).toLocaleString() + ' ៛)\n' +
            '• ថវិកាសរុបខែនេះ៖ <b>$' + stSet.summary.totalPool.toFixed(2) + '</b>\n' +
            '• សមតុល្យសល់បច្ចុប្បន្ន៖ <b>$' + stSet.summary.remaining.toFixed(2) + '</b>' +
            (data.note ? '\n• កំណត់ចំណាំ៖ ' + data.note : '')
          );
        }
        return jsonOut_({ ok: true, state: stSet });
      }
      var existingDeps = readMonthDeposits_(monthKey);
      var receiptNo = nextVoucherNo_('DEP', monthKey, existingDeps, 'receiptNo');
      var depSlipUrl = data.slipBase64 ? saveSlipToDrive_(data.slipBase64, receiptNo) : '';
      var depSheetA = getOrCreateDepositSheet_();
      var depTs = getNowStr_();
      var depKhr = Math.round(amtD * Number(cfg.exchangeRate || 4000));
      depSheetA.appendRow([
        receiptNo, depTs,
        data.sender || 'ម្ចាស់អាជីវកម្ម (Manual)',
        data.bankName || 'ABA Bank',
        data.abaRef || '',
        amtD, depKhr,
        data.note || 'ដាក់ថវិកាបន្ថែម',
        depSlipUrl
      ]);
      var dlr = depSheetA.getLastRow();
      depSheetA.getRange(dlr, 1, 1, DEPOSIT_HEADERS.length).setFontFamily(FONT_NAME).setFontSize(10);
      depSheetA.getRange(dlr, 6).setNumberFormat('$#,##0.00');
      depSheetA.getRange(dlr, 7).setNumberFormat('#,##0" ៛"');
      recalcMonthRunningBalances_(monthKey);
      var stDep = buildState_(monthKey);
      if (cfg.chatId) {
        sendTelegramMsg_(cfg.chatId,
          '✅ <b>វិក្កយបត្រទទួលប្រាក់ផ្លូវការ (OFFICIAL DEPOSIT RECEIPT)</b>\n' +
          '• លេខវិក្កយបត្រ៖ <b>' + receiptNo + '</b>\n' +
          '• ទទួលពី៖ ' + (data.sender || 'Manual') + '\n' +
          '• បរិយាយ៖ ' + (data.note || 'ដាក់ថវិកាបន្ថែម') + '\n' +
          '• ចំនួនទឹកប្រាក់ចូល៖ <b>+$' + amtD.toFixed(2) + '</b> (' + depKhr.toLocaleString() + ' ៛)\n' +
          '• ថវិកាសរុបខែនេះ៖ $' + stDep.summary.totalPool.toFixed(2) + '\n' +
          '• សមតុល្យសល់ថ្មី៖ <b>$' + stDep.summary.remaining.toFixed(2) + '</b>' +
          (depSlipUrl ? '\n• 📎 <a href="' + depSlipUrl + '">មើលរូបវិក្កយបត្រ</a>' : '')
        );
      }
      return jsonOut_({ ok: true, receiptNo: receiptNo, slipUrl: depSlipUrl, state: stDep });
    }

    // 7. Cloud POS: Delete Deposit
    if (action === 'deleteDeposit') {
      var depId = String(data.id || '');
      var deps = readMonthDeposits_(monthKey);
      var depSheetDel = getOrCreateDepositSheet_();
      for (var k = 0; k < deps.length; k++) {
        if (deps[k].id === depId || deps[k].receiptNo === depId) {
          depSheetDel.deleteRow(deps[k].rowIndex);
          recalcMonthRunningBalances_(monthKey);
          return jsonOut_({ ok: true, state: buildState_(monthKey) });
        }
      }
      return jsonOut_({ ok: false, error: 'រកមិនឃើញវិក្កយបត្រទទួលប្រាក់ទេ' });
    }

    // 8. Cloud POS: Reset Month to $0.00
    if (action === 'resetMonth') {
      setStartingBalance_(monthKey, 0);
      var expS = getOrCreateMonthSheet_(monthKey);
      if (expS.getLastRow() > 1) expS.deleteRows(2, expS.getLastRow() - 1);
      var depS = getOrCreateDepositSheet_();
      var allDeps = readMonthDeposits_(monthKey);
      for (var ri = allDeps.length - 1; ri >= 0; ri--) {
        depS.deleteRow(allDeps[ri].rowIndex);
      }
      return jsonOut_({ ok: true, state: buildState_(monthKey) });
    }

    // 9. Cloud POS: Close / Reopen Month
    if (action === 'closeMonth' || action === 'reopenMonth') {
      var metaC = cfg.monthMeta || {};
      if (!metaC[monthKey]) metaC[monthKey] = {};
      if (action === 'closeMonth') {
        metaC[monthKey].status = 'closed';
        metaC[monthKey].closedAt = getNowStr_();
        metaC[monthKey].closedBy = data.closedBy || 'VOEURN SEAKHUY';
        metaC[monthKey].closingNote = data.closingNote || '';
      } else {
        metaC[monthKey].status = 'open';
      }
      saveCloudConfig_({ monthMeta: metaC });
      return jsonOut_({ ok: true, state: buildState_(monthKey) });
    }

    // 10. Cloud POS: Save Config / Add Custom Category / Test Telegram
    if (action === 'saveConfig') {
      var updatedCfg = saveCloudConfig_(data);
      return jsonOut_({ ok: true, config: updatedCfg, state: buildState_(monthKey) });
    }

    if (action === 'addCategory') {
      var label = String(data.label || '').trim();
      if (!label) return jsonOut_({ ok: false, error: 'សូមវាយឈ្មោះប្រភេទចំណាយ' });
      var customList = cfg.customCategories || [];
      customList.push({ id: 'custom_' + Date.now(), label: label });
      saveCloudConfig_({ customCategories: customList });
      return jsonOut_({ ok: true, state: buildState_(monthKey) });
    }

    if (action === 'testTelegram') {
      var sent = sendTelegramMsg_(cfg.chatId, '✅ <b>[Cloud POS]</b> ការតភ្ជាប់ Google Apps Script ↔ Telegram ដំណើរការ ១០០%!');
      return jsonOut_({ ok: sent, error: sent ? '' : 'សូមដាក់ Bot Token ក្នុង Apps Script ឬផ្ទាំងការកំណត់ជាមុន' });
    }

    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// Optional 24/7 Serverless Telegram Bot Webhook (Run when PC is OFF)
// ============================================================================

function handleTelegramUpdate_(update) {
  var cfg = getCloudConfig_();
  var monthKey = getCurrentMonthKey_();

  // 1-Tap Inline Delete Button
  if (update.callback_query) {
    var cb = update.callback_query;
    var cbData = String(cb.data || '');
    if (cbData.indexOf('del:') === 0) {
      var voucher = cbData.slice(4);
      var cats = getAllCategories_(cfg);
      var rows = readMonthExpenses_(monthKey, cats);
      var sheet = getOrCreateMonthSheet_(monthKey);
      for (var i = 0; i < rows.length; i++) {
        if (rows[i].voucherNo === voucher) {
          sheet.deleteRow(rows[i].rowIndex);
          recalcMonthRunningBalances_(monthKey);
          var st = buildState_(monthKey);
          sendTelegramMsg_(cb.message.chat.id, '🗑️ បានលុប <b>' + voucher + '</b> (+$' + rows[i].amountUsd.toFixed(2) + ')\n💰 សមតុល្យសល់ថ្មី៖ <b>$' + st.summary.remaining.toFixed(2) + '</b>');
          break;
        }
      }
    }
    return;
  }

  var msg = update.message || update.edited_message;
  if (!msg) return;
  var chatId = String(msg.chat.id);
  var text = String(msg.text || msg.caption || '').trim();
  if (!text) return;

  // Balance check
  if (/^(?:\/balance|balance|សល់ប៉ុន្មាន|សមតុល្យ|ឆែកលុយ|លុយសល់)/i.test(text)) {
    var stB = buildState_(monthKey);
    sendTelegramMsg_(chatId,
      '💰 <b>សមតុល្យបច្ចុប្បន្ន (' + monthKey + ')</b>\n' +
      '• ថវិកាសរុប៖ $' + stB.summary.totalPool.toFixed(2) + '\n' +
      '• ចំណាយសរុប៖ -$' + stB.summary.totalSpent.toFixed(2) + ' (' + stB.summary.txCount + ' វិក្កយបត្រ)\n' +
      '• <b>សមតុល្យសល់៖ $' + stB.summary.remaining.toFixed(2) + '</b> (' + Math.round(stB.summary.remaining * cfg.exchangeRate).toLocaleString() + ' ៛)'
    );
    return;
  }

  // Quick Expense: -20 ទិញសាប៊ូ OR -48000R ...
  var mExp = text.match(/^\-\s*([\d,]+(?:\.\d+)?)\s*(khr|r|៛|រៀល|\$|usd)?\s*(.*)$/i);
  if (mExp) {
    var rawNum = Number(mExp[1].replace(/,/g, ''));
    var unit = (mExp[2] || '').toLowerCase();
    var isKhr = (unit === 'khr' || unit === 'r' || unit === '៛' || unit === 'រៀល') && rawNum >= 100;
    var usd = isKhr ? Number((rawNum / cfg.exchangeRate).toFixed(2)) : rawNum;
    var note = standardizeKhmerRemark_(mExp[3] || (msg.reply_to_message && (msg.reply_to_message.caption || msg.reply_to_message.text)) || 'ចំណាយពី Telegram');
    var senderName = [msg.from && msg.from.first_name, msg.from && msg.from.last_name].filter(Boolean).join(' ') || (msg.from && msg.from.username) || 'Telegram';
    var catsE = getAllCategories_(cfg);
    var catLabel = findCategoryLabel_(autoClassifyCategory_(note), catsE);
    var st0 = buildState_(monthKey);
    var vNo = nextVoucherNo_('NB', monthKey, st0.transactions, 'voucherNo');
    var remNew = Number((st0.summary.remaining - usd).toFixed(2));

    var sE = getOrCreateMonthSheet_(monthKey);
    sE.appendRow([vNo, getNowStr_(), 'Telegram Cloud', senderName, '', 'ABA Bank', '', catLabel, note, -usd, -Math.round(usd * cfg.exchangeRate), st0.summary.totalPool, remNew, '', '']);
    var lrE = sE.getLastRow();
    sE.getRange(lrE, 1, 1, EXPENSE_HEADERS.length).setFontFamily(FONT_NAME).setFontSize(10);

    sendTelegramMsg_(chatId,
      '✅ <b>កត់ត្រាចំណាយជោគជ័យ (Cloud 24/7)</b>\n' +
      '• វិក្កយបត្រ៖ <b>' + vNo + '</b>\n' +
      '• ប្រភេទ៖ ' + catLabel + '\n' +
      '• បរិយាយ៖ ' + note + '\n' +
      '• ចំណាយ៖ <b>-$' + usd.toFixed(2) + '</b>\n' +
      '• សល់៖ <b>$' + remNew.toFixed(2) + '</b>',
      { inline_keyboard: [[{ text: '🗑️ លុបវិក្កយបត្រនេះ', callback_data: 'del:' + vNo }]] }
    );
    return;
  }

  // Quick Deposit: +500 ...
  var mDep = text.match(/^\+\s*([\d,]+(?:\.\d+)?)\s*(.*)$/);
  if (mDep) {
    var depUsd = Number(mDep[1].replace(/,/g, ''));
    if (depUsd > 0) {
      var depSender = [msg.from && msg.from.first_name, msg.from && msg.from.last_name].filter(Boolean).join(' ') || 'Telegram';
      var depNote = String(mDep[2] || '').trim() || 'ដាក់ថវិកាបន្ថែមតាម Telegram';
      var depNo = nextVoucherNo_('DEP', monthKey, readMonthDeposits_(monthKey), 'receiptNo');
      var ds = getOrCreateDepositSheet_();
      ds.appendRow([depNo, getNowStr_(), depSender, 'ABA Bank', '', depUsd, Math.round(depUsd * Number(cfg.exchangeRate || 4000)), depNote, '']);
      ds.getRange(ds.getLastRow(), 1, 1, DEPOSIT_HEADERS.length).setFontFamily(FONT_NAME).setFontSize(10);
      ds.getRange(ds.getLastRow(), 6).setNumberFormat('$#,##0.00');
      ds.getRange(ds.getLastRow(), 7).setNumberFormat('#,##0" ៛"');
      recalcMonthRunningBalances_(monthKey);
      var stD = buildState_(monthKey);
      sendTelegramMsg_(chatId,
        '✅ <b>វិក្កយបត្រទទួលប្រាក់ (Cloud 24/7)</b>\n' +
        '• លេខ៖ <b>' + depNo + '</b>\n' +
        '• ទទួលពី៖ ' + depSender + '\n' +
        '• ចូល៖ <b>+$' + depUsd.toFixed(2) + '</b>\n' +
        '• សមតុល្យសល់ថ្មី៖ <b>$' + stD.summary.remaining.toFixed(2) + '</b>'
      );
    }
  }
}

/**
 * ចុច Run អនុគមន៍នេះក្នុង Apps Script (បន្ទាប់ពីដាក់ TG_BOT_TOKEN ក្នុង Script Properties)
 * ប្រសិនបើចង់ឱ្យ Bot Telegram ដំណើរការ 24/7 លើ Google Cloud ដោយបិទកុំព្យូទ័រ!
 * (ចំណាំ៖ កុំបើកព្រមគ្នាជាមួយ Local Windows Bot)
 */
function setupTelegramWebhook() {
  var token = PropertiesService.getScriptProperties().getProperty('TG_BOT_TOKEN');
  var webAppUrl = ScriptApp.getService().getUrl();
  if (!token) throw new Error('សូមដាក់ TG_BOT_TOKEN ក្នុង Project Settings -> Script Properties ជាមុនសិន!');
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/setWebhook?url=' + encodeURIComponent(webAppUrl));
  Logger.log(res.getContentText());
}

function removeTelegramWebhook() {
  var token = PropertiesService.getScriptProperties().getProperty('TG_BOT_TOKEN');
  if (!token) throw new Error('មិនទាន់មាន TG_BOT_TOKEN ទេ');
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/deleteWebhook');
  Logger.log(res.getContentText());
}
