/**
 * Expense Tracker — Gmail Bank, GPay/UPI & Multi-Card Alert Auto-Parser (v8)
 *
 * SETUP (one time, or updating from v4):
 * 1. Open your "Expense Tracker Sync" Google Sheet -> Extensions -> Apps Script.
 * 2. Replace the script contents with this entire file -> Save.
 * 3. If first time: select "setupExpenseTracker" -> Run -> authorize permissions -> copy SYNC_TOKEN from Execution Log.
 *    If upgrading from v4: run "setupExpenseTracker" once (keeps your existing token & adds the CardLast4 column Q header).
 * 4. Gmail filter label: "ExpenseAlerts"
 *    from:(hdfcbank.net OR hdfcbank.com OR icicibank.com OR sbi.co.in OR axisbank.com OR kotak.com)
 *    ("debited" OR "credited" OR "spent" OR "Transaction" OR "UPI" OR "Credit Card" OR "Payment")
 * 5. Deploy -> Manage deployments -> Edit (or New deployment) -> Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone (protected by secret SYNC_TOKEN inside POST body)
 *    Copy the /exec URL into Expense Tracker -> Settings -> Gmail Auto-Import.
 *
 * Security notes:
 * - SYNC_TOKEN stays in Apps Script Properties & your phone's localStorage (never on GitHub).
 * - doGet() exposes no financial data; all authenticated requests use POST text/plain.
 * - Original emails are never deleted or modified; processed threads only receive label "ExpenseAlerts_Done".
 */

var SHEET_INBOX = 'Inbox';
var SHEET_RULES = 'Rules';
var LABEL_INBOX = 'ExpenseAlerts';
var LABEL_DONE = 'ExpenseAlerts_Done';
var LOOKBACK_DAYS = 21;
var MAX_THREADS_PER_RUN = 50;

// Column 17 (Q): CardLast4 appended at the END to stay 100% compatible with v4 sheets
var INBOX_HEADERS = [
  'ExternalID', 'Date', 'Type', 'Description', 'Category', 'Mode',
  'Account', 'Amount', 'TotalPaid', 'OwedAmount', 'FromAccount',
  'ToAccount', 'Source', 'RawSnippet', 'CreatedAt', 'MessageId', 'CardLast4'
];

var DEFAULT_RULES = [
  ['Salary', 'salary,sal,payroll,stipend,credited salary'],
  ['Bonus', 'bonus,incentive,arrears'],
  ['Freelance', 'freelance,client,payout,consulting'],
  ['Refund / Cashback', 'refund,cashback,reversal,reimbursement'],
  ['Interest / Dividend', 'interest,dividend,int pd'],
  ['Food', 'food,chai,tea,coffee,lunch,dinner,breakfast,tiffin,dosa,idli,biryani,swiggy,zomato,snacks,hotel,cafe,mess,parotta,juice,shawarma,pizza,burger,kfc,mcd,dominos,chowman,wok'],
  ['Groceries', 'grocery,groceries,blinkit,zepto,instamart,bigbasket,milk,eggs,egg,oats,soya,vegetables,veggies,fruits,dmart,supermarket'],
  ['Travel', 'travel,rapido,uber,ola,auto,cab,metro,bmrc,bmtc,cmrl,bus,train,irctc,flight,indigo,petrol,fuel,diesel,parking,redbus,toll'],
  ['Housing & Bills', 'pg,rent,wifi,airtel,jio,broadband,electricity,eb,bescom,water,gas,recharge,mobile,bill,maintenance'],
  ['Shopping', 'amazon,flipkart,myntra,ajio,clothes,shirt,shoes,shop,shopping,electronics,gadget'],
  ['Health', 'medicine,pharmacy,apollo,doctor,hospital,clinic,health,gym,protein,whey,lab,test'],
  ['Entertainment', 'movie,cinema,bookmyshow,pvr,inox,game,badminton,playo,outing,trip,concert'],
  ['Subscriptions', 'netflix,prime,hotstar,spotify,youtube,icloud,google one,openai,copilot,subscription'],
  ['Investment / SIP', 'sip,mutual fund,mf,nifty,etf,stocks,stock,equity,groww,zerodha,indmoney,angel,ppf,nps,fd,rd,gold,invest']
];

function getSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var sheetId = props.getProperty('SHEET_ID');
  if (sheetId) {
    try { return SpreadsheetApp.openById(sheetId); } catch (e) {}
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureSheetsAndLabels_() {
  var ss = getSpreadsheet_();
  var inbox = ss.getSheetByName(SHEET_INBOX);
  if (!inbox) {
    inbox = ss.insertSheet(SHEET_INBOX);
    inbox.appendRow(INBOX_HEADERS);
    inbox.getRange(1, 1, 1, INBOX_HEADERS.length).setFontWeight('bold');
    inbox.setFrozenRows(1);
  } else {
    // Non-destructive header upgrade for v4 -> v8
    var lastCol = inbox.getLastColumn();
    if (lastCol < INBOX_HEADERS.length) {
      inbox.getRange(1, INBOX_HEADERS.length).setValue('CardLast4').setFontWeight('bold');
    }
  }
  var rulesSheet = ss.getSheetByName(SHEET_RULES);
  if (!rulesSheet) {
    rulesSheet = ss.insertSheet(SHEET_RULES);
    rulesSheet.appendRow(['Category', 'Keywords (comma separated)']);
    rulesSheet.getRange(1, 1, 1, 2).setFontWeight('bold');
    rulesSheet.setFrozenRows(1);
    rulesSheet.getRange(2, 1, DEFAULT_RULES.length, 2).setValues(DEFAULT_RULES);
  }
  var labelIn = GmailApp.getUserLabelByName(LABEL_INBOX) || GmailApp.createLabel(LABEL_INBOX);
  var labelDone = GmailApp.getUserLabelByName(LABEL_DONE) || GmailApp.createLabel(LABEL_DONE);
  return { inbox: inbox, rulesSheet: rulesSheet, labelIn: labelIn, labelDone: labelDone };
}

function generateToken_() {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  var out = '';
  for (var i = 0; i < 28; i++) {
    out += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return out;
}

function setupExpenseTracker() {
  ensureSheetsAndLabels_();
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('SYNC_TOKEN');
  if (!token) {
    token = generateToken_();
    props.setProperty('SYNC_TOKEN', token);
  }
  var ss = getSpreadsheet_();
  if (ss) props.setProperty('SHEET_ID', ss.getId());

  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'scanGmailAlerts') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('scanGmailAlerts').timeBased().everyMinutes(15).create();

  Logger.log('=== EXPENSE TRACKER v8 SETUP COMPLETE ===');
  Logger.log('SYNC_TOKEN (paste into Expense Tracker Settings): ' + token);
  Logger.log('Gmail Label to filter into: ' + LABEL_INBOX);
  Logger.log('Processed Label: ' + LABEL_DONE);
  Logger.log('Trigger: scanGmailAlerts every 15 minutes');
}

function showSyncToken() {
  var token = PropertiesService.getScriptProperties().getProperty('SYNC_TOKEN') || '(not set — run setupExpenseTracker first)';
  Logger.log('SYNC_TOKEN: ' + token);
}

function loadRules_(rulesSheet) {
  var map = {};
  var lastRow = rulesSheet.getLastRow();
  if (lastRow < 2) return map;
  var vals = rulesSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    var cat = String(vals[i][0] || '').trim();
    var kwRaw = String(vals[i][1] || '');
    if (!cat) continue;
    var parts = kwRaw.split(',').map(function(s) { return s.trim().toLowerCase(); }).filter(Boolean);
    if (parts.length) map[cat] = parts;
  }
  return map;
}

function detectCategory_(text, type, rulesMap) {
  if (type === 'transfer') {
    return /credit\s*card|\bcc\b|card\s*bill|card\s*payment/i.test(text) ? 'Card Bill Payment' : 'Transfer';
  }
  var low = ' ' + String(text || '').toLowerCase() + ' ';
  var incomeCats = ['Salary', 'Bonus', 'Freelance', 'Refund / Cashback', 'Interest / Dividend', 'Other Income'];
  var expenseCats = ['Food', 'Groceries', 'Travel', 'Housing & Bills', 'Shopping', 'Health', 'Entertainment', 'Subscriptions', 'Investment / SIP', 'Transfer / Other'];
  var order = (type === 'income') ? incomeCats : expenseCats;
  for (var i = 0; i < order.length; i++) {
    var cat = order[i];
    var kws = rulesMap[cat] || [];
    for (var j = 0; j < kws.length; j++) {
      var kw = kws[j];
      var esc = kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      var re = kw.indexOf(' ') >= 0 ? new RegExp(esc, 'i') : new RegExp('\\b' + esc + '\\b', 'i');
      if (re.test(low)) return cat;
    }
  }
  return (type === 'income') ? 'Other Income' : 'Transfer / Other';
}

function cleanHtml_(html) {
  return String(html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<(br|\/p|\/div|\/tr|\/li|\/h\d)[^>]*>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&#8377;/g, '₹')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/g, "'")
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function extractEmailDate_(text, fallbackDate) {
  var tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
  var months = { jan:0,feb:1,mar:2,apr:3,may:4,jun:5,jul:6,aug:7,sep:8,sept:8,oct:9,nov:10,dec:11 };
  var dIso = text.match(/\b(20\d{2})[\/\-](\d{1,2})[\/\-](\d{1,2})\b/);
  if (dIso) {
    var dt0 = new Date(Number(dIso[1]), Number(dIso[2]) - 1, Number(dIso[3]), 12, 0, 0);
    if (!isNaN(dt0.getTime())) return Utilities.formatDate(dt0, tz, 'yyyy-MM-dd');
  }
  var d1 = text.match(/\b(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})\b/);
  if (d1) {
    var yy1 = Number(d1[3]); if (yy1 < 100) yy1 += 2000;
    var dd1 = Number(d1[1]), mm1 = Number(d1[2]);
    if (dd1 >= 1 && dd1 <= 31 && mm1 >= 1 && mm1 <= 12) {
      var dt1 = new Date(yy1, mm1 - 1, dd1, 12, 0, 0);
      if (!isNaN(dt1.getTime())) return Utilities.formatDate(dt1, tz, 'yyyy-MM-dd');
    }
  }
  var d2 = text.match(/\b(\d{1,2})[\s\-]?(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*[\s\-]?(\d{2,4})\b/i);
  if (d2) {
    var yy2 = Number(d2[3]); if (yy2 < 100) yy2 += 2000;
    var dd2 = Number(d2[1]), mm2 = months[d2[2].toLowerCase()];
    if (dd2 >= 1 && dd2 <= 31 && mm2 !== undefined) {
      var dt2 = new Date(yy2, mm2, dd2, 12, 0, 0);
      if (!isNaN(dt2.getTime())) return Utilities.formatDate(dt2, tz, 'yyyy-MM-dd');
    }
  }
  return Utilities.formatDate(fallbackDate || new Date(), tz, 'yyyy-MM-dd');
}

function extractCardLast4_(text) {
  var m = text.match(/\b(?:credit\s*card|bank\s*card|cc|card)(?:\s+(?:no\.?|number|account|a\/c))?\s*(?:ending(?:\s+with|\s+in)?|xx+|x+|\*+|[•*]{2,}|no\.?)\s*(?:xx+|x+|\*+|[•*]{2,}|-)?\s*(\d{4})\b/i);
  if (m && m[1]) return m[1];
  var m2 = text.match(/\b(?:millennia|regalia|moneyback|tata\s*neu|amazon\s*pay\s*icici|onecard|sbi\s*card|axis\s*card|coral|rubyx|flipkart\s*axis|swiggy\s*hdfc|rupay\s*card)[^.\n]{0,30}?(?:ending(?:\s+with|\s+in)?|xx+|x+|\*+|[•*]{2,})\s*(\d{4})\b/i);
  if (m2 && m2[1]) return m2[1];
  var m3 = text.match(/\b(?:credit\s*card|card)\s+(\d{4})(?!\.\d|\s*(?:rs|inr|₹|\/))/i);
  if (m3 && m3[1]) return m3[1];
  return '';
}

function parseAlertMessage_(subject, plainBody, htmlBody, msgDate, msgId, rulesMap) {
  var plain = String(plainBody || '').trim();
  var htmlClean = cleanHtml_(htmlBody);
  var amountRe = /(?:rs\.?|inr\.?|₹)\s*([0-9][0-9,]*(?:\.\d{1,2})?)/i;
  var text = amountRe.test(subject + ' ' + plain) ? (subject + '\n' + plain)
    : (amountRe.test(htmlClean) ? (subject + '\n' + htmlClean) : (subject + '\n' + plain + '\n' + htmlClean));
  text = text.replace(/\s+/g, ' ').trim();

  if (/\b(one time password|otp is|is your otp|verification code|statement is (?:ready|generated)|e-statement|monthly statement|bill is generated|payment due reminder|due date is|transaction (?:failed|declined)|could not be processed|unsuccessful|offer valid|pre-approved|cashback offer|win rewards)\b/i.test(text)) {
    if (!/\b(has been debited|has been credited|spent on your|successfully paid|received towards your)\b/i.test(text)) {
      return null;
    }
  }

  var amtMatch = text.match(/(?:rs\.?|inr\.?|₹)\s*([0-9][0-9,]*(?:\.\d{1,2})?)/i)
    || text.match(/\b(?:debited|credited|spent|paid)\s+(?:by|for|with|of)\s+(?:rs\.?|inr\.?|₹)?\s*([0-9][0-9,]*(?:\.\d{1,2})?)/i);
  if (!amtMatch) return null;
  var amount = Math.round(parseFloat(amtMatch[1].replace(/,/g, '')) * 100) / 100;
  if (!amount || amount <= 0) return null;

  var dateStr = extractEmailDate_(text, msgDate);

  var isDebitCardOnly = /\bdebit\s*card\b/i.test(text) && !/\bcredit\s*card\b/i.test(text);
  var isCreditCardMention = !isDebitCardOnly && /\b(credit\s*card|cc\s*(?:ending|xx|x+|\*+|[•*]{2,}|\d{4})|card\s*(?:no\.?\s*)?(?:ending|xx|x+|\*+|[•*]{2,})\s*\d{0,4}|amazon\s*pay\s*icici|onecard|millennia|regalia|moneyback|tata\s*neu|swiggy\s*hdfc|flipkart\s*axis|sbi\s*card|axis\s*card|bank\s*card\s*(?:ending|xx|x+|\*+|\d{4}))/i.test(text);
  var isCardBillPay = isCreditCardMention && /\b(payment(?: of .*?)? received towards|bill payment|towards your .*? credit card|paid .*? credit card|cred\b|cc bill|credit card bill)\b/i.test(text);
  var isAtmWithdraw = /\b(atm\s*(?:cash\s*)?withdrawal|withdrawn at atm|cash withdrawn)\b/i.test(text);
  var cardLast4 = isCreditCardMention ? extractCardLast4_(text) : '';

  var type = 'expense';
  var account = 'bank';
  var fromAccount = '';
  var toAccount = '';
  var mode = 'UPI';
  var merchant = '';

  if (isCardBillPay) {
    type = 'transfer';
    account = 'bank';
    fromAccount = 'bank';
    toAccount = 'credit';
    mode = /\bupi|gpay\b/i.test(text) ? 'UPI' : (/\bneft|imps|netbanking\b/i.test(text) ? 'NetBanking' : 'Bank');
    merchant = cardLast4 ? ('Card Bill Payment ••' + cardLast4) : 'Credit Card Bill Payment';
  } else if (isAtmWithdraw) {
    type = 'transfer';
    account = 'bank';
    fromAccount = 'bank';
    toAccount = 'cash';
    mode = 'Debit Card';
    merchant = 'ATM Cash Withdrawal';
    cardLast4 = '';
  } else {
    var hasCredit = /\b(credited|received|deposited|credit alert|has been credited|salary credited|refund(?:ed)?|cashback credited)\b/i.test(text);
    var hasDebit = /\b(debited|sent|paid|spent|purchase|withdrawn|charged|used at|thank you for using|txn of|payment of)\b/i.test(text);
    if (hasCredit && !hasDebit) type = 'income';
    else if (hasDebit && !hasCredit) type = 'expense';
    else if (hasCredit && hasDebit) {
      var ci = text.search(/\b(credited|received|deposited|refund)\b/i);
      var di = text.search(/\b(debited|sent|paid|spent|purchase|charged|used at|thank you for using)\b/i);
      type = (ci >= 0 && (di < 0 || ci < di)) ? 'income' : 'expense';
    } else {
      return null;
    }

    if (isCreditCardMention) {
      account = 'credit';
      mode = 'Credit Card';
    } else {
      account = 'bank';
      if (/\bgpay|google pay\b/i.test(text)) mode = 'GPay';
      else if (/\bphonepe\b/i.test(text)) mode = 'PhonePe';
      else if (/\bpaytm\b/i.test(text)) mode = 'Paytm';
      else if (/\bupi|vpa\b/i.test(text)) mode = 'UPI';
      else if (/\bdebit\s*card\b/i.test(text)) mode = 'Debit Card';
      else if (/\bneft|imps|rtgs\b/i.test(text)) mode = 'NetBanking';
      else mode = 'Bank';
    }

    var paren = text.match(/\bVPA\s+\S+@\S+\s*\(([^)]{2,36})\)/i);
    var mVpa = text.match(/\bto\s+VPA\s+([A-Za-z0-9._\-]+@[A-Za-z0-9._\-]+)/i);
    var mTrf = text.match(/\b(?:trf\s+to|transfer(?:red)?\s+to|paid\s+to|sent\s+to)\s+([A-Za-z0-9@._&'\- ]{2,36}?)(?=\s+(?:on|via|ref|refno|upi|bal|avl|not|if|using|from|txn|date|info|your)|[.,]|$)/i);
    var mAt = text.match(/\b(?:at|towards|for|info[:\s]+(?:neft|imps|rtgs|upi)?[\/\-\s]*)([A-Za-z0-9@._&'\- ]{2,36}?)(?=\s+(?:on|via|ref|refno|upi|bal|avl|not|if|using|from|txn|date|your|avl|ending)|[.,]|$)/i);
    var mTo = text.match(/\bto\s+([A-Za-z0-9@._&'\- ]{2,36}?)(?=\s+(?:on|via|ref|refno|upi|bal|avl|not|if|using|from|txn|date|your)|[.,]|$)/i);
    var mFrom = text.match(/\b(?:from|by)\s+([A-Za-z0-9._&'\- ]{2,36}?)(?=\s+(?:on|via|ref|refno|upi|bal|avl|to|in|txn|date|towards)|[.,]|$)/i);
    var isNoise = function(s) {
      return /^(your|a\/c|ac|account|hdfc|icici|sbi|axis|kotak|rs\.?|inr|₹|\d|the|our)/i.test(String(s || '').trim());
    };

    if (type === 'expense') {
      if (paren) merchant = paren[1].trim();
      else if (mAt && isCreditCardMention && !isNoise(mAt[1])) merchant = mAt[1].trim();
      else if (mTrf && !isNoise(mTrf[1])) merchant = mTrf[1].trim();
      else if (mTo && !isNoise(mTo[1])) merchant = mTo[1].trim();
      else if (mAt && !isNoise(mAt[1])) merchant = mAt[1].trim();
      else if (mVpa) merchant = mVpa[1].split('@')[0];
    } else {
      if (mTo && /salary|refund|bonus|payout|interest|cashback/i.test(mTo[1])) merchant = mTo[1].trim();
      else if (mAt && /salary|refund|bonus|payout|interest|cashback/i.test(mAt[1])) merchant = mAt[1].trim();
      else if (mFrom && !isNoise(mFrom[1])) merchant = mFrom[1].trim();
      else if (/\bsalary\b/i.test(text)) merchant = 'Salary';
      else if (/\brefund\b/i.test(text)) merchant = 'Refund';
      else if (/\bcashback\b/i.test(text)) merchant = 'Cashback';
    }
    if (!merchant) merchant = (type === 'income') ? (account === 'credit' ? 'Card Refund' : 'Bank Credit') : (account === 'credit' ? 'Card Spend' : 'Bank Debit');
    merchant = merchant.replace(/\b(pvt|ltd|private|limited|india|upi|refno|ref|vpa)\b/gi, '').replace(/\s+/g, ' ').replace(/^[:\-\s]+|[:\-\s]+$/g, '').trim();
    if (!merchant) merchant = (type === 'income') ? 'Bank Credit' : 'Bank Debit';
    merchant = merchant.charAt(0).toUpperCase() + merchant.slice(1);
  }

  var category = detectCategory_(merchant + ' ' + text, type, rulesMap);
  var snippet = text.slice(0, 180);

  return {
    externalId: 'gm_' + msgId,
    date: dateStr,
    type: type,
    note: merchant,
    category: category,
    mode: mode,
    account: account,
    amount: amount,
    totalPaid: amount,
    owedAmount: 0,
    fromAccount: fromAccount,
    toAccount: toAccount,
    source: 'gmail',
    rawSnippet: snippet,
    createdAt: msgDate ? msgDate.getTime() : Date.now(),
    messageId: msgId,
    cardLast4: cardLast4
  };
}

function dateDiffDays_(isoA, isoB) {
  var a = new Date(isoA + 'T12:00:00Z').getTime();
  var b = new Date(isoB + 'T12:00:00Z').getTime();
  return Math.abs(a - b) / 86400000;
}

function scanGmailAlerts() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) {
    return { skipped: true, reason: 'Another scan is already running', added: 0 };
  }
  try {
    var env = ensureSheetsAndLabels_();
    var rulesMap = loadRules_(env.rulesSheet);
    var inbox = env.inbox;
    var lastRow = inbox.getLastRow();

    var existingIds = {};
    var recentCardTransfers = [];
    if (lastRow >= 2) {
      var readCols = Math.max(16, Math.min(inbox.getLastColumn(), INBOX_HEADERS.length));
      var existing = inbox.getRange(2, 1, lastRow - 1, readCols).getValues();
      for (var i = 0; i < existing.length; i++) {
        var eid = String(existing[i][0] || '');
        if (eid) existingIds[eid] = true;
        if (existing[i][2] === 'transfer' && existing[i][11] === 'credit') {
          recentCardTransfers.push({
            date: String(existing[i][1] || ''),
            amount: Number(existing[i][7]) || 0,
            cardLast4: readCols >= 17 ? String(existing[i][16] || '') : ''
          });
        }
      }
    }

    var query = 'label:' + LABEL_INBOX + ' -label:' + LABEL_DONE + ' newer_than:' + LOOKBACK_DAYS + 'd';
    var threads = GmailApp.search(query, 0, MAX_THREADS_PER_RUN);
    var toAppend = [];
    var scannedMsgs = 0;

    for (var t = 0; t < threads.length; t++) {
      var thread = threads[t];
      var msgs = thread.getMessages();
      for (var m = 0; m < msgs.length; m++) {
        var msg = msgs[m];
        var msgId = msg.getId();
        var extId = 'gm_' + msgId;
        if (existingIds[extId]) continue;
        scannedMsgs++;

        var parsed = parseAlertMessage_(
          msg.getSubject(),
          msg.getPlainBody(),
          msg.getBody(),
          msg.getDate(),
          msgId,
          rulesMap
        );
        if (!parsed) continue;

        if (parsed.type === 'transfer' && parsed.toAccount === 'credit') {
          var dupTransfer = recentCardTransfers.some(function(tr) {
            var sameAmt = Math.abs(tr.amount - parsed.amount) < 0.01;
            var nearDate = dateDiffDays_(tr.date, parsed.date) <= 1;
            var cardCompat = !tr.cardLast4 || !parsed.cardLast4 || tr.cardLast4 === parsed.cardLast4;
            return sameAmt && nearDate && cardCompat;
          });
          if (dupTransfer) {
            existingIds[extId] = true;
            continue;
          }
          recentCardTransfers.push({ date: parsed.date, amount: parsed.amount, cardLast4: parsed.cardLast4 });
        }

        existingIds[extId] = true;
        toAppend.push([
          parsed.externalId, parsed.date, parsed.type, parsed.note, parsed.category,
          parsed.mode, parsed.account, parsed.amount, parsed.totalPaid, parsed.owedAmount,
          parsed.fromAccount, parsed.toAccount, parsed.source, parsed.rawSnippet,
          parsed.createdAt, parsed.messageId, parsed.cardLast4
        ]);
      }
      thread.addLabel(env.labelDone);
    }

    if (toAppend.length > 0) {
      inbox.getRange(inbox.getLastRow() + 1, 1, toAppend.length, INBOX_HEADERS.length).setValues(toAppend);
    }

    var props = PropertiesService.getScriptProperties();
    var nowIso = new Date().toISOString();
    props.setProperty('LAST_SCAN_AT', nowIso);
    props.setProperty('LAST_SCAN_COUNT', String(toAppend.length));

    return {
      ok: true,
      threadsChecked: threads.length,
      messagesChecked: scannedMsgs,
      added: toAppend.length,
      lastScanAt: nowIso
    };
  } finally {
    lock.releaseLock();
  }
}

function readInboxRows_(inbox, sinceMs) {
  var lastRow = inbox.getLastRow();
  if (lastRow < 2) return [];
  var readCols = Math.max(16, Math.min(inbox.getLastColumn(), INBOX_HEADERS.length));
  var vals = inbox.getRange(2, 1, lastRow - 1, readCols).getValues();
  var tz = Session.getScriptTimeZone() || 'Asia/Kolkata';
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (!r[0] && !r[7]) continue;
    var created = Number(r[14]) || 0;
    if (sinceMs && created > 0 && created < sinceMs) continue;
    var dateVal = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1] || '');
    out.push({
      externalId: String(r[0] || ''),
      date: dateVal,
      type: String(r[2] || 'expense'),
      note: String(r[3] || ''),
      category: String(r[4] || ''),
      mode: String(r[5] || 'UPI'),
      account: String(r[6] || 'bank'),
      amount: Number(r[7]) || 0,
      totalPaid: Number(r[8]) || Number(r[7]) || 0,
      owedAmount: Number(r[9]) || 0,
      fromAccount: String(r[10] || ''),
      toAccount: String(r[11] || ''),
      source: String(r[12] || 'gmail'),
      rawSnippet: String(r[13] || ''),
      createdAt: created || Date.now(),
      cardLast4: readCols >= 17 ? String(r[16] || '') : ''
    });
  }
  return out;
}

function safeTokenEquals_(a, b) {
  var sa = String(a || ''), sb = String(b || '');
  if (!sa || !sb || sa.length !== sb.length) return false;
  var diff = 0;
  for (var i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return jsonOut_({ ok: true, service: 'Expense Tracker Gmail Bridge v8', note: 'Use POST with token in body.' });
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var props = PropertiesService.getScriptProperties();
    var expected = props.getProperty('SYNC_TOKEN') || '';

    if (!expected || !safeTokenEquals_(body.token, expected)) {
      return jsonOut_({ ok: false, error: 'Unauthorized: invalid SYNC_TOKEN' });
    }

    var env = ensureSheetsAndLabels_();
    var action = String(body.action || 'pull').toLowerCase();

    if (action === 'ping') {
      return jsonOut_({
        ok: true,
        rowCount: Math.max(0, env.inbox.getLastRow() - 1),
        lastScanAt: props.getProperty('LAST_SCAN_AT') || null,
        lastScanCount: Number(props.getProperty('LAST_SCAN_COUNT') || 0),
        alertLabel: LABEL_INBOX,
        doneLabel: LABEL_DONE
      });
    }

    if (action === 'scan') {
      return jsonOut_(scanGmailAlerts());
    }

    if (action === 'pull') {
      var scanSummary = null;
      if (body.scanNow) scanSummary = scanGmailAlerts();
      var sinceMs = Number(body.sinceMs) || 0;
      var rows = readInboxRows_(env.inbox, sinceMs);
      return jsonOut_({
        ok: true,
        rows: rows,
        scanSummary: scanSummary,
        lastScanAt: props.getProperty('LAST_SCAN_AT') || null,
        lastScanCount: Number(props.getProperty('LAST_SCAN_COUNT') || 0)
      });
    }

    if (action === 'push') {
      var incoming = Array.isArray(body.rows) ? body.rows : [];
      if (!incoming.length) return jsonOut_({ ok: true, added: 0 });
      var lock = LockService.getScriptLock();
      if (!lock.tryLock(20000)) return jsonOut_({ ok: false, error: 'Sheet busy, retry shortly' });
      try {
        var existingIds = {};
        var lastRow = env.inbox.getLastRow();
        if (lastRow >= 2) {
          var ids = env.inbox.getRange(2, 1, lastRow - 1, 1).getValues();
          for (var i = 0; i < ids.length; i++) {
            if (ids[i][0]) existingIds[String(ids[i][0])] = true;
          }
        }
        var toWrite = [];
        for (var j = 0; j < incoming.length; j++) {
          var r = incoming[j];
          var eid = String(r.externalId || ('app_' + (r.id || '')));
          if (!eid || existingIds[eid]) continue;
          existingIds[eid] = true;
          toWrite.push([
            eid, String(r.date || ''), String(r.type || 'expense'), String(r.note || ''),
            String(r.category || ''), String(r.mode || 'UPI'), String(r.account || 'bank'),
            Number(r.amount) || 0, Number(r.totalPaid) || Number(r.amount) || 0,
            Number(r.owedAmount) || 0, String(r.fromAccount || ''), String(r.toAccount || ''),
            'app', '', Number(r.createdAt) || Date.now(), '', String(r.cardLast4 || '')
          ]);
        }
        if (toWrite.length) {
          env.inbox.getRange(env.inbox.getLastRow() + 1, 1, toWrite.length, INBOX_HEADERS.length).setValues(toWrite);
        }
        return jsonOut_({ ok: true, added: toWrite.length });
      } finally {
        lock.releaseLock();
      }
    }

    return jsonOut_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
