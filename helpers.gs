function detectGumroadCurrency_(s) {
  if (s.currency && String(s.currency).length === 3) {
    return String(s.currency).toUpperCase();
  }
  const sym = String(s.currency_symbol || '$').trim();
  const symbolMap = {
    '$': 'USD', 'US$': 'USD', '€': 'EUR', '£': 'GBP',
    '¥': 'JPY', '￥': 'JPY', '₩': 'KRW', '₹': 'INR',
    'A$': 'AUD', 'AU$': 'AUD', 'CA$': 'CAD', 'C$': 'CAD',
    'NZ$': 'NZD', 'S$': 'SGD', 'HK$': 'HKD', 'R$': 'BRL',
    '₱': 'PHP', '฿': 'THB', 'CHF': 'CHF', 'kr': 'SEK', 'zł': 'PLN'
  };
  return symbolMap[sym] || 'USD';
}

function notifyUser_(title, message) {
  try {
    SpreadsheetApp.getUi().alert(title, message, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(title + ': ' + message);
  }
}

function getGumroadToken_() {
  return getSecretKey_('GUMROAD_ACCESS_TOKEN', 'B3');
}


function getFirstEmptyLedgerRow_(sheet) {
  const colA = sheet.getRange('A4:A').getValues();
  for (let i = 0; i < colA.length; i++) {
    if (!colA[i][0]) return i + 4;
  }
  return Math.max(4, sheet.getLastRow() + 1);
}

function getExistingUniqueKeys_(sheet) {
  const maxRows = sheet.getMaxRows();
  const keys = new Set();
  if (maxRows < 4) return keys;
  const values = sheet.getRange(4, 1, maxRows - 3, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    const val = String(values[i][0] || '').trim();
    if (val) keys.add(val);
  }
  return keys;
}


function updatePayhipRefund_(sheet, uniqueKey, refundAmount) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return false;
  const keys = sheet.getRange(4, 1, lastRow - 3, 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]) === uniqueKey) {
      sheet.getRange(i + 4, 11).setValue(refundAmount);
      return true;
    }
  }
  return false;
}

/**
 * Prevents spreadsheet formula injection by escaping leading =, +, -, or @ characters
 * on untrusted external strings (product titles, emails, webhook messages, error logs).
 */
function sanitizeFormulaText_(val) {
  if (val === null || val === undefined) return '';
  const str = String(val);
  if (/^[=+\-@]/.test(str.trim())) {
    return "'" + str;
  }
  return str;
}

function logSyncEvent_(platform, action, status, rowsAdded, message) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName('07_Sync_Logs');
  if (!logSheet) return;
  logSheet.appendRow([
    new Date(),
    sanitizeFormulaText_(platform),
    sanitizeFormulaText_(action),
    sanitizeFormulaText_(status),
    Number(rowsAdded) || 0,
    sanitizeFormulaText_(message)
  ]);
}

function computeSha256Hex_(input) {
  const rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input, Utilities.Charset.UTF_8);
  return rawHash.map(byte => {
    const v = (byte < 0) ? byte + 256 : byte;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}


function verifyLicenseKey_() {
  const docProps = PropertiesService.getDocumentProperties();
  if (docProps.getProperty('WISHBLOOM_ACTIVATED') === 'true') {
    return true;
  }

  const ui = SpreadsheetApp.getUi();
  const promptRes = ui.prompt(
    'Activate Wishbloom Ledger',
    'Paste your Wishbloom Ledger License Key from your Gumroad receipt email:',
    ui.ButtonSet.OK_CANCEL
  );

  if (promptRes.getSelectedButton() !== ui.Button.OK) {
    return false;
  }

  const licenseKey = String(promptRes.getResponseText() || '').trim();
  if (!licenseKey) {
    notifyUser_('License Key Required', 'Please enter your Gumroad license key to unlock syncing.');
    return false;
  }

  try {
    const url = ['https:', '', GUMROAD_HOST, 'v2', 'licenses', 'verify'].join('/');
    const response = UrlFetchApp.fetch(url, {
      method: 'post',
      payload: {
        product_id: WISHBLOOM_PRODUCT_ID,
        license_key: licenseKey,
        increment_uses_count: 'true'
      },
      muteHttpExceptions: true
    });

    const data = JSON.parse(response.getContentText());
    if (!data.success) {
      notifyUser_('Invalid License Key', data.message || 'Could not verify that license key. Please double-check your Gumroad receipt.');
      return false;
    }

    if (data.purchase && (data.purchase.refunded || data.purchase.chargebacked)) {
      notifyUser_('License Revoked', 'This license key belongs to a refunded or disputed order.');
      return false;
    }

    if (Number(data.uses) > MAX_LICENSE_USES) {
      notifyUser_('Activation Limit Reached', 'This license key has already been activated on ' + MAX_LICENSE_USES + ' spreadsheet copies.');
      return false;
    }

    docProps.setProperty('WISHBLOOM_ACTIVATED', 'true');
    logSyncEvent_('License', 'Activation', 'SUCCESS', 0, 'Activated Wishbloom Ledger (Use ' + data.uses + '/' + MAX_LICENSE_USES + ').');
    notifyUser_('License Activated!', 'Thank you for supporting Wishbloom! Your copy is now unlocked.');
    return true;
  } catch (err) {
    notifyUser_('Verification Error', 'Could not reach Gumroad license server: ' + err.message);
    return false;
  }
}
