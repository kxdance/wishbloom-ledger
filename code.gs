const GUMROAD_HOST = 'api' + '.' + 'gumroad' + '.' + 'com';
const JINXXY_HOST = 'api' + '.' + 'creators' + '.' + 'jinxxy' + '.' + 'com';
const WISHBLOOM_PRODUCT_ID = 'Whl8Qc3VpkJ_PCXdkYU0fQ==';
const MAX_LICENSE_USES = 2;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Creator Sync')
    .addItem('Sync All API Stores (Gumroad & Jinxxy)', 'syncAllApiStores')
    .addItem('Enable Automatic Daily Sync (6 AM)', 'enableAutoSync')
    .addItem('Disable Automatic Sync', 'disableAutoSync')
    .addSeparator()
    .addItem('Import Payhip CSV Tab', 'importPayhipCsv')
    .addItem('Import Sellfy CSV Tab', 'importSellfyCsv')
    .addItem('Import BOOTH CSV Tab', 'importBoothCsv')
    .addItem('Import Ko-fi CSV Tab', 'importKofiCsv')
    .addSeparator()
    .addItem('Refresh Product Mapping List', 'setupProductGrouping')
    .addItem('Apply Base Currency Format', 'applyBaseCurrencyFormatting')
    .addItem('Apply Tax Region Schedule', 'applyTaxRegionSettings')
    .addItem('Auto-Hide Unused Store Columns', 'autoHideUnusedStores')
    .addItem('Show All 6 Store Columns', 'showAllStoreColumns')
    .addSeparator()
    .addItem('Switch to Dark Mode', 'enableDarkMode')
    .addItem('Switch to Light Mode', 'enableLightMode')
    .addSeparator()
    .addItem('Set API Keys (Private Vault)', 'setApiKeysViaDialog')
    .addItem('Clear Saved Vault Keys', 'clearVaultKeys')
    .addItem('Test Gumroad Connection', 'testGumroadConnection')
    .addItem('Clear All Ledger & Demo Data', 'clearSampleData')
    .addToUi();
}


function testGumroadConnection() {
  const token = getGumroadToken_();
  if (!token) {
    notifyUser_('Missing Token', 'Please paste your Gumroad Access Token into 06_Config_&_Sync cell B3.');
    return;
  }
  const url = ['https:', '', GUMROAD_HOST, 'v2', 'user'].join('/');
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { 'Authorization': 'Bearer ' + token },
    muteHttpExceptions: true
  });
  const data = JSON.parse(response.getContentText());
  if (data.success) {
    notifyUser_('Connected!', 'Successfully authenticated as: ' + (data.user.name || data.user.email));
  } else {
    notifyUser_('Connection Failed', data.message || 'Invalid Gumroad Access Token.');
  }
}

function backfillGumroadSales() {
  if (!verifyLicenseKey_()) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ledgerSheet = ss.getSheetByName('02_Unified_Ledger');
  const configSheet = ss.getSheetByName('06_Config_&_Sync');
  const token = getGumroadToken_();
  if (!token) {
    logSyncEvent_('Gumroad', 'Historical Backfill', 'ERROR', 0, 'Missing Access Token in 06_Config_&_Sync!B3');
    notifyUser_('Missing Token', 'Please add your Gumroad Access Token in 06_Config_&_Sync cell B3 first.');
    return;
  }

  const existingKeys = getExistingUniqueKeys_(ledgerSheet);
  let pageUrl = ['https:', '', GUMROAD_HOST, 'v2', 'sales'].join('/');
  let newRowsPart1 = [], newRowsPart2 = [], newRowsPart3 = [];
  let pagesFetched = 0;

  try {
    while (pageUrl) {
      const response = UrlFetchApp.fetch(pageUrl, {
        method: 'get',
        headers: { 'Authorization': 'Bearer ' + token },
        muteHttpExceptions: true
      });
      const statusCode = response.getResponseCode();
      const payload = JSON.parse(response.getContentText());
      if (statusCode !== 200 || !payload.success) {
        throw new Error(payload.message || 'HTTP ' + statusCode + ' from Gumroad API');
      }

      const sales = payload.sales || [];
      for (let i = 0; i < sales.length; i++) {
        const s = sales[i];
        const orderId = sanitizeFormulaText_(String(s.id || '').trim());
        if (!orderId) continue;

        const uniqueKey = 'Gumroad_' + orderId;
        if (existingKeys.has(uniqueKey)) continue;

        const currency = detectGumroadCurrency_(s);
        const divisor = (currency === 'JPY' || currency === 'KRW') ? 1 : 100;

        const grossAmount = (Number(s.price) || 0) / divisor;
        const platformFee = (Number(s.gumroad_fee) || 0) / divisor;
        let refundAmount = 0;
        if (s.refunded === true) {
          refundAmount = grossAmount;
        } else if (s.partially_refunded === true && s.amount_refundable_in_cents !== undefined) {
          const remaining = (Number(s.amount_refundable_in_cents) || 0) / divisor;
          refundAmount = Math.max(0, grossAmount - remaining);
        }

        const saleDate = s.created_at ? new Date(s.created_at) : new Date();
        const productName = sanitizeFormulaText_(s.product_name || 'Unknown Product');
        const buyerEmail = sanitizeFormulaText_(s.email || '');

        newRowsPart1.push([uniqueKey, saleDate]);
        newRowsPart2.push(['Gumroad', orderId, productName, currency, grossAmount, platformFee, 0, refundAmount]);
        newRowsPart3.push([buyerEmail]);
        existingKeys.add(uniqueKey);
      }

      pagesFetched++;
      if (payload.next_page_url) {
        let nextPath = String(payload.next_page_url).trim();
        // Strictly pin pagination host to GUMROAD_HOST so an untrusted redirect URL can never receive the Bearer token
        if (nextPath.startsWith('http://') || nextPath.startsWith('https://')) {
          const expectedPrefix = 'https://' + GUMROAD_HOST + '/';
          if (!nextPath.startsWith(expectedPrefix)) {
            throw new Error('Blocked untrusted pagination host in Gumroad response.');
          }
          pageUrl = nextPath;
        } else {
          if (!nextPath.startsWith('/')) nextPath = '/' + nextPath;
          pageUrl = ['https:', '', GUMROAD_HOST].join('/') + nextPath;
        }
        Utilities.sleep(250);
      } else {
        pageUrl = null;
      }
    }

    const addedCount = newRowsPart1.length;
    if (addedCount > 0) {
      newRowsPart1.reverse();
      newRowsPart2.reverse();
      newRowsPart3.reverse();
      const startRow = getFirstEmptyLedgerRow_(ledgerSheet);
      ledgerSheet.getRange(startRow, 1, addedCount, 2).setValues(newRowsPart1);
      ledgerSheet.getRange(startRow, 4, addedCount, 8).setValues(newRowsPart2);
      ledgerSheet.getRange(startRow, 13, addedCount, 1).setValues(newRowsPart3);
    }

    if (configSheet) configSheet.getRange('B18').setValue(new Date());
    logSyncEvent_('Gumroad', 'Historical Backfill', 'SUCCESS', addedCount, 'Added ' + addedCount + ' new Gumroad sales across ' + pagesFetched + ' page(s).');
    notifyUser_('Sync Complete', 'Added ' + addedCount + ' new Gumroad sales (duplicates skipped).');
  } catch (err) {
    logSyncEvent_('Gumroad', 'Historical Backfill', 'ERROR', 0, err.message);
    notifyUser_('Sync Error', err.message);
  }
}

 
/**
 * Reads the existing 'Tax Region' dropdown on '06_Config_&_Sync' and updates
 * 01_Dashboard's Quarterly Tax Tracker (A23:F27) in true Q1 -> Q4 fiscal order.
 */
function applyTaxRegionSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  const dash = ss.getSheetByName('01_Dashboard');
  if (!cfg || !dash) return;

  const cfgVals = cfg.getRange('A1:B20').getValues();
  let region = 'US (IRS Quarterly)';
  let taxCell = 'B9';
  for (let i = 0; i < cfgVals.length; i++) {
    const label = String(cfgVals[i][0] || '').trim().toLowerCase();
    if (label === 'tax region') region = String(cfgVals[i][1] || 'US (IRS Quarterly)').trim();
    if (label.includes('target tax reserve') || label.includes('tax reserve %')) taxCell = 'B' + (i + 1);
  }
  const taxRef = "'06_Config_&_Sync'!$" + taxCell.replace('B', 'B$');

  // Monthly P&L row map on 01_Dashboard:
  // J8=Jan, J9=Feb, J10=Mar, J11=Apr, J12=May, J13=Jun, J14=Jul, J15=Aug, J16=Sep, J17=Oct, J18=Nov, J19=Dec
  const presets = {
    'US (IRS Quarterly)': {
      dueHeader: 'IRS Due Date',
      safeLabel: 'Quarterly IRS Safe Harbor',
      rows: [
        ['Q1 (Jan–Mar)', 'April 15', '=SUM(J8:J10)'],
        ['Q2 (Apr–May)', 'June 15', '=SUM(J11:J12)'],
        ['Q3 (Jun–Aug)', 'September 15', '=SUM(J13:J15)'],
        ['Q4 (Sep–Dec)', 'January 15', '=SUM(J16:J19)']
      ]
    },
    'UK (HMRC Self-Assessment)': {
      dueHeader: 'HMRC Milestone',
      safeLabel: 'Quarterly Tax Installment',
      rows: [
        ['Q1 (Apr–Jun)', 'July 31 (POA 2)', '=SUM(J11:J13)'],
        ['Q2 (Jul–Sep)', 'Jan 31 (Final)', '=SUM(J14:J16)'],
        ['Q3 (Oct–Dec)', 'Jan 31 (Final)', '=SUM(J17:J19)'],
        ['Q4 (Jan–Mar)', 'Jan 31 (POA 1)', '=SUM(J8:J10)']
      ]
    },
    'Canada (CRA Quarterly)': {
      dueHeader: 'CRA Due Date',
      safeLabel: 'Quarterly CRA Installment',
      rows: [
        ['Q1 (Jan–Mar)', 'March 15', '=SUM(J8:J10)'],
        ['Q2 (Apr–Jun)', 'June 15', '=SUM(J11:J13)'],
        ['Q3 (Jul–Sep)', 'September 15', '=SUM(J14:J16)'],
        ['Q4 (Oct–Dec)', 'December 15', '=SUM(J17:J19)']
      ]
    },
    'Australia (ATO BAS)': {
      dueHeader: 'ATO BAS Due Date',
      safeLabel: 'Quarterly PAYG Installment',
      rows: [
        ['Q1 (Jul–Sep)', 'October 28', '=SUM(J14:J16)'],
        ['Q2 (Oct–Dec)', 'February 28', '=SUM(J17:J19)'],
        ['Q3 (Jan–Mar)', 'April 28', '=SUM(J8:J10)'],
        ['Q4 (Apr–Jun)', 'July 28', '=SUM(J11:J13)']
      ]
    },
    'Standard Calendar Quarters': {
      dueHeader: 'Quarter End',
      safeLabel: 'Quarterly Tax Estimate',
      rows: [
        ['Q1 (Jan–Mar)', 'March 31', '=SUM(J8:J10)'],
        ['Q2 (Apr–Jun)', 'June 30', '=SUM(J11:J13)'],
        ['Q3 (Jul–Sep)', 'September 30', '=SUM(J14:J16)'],
        ['Q4 (Oct–Dec)', 'December 31', '=SUM(J17:J19)']
      ]
    }
  };

  const selected = presets[region] || presets['US (IRS Quarterly)'];

  dash.getRange('B23').setValue(selected.dueHeader);
  if (String(dash.getRange('M3').getValue()).toLowerCase().includes('prior year')) {
    dash.getRange('P3').setValue(selected.safeLabel);
  }

  for (let q = 0; q < 4; q++) {
    const qr = 24 + q;
    dash.getRange(qr, 1).setValue(selected.rows[q][0]);
    dash.getRange(qr, 2).setValue(selected.rows[q][1]);
    dash.getRange(qr, 3).setFormula(selected.rows[q][2]);
    dash.getRange(qr, 4).setFormula('=MAX(0, C' + qr + ' * ' + taxRef + ')');
  }

  notifyUser_('Tax Region Updated', 'Quarterly tax schedule updated to ' + region + '.');
}


function syncAllApiStores() {
  if (!verifyLicenseKey_()) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  if (!cfg) return;

const gumroadToken = getSecretKey_('GUMROAD_ACCESS_TOKEN', 'B3');
const jinxxyKey = getSecretKey_('JINXXY_API_KEY', 'B5');

  if (!gumroadToken && !jinxxyKey) {
    notifyUser_('No API Keys Found', 'Paste at least one API key (Gumroad in B3 or Jinxxy in B5) on 06_Config_&_Sync first.');
    return;
  }

  const synced = [];
  if (gumroadToken) {
    backfillGumroadSales();
    synced.push('Gumroad');
  }
  if (jinxxyKey) {
    backfillJinxxySales();
    synced.push('Jinxxy');
  }

  if (typeof setupProductGrouping === 'function') {
    setupProductGrouping();
  }
  notifyUser_('All Stores Refreshed!', 'Finished syncing: ' + synced.join(' & ') + '.');
}

function enableAutoSync() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');

  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncAllApiStores') ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger('syncAllApiStores').timeBased().everyDays(1).atHour(6).create();
  if (cfg) cfg.getRange('B20').setValue('Auto-Sync ON (Daily @ 6 AM)');
  logSyncEvent_('System', 'Enable Auto-Sync', 'SUCCESS', 0, 'Installed daily 6 AM sync trigger.');
  notifyUser_('Auto-Sync Enabled', 'Sales will sync automatically every morning around 6:00 AM.');
}

function disableAutoSync() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  let removed = 0;

  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncAllApiStores') {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });

  if (cfg) cfg.getRange('B20').setValue('Manual Sync Only');
  logSyncEvent_('System', 'Disable Auto-Sync', 'INFO', 0, 'Removed ' + removed + ' sync trigger(s).');
  notifyUser_('Auto-Sync Disabled', 'Daily background syncing has been turned off.');
}

function extractJinxxyProductName_(orderObj) {
  const lineItems = orderObj.order_items || orderObj.items || orderObj.line_items || [];
  if (Array.isArray(lineItems) && lineItems.length > 0) {
    const names = lineItems
      .filter(item => String(item.target_type || '').toUpperCase() !== 'PLATFORM_FEE' && String(item.name || '').toLowerCase() !== 'platform fee')
      .map(item => item.name || item.title || item.product_name || (item.product && (item.product.name || item.product.title)) || '')
      .filter(Boolean);
    if (names.length > 0) return names.join(', ');
  }
  if (orderObj.product && (orderObj.product.name || orderObj.product.title)) {
    return orderObj.product.name || orderObj.product.title;
  }
  return orderObj.product_name || orderObj.title || orderObj.name || '';
}

function backfillJinxxySales() {
  if (!verifyLicenseKey_()) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ledgerSheet = ss.getSheetByName('02_Unified_Ledger');
  const configSheet = ss.getSheetByName('06_Config_&_Sync');
 const apiKey = getSecretKey_('JINXXY_API_KEY', 'B5');


  if (!apiKey) {
    logSyncEvent_('Jinxxy', 'Historical Backfill', 'ERROR', 0, 'Missing Jinxxy API Key in 06_Config_&_Sync!B5');
    notifyUser_('Missing Key', 'Please paste your Jinxxy API Key into 06_Config_&_Sync cell B5 first.');
    return;
  }

  const existingKeys = getExistingUniqueKeys_(ledgerSheet);
  let page = 1;
  let hasMore = true;
  let newRowsPart1 = [], newRowsPart2 = [], newRowsPart3 = [];
  let pagesFetched = 0;

  try {
    while (hasMore) {
      const url = ['https:', '', JINXXY_HOST, 'v1', 'orders?page=' + page + '&limit=50&sort_field=created_at&sort_order=desc'].join('/');
      const response = UrlFetchApp.fetch(url, { method: 'get', headers: { 'x-api-key': apiKey }, muteHttpExceptions: true });
      const statusCode = response.getResponseCode();
      const payload = JSON.parse(response.getContentText());
      if (statusCode !== 200) throw new Error(payload.message || 'HTTP ' + statusCode + ' from Jinxxy API');

      const orders = payload.results || [];
      for (let i = 0; i < orders.length; i++) {
        const o = orders[i];
        const orderId = String(o.id || '').trim();
        if (!orderId) continue;

        const uniqueKey = 'Jinxxy_' + orderId;
        if (existingKeys.has(uniqueKey)) continue;

        const status = String(o.payment_status || '').toLowerCase();
        if (status && status !== 'paid' && status !== 'completed' && status !== 'refunded') continue;

        let productName = extractJinxxyProductName_(o);
        if (!productName) {
          const detailUrl = ['https:', '', JINXXY_HOST, 'v1', 'orders', orderId].join('/');
          const detailRes = UrlFetchApp.fetch(detailUrl, { method: 'get', headers: { 'x-api-key': apiKey }, muteHttpExceptions: true });
          if (detailRes.getResponseCode() === 200) {
            const detailJson = JSON.parse(detailRes.getContentText());
            productName = extractJinxxyProductName_(detailJson.order || detailJson.result || detailJson);
          }
          Utilities.sleep(120);
        }
        if (!productName) productName = 'Jinxxy Product';

        const netPayout = (Number(o.payout_total) || 0) / 100;
        const refundAmount = status.includes('refund') ? netPayout : 0;
        const saleDate = o.paid_at ? new Date(o.paid_at) : (o.created_at ? new Date(o.created_at) : new Date());
        const currency = String(o.currency_code || 'USD').toUpperCase();
        const buyerEmail = o.email || (o.user && o.user.email) || '';

         newRowsPart1.push([uniqueKey, saleDate]);
         newRowsPart2.push([
          'Jinxxy',
          sanitizeFormulaText_(orderId),
          sanitizeFormulaText_(productName),
          currency,
          netPayout,
          0,
          0,
          refundAmount
        ]);
        newRowsPart3.push([sanitizeFormulaText_(buyerEmail)]);

        existingKeys.add(uniqueKey);
      }

      pagesFetched++;
      if (page < (Number(payload.page_count) || 1) && orders.length > 0) {
        page++;
        Utilities.sleep(250);
      } else {
        hasMore = false;
      }
    }

    const addedCount = newRowsPart1.length;
    if (addedCount > 0) {
      newRowsPart1.reverse();
      newRowsPart2.reverse();
      newRowsPart3.reverse();
      const startRow = getFirstEmptyLedgerRow_(ledgerSheet);
      ledgerSheet.getRange(startRow, 1, addedCount, 2).setValues(newRowsPart1);
      ledgerSheet.getRange(startRow, 4, addedCount, 8).setValues(newRowsPart2);
      ledgerSheet.getRange(startRow, 13, addedCount, 1).setValues(newRowsPart3);
    }

    if (configSheet) configSheet.getRange('B18').setValue(new Date());
    logSyncEvent_('Jinxxy', 'Historical Backfill', 'SUCCESS', addedCount, 'Added ' + addedCount + ' new Jinxxy orders across ' + pagesFetched + ' page(s).');
    notifyUser_('Jinxxy Sync Complete', 'Added ' + addedCount + ' new Jinxxy orders (duplicates skipped).');
  } catch (err) {
    logSyncEvent_('Jinxxy', 'Historical Backfill', 'ERROR', 0, err.message);
    notifyUser_('Jinxxy Sync Error', err.message);
  }

}
function importPayhipCsv() {
  if (!verifyLicenseKey_()) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const importSheet = ss.getSheetByName('Payhip_CSV_Import');
  const ledgerSheet = ss.getSheetByName('02_Unified_Ledger');
  const configSheet = ss.getSheetByName('06_Config_&_Sync');

  if (!importSheet) {
    const newTab = ss.insertSheet('Payhip_CSV_Import');
    newTab.getRange('A1').setValue('Paste your raw Payhip CSV export starting in cell A1, then run importPayhipCsv again');
    logSyncEvent_('Payhip', 'Historical CSV Import', 'INFO', 0, 'Created Payhip_CSV_Import staging tab.');
    notifyUser_('Staging Tab Created', 'A new tab named Payhip_CSV_Import was created. Paste your Payhip CSV export into cell A1 and run this again.');
    return;
  }

  const rawData = importSheet.getDataRange().getValues();
  if (rawData.length < 2) {
    notifyUser_('No Data Found', 'Please paste your Payhip CSV rows (including the header row) into Payhip_CSV_Import first.');
    return;
  }

  const headers = rawData[0].map(h => String(h).trim().toLowerCase());
  const findCol = (candidates) => {
    for (let c of candidates) {
      const idx = headers.indexOf(c);
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const idxId = findCol(['order id', 'transaction id', 'sale id', 'order number', 'id']);
  const idxDate = findCol(['date', 'sale date', 'created at', 'date (utc)', 'timestamp']);
  const idxProd = findCol(['item name', 'items in cart', 'product', 'product name', 'item', 'title']);
  const idxVariant = findCol(['variant name', 'variant', 'tier']);
  const idxCurr = findCol(['currency', 'currency code']);
  const idxGross = findCol([
    'amount paid for this single item',
    'amount gross',
    'amount paid for entire order',
    'price',
    'gross',
    'amount',
    'total'
  ]);
  const idxPayhipFee = findCol(['payhip fee', 'platform fee']);
  const idxProcFee = findCol(['paypal/stripe fee', 'stripe fee', 'paypal fee', 'processor fee', 'payment fee']);
  const idxStatus = findCol(['status', 'refunded', 'payment status']);
  const idxEmail = findCol(['email', 'buyer email', 'customer email', 'payer email']);
  const idxTaxCollected = findCol(['payhip collected sales tax amount', 'custom vat amount', 'sales tax']);
  const idxTaxIncluded = findCol(['sales tax included in price', 'custom vat included in price']);

  if (idxId === -1 || idxDate === -1 || idxGross === -1) {
    logSyncEvent_('Payhip', 'Historical CSV Import', 'ERROR', 0, 'Unrecognized CSV headers: ' + headers.join(', '));
    notifyUser_('Unrecognized CSV Headers', 'Could not find required Payhip columns (order id, date, amount).');
    return;
  }

  const isLineItemExport = headers.includes('amount paid for this single item');
  const existingKeys = getExistingUniqueKeys_(ledgerSheet);
  let newRowsPart1 = [];
  let newRowsPart2 = [];
  let newRowsPart3 = [];

  const cleanNum = (val) => parseFloat(String(val || '0').replace(/[^0-9.-]/g, '')) || 0;
  const isTruthy = (val) => ['true', 'yes', '1'].includes(String(val || '').trim().toLowerCase());

  for (let r = 1; r < rawData.length; r++) {
    const row = rawData[r];
    const orderId = String(row[idxId] || '').trim();
    if (!orderId) continue;

    let productName = idxProd !== -1 ? String(row[idxProd] || 'Payhip Product').trim() : 'Payhip Product';
    const variantName = idxVariant !== -1 ? String(row[idxVariant] || '').trim() : '';
    if (variantName) {
      productName += ' (' + variantName + ')';
    }

    const uniqueKey = isLineItemExport
      ? 'Payhip_' + orderId + '_' + productName.replace(/[^a-zA-Z0-9]/g, '').slice(0, 20)
      : 'Payhip_' + orderId;

    if (existingKeys.has(uniqueKey)) continue;

    const saleDate = row[idxDate] ? new Date(row[idxDate]) : new Date();
    const currency = idxCurr !== -1 ? String(row[idxCurr] || 'USD').trim().toUpperCase() : 'USD';

    let grossAmount = cleanNum(row[idxGross]);
    if (idxTaxCollected !== -1 && idxTaxIncluded !== -1 && isTruthy(row[idxTaxIncluded])) {
      const remittedTax = cleanNum(row[idxTaxCollected]);
      grossAmount = Math.max(0, grossAmount - remittedTax);
    }

    const platformFee = idxPayhipFee !== -1 ? cleanNum(row[idxPayhipFee]) : 0;
    const processorFee = idxProcFee !== -1 ? cleanNum(row[idxProcFee]) : 0;
    let refundAmount = 0;
    if (idxStatus !== -1 && String(row[idxStatus]).toLowerCase().includes('refund')) {
      refundAmount = grossAmount;
    }

    const buyerEmail = idxEmail !== -1 ? String(row[idxEmail] || '').trim() : '';

        newRowsPart1.push([uniqueKey, saleDate]);
    newRowsPart2.push([
      'Payhip',
      sanitizeFormulaText_(orderId),
      sanitizeFormulaText_(productName),
      currency,
      grossAmount,
      platformFee,
      processorFee,
      refundAmount
    ]);
    newRowsPart3.push([sanitizeFormulaText_(buyerEmail)]);
    existingKeys.add(uniqueKey);
  }

  const addedCount = newRowsPart1.length;
  if (addedCount > 0) {
    const combined = newRowsPart1.map((p1, i) => ({ p1, p2: newRowsPart2[i], p3: newRowsPart3[i] }));
    combined.sort((a, b) => a.p1[1] - b.p1[1]);
    const startRow = getFirstEmptyLedgerRow_(ledgerSheet);
    ledgerSheet.getRange(startRow, 1, addedCount, 2).setValues(combined.map(x => x.p1));
    ledgerSheet.getRange(startRow, 4, addedCount, 8).setValues(combined.map(x => x.p2));
    ledgerSheet.getRange(startRow, 13, addedCount, 1).setValues(combined.map(x => x.p3));
  }

  if (configSheet) configSheet.getRange('B18').setValue(new Date());
  logSyncEvent_('Payhip', 'Historical CSV Import', 'SUCCESS', addedCount, 'Imported ' + addedCount + ' historical Payhip rows.');
  notifyUser_('Import Complete', 'Successfully imported ' + addedCount + ' historical Payhip rows into 02_Unified_Ledger.');
}

function importSellfyCsv() {
  if (!verifyLicenseKey_()) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const importSheet = ss.getSheetByName('Sellfy_CSV_Import');
  const ledgerSheet = ss.getSheetByName('02_Unified_Ledger');
  const configSheet = ss.getSheetByName('06_Config_&_Sync');

  if (!importSheet) {
    const newTab = ss.insertSheet('Sellfy_CSV_Import');
    newTab.getRange('A1').setValue('Paste your raw Sellfy Orders CSV export starting in cell A1, then run importSellfyCsv again');
    logSyncEvent_('Sellfy', 'Historical CSV Import', 'INFO', 0, 'Created Sellfy_CSV_Import staging tab.');
    notifyUser_('Staging Tab Created', 'A new tab named Sellfy_CSV_Import was created. Paste your Sellfy CSV export into cell A1 and run this again.');
    return;
  }

  const rawData = importSheet.getDataRange().getValues();
  if (rawData.length < 2) {
    notifyUser_('No Data Found', 'Please paste your Sellfy CSV rows (including headers) into Sellfy_CSV_Import first.');
    return;
  }

  const headers = rawData[0].map(h => String(h).trim().toLowerCase());
  const findCol = (candidates) => {
    for (let i = 0; i < candidates.length; i++) {
      const idx = headers.indexOf(candidates[i]);
      if (idx !== -1) return idx;
    }
    return -1;
  };

  const idxId = findCol(['order no', 'order id', 'order number', 'id']);
  const idxDate = findCol(['date', 'created at', 'sale date']);
  const idxProd = findCol(['product', 'product name', 'item', 'title']);
  const idxCurr = findCol(['currency']);
  const idxSubtotal = findCol(['subtotal', 'price']);
  const idxDiscount = findCol(['discount']);
  const idxTotal = findCol(['total', 'amount', 'gross']);
  const idxTax = findCol(['tax', 'vat']);
  const idxStatus = findCol(['status']);
  const idxEmail = findCol(['payer email', 'email', 'buyer email']);

  if (idxId === -1 || idxDate === -1 || (idxTotal === -1 && idxSubtotal === -1)) {
    logSyncEvent_('Sellfy', 'Historical CSV Import', 'ERROR', 0, 'Unrecognized Sellfy headers: ' + headers.join(', '));
    notifyUser_('Unrecognized Headers', 'Could not find required Sellfy columns (Order No, Date, Subtotal/Total).');
    return;
  }

  const existingKeys = getExistingUniqueKeys_(ledgerSheet);
  const newRowsPart1 = [];
  const newRowsPart2 = [];
  const newRowsPart3 = [];
  const cleanNum = (val) => parseFloat(String(val || '0').replace(/[^0-9.-]/g, '')) || 0;

  for (let r = 1; r < rawData.length; r++) {
    const row = rawData[r];
    const orderId = String(row[idxId] || '').trim();
    if (!orderId) continue;

    const uniqueKey = 'Sellfy_' + orderId;
    if (existingKeys.has(uniqueKey)) continue;

    const status = idxStatus !== -1 ? String(row[idxStatus] || '').toLowerCase() : 'completed';
    if (status.includes('pending') || status.includes('failed') || status.includes('cancel')) continue;

    let grossAmount = 0;
    if (idxTotal !== -1) {
      const total = cleanNum(row[idxTotal]);
      const tax = idxTax !== -1 ? cleanNum(row[idxTax]) : 0;
      grossAmount = Math.max(0, total - tax);
    } else {
      const sub = cleanNum(row[idxSubtotal]);
      const disc = idxDiscount !== -1 ? cleanNum(row[idxDiscount]) : 0;
      grossAmount = Math.max(0, sub - disc);
    }

    const refundAmount = status.includes('refund') ? grossAmount : 0;
    const saleDate = row[idxDate] ? new Date(row[idxDate]) : new Date();
    const productName = idxProd !== -1 ? String(row[idxProd] || 'Sellfy Product').trim() : 'Sellfy Product';
    const currency = idxCurr !== -1 ? String(row[idxCurr] || 'USD').trim().toUpperCase() : 'USD';
    const buyerEmail = idxEmail !== -1 ? String(row[idxEmail] || '').trim() : '';

    newRowsPart1.push([uniqueKey, saleDate]);
    newRowsPart2.push([
      'Sellfy',
      sanitizeFormulaText_(orderId),
      sanitizeFormulaText_(productName),
      currency,
      grossAmount,
      0,
      0,
      refundAmount
    ]);
    newRowsPart3.push([sanitizeFormulaText_(buyerEmail)]);

    existingKeys.add(uniqueKey);
  }

  const addedCount = newRowsPart1.length;
  if (addedCount > 0) {
    const combined = [];
    for (let j = 0; j < addedCount; j++) {
      combined.push({ p1: newRowsPart1[j], p2: newRowsPart2[j], p3: newRowsPart3[j] });
    }
    combined.sort((a, b) => a.p1[1] - b.p1[1]);

    const part1Sorted = combined.map(x => x.p1);
    const part2Sorted = combined.map(x => x.p2);
    const part3Sorted = combined.map(x => x.p3);

    const startRow = getFirstEmptyLedgerRow_(ledgerSheet);
    ledgerSheet.getRange(startRow, 1, addedCount, 2).setValues(part1Sorted);
    ledgerSheet.getRange(startRow, 4, addedCount, 8).setValues(part2Sorted);
    ledgerSheet.getRange(startRow, 13, addedCount, 1).setValues(part3Sorted);
  }

  if (configSheet) configSheet.getRange('B18').setValue(new Date());
  logSyncEvent_('Sellfy', 'Historical CSV Import', 'SUCCESS', addedCount, 'Imported ' + addedCount + ' historical Sellfy orders.');
  notifyUser_('Sellfy Import Complete', 'Imported ' + addedCount + ' historical Sellfy sales into 02_Unified_Ledger.');
}
function importKofiCsv() {
  if (!verifyLicenseKey_()) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const importSheet = ss.getSheetByName('Kofi_CSV_Import');
  const ledgerSheet = ss.getSheetByName('02_Unified_Ledger');
  const configSheet = ss.getSheetByName('06_Config_&_Sync');

  if (!importSheet) {
    const newTab = ss.insertSheet('Kofi_CSV_Import');
    newTab.getRange('A1').setValue('Paste your raw Ko-fi CSV export starting in cell A1, then run importKofiCsv again');
    logSyncEvent_('Ko-fi', 'Historical CSV Import', 'INFO', 0, 'Created Kofi_CSV_Import staging tab.');
    notifyUser_('Staging Tab Created', 'A new tab named Kofi_CSV_Import was created. Paste your Ko-fi CSV export into cell A1 and run this again.');
    return;
  }

  const rawData = importSheet.getDataRange().getValues();
  if (rawData.length < 2) {
    notifyUser_('No Data Found', 'Please paste your Ko-fi CSV rows (including the header row) into Kofi_CSV_Import first.');
    return;
  }

  const headers = rawData[0].map(h => String(h).trim().toLowerCase());
  const findCol = (candidates) => {
    for (let i = 0; i < candidates.length; i++) {
      const idx = headers.indexOf(candidates[i]);
      if (idx !== -1) return idx;
    }
    return -1;
  };

  // Exact match for Ko-fi CSV headers + standard fallbacks
  const idxDate = findCol(['datetime (utc)', 'time', 'date', 'timestamp', 'created at']);
  const idxId = findCol(['transactionid', 'transaction id', 'kofi transaction id', 'reference', 'order id', 'id']);
  const idxType = findCol(['transactiontype', 'transaction type', 'shopordertype', 'type']);
  const idxItem = findCol(['item', 'items', 'shop items', 'product', 'tier name', 'description']);
  const idxVariant = findCol(['variationname', 'variation name', 'variant', 'addon']);
  const idxCurr = findCol(['currency']);
  const idxReceived = findCol(['received', 'amount', 'total', 'gross']);
  const idxGiven = findCol(['given', 'priceperunit']);
  const idxTax = findCol(['salestax', 'sales tax']);
  const idxEmail = findCol(['buyeremail', 'buyer email', 'from email', 'email']);

  if (idxDate === -1 || idxReceived === -1) {
    logSyncEvent_('Ko-fi', 'Historical CSV Import', 'ERROR', 0, 'Unrecognized Ko-fi headers: ' + headers.join(', '));
    notifyUser_('Unrecognized Headers', 'Could not find required Ko-fi columns (DateTime (UTC), Received).');
    return;
  }

  const existingKeys = getExistingUniqueKeys_(ledgerSheet);
  const newRowsPart1 = [], newRowsPart2 = [], newRowsPart3 = [];
  const cleanNum = (val) => parseFloat(String(val || '0').replace(/[^0-9.-]/g, '')) || 0;

  for (let r = 1; r < rawData.length; r++) {
    const row = rawData[r];
    const saleDate = row[idxDate] ? new Date(row[idxDate]) : null;
    if (!saleDate || isNaN(saleDate.getTime())) continue;

    // 'Received' is net of Ko-fi's service fee; strip SalesTax if present
    let netReceived = cleanNum(row[idxReceived]);
    const salesTax = idxTax !== -1 ? cleanNum(row[idxTax]) : 0;
    if (salesTax > 0 && netReceived > salesTax) {
      netReceived = netReceived - salesTax;
    }
    if (netReceived <= 0) continue;

    // Build clean product/variation title
    const itemName = idxItem !== -1 ? String(row[idxItem] || '').trim() : '';
    const variantName = idxVariant !== -1 ? String(row[idxVariant] || '').trim() : '';
    const txType = idxType !== -1 ? String(row[idxType] || '').trim() : 'Ko-fi Sale';

    let productName = itemName || txType || 'Ko-fi Support';
    if (variantName && !productName.includes(variantName)) {
      productName += ' (' + variantName + ')';
    }

    // Include item+variant slug in Unique_Key so multi-item Ko-fi shop orders don't collide
    const rawId = idxId !== -1 ? String(row[idxId] || '').trim() : '';
    const baseId = rawId || ('KOFI_' + saleDate.getTime() + '_' + r);
    const slug = productName.replace(/[^a-zA-Z0-9]/g, '').slice(0, 16);
    const uniqueKey = 'Ko-fi_' + baseId + (slug ? '_' + slug : '');
    if (existingKeys.has(uniqueKey)) continue;

    const currency = idxCurr !== -1 ? String(row[idxCurr] || 'USD').trim().toUpperCase() : 'USD';
    const buyerEmail = idxEmail !== -1 ? String(row[idxEmail] || '').trim() : '';

        newRowsPart1.push([uniqueKey, saleDate]);
    newRowsPart2.push([
      'Ko-fi',
      sanitizeFormulaText_(baseId),
      sanitizeFormulaText_(productName),
      currency,
      netReceived,
      0,
      0,
      0
    ]);
    newRowsPart3.push([sanitizeFormulaText_(buyerEmail)]);
    existingKeys.add(uniqueKey);
  }

  const addedCount = newRowsPart1.length;
  if (addedCount > 0) {
    const combined = newRowsPart1.map((p1, i) => ({ p1, p2: newRowsPart2[i], p3: newRowsPart3[i] }));
    combined.sort((a, b) => a.p1[1] - b.p1[1]);

    const startRow = getFirstEmptyLedgerRow_(ledgerSheet);
    ledgerSheet.getRange(startRow, 1, addedCount, 2).setValues(combined.map(x => x.p1));
    ledgerSheet.getRange(startRow, 4, addedCount, 8).setValues(combined.map(x => x.p2));
    ledgerSheet.getRange(startRow, 13, addedCount, 1).setValues(combined.map(x => x.p3));
  }

  if (configSheet) configSheet.getRange('B18').setValue(new Date());
  logSyncEvent_('Ko-fi', 'Historical CSV Import', 'SUCCESS', addedCount, 'Imported ' + addedCount + ' historical Ko-fi rows.');
  notifyUser_('Ko-fi Import Complete', 'Imported ' + addedCount + ' historical Ko-fi transactions.');
}

/**
 * One-Click BOOTH (booth.pm) CSV Importer
 * Recognizes both native Japanese BOOTH CSV headers and English-translated headers.
 * Records transactions in 'JPY' so Column N (GOOGLEFINANCE) converts to Base Currency automatically.
 */
function importBoothCsv() {
  if (!verifyLicenseKey_()) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const importSheet = ss.getSheetByName('Booth_CSV_Import');
  const ledgerSheet = ss.getSheetByName('02_Unified_Ledger');
  const configSheet = ss.getSheetByName('06_Config_&_Sync');

  if (!importSheet) {
    const newTab = ss.insertSheet('Booth_CSV_Import');
    newTab.getRange('A1').setValue('Paste your raw BOOTH CSV export starting in cell A1, then run importBoothCsv again');
    logSyncEvent_('BOOTH', 'Historical CSV Import', 'INFO', 0, 'Created Booth_CSV_Import staging tab.');
    notifyUser_('Staging Tab Created', 'A new tab named Booth_CSV_Import was created. Paste your BOOTH CSV export into cell A1 and run this again.');
    return;
  }

  const rawData = importSheet.getDataRange().getValues();
  if (rawData.length < 2) {
    notifyUser_('No Data Found', 'Please paste your BOOTH CSV rows (including the header row) into Booth_CSV_Import first.');
    return;
  }

  const headers = rawData[0].map(h => String(h).trim().toLowerCase());
  const findCol = (candidates) => {
    for (let i = 0; i < candidates.length; i++) {
      const idx = headers.indexOf(candidates[i]);
      if (idx !== -1) return idx;
    }
    return -1;
  };

  // Match both Japanese BOOTH export headers and English translated headers
  const idxId = findCol(['注文番号', 'order id', 'order number', 'id']);
  const idxDate = findCol(['注文日時', '支払い日時', 'order date', 'paid at', 'date']);
  const idxProd = findCol(['商品名', 'バリエーション名', 'product name', 'item name', 'product']);
  const idxVariant = findCol(['バリエーション名', 'variant name', 'variation']);
  const idxGross = findCol(['小計', '合計金額', '支払金額', 'subtotal', 'total', 'amount', 'price']);
  const idxFee = findCol(['サービス利用料', '手数料', 'service fee', 'platform fee', 'fee']);
  const idxNet = findCol(['受取金額', '売上金額', 'net payout', 'payout', 'net']);
  const idxStatus = findCol(['ステータス', '状況', 'status']);

  if (idxId === -1 || idxDate === -1 || (idxGross === -1 && idxNet === -1)) {
    logSyncEvent_('BOOTH', 'Historical CSV Import', 'ERROR', 0, 'Unrecognized BOOTH headers: ' + headers.join(', '));
    notifyUser_('Unrecognized Headers', 'Could not find required BOOTH columns (注文番号/Order ID, 注文日時/Date, 小計/Subtotal).');
    return;
  }

  const existingKeys = getExistingUniqueKeys_(ledgerSheet);
  const newRowsPart1 = [];
  const newRowsPart2 = [];
  const newRowsPart3 = [];
  const cleanNum = (val) => parseFloat(String(val || '0').replace(/[^0-9.-]/g, '')) || 0;

  for (let r = 1; r < rawData.length; r++) {
    const row = rawData[r];
    const orderId = String(row[idxId] || '').trim();
    if (!orderId) continue;

    let productName = idxProd !== -1 ? String(row[idxProd] || 'BOOTH Product').trim() : 'BOOTH Product';
    const variantName = (idxVariant !== -1 && idxVariant !== idxProd) ? String(row[idxVariant] || '').trim() : '';
    if (variantName && !productName.includes(variantName)) {
      productName += ' (' + variantName + ')';
    }

    // Include product+variant in Unique_Key so multi-item BOOTH orders don't collide
    const uniqueKey = 'BOOTH_' + orderId + '_' + productName.replace(/[^a-zA-Z0-9\u3040-\u30ff\u4e00-\u9faf]/g, '').slice(0, 16);
    if (existingKeys.has(uniqueKey)) continue;

    const status = idxStatus !== -1 ? String(row[idxStatus] || '').toLowerCase() : '';
    if (status.includes('キャンセル') || status.includes('cancel') || status.includes('未払い') || status.includes('unpaid')) {
      continue;
    }

    let grossAmount = idxGross !== -1 ? cleanNum(row[idxGross]) : 0;
    let platformFee = idxFee !== -1 ? cleanNum(row[idxFee]) : 0;
    const netAmount = idxNet !== -1 ? cleanNum(row[idxNet]) : 0;

    // Derive missing fee or gross if BOOTH CSV only provides two of the three
    if (grossAmount === 0 && netAmount > 0) {
      grossAmount = netAmount + platformFee;
    } else if (platformFee === 0 && grossAmount > 0 && netAmount > 0 && grossAmount >= netAmount) {
      platformFee = grossAmount - netAmount;
    }

    const refundAmount = (status.includes('返金') || status.includes('refund')) ? grossAmount : 0;
    const saleDate = row[idxDate] ? new Date(row[idxDate]) : new Date();

    newRowsPart1.push([uniqueKey, saleDate]);
    newRowsPart2.push([
      'BOOTH',
      sanitizeFormulaText_(orderId),
      sanitizeFormulaText_(productName),
      'JPY',
      grossAmount,
      platformFee,
      0,
      refundAmount
    ]);
    newRowsPart3.push(['']);

    existingKeys.add(uniqueKey);
  }

  const addedCount = newRowsPart1.length;
  if (addedCount > 0) {
    const combined = [];
    for (let j = 0; j < addedCount; j++) {
      combined.push({ p1: newRowsPart1[j], p2: newRowsPart2[j], p3: newRowsPart3[j] });
    }
    combined.sort((a, b) => a.p1[1] - b.p1[1]);

    const startRow = getFirstEmptyLedgerRow_(ledgerSheet);
    ledgerSheet.getRange(startRow, 1, addedCount, 2).setValues(combined.map(x => x.p1));
    ledgerSheet.getRange(startRow, 4, addedCount, 8).setValues(combined.map(x => x.p2));
    ledgerSheet.getRange(startRow, 13, addedCount, 1).setValues(combined.map(x => x.p3));
  }

  if (configSheet) configSheet.getRange('B18').setValue(new Date());
  logSyncEvent_('BOOTH', 'Historical CSV Import', 'SUCCESS', addedCount, 'Imported ' + addedCount + ' historical BOOTH orders (JPY).');
  notifyUser_('BOOTH Import Complete', 'Imported ' + addedCount + ' historical BOOTH orders (auto-converted from JPY).');
}

function autoHideUnusedStores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('01_Dashboard');
  if (!dash) return;

  const hiddenNames = [];
  const shownNames = [];

  // Check Monthly P&L columns B (2) through G (7) for all 6 stores
  for (let col = 2; col <= 7; col++) {
    const storeName = String(dash.getRange(7, col).getValue()).trim();
    const monthlyVals = dash.getRange(8, col, 12, 1).getValues().flat();
    const totalActivity = monthlyVals.reduce((sum, val) => sum + Math.abs(Number(val) || 0), 0);

    if (totalActivity === 0) {
      dash.hideColumns(col);
      hiddenNames.push(storeName);
    } else {
      dash.showColumns(col);
      shownNames.push(storeName);
    }
  }

  // Also hide/show matching $0 rows in Platform Breakdown table (Rows 8 to 13, Col M)
  if (String(dash.getRange('M7').getValue()).toLowerCase() === 'platform') {
    for (let r = 8; r <= 13; r++) {
      const platName = String(dash.getRange(r, 13).getValue()).trim();
      if (hiddenNames.includes(platName)) {
        dash.hideRows(r);
      } else {
        dash.showRows(r);
      }
    }
  }

  const msg = hiddenNames.length > 0
    ? 'Showing: ' + (shownNames.join(', ') || 'None') + ' | Hidden ($0): ' + hiddenNames.join(', ')
    : 'All 6 storefronts have active sales and are visible.';

  notifyUser_('Dashboard Cleaned Up', msg);
}

function showAllStoreColumns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName('01_Dashboard');
  if (!dash) return;

  dash.showColumns(2, 6); // Unhides Cols B, C, D, E, F, G
  if (String(dash.getRange('M7').getValue()).toLowerCase() === 'platform') {
    dash.showRows(8, 6); // Unhides Rows 8 through 13
  }

  notifyUser_('All Stores Visible', 'BOOTH, Gumroad, Jinxxy, Ko-fi, Payhip, and Sellfy columns are now visible.');
}

/**
 * One-Click Ko-fi CSV Importer (supports Shop Orders, Commissions, Subscriptions & Donations)
 */
/**
 * One-Click Ko-fi CSV Importer
 * Matches Ko-fi's exact PascalCase export headers (DateTime (UTC), Item, VariationName,
 * Received, Currency, TransactionType, TransactionId, BuyerEmail).
 */


function applyBaseCurrencyFormatting() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  const dash = ss.getSheetByName('01_Dashboard');
  const ledger = ss.getSheetByName('02_Unified_Ledger');
  const exp = ss.getSheetByName('03_Expenses');
  const prod = ss.getSheetByName('04_Product_Analytics');

  const cfgVals = cfg.getRange('A1:B20').getValues();
  let currCode = 'USD';
  for (let i = 0; i < cfgVals.length; i++) {
    if (String(cfgVals[i][0] || '').trim().toLowerCase() === 'base currency') {
      currCode = String(cfgVals[i][1] || 'USD').trim().toUpperCase();
      break;
    }
  }

  const symbolMap = {
    'USD': '$', 'EUR': '€', 'GBP': '£', 'CAD': 'CA$', 'AUD': 'A$',
    'JPY': '¥', 'NZD': 'NZ$', 'SGD': 'S$', 'CHF': 'CHF ', 'SEK': 'kr ',
    'BRL': 'R$', 'INR': '₹', 'KRW': '₩'
  };
  const sym = symbolMap[currCode] || (currCode + ' ');
  const isZeroDec = (currCode === 'JPY' || currCode === 'KRW');
  const fmt = isZeroDec ? ('"' + sym + '"#,##0') : ('"' + sym + '"#,##0.00');

  if (dash) {
    dash.getRange('A4:G4').setNumberFormat(fmt);
    dash.getRange('B8:K20').setNumberFormat(fmt);
    dash.getRange('C24:F27').setNumberFormat(fmt);
    dash.getRange('M4').setNumberFormat(fmt);
    dash.getRange('P4').setNumberFormat(fmt);
    dash.getRange('O8:Q14').setNumberFormat(fmt);
    dash.getRange('N18:N25').setNumberFormat(fmt);
  }

  if (ledger) {
    ledger.getRange('H4:L').setNumberFormat('#,##0.00');
    if (String(ledger.getRange('N3').getValue()).trim() === 'Base_Currency_Net') {
      ledger.getRange('N4:N').setNumberFormat(fmt);
    }
    if (String(ledger.getRange('P3').getValue()).trim() === 'Base_Currency_Gross') {
      ledger.getRange('P4:Q').setNumberFormat(fmt);
    }
  }

  if (exp) exp.getRange('F4:F').setNumberFormat(fmt);
  if (prod) prod.getRange('C4:F').setNumberFormat(fmt);

  notifyUser_('Currency Updated!', 'Updated all summary currency symbols to ' + currCode + ' (' + sym.trim() + ').');
}

function clearSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let confirmed = true;

  try {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      'Clear All Ledger & Demo Data?',
      'This will delete all rows in 02_Unified_Ledger, 03_Expenses, 06_Sync_Logs, and 05_Product_Mapping (your API keys and banners will stay safe). Continue?',
      ui.ButtonSet.YES_NO
    );
    confirmed = (response === ui.Button.YES);
  } catch (e) {
    confirmed = true;
  }

  if (!confirmed) return;

  // Auto-detect Row-4 banner layout vs Row-2 legacy layout
  const ledger = ss.getSheetByName('02_Unified_Ledger');
  const hasBanner = ledger && String(ledger.getRange('A1').getValue()).trim().startsWith('WISHBLOOM LEDGER');
  const startRow = hasBanner ? 4 : 2;
  const offset = startRow - 1;

  // 1. Clear 02_Unified_Ledger
  if (ledger && ledger.getLastRow() >= startRow) {
    const numRows = ledger.getLastRow() - offset;
    ledger.getRange(startRow, 1, numRows, 2).clearContent();
    ledger.getRange(startRow, 4, numRows, 8).clearContent();
    ledger.getRange(startRow, 13, numRows, 1).clearContent();
  }

  // 2. Clear 03_Expenses (preserves Year_Month formula in Col B)
  const exp = ss.getSheetByName('03_Expenses');
  if (exp && exp.getLastRow() >= startRow) {
    const expRows = exp.getLastRow() - offset;
    exp.getRange(startRow, 1, expRows, 1).clearContent();
    exp.getRange(startRow, 3, expRows, 4).clearContent();
  }

  // 3. Clear 06_Sync_Logs
    // 3. Clear 07_Sync_Logs
  const logs = ss.getSheetByName('07_Sync_Logs');
  if (logs && logs.getLastRow() >= startRow) {
    logs.getRange(startRow, 1, logs.getLastRow() - offset, 6).clearContent();
  }

  // 4. Clear 05_Product_Mapping (wipes demo product groupings cleanly)
  const mapSheet = ss.getSheetByName('05_Product_Mapping');
  if (mapSheet && mapSheet.getLastRow() >= startRow) {
    mapSheet.getRange(startRow, 1, mapSheet.getLastRow() - offset, 2).clearContent();
  }

  // 5. Update Sync Status on 06_Config_&_Sync
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  if (cfg) {
    cfg.getRange('B18').setValue(new Date());
    cfg.getRange('B20').setValue('Ready (Data Cleared)');
  }

  logSyncEvent_('System', 'Clear All Data', 'SUCCESS', 0, 'Cleared all ledger, expense, log, and product mapping rows.');
  notifyUser_('Reset Complete', 'All ledger, expense, log, and product mapping rows have been wiped cleanly.');
}

function setupProductGrouping() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ledger = ss.getSheetByName('02_Unified_Ledger');
  const prod = ss.getSheetByName('04_Product_Analytics');
  let mapSheet = ss.getSheetByName('05_Product_Mapping');
  if (!ledger || !prod) return;

  const hasBanner = String(ledger.getRange('A1').getValue()).trim().startsWith('WISHBLOOM LEDGER');
  const headerRow = hasBanner ? 3 : 1;
  const startRow = hasBanner ? 4 : 2;
  const offset = startRow - 1;

  if (!mapSheet) {
    mapSheet = ss.insertSheet('05_Product_Mapping');
  }

  mapSheet.getRange(headerRow, 1, 1, 2)
    .setValues([['Raw_Storefront_Name (Exact Match)', 'Master_Product_Name (Edit This Column to Group)']])
    .setFontWeight('bold')
    .setBackground('#000000')
    .setFontColor('#ffffff');
  mapSheet.setFrozenRows(headerRow);

  // 1. Read and preserve all existing custom edits in 05_Product_Mapping
  const existingMap = new Map();
  const mapLastRow = mapSheet.getLastRow();
  if (mapLastRow >= startRow) {
    const existingData = mapSheet.getRange(startRow, 1, mapLastRow - offset, 2).getValues();
    for (let i = 0; i < existingData.length; i++) {
      const raw = String(existingData[i][0] || '').trim();
      const master = String(existingData[i][1] || '').trim();
      if (raw) existingMap.set(raw, master || raw);
    }
  }

  // 2. Append only brand-new product names from 02_Unified_Ledger!F
  let newItemsAdded = 0;
  const ledgerLastRow = ledger.getLastRow();
  if (ledgerLastRow >= startRow) {
    const rawNames = ledger.getRange(startRow, 6, ledgerLastRow - offset, 1).getValues().flat().filter(Boolean);
    for (let j = 0; j < rawNames.length; j++) {
      const cleanRaw = String(rawNames[j]).trim();
      if (cleanRaw && !existingMap.has(cleanRaw)) {
        existingMap.set(cleanRaw, cleanRaw);
        newItemsAdded++;
      }
    }
  }

  // 3. Write combined list back cleanly (preserving all custom Master_Product_Name edits)
  if (existingMap.size > 0) {
    const sortedRows = Array.from(existingMap.entries()).sort((a, b) => a[0].localeCompare(b[0]));
    if (mapLastRow >= startRow) {
      mapSheet.getRange(startRow, 1, mapLastRow - offset, 2).clearContent();
    }
    mapSheet.getRange(startRow, 1, sortedRows.length, 2).setValues(sortedRows);
  }
  mapSheet.autoResizeColumns(1, 2);

  // 4. Keep Master_Product ARRAYFORMULA in Column O active
  ledger.getRange(startRow, 15, Math.max(1, ledger.getMaxRows() - offset), 1).clearContent();
  ledger.getRange(headerRow, 15)
    .setFormula('={"Master_Product"; ARRAYFORMULA(IF(F' + startRow + ':F="","",IFERROR(VLOOKUP(F' + startRow + ':F,\'05_Product_Mapping\'!A$' + startRow + ':B,2,FALSE),F' + startRow + ':F)))}')
    .setFontWeight('bold')
    .setBackground('#000000')
    .setFontColor('#ffffff');

  notifyUser_(
    'Product Mapping Updated!',
    'Preserved all custom SKU groupings and added ' + newItemsAdded + ' new product(s).'
  );
}


/**
/**
 * Full-Sheet Dark Mode (6-Store Alphabetical Layout):
 * Paints 100% of rows & columns across EVERY tab in the workbook.
 */
function enableDarkMode() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();

  // 1. Paint every cell of every tab dark (#0d1117)
  sheets.forEach(sheet => {
    const maxR = sheet.getMaxRows();
    const maxC = sheet.getMaxColumns();
    sheet.setHiddenGridlines(true);

    sheet.getRange(1, 1, maxR, maxC)
      .setBackground('#0d1117')
      .setFontColor('#e6edf3');

    const headerCols = Math.max(1, sheet.getLastColumn());
    sheet.getRange(1, 1, 1, headerCols)
      .setBackground('#000000')
      .setFontColor('#ffffff')
      .setFontWeight('bold');

    const name = sheet.getName();
    if (name !== '01_Dashboard' && name !== '00_Start_Here' && name !== '06_Config_&_Sync') {
      const dataRows = sheet.getLastRow() - 1;
      if (dataRows > 0 && headerCols > 0) {
        sheet.getRange(2, 1, dataRows, headerCols)
          .setBackground('#161b22')
          .setFontColor('#e6edf3')
          .setBorder(true, true, true, true, false, true, '#30363d', SpreadsheetApp.BorderStyle.SOLID);
      }
    }
  });

  // 2. Style '00_Start_Here'
  const start = ss.getSheetByName('00_Start_Here');
  if (start) {
    start.getRange('A1:C1').setBackground('#000000').setFontColor('#ffffff');
    start.getRange('A3:C3').setBackground('#000000').setFontColor('#ffffff');
    for (let r = 4; r <= 10; r++) {
      start.getRange(r, 1, 1, 3)
        .setBackground(r % 2 === 0 ? '#161b22' : '#0d1117')
        .setFontColor('#e6edf3')
        .setBorder(true, true, true, true, false, true, '#30363d', SpreadsheetApp.BorderStyle.SOLID);
    }
    start.getRange('A12:C12').setBackground('#000000').setFontColor('#ffffff');
    start.getRange('A13:C13')
      .setBackground('#161b22')
      .setFontColor('#e6edf3')
      .setBorder(true, true, true, true, false, false, '#30363d', SpreadsheetApp.BorderStyle.SOLID);
  }

  // 3. Style '06_Config_&_Sync'
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  if (cfg) {
    ['A1:B1', 'A2:B2', 'A8:B8', 'A14:B14'].forEach(r => {
      cfg.getRange(r).setBackground('#000000').setFontColor('#ffffff');
    });
    ['A3:B6', 'A9:B12', 'A15:B17'].forEach(r => {
      cfg.getRange(r).setBackground('#161b22').setFontColor('#e6edf3')
        .setBorder(true, true, true, true, true, true, '#30363d', SpreadsheetApp.BorderStyle.SOLID);
    });
    cfg.getRange('B2:B6').setBackground('#1c2536').setFontColor('#ffffff');
    cfg.getRange('B9:B12').setBackground('#1c2536').setFontColor('#ffffff');
  }

  // 4. Style '01_Dashboard' (6-Store Alphabetical Layout: Cols A:K & M:R)
  const dash = ss.getSheetByName('01_Dashboard');
  if (dash) {
    const dashMaxC = dash.getMaxColumns();
    dash.getRange(1, 1, 1, dashMaxC).setBackground('#000000').setFontColor('#ffffff');
    ['A7:K7', 'A23:F23', 'M7:R7', 'M17:O17', 'A20:K20', 'M14:R14', 'M25:O25'].forEach(r => {
      dash.getRange(r).setBackground('#000000').setFontColor('#ffffff');
    });

    dash.getRange('A3:G3').setBackground('#161b22').setFontColor('#8b949e');
    dash.getRange('A4:G4').setBackground('#161b22').setFontColor('#ffffff');
    dash.getRange('F4').setBackground('#052e16').setFontColor('#4ade80');
    dash.getRange('G4').setBackground('#451a03').setFontColor('#fbbf24');

    dash.getRange('M3:P3').setBackground('#161b22').setFontColor('#8b949e');
    dash.getRange('M4:P4').setBackground('#161b22').setFontColor('#ffffff');

    ['A8:K19', 'A24:F27', 'M8:R13', 'M18:O24'].forEach(r => {
      dash.getRange(r).setBackground('#161b22').setFontColor('#e6edf3');
    });

    const darkBrands = {
      'booth':   { header: '#ef4444', tint: '#2b1212', text: '#f87171' },
      'gumroad': { header: '#ec4899', tint: '#2a121f', text: '#f472b6' },
      'jinxxy':  { header: '#8b5cf6', tint: '#1e1533', text: '#a78bfa' },
      'ko-fi':   { header: '#06b6d4', tint: '#164e63', text: '#22d3ee' },
      'payhip':  { header: '#3b82f6', tint: '#111d33', text: '#60a5fa' },
      'sellfy':  { header: '#10b981', tint: '#0d261e', text: '#34d399' }
    };

    for (let col = 2; col <= 7; col++) {
      const name = String(dash.getRange(7, col).getValue()).trim().toLowerCase();
      if (darkBrands[name]) {
        dash.getRange(7, col).setBackground(darkBrands[name].header).setFontColor('#ffffff');
        dash.getRange(8, col, 12, 1).setBackground(darkBrands[name].tint).setFontColor('#ffffff');
      }
    }
    for (let r = 8; r <= 13; r++) {
      const name = String(dash.getRange(r, 13).getValue()).trim().toLowerCase();
      if (darkBrands[name]) {
        dash.getRange(r, 13).setBackground(darkBrands[name].tint).setFontColor(darkBrands[name].text);
      }
    }

    ['A3:G4', 'M3:P4', 'A7:K20', 'A23:F27', 'M7:R14', 'M17:O25'].forEach(rng => {
      dash.getRange(rng).setBorder(true, true, true, true, true, true, '#30363d', SpreadsheetApp.BorderStyle.SOLID);
    });

    dash.clearConditionalFormatRules();
    const yoyCell = dash.getRange('N4');
    const taxDueRange = dash.getRange('F24:F27');
    dash.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#052e16').setFontColor('#4ade80').setRanges([yoyCell]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setBackground('#450a0a').setFontColor('#f87171').setRanges([yoyCell]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberLessThanOrEqualTo(0).setBackground('#052e16').setFontColor('#4ade80').setRanges([taxDueRange]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#451a03').setFontColor('#fbbf24').setRanges([taxDueRange]).build()
    ]);

    dash.getCharts().forEach(chart => {
      const updated = chart.modify()
        .setOption('backgroundColor', '#161b22')
        .setOption('titleTextStyle.color', '#ffffff')
        .setOption('legend.textStyle.color', '#e6edf3')
        .setOption('hAxis.textStyle.color', '#8b949e')
        .setOption('vAxis.textStyle.color', '#8b949e')
        .build();
      dash.updateChart(updated);
    });
  }
  const prod = ss.getSheetByName('04_Product_Analytics');
  if (prod) {
    prod.getCharts().forEach(chart => {
      const updated = chart.modify()
        .setOption('backgroundColor', '#161b22')
        .setOption('titleTextStyle.color', '#ffffff')
        .setOption('hAxis.textStyle.color', '#8b949e')
        .setOption('vAxis.textStyle.color', '#e6edf3')
        .build();
      prod.updateChart(updated);
    });
  }

  notifyUser_('Dark Mode', 'Switched to Dark Mode.');
  
}

/**
 * Full-Sheet Light Mode (6-Store Alphabetical Layout):
 * Restores Light Mode cards, borders, black headers & 6 storefront brand colors across every tab.
 */
function enableLightMode() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();

  // 1. Reset every cell of every sheet back to crisp white (#ffffff) with dark slate text
  sheets.forEach(sheet => {
    const maxR = sheet.getMaxRows();
    const maxC = sheet.getMaxColumns();
    sheet.getRange(1, 1, maxR, maxC)
      .setBackground('#ffffff')
      .setFontColor('#0f172a');

    const name = sheet.getName();
    if (name !== '01_Dashboard' && name !== '00_Start_Here' && name !== '06_Config_&_Sync') {
      sheet.setHiddenGridlines(false);
      const headerCols = Math.max(1, sheet.getLastColumn());
      sheet.getRange(1, 1, 1, headerCols)
        .setBackground('#000000')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      const dataRows = sheet.getLastRow() - 1;
      if (dataRows > 0 && headerCols > 0) {
        sheet.getRange(2, 1, dataRows, headerCols)
          .setBorder(null, null, null, null, null, null);
      }
    }
  });

  // 2. Restore '00_Start_Here' Light Mode
  const start = ss.getSheetByName('00_Start_Here');
  if (start) {
    start.setHiddenGridlines(true);
    start.getRange('A1:C1').setBackground('#000000').setFontColor('#ffffff');
    start.getRange('A3:C3').setBackground('#000000').setFontColor('#ffffff');
    for (let r = 4; r <= 10; r++) {
      start.getRange(r, 1, 1, 3)
        .setBackground(r % 2 === 0 ? '#ffffff' : '#f8fafc')
        .setFontColor('#0f172a')
        .setBorder(null, null, null, null, null, null);
    }
    start.getRange('A12:C12').setBackground('#e2e8f0').setFontColor('#0f172a');
    start.getRange('A13:C13').setBackground('#f1f5f9').setFontColor('#0f172a').setBorder(null, null, null, null, null, null);
  }

  // 3. Restore '06_Config_&_Sync' Light Mode
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  if (cfg) {
    cfg.getRange('A1:B1').setBackground('#000000').setFontColor('#ffffff');
    ['A2:B2', 'A8:B8', 'A14:B14'].forEach(r => {
      cfg.getRange(r).setBackground('#e5e7eb').setFontColor('#0f172a');
    });
    ['A3:B6', 'A9:B12', 'A15:B17'].forEach(r => {
      cfg.getRange(r).setBackground('#ffffff').setFontColor('#0f172a')
        .setBorder(null, null, null, null, null, null);
    });
  }

  // 4. Restore '01_Dashboard' Light Mode (6-Store Alphabetical Layout: Cols A:K & M:R)
  const dash = ss.getSheetByName('01_Dashboard');
  if (dash) {
    dash.setHiddenGridlines(true);
    const dashMaxC = dash.getMaxColumns();
    dash.getRange(1, 1, 1, dashMaxC).setBackground('#000000').setFontColor('#ffffff');
    ['A7:K7', 'A23:F23', 'M7:R7', 'M17:O17'].forEach(r => {
      dash.getRange(r).setBackground('#000000').setFontColor('#ffffff');
    });
    ['A20:K20', 'M14:R14', 'M25:O25'].forEach(r => {
      dash.getRange(r).setBackground('#f3f4f6').setFontColor('#0f172a');
    });

    dash.getRange('A3:G3').setBackground('#f1f5f9').setFontColor('#475569');
    dash.getRange('A4:G4').setBackground('#ffffff').setFontColor('#0f172a');
    dash.getRange('F4').setBackground('#ecfdf5').setFontColor('#065f46');
    dash.getRange('G4').setBackground('#fffbeb').setFontColor('#92400e');

    dash.getRange('M3:P3').setBackground('#f1f5f9').setFontColor('#475569');
    dash.getRange('M4:P4').setBackground('#ffffff').setFontColor('#0f172a');

    // Restore 6 Storefront Brand Colors (Red, Pink, Purple, Teal, Blue, Green)
    const lightBrands = {
    'booth':   { headerBg: '#ef4444', softBg: '#fef2f2', text: '#b91c1c' },
    'gumroad': { headerBg: '#ec4899', softBg: '#fdf2f8', text: '#be185d' },
    'jinxxy':  { headerBg: '#8b5cf6', softBg: '#f5f3ff', text: '#6d28d9' },
    'ko-fi':   { headerBg: '#06b6d4', softBg: '#ecfeff', text: '#0e7490' },
    'payhip':  { headerBg: '#3b82f6', softBg: '#eff6ff', text: '#1d4ed8' },
    'sellfy':  { headerBg: '#10b981', softBg: '#ecfdf5', text: '#047857' }
};
for (let col = 2; col <= 7; col++) {
const storeName = String(dash.getRange(7, col).getValue()).trim().toLowerCase();
const style = lightBrands[storeName];
if (style) {
dash.getRange(7, col).setBackground(style.headerBg).setFontColor('#ffffff');
dash.getRange(8, col, 12, 1).setBackground(style.softBg).setFontColor('#0f172a');
}
}
for (let r = 8; r <= 13; r++) {
const platName = String(dash.getRange(r, 13).getValue()).trim().toLowerCase();
const style = lightBrands[platName];
if (style) {
dash.getRange(r, 13).setBackground(style.softBg).setFontColor(style.text);
}
}
['A3:G4', 'M3:P4'].forEach(rng => {
dash.getRange(rng).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
});
['A7:K20', 'A23:F27', 'M7:R14', 'M17:O25'].forEach(rng => {
dash.getRange(rng).setBorder(true, true, true, true, false, true, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
});
dash.clearConditionalFormatRules();
const yoyCell = dash.getRange('N4');
const taxDueRange = dash.getRange('F24:F27');
dash.setConditionalFormatRules([
SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#dcfce7').setFontColor('#166534').setRanges([yoyCell]).build(),
SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setBackground('#fee2e2').setFontColor('#991b1b').setRanges([yoyCell]).build(),
SpreadsheetApp.newConditionalFormatRule().whenNumberLessThanOrEqualTo(0).setBackground('#dcfce7').setFontColor('#166534').setRanges([taxDueRange]).build(),
SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#fef3c7').setFontColor('#92400e').setRanges([taxDueRange]).build()
]);
dash.getCharts().forEach(chart => {
const updated = chart.modify()
.setOption('backgroundColor', '#ffffff')
.setOption('titleTextStyle.color', '#000000')
.setOption('legend.textStyle.color', '#0f172a')
.setOption('hAxis.textStyle.color', '#475569')
.setOption('vAxis.textStyle.color', '#475569')
.build();
dash.updateChart(updated);
});
}
  const prod = ss.getSheetByName('04_Product_Analytics');
  if (prod) {
    prod.getCharts().forEach(chart => {
      const updated = chart.modify()
        .setOption('backgroundColor', '#ffffff')
        .setOption('titleTextStyle.color', '#000000')
        .setOption('hAxis.textStyle.color', '#475569')
        .setOption('vAxis.textStyle.color', '#0f172a')
        .build();
      prod.updateChart(updated);
    });
  }

notifyUser_('Light Mode', 'Switched to Light Mode.');
}

/**
 * Unified Webhook Receiver: Handles both Ko-fi (form-encoded e.parameter.data)
 * and Payhip (raw JSON e.postData.contents) real-time sales & refunds.
 */
function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configSheet = ss.getSheetByName('06_Config_&_Sync');
    const ledgerSheet = ss.getSheetByName('02_Unified_Ledger');
    const scriptProps = PropertiesService.getScriptProperties();

    // 1. Ko-fi Webhook (Strictly requires KOFI_VERIFY_TOKEN stored in Private Vault)
    if (e && e.parameter && e.parameter.data) {
      const kofiData = JSON.parse(e.parameter.data);
      const expectedKofiToken = String(scriptProps.getProperty('KOFI_VERIFY_TOKEN') || '').trim();

      if (!expectedKofiToken || kofiData.verification_token !== expectedKofiToken) {
        logSyncEvent_('Ko-fi', 'Webhook', 'ERROR', 0, 'Rejected unauthenticated Ko-fi webhook (missing or invalid vault token).');
        return ContentService.createTextOutput('Unauthorized').setMimeType(ContentService.MimeType.TEXT);
      }

      const orderId = sanitizeFormulaText_(String(kofiData.kofi_transaction_id || kofiData.message_id || '').trim());
      if (!orderId) return ContentService.createTextOutput('Missing ID').setMimeType(ContentService.MimeType.TEXT);

      const uniqueKey = 'Ko-fi_' + orderId;
      const existingKeys = getExistingUniqueKeys_(ledgerSheet);
      if (existingKeys.has(uniqueKey)) {
        return ContentService.createTextOutput('Duplicate ignored').setMimeType(ContentService.MimeType.TEXT);
      }

      const grossAmount = parseFloat(kofiData.amount) || 0;
      let rawName = kofiData.type || 'Ko-fi Support';
      if (Array.isArray(kofiData.shop_items) && kofiData.shop_items.length > 0) {
        rawName = kofiData.shop_items.map(item => item.direct_link_code || item.variation_name || 'Shop Item').join(', ');
      } else if (kofiData.tier_name) {
        rawName = 'Membership: ' + kofiData.tier_name;
      }

      const productName = sanitizeFormulaText_(rawName);
      const saleDate = kofiData.timestamp ? new Date(kofiData.timestamp) : new Date();
      const currency = String(kofiData.currency || 'USD').toUpperCase();
      const buyerEmail = sanitizeFormulaText_(kofiData.email || '');
      const startRow = getFirstEmptyLedgerRow_(ledgerSheet);

      ledgerSheet.getRange(startRow, 1, 1, 2).setValues([[uniqueKey, saleDate]]);
      ledgerSheet.getRange(startRow, 4, 1, 8).setValues([['Ko-fi', orderId, productName, currency, grossAmount, 0, 0, 0]]);
      ledgerSheet.getRange(startRow, 13, 1, 1).setValues([[buyerEmail]]);

      if (configSheet) configSheet.getRange('B18').setValue(new Date());
      logSyncEvent_('Ko-fi', 'Webhook (' + sanitizeFormulaText_(kofiData.type || 'Sale') + ')', 'SUCCESS', 1, 'Recorded Ko-fi ' + orderId);
      return ContentService.createTextOutput('OK').setMimeType(ContentService.MimeType.TEXT);
    }

    // 2. Payhip Webhook (Strictly requires PAYHIP_API_KEY in Private Vault + valid SHA-256 signature)
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput('No payload').setMimeType(ContentService.MimeType.TEXT);
    }
    const payload = JSON.parse(e.postData.contents);
    const payhipApiKey = String(scriptProps.getProperty('PAYHIP_API_KEY') || '').trim();

    if (!payhipApiKey || !payload.signature) {
      logSyncEvent_('Payhip', 'Webhook', 'ERROR', 0, 'Rejected unauthenticated Payhip webhook (missing vault key or signature).');
      return ContentService.createTextOutput('Unauthorized').setMimeType(ContentService.MimeType.TEXT);
    }

    const expectedSig = computeSha256Hex_(payhipApiKey);
    if (expectedSig !== String(payload.signature).toLowerCase()) {
      logSyncEvent_('Payhip', 'Webhook', 'ERROR', 0, 'Invalid Payhip webhook signature.');
      return ContentService.createTextOutput('Unauthorized').setMimeType(ContentService.MimeType.TEXT);
    }

    const eventType = payload.type;
    const orderId = sanitizeFormulaText_(String(payload.id || '').trim());
    const uniqueKey = 'Payhip_' + orderId;

    if (eventType === 'paid') {
      const existingKeys = getExistingUniqueKeys_(ledgerSheet);
      if (existingKeys.has(uniqueKey)) {
        return ContentService.createTextOutput('Duplicate ignored').setMimeType(ContentService.MimeType.TEXT);
      }
      const grossAmount = (Number(payload.price) || 0) / 100;
      const platformFee = (Number(payload.payhip_fee) || 0) / 100;
      const processorFee = (Number(payload.stripe_fee) || 0) / 100;
      let rawName = 'Payhip Product';
      if (Array.isArray(payload.items) && payload.items.length > 0) {
        rawName = payload.items.map(item => item.product_name).join(', ');
      }
      const productName = sanitizeFormulaText_(rawName);
      const saleDate = payload.date ? new Date(Number(payload.date) * 1000) : new Date();
      const currency = payload.currency || 'USD';
      const buyerEmail = sanitizeFormulaText_(payload.email || '');
      const startRow = getFirstEmptyLedgerRow_(ledgerSheet);

      ledgerSheet.getRange(startRow, 1, 1, 2).setValues([[uniqueKey, saleDate]]);
      ledgerSheet.getRange(startRow, 4, 1, 8).setValues([['Payhip', orderId, productName, currency, grossAmount, platformFee, processorFee, 0]]);
      ledgerSheet.getRange(startRow, 13, 1, 1).setValues([[buyerEmail]]);

      if (configSheet) configSheet.getRange('B18').setValue(new Date());
      logSyncEvent_('Payhip', 'Webhook (paid)', 'SUCCESS', 1, 'Recorded sale ' + orderId);
    } else if (eventType === 'refunded') {
      const refundAmount = (Number(payload.amount_refunded) || Number(payload.price) || 0) / 100;
      const updated = updatePayhipRefund_(ledgerSheet, uniqueKey, refundAmount);
      logSyncEvent_('Payhip', 'Webhook (refunded)', 'SUCCESS', updated ? 1 : 0, 'Refunded ' + refundAmount + ' on ' + orderId);
    }
    return ContentService.createTextOutput('OK').setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    logSyncEvent_('Webhook', 'Incoming Event', 'ERROR', 0, err.message);
    return ContentService.createTextOutput('Error').setMimeType(ContentService.MimeType.TEXT);
  }
}

/**
 * Moves API keys from 06_Config_&_Sync (B2:B6) into Google's hidden UserProperties vault
 * and wipes the plaintext keys from the visible cells immediately.
 */
function saveKeysToVault() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  if (!cfg) return;

  const userProps = PropertiesService.getUserProperties();
  const scriptProps = PropertiesService.getScriptProperties();
  const keyMap = [
    { cell: 'B2', prop: 'WISHBLOOM_LICENSE_KEY', isWebhook: false },
    { cell: 'B3', prop: 'GUMROAD_ACCESS_TOKEN',  isWebhook: false },
    { cell: 'B4', prop: 'PAYHIP_API_KEY',        isWebhook: true },
    { cell: 'B5', prop: 'JINXXY_API_KEY',        isWebhook: false },
    { cell: 'B6', prop: 'KOFI_VERIFY_TOKEN',     isWebhook: true }
  ];

  let savedCount = 0;
  keyMap.forEach(item => {
    const rawVal = String(cfg.getRange(item.cell).getValue() || '').trim();
    if (rawVal && !rawVal.startsWith('🔒')) {
      userProps.setProperty(item.prop, rawVal);
      if (item.isWebhook) {
        scriptProps.setProperty(item.prop, rawVal);
      }
      cfg.getRange(item.cell)
        .setValue('🔒 Stored in Private Vault')
        .setFontColor('#10b981')
        .setFontWeight('bold');
      savedCount++;
    }
  });

  if (savedCount === 0) {
    notifyUser_('No New Keys Found', 'Paste your API key(s) into B2:B6 on 06_Config_&_Sync first, then click Lock API Keys into Private Vault.');
    return;
  }

  logSyncEvent_('Security', 'Vault Lock', 'SUCCESS', savedCount, 'Moved ' + savedCount + ' key(s) to hidden vault and cleared cells.');
  notifyUser_('Keys Locked in Private Vault!', 'Moved ' + savedCount + ' key(s) out of the spreadsheet cells into hidden storage.');
}

function clearVaultKeys() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  const userProps = PropertiesService.getUserProperties();
  const scriptProps = PropertiesService.getScriptProperties();

  ['WISHBLOOM_LICENSE_KEY', 'GUMROAD_ACCESS_TOKEN', 'PAYHIP_API_KEY', 'JINXXY_API_KEY', 'KOFI_VERIFY_TOKEN'].forEach(k => {
    userProps.deleteProperty(k);
    scriptProps.deleteProperty(k);
  });

  if (cfg) {
    cfg.getRange('B2:B6').clearContent().setFontColor('#0f172a').setFontWeight('normal');
  }

  logSyncEvent_('Security', 'Vault Clear', 'INFO', 0, 'Cleared all stored keys from private vault.');
  notifyUser_('Vault Cleared', 'All saved API keys have been permanently deleted from your private vault.');
}

/**
 * Helper: Reads a key from the hidden UserProperties vault first,
 * falling back to the cell on 06_Config_&_Sync if the user hasn't locked it yet.
 */
function getSecretKey_(propName, cellRef) {
  const vaultVal = PropertiesService.getUserProperties().getProperty(propName);
  if (vaultVal) return String(vaultVal).trim();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  if (!cfg) return '';
  const cellVal = String(cfg.getRange(cellRef).getValue() || '').trim();
  return cellVal.startsWith('🔒') ? '' : cellVal;
}

/**
 * Opens clean popup prompts so buyers can paste their API keys directly into
 * Google's hidden vault without the keys ever touching a spreadsheet cell or Version History.
 */
function setApiKeysViaDialog() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = ss.getSheetByName('06_Config_&_Sync');
  const userProps = PropertiesService.getUserProperties();
  const scriptProps = PropertiesService.getScriptProperties();

  const keysToPrompt = [
    {
      title: '1/4 — Gumroad Access Token',
      prompt: 'Paste your Gumroad Read-Only Access Token (or leave blank & click OK to skip):',
      prop: 'GUMROAD_ACCESS_TOKEN',
      cell: 'B3',
      isWebhook: false
    },
    {
      title: '2/4 — Jinxxy API Key',
      prompt: 'Paste your Jinxxy Creator API Key (or leave blank & click OK to skip):',
      prop: 'JINXXY_API_KEY',
      cell: 'B5',
      isWebhook: false
    },
    {
      title: '3/4 — Payhip API Key (Optional — Webhooks Only)',
      prompt: 'Paste your Payhip API Key for live webhooks (or leave blank & click OK to skip):',
      prop: 'PAYHIP_API_KEY',
      cell: 'B4',
      isWebhook: true
    },
    {
      title: '4/4 — Ko-fi Verification Token (Optional — Webhooks Only)',
      prompt: 'Paste your Ko-fi Verification Token for live webhooks (or leave blank & click OK to skip):',
      prop: 'KOFI_VERIFY_TOKEN',
      cell: 'B6',
      isWebhook: true
    }
  ];

  let savedCount = 0;

  for (let i = 0; i < keysToPrompt.length; i++) {
    const item = keysToPrompt[i];
    const response = ui.prompt(item.title, item.prompt, ui.ButtonSet.OK_CANCEL);

    // Stop immediately if user clicks Cancel or closes the X
    if (response.getSelectedButton() !== ui.Button.OK) {
      break;
    }

    const val = String(response.getResponseText() || '').trim();
    if (val) {
      userProps.setProperty(item.prop, val);
      if (item.isWebhook) {
        scriptProps.setProperty(item.prop, val);
      }
      if (cfg) {
        cfg.getRange(item.cell)
          .setValue('🔒 Stored in Private Vault')
          .setFontColor('#10b981')
          .setFontWeight('bold');
      }
      savedCount++;
    }
  }

  if (savedCount > 0) {
    logSyncEvent_('Security', 'Vault Dialog Save', 'SUCCESS', savedCount, 'Saved ' + savedCount + ' key(s) directly into private vault via popup.');
    notifyUser_(
      'Keys Saved to Private Vault!',
      'Saved ' + savedCount + ' key(s) directly into Google\'s hidden vault—zero keys ever touched a spreadsheet cell.'
    );
  }
}

