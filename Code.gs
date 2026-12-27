// Monthly Invoice Automation (sandbox). QuickBooks sends the invoice emails.
// Step 1: connect to QuickBooks

function getService_() {
  var props = PropertiesService.getScriptProperties();
  var clientId = props.getProperty('QBO_CLIENT_ID');
  var clientSecret = props.getProperty('QBO_CLIENT_SECRET');
  return OAuth2.createService('quickbooks')
    .setAuthorizationBaseUrl('https://appcenter.intuit.com/connect/oauth2')
    .setTokenUrl('https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer')
    .setClientId(clientId)
    .setClientSecret(clientSecret)
    .setCallbackFunction('authCallback')
    .setPropertyStore(props)
    .setScope('com.intuit.quickbooks.accounting')
    .setTokenHeaders({
      'Authorization': 'Basic ' + Utilities.base64Encode(clientId + ':' + clientSecret),
      'Accept': 'application/json'
    })
    .setTokenPayloadHandler(function (payload) {
      delete payload.client_id;
      delete payload.client_secret;
      return payload;
    });
}

function authCallback(request) {
  var service = getService_();
  var ok = service.handleCallback(request);
  if (ok) {
    PropertiesService.getScriptProperties()
      .setProperty('QBO_REALM_ID', request.parameter.realmId);
    return HtmlService.createHtmlOutput('Connected to QuickBooks. You can close this tab.');
  }
  return HtmlService.createHtmlOutput('Connection failed. Go back and try again.');
}

function connectQuickBooks() {
  var service = getService_();
  if (service.hasAccess()) {
    Logger.log('Already connected.');
    return;
  }
  Logger.log('Open this link to connect:\n' + service.getAuthorizationUrl());
}

function testConnection() {
  var service = getService_();
  if (!service.hasAccess()) {
    Logger.log('Not connected yet. Run connectQuickBooks first.');
    return;
  }
  var realmId = PropertiesService.getScriptProperties().getProperty('QBO_REALM_ID');
  var url = 'https://sandbox-quickbooks.api.intuit.com/v3/company/' + realmId +
            '/companyinfo/' + realmId + '?minorversion=75';
  var response = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + service.getAccessToken(), Accept: 'application/json' },
    muteHttpExceptions: true
  });
  if (response.getResponseCode() === 200) {
    Logger.log('Connected to: ' + JSON.parse(response.getContentText()).CompanyInfo.CompanyName);
  } else {
    Logger.log('Problem ' + response.getResponseCode() + ': ' + response.getContentText());
  }
}
// ===== Step 2: create, file and send invoices =====

var BASE_URL = 'https://sandbox-quickbooks.api.intuit.com/v3/company/';
var APP_NAME = 'Monthly Invoice Automation';
var OLD_APP_NAME = 'First Monday Billing'; // only used to clear protections made under the old name
var FOLDER_NAME = APP_NAME + ' - Invoices';

function onOpen() {
  SpreadsheetApp.getUi().createMenu(APP_NAME)
    .addItem('Send approved invoices now (demo)', 'runNow')
    .addItem('Run scheduled check', 'runScheduled')
    .addItem('Check rows (sends nothing)', 'checkRows')
    .addSeparator()
    .addItem('Add project dropdown', 'addProjectDropdown')
    .addItem('Create customer folders', 'createCustomerFolders')
    .addItem('Tidy existing PDFs (one time)', 'tidyDrive')
    .addItem('Protect sheet cells', 'protectSheet')
    .addToUi();
}

function toast_(message) {
  SpreadsheetApp.getActiveSpreadsheet().toast(message, APP_NAME, 8);
}

function runNow() {
  var mode;
  try {
    mode = readSettings_(SpreadsheetApp.getActiveSpreadsheet()).mode;
  } catch (e) {
    toast_(e.message);
    return;
  }
  if (mode === 'live') {
    toast_('Send now is for Demo mode only. In Live mode, use Run scheduled check, which follows the dates.');
    return;
  }
  var result = runCycle_(true, true);
  toast_(result.sent + ' invoice(s) sent. ' + result.problems.length + ' problem(s). Check the Notes column.');
}

function runScheduled() {
  runCycle_(false, false);
}

function runCycle_(ignoreDate, interactive) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { sent: 0, problems: interactive ? ['Another run is already in progress. Try again in a minute.'] : [] };
  }
  try {
    try {
      keepAlive_();
    } catch (e) {
      var msg = 'Could not reach QuickBooks: ' + e.message;
      if (!interactive) {
        alertOwner_('QuickBooks connection problem', msg + '\n\nOpen the script and run connectQuickBooks to reconnect.');
      }
      return { sent: 0, problems: [msg] };
    }
    var result;
    try {
      result = processInvoices_(ignoreDate);
    } catch (e) {
      var stopped = 'The run stopped before it finished: ' + e.message;
      if (!interactive) alertOwner_('The run stopped', stopped);
      return { sent: 0, problems: [stopped] };
    }
    if (!interactive && result.problems.length) {
      alertOwner_(result.problems.length + ' invoice(s) need attention',
        result.problems.join('\n\n') + '\n\nDetails are in the Notes column of the Invoice Log.');
    }
    return result;
  } finally {
    lock.releaseLock();
  }
}

function setupDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runScheduled') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runScheduled').timeBased().everyDays(1).atHour(8).create();
}

function keepAlive_() {
  var realmId = PropertiesService.getScriptProperties().getProperty('QBO_REALM_ID');
  qbo_('get', '/companyinfo/' + realmId);
}

function alertOwner_(subject, body) {
  try {
    GmailApp.sendEmail(Session.getEffectiveUser().getEmail(), '[' + APP_NAME + '] ' + subject, body);
  } catch (e) {
    Logger.log('Could not send alert: ' + e.message);
  }
}

function qbo_(method, path, body) {
  var service = getService_();
  if (!service.hasAccess()) throw new Error('Not connected to QuickBooks. Run connectQuickBooks first.');
  var realmId = PropertiesService.getScriptProperties().getProperty('QBO_REALM_ID');
  var sep = path.indexOf('?') === -1 ? '?' : '&';
  var options = {
    method: method,
    headers: { Authorization: 'Bearer ' + service.getAccessToken(), Accept: 'application/json' },
    muteHttpExceptions: true
  };
  if (body) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(body);
  }
  var res = UrlFetchApp.fetch(BASE_URL + realmId + path + sep + 'minorversion=75', options);
  if (res.getResponseCode() >= 300) {
    throw new Error('QuickBooks ' + res.getResponseCode() + ': ' + res.getContentText());
  }
  return JSON.parse(res.getContentText());
}

function query_(sql) {
  return qbo_('get', '/query?query=' + encodeURIComponent(sql)).QueryResponse;
}

function esc_(text) {
  return String(text).replace(/'/g, "\\'");
}

// Splits the Contact cell ("Dana Whitfield") into first and last name for QuickBooks.
function splitContact_(contact) {
  var parts = String(contact || '').trim().split(/\s+/).filter(String);
  if (!parts.length) return { given: '', family: '' };
  return { given: parts[0], family: parts.slice(1).join(' ') };
}

function getOrCreateCustomer_(c) {
  var names = splitContact_(c.contact);
  var found = query_("select Id, SyncToken, GivenName, FamilyName from Customer where DisplayName = '" + esc_(c.name) + "'").Customer;
  if (found && found.length) {
    var cust = found[0];
    // Older customers were created without a contact name, so QuickBooks greets them by company name.
    // Fill it in once, only when it is empty, so nothing typed in QuickBooks is overwritten.
    if (names.given && !cust.GivenName && !cust.FamilyName) {
      qbo_('post', '/customer', {
        Id: cust.Id, SyncToken: cust.SyncToken, sparse: true,
        GivenName: names.given, FamilyName: names.family
      });
    }
    return cust.Id;
  }
  var body = {
    DisplayName: c.name,
    PrimaryEmailAddr: { Address: c.email },
    BillAddr: { Line1: c.street, City: c.city, CountrySubDivisionCode: c.state, PostalCode: c.zip }
  };
  if (names.given) { body.GivenName = names.given; body.FamilyName = names.family; }
  var res = qbo_('post', '/customer', body);
  return res.Customer.Id;
}

function getOrCreateItem_() {
  var found = query_("select Id from Item where Name = 'Consulting Services'").Item;
  if (found && found.length) return found[0].Id;
  var acct = query_("select Id from Account where AccountType = 'Income' maxresults 1").Account;
  var res = qbo_('post', '/item', {
    Name: 'Consulting Services',
    Type: 'Service',
    IncomeAccountRef: { value: acct[0].Id }
  });
  return res.Item.Id;
}

function createInvoice_(customer, project, milestone, amount, txnDate) {
  var customerId = getOrCreateCustomer_(customer);
  var itemId = getOrCreateItem_();
  var res = qbo_('post', '/invoice', {
    CustomerRef: { value: customerId },
    TxnDate: txnDate,
    BillEmail: { Address: customer.email },
    CustomerMemo: { value: 'Project: ' + project },
    Line: [{
      DetailType: 'SalesItemLineDetail',
      Amount: amount,
      Description: project + ': ' + milestone,
      SalesItemLineDetail: { ItemRef: { value: itemId }, Qty: 1, UnitPrice: amount }
    }]
  });
  return { id: res.Invoice.Id, docNumber: res.Invoice.DocNumber };
}

function findInvoiceId_(docNumber) {
  var found = query_("select Id from Invoice where DocNumber = '" + esc_(docNumber) + "'").Invoice;
  if (!found || !found.length) throw new Error('Invoice ' + docNumber + ' not found in QuickBooks');
  return found[0].Id;
}

function getInvoicePdf_(invoiceId, fileName) {
  var service = getService_();
  var realmId = PropertiesService.getScriptProperties().getProperty('QBO_REALM_ID');
  var res = UrlFetchApp.fetch(BASE_URL + realmId + '/invoice/' + invoiceId + '/pdf?minorversion=75', {
    headers: { Authorization: 'Bearer ' + service.getAccessToken(), Accept: 'application/pdf' },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    throw new Error('Could not get PDF: ' + res.getResponseCode() + ' ' + res.getContentText());
  }
  return res.getBlob().setName(fileName);
}

function safeName_(text) {
  return String(text).replace(/[\\\/:*?"<>|]/g, '-').trim();
}

function getOrCreateFolderIn_(parent, name) {
  var folders = parent.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : parent.createFolder(name);
}

function rootFolder_() {
  var folders = DriveApp.getFoldersByName(FOLDER_NAME);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);
}

function customerFolder_(customerName) {
  return getOrCreateFolderIn_(rootFolder_(), safeName_(customerName));
}

function pdfName_(docNumber, project, milestone, date, tz) {
  var month = Utilities.formatDate(date, tz, 'yyyy-MM');
  return safeName_(month + ' Invoice ' + docNumber + ' - ' + project + ' - ' + milestone) + '.pdf';
}

function savePdf_(folder, blob, docNumber) {
  var marker = 'Invoice ' + docNumber + ' - ';
  var old = [];
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    if (f.getName().indexOf(marker) !== -1) old.push(f);
  }
  old.forEach(function (f) { f.setTrashed(true); });
  return folder.createFile(blob);
}

function readSettings_(ss) {
  var rows = ss.getSheetByName('Settings').getRange('A2:B6').getValues();
  var s = {};
  rows.forEach(function (r) { s[r[0]] = r[1]; });
  var mode = String(s['Mode']).trim().toLowerCase();
  if (mode !== 'demo' && mode !== 'live') throw new Error('Mode on the Settings tab must be Demo or Live.');
  return {
    sendTo: s['Send invoices to (test address)'],
    cc: s['CC (consultant)'],
    mode: mode,
    business: s['Business name (sandbox)'] || 'Billing'
  };
}

function readCustomers_(ss) {
  var rows = ss.getSheetByName('Customers').getDataRange().getValues();
  var map = {};
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    map[r[0]] = { name: r[0], contact: r[1], email: r[2], street: r[4], city: r[5], state: r[6], zip: String(r[7]) };
  }
  return map;
}

function validEmail_(text) {
  return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(String(text || '').trim());
}

function money_(n) {
  return '$' + Number(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function normalize_(text) {
  return String(text || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

// Column number (1-based) of the first header that matches one of the names, or 0.
function headerCol_(sheet, names) {
  var width = Math.max(sheet.getLastColumn(), 1);
  var head = sheet.getRange(1, 1, 1, width).getValues()[0];
  for (var c = 0; c < head.length; c++) {
    if (names.indexOf(normalize_(head[c])) !== -1) return c + 1;
  }
  return 0;
}

function projectColumn_(sheet) {
  var col = headerCol_(sheet, ['project', 'project name', 'project title']);
  if (!col) {
    var heads = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].join(', ');
    throw new Error("Could not find a 'Project' column on the Projects tab. Headers found: " + heads);
  }
  return col;
}

function projectKey_(customer, project) {
  return normalize_(customer) + '|' + normalize_(project);
}

// The customer and project pairs listed on the Projects tab.
function readProjects_(ss) {
  var sheet = ss.getSheetByName('Projects');
  if (!sheet) throw new Error('There is no Projects tab.');
  var projectCol = projectColumn_(sheet);
  var customerCol = headerCol_(sheet, ['customer', 'customer name']);
  if (!customerCol) throw new Error("Could not find a 'Customer' column on the Projects tab.");
  var n = Math.max(sheet.getLastRow() - 1, 1);
  var projects = sheet.getRange(2, projectCol, n, 1).getValues();
  var customers = sheet.getRange(2, customerCol, n, 1).getValues();
  var map = {};
  for (var i = 0; i < n; i++) {
    if (projects[i][0] !== '' && customers[i][0] !== '') {
      map[projectKey_(customers[i][0], projects[i][0])] = true;
    }
  }
  return map;
}

// How many rows use each invoice number.
function docCounts_(data) {
  var counts = {};
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] !== '') {
      var k = String(data[i][1]);
      counts[k] = (counts[k] || 0) + 1;
    }
  }
  return counts;
}

// Asks QuickBooks to email the invoice. Returns only if QuickBooks confirms EmailSent.
function postSend_(invoiceId, to) {
  var service = getService_();
  if (!service.hasAccess()) throw new Error('Not connected to QuickBooks. Run connectQuickBooks first.');
  var realmId = PropertiesService.getScriptProperties().getProperty('QBO_REALM_ID');
  var url = BASE_URL + realmId + '/invoice/' + invoiceId + '/send?sendTo=' +
    encodeURIComponent(to) + '&minorversion=75';
  var res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/octet-stream',
    headers: { Authorization: 'Bearer ' + service.getAccessToken(), Accept: 'application/json' },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) {
    throw new Error('QuickBooks could not send the email (' + res.getResponseCode() + '): ' +
      res.getContentText().substring(0, 250));
  }
  var inv = JSON.parse(res.getContentText()).Invoice;
  var status = inv ? inv.EmailStatus : 'no invoice returned';
  if (status !== 'EmailSent') {
    throw new Error('QuickBooks did not confirm the email. EmailStatus: ' + status);
  }
}

// The recipient is always chosen here, from the mode, and passed to QuickBooks on every send.
// Demo: the test address in Settings. Live: the customer's email on the Customers tab.
// The email stored on the invoice is never used to decide who gets the message.
function recipient_(settings, customer) {
  var demo = settings.mode !== 'live';
  var to = String((demo ? settings.sendTo : customer.email) || '').trim();
  if (!validEmail_(to)) {
    throw new Error('No valid email address to send to (' +
      (demo ? 'test address on the Settings tab' : 'Customers tab, ' + customer.name) + '): "' + to + '"');
  }
  if (!demo && /(\.(example|invalid|test|localhost)|@example\.(com|org|net))$/i.test(to)) {
    throw new Error('Live mode: the email for ' + customer.name + ' looks like a placeholder: ' + to);
  }
  return to;
}

// Optional. The send command has no CC setting, so QuickBooks' own Cc option (Messages settings) is the default.
// If the CC cell on the Settings tab is filled in, that address also gets a separate copy by Gmail
// after QuickBooks confirms the send. Returns '' when it worked or was not needed, or a warning.
function sendCopy_(settings, customer, to, pdf, docNumber, project, milestone, amount) {
  var cc = String(settings.cc || '').trim();
  if (!cc) return '';
  try {
    if (!validEmail_(cc)) throw new Error('"' + cc + '" is not a valid email address');
    var body = 'This is your copy. QuickBooks emailed invoice ' + docNumber + ' to ' + customer.name +
      ' (' + to + ').\n\n' +
      'Project: ' + project + ', ' + milestone + '\n' +
      'Amount due: ' + money_(amount) + '\n\n' +
      'The invoice is attached.' +
      (settings.mode !== 'live' ? '\n\n[Demo mode: the invoice went to the test address, not the customer.]' : '');
    GmailApp.sendEmail(cc, 'Copy: Invoice ' + docNumber + ' sent to ' + customer.name, body,
      { attachments: [pdf], name: settings.business });
    return '';
  } catch (e) {
    return 'Invoice sent, but the copy to the CC address failed: ' + String(e.message).substring(0, 200);
  }
}

function processInvoices_(ignoreDate) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = ss.getSheetByName('Invoice Log');
  var data = log.getDataRange().getValues();
  var tz = ss.getSpreadsheetTimeZone();
  var today = new Date();
  today.setHours(0, 0, 0, 0);
  var settings = readSettings_(ss);
  var customers = readCustomers_(ss);
  var counts = docCounts_(data);
  var projects = null;
  var sentCount = 0;
  var problems = [];
  log.getRange('M1').setValue('Notes');
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    var rowNum = i + 1;
    if (r[7] !== true || r[10] === true) continue;
    var scheduled = new Date(r[6]);
    scheduled.setHours(0, 0, 0, 0);
    var badDate = isNaN(scheduled.getTime());
    if (!ignoreDate && !badDate && scheduled > today) continue;
    var docNumber = r[1] ? String(r[1]) : '';
    try {
      if (!ignoreDate && badDate) throw new Error('Scheduled date is missing or not a date.');
      if (docNumber && counts[docNumber] > 1) throw new Error('Invoice number ' + docNumber + ' is on more than one row.');
      var customer = customers[r[2]];
      if (!customer) throw new Error('Customer not found on Customers tab: ' + r[2]);
      var amount = Number(r[5]);
      if (!(amount > 0)) throw new Error('Amount is missing or not a positive number.');
      if (!docNumber) {
        if (projects === null) projects = readProjects_(ss);
        if (!projects[projectKey_(r[2], r[3])]) {
          throw new Error('Project "' + r[3] + '" is not listed for ' + r[2] + ' on the Projects tab.');
        }
      }
      var to = recipient_(settings, customer);
      var invDate = (r[8] instanceof Date) ? r[8] : new Date();
      var invoiceId;
      if (docNumber) {
        invoiceId = findInvoiceId_(docNumber);
      } else {
        var made = createInvoice_(customer, r[3], r[4], amount, Utilities.formatDate(invDate, tz, 'yyyy-MM-dd'));
        invoiceId = made.id;
        docNumber = made.docNumber;
        log.getRange(rowNum, 2).setValue(docNumber);
        log.getRange(rowNum, 9).setValue(invDate);
        SpreadsheetApp.flush();
      }
      var pdf = getInvoicePdf_(invoiceId, pdfName_(docNumber, r[3], r[4], invDate, tz));
      var file = savePdf_(customerFolder_(customer.name), pdf, docNumber);
      log.getRange(rowNum, 10).setFormula('=HYPERLINK("' + file.getUrl() + '","Invoice ' + docNumber + '")');
      postSend_(invoiceId, to);
      log.getRange(rowNum, 11).setValue(true);
      log.getRange(rowNum, 13).setValue('');
      SpreadsheetApp.flush();
      sentCount++;
      var warning = sendCopy_(settings, customer, to, pdf, docNumber, r[3], r[4], amount);
      if (warning) {
        log.getRange(rowNum, 13).setValue(warning);
        problems.push(r[0] + ' (' + r[2] + '): ' + warning);
      }
    } catch (e) {
      var note = String(e.message);
      if (docNumber) note = 'Not sent. Invoice ' + docNumber + ' will be reused on the next run. ' + note;
      note = note.substring(0, 400);
      log.getRange(rowNum, 13).setValue(note);
      problems.push(r[0] + ' (' + r[2] + '): ' + note);
    }
  }
  return { sent: sentCount, problems: problems };
}

// Looks at every unsent row and lists what would stop it. Sends and creates nothing.
function checkRows() {
  var ui = SpreadsheetApp.getUi();
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var data = ss.getSheetByName('Invoice Log').getDataRange().getValues();
    var settings = readSettings_(ss);
    var customers = readCustomers_(ss);
    var counts = docCounts_(data);
    var projects = null;
    var issues = [];
    var checked = 0;
    for (var i = 1; i < data.length; i++) {
      var r = data[i];
      if (r[10] === true || (!r[0] && !r[2])) continue;
      checked++;
      var docNumber = r[1] ? String(r[1]) : '';
      try {
        if (isNaN(new Date(r[6]).getTime())) throw new Error('Scheduled date is missing or not a date.');
        if (docNumber && counts[docNumber] > 1) throw new Error('Invoice number ' + docNumber + ' is on more than one row.');
        var customer = customers[r[2]];
        if (!customer) throw new Error('Customer not found on Customers tab: ' + r[2]);
        if (!(Number(r[5]) > 0)) throw new Error('Amount is missing or not a positive number.');
        if (!docNumber) {
          if (projects === null) projects = readProjects_(ss);
          if (!projects[projectKey_(r[2], r[3])]) {
            throw new Error('Project "' + r[3] + '" is not listed for ' + r[2] + ' on the Projects tab.');
          }
        }
        recipient_(settings, customer);
      } catch (e) {
        issues.push((r[0] || 'Row ' + (i + 1)) + ': ' + e.message);
      }
    }
    var shown = issues.slice(0, 20).join('\n');
    if (issues.length > 20) shown += '\n...and ' + (issues.length - 20) + ' more.';
    ui.alert('Check rows', checked + ' unsent row(s) checked (' + settings.mode + ' mode).\n\n' +
      (issues.length ? shown : 'No problems found.'), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Check rows', 'Could not run the check: ' + e.message, ui.ButtonSet.OK);
  }
}

// Adds a dropdown to the Project column of the Invoice Log, fed by the Projects tab.
function addProjectDropdown() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = ss.getSheetByName('Invoice Log');
  var projectsSheet = ss.getSheetByName('Projects');
  var logCol = headerCol_(log, ['project']);
  if (!logCol) throw new Error("Could not find a 'Project' column on the Invoice Log.");
  var source = projectsSheet.getRange(2, projectColumn_(projectsSheet), 99, 1);
  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(source, true)
    .setAllowInvalid(false)
    .setHelpText('Pick a project from the Projects tab.')
    .build();
  log.getRange(2, logCol, 199, 1).setDataValidation(rule);
  toast_('Project dropdown added. Rows with a project that is not on the Projects tab now show a warning.');
}

function createCustomerFolders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Customers');
  var data = sheet.getDataRange().getValues();
  sheet.getRange('I1').copyTo(sheet.getRange('J1'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  sheet.getRange('J1').setValue('Folder');
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    var folder = customerFolder_(data[i][0]);
    sheet.getRange(i + 1, 10).setFormula('=HYPERLINK("' + folder.getUrl() + '","Open folder")');
    count++;
  }
  toast_(count + ' customer folder(s) ready.');
}

function tidyDrive() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = ss.getSheetByName('Invoice Log');
  var data = log.getDataRange().getValues();
  var tz = ss.getSpreadsheetTimeZone();
  var byDoc = {};
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] !== '') {
      byDoc[String(data[i][1])] = {
        row: i + 1, customer: data[i][2], project: data[i][3], milestone: data[i][4], date: data[i][8]
      };
    }
  }
  var groups = {};
  var files = rootFolder_().getFiles();
  while (files.hasNext()) {
    var f = files.next();
    var m = f.getName().match(/Invoice (\d+) /);
    if (m) {
      if (!groups[m[1]]) groups[m[1]] = [];
      groups[m[1]].push(f);
    }
  }
  var moved = 0;
  var trashed = 0;
  Object.keys(groups).forEach(function (doc) {
    var info = byDoc[doc];
    if (!info) return;
    var list = groups[doc];
    list.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
    for (var j = 1; j < list.length; j++) {
      list[j].setTrashed(true);
      trashed++;
    }
    var keep = list[0];
    var invDate = (info.date instanceof Date) ? info.date : new Date();
    keep.moveTo(customerFolder_(info.customer));
    keep.setName(pdfName_(doc, info.project, info.milestone, invDate, tz));
    log.getRange(info.row, 10).setFormula('=HYPERLINK("' + keep.getUrl() + '","Invoice ' + doc + '")');
    moved++;
  });
  toast_(moved + ' PDF(s) moved and renamed, ' + trashed + ' duplicate(s) moved to trash.');
}

function protectSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var plan = {
    'Invoice Log': [['A1:M1', 'header'], ['B2:B200', 'invoice numbers'], ['I2:J200', 'invoiced date and file link'], ['L2:L200', 'status formulas']],
    'Projects': [['A1:I1', 'header'], ['G2:I100', 'calculated columns']],
    'Customers': [['A1:J1', 'header'], ['J2:J200', 'folder links']],
    'Settings': [['A1:C1', 'header']]
  };
  Object.keys(plan).forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) {
      var d = p.getDescription();
      if (d.indexOf(APP_NAME) === 0 || d.indexOf(OLD_APP_NAME) === 0) p.remove();
    });
    plan[name].forEach(function (item) {
      var p = sheet.getRange(item[0]).protect();
      p.setDescription(APP_NAME + ': ' + item[1]);
      p.setWarningOnly(true);
    });
  });
  toast_('Protection added. Editing those cells now shows a warning first.');
}
