// Bind to a PRIVATE Google spreadsheet. Run setup once before deploying.
function setup() {
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());
}
function doPost(e) {
  try {
    const raw = e.parameter.payload;
    if (!raw || raw.length > 50000) throw new Error('Invalid submission');
    const d = JSON.parse(raw);
    if (!d.confirmed || !Array.isArray(d.entities) || !d.entities.length || !Array.isArray(d.signers) || !d.signers.length) throw new Error('Incomplete submission');
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const sh = ss.getSheetByName('Employer Account Setup') || ss.insertSheet('Employer Account Setup');
      if (!sh.getLastRow()) sh.appendRow(['Received','Company entities','Business','Payroll','Eligibility','Signers','Billing','No additional billing access','Confirmed']);
      sh.appendRow([new Date(),JSON.stringify(d.entities),JSON.stringify(d.business),JSON.stringify(d.payroll),JSON.stringify(d.eligibility),JSON.stringify(d.signers),JSON.stringify(d.billing),Boolean(d.noAdditionalBilling),true]);
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
    return HtmlService.createHtmlOutput('<h1>Thank you!</h1><p>Your employer account setup has been received by .</p>');
  } catch (err) { return HtmlService.createHtmlOutput('<h1>Submission not received</h1><p>Please contact or return to the form and try again.</p>'); }
}
