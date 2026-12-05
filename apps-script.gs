const TO_EMAIL = 'jeemedia495@gmail.com';
const CC_EMAIL = 'saravananlbtechit@gmail.com';

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Enquiries') || ss.getActiveSheet();
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['Timestamp', 'Name', 'Phone / WhatsApp', 'Business / Org', 'Service', 'Project Details']);
    }

    const data = JSON.parse(e.postData.contents);
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([
      timestamp,
      data.name || '',
      data.phone || '',
      data.business || '',
      data.service || '',
      data.brief || ''
    ]);

    const subject = 'New Website Enquiry: ' + (data.service || 'Jee Media');
    const body = [
      'New enquiry received from the Jee Media / KM Mahal website:',
      '',
      'Time (IST): ' + timestamp,
      'Name: ' + (data.name || ''),
      'Phone / WhatsApp: ' + (data.phone || ''),
      'Business / Org: ' + (data.business || ''),
      'Service: ' + (data.service || ''),
      '',
      'Project Details:',
      data.brief || ''
    ].join('\n');

    const mailOptions = { to: TO_EMAIL, subject: subject, body: body };
    if (CC_EMAIL) mailOptions.cc = CC_EMAIL;
    MailApp.sendEmail(mailOptions);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
