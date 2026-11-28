const NOTIFY_EMAIL = 'w.elkady1988@gmail.com';
const SITE_URL = 'https://welqady.github.io/katb-ketab-thank-you/';

function doPost(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const data = JSON.parse(e.postData.contents);
    const timestamp = new Date().toLocaleString('ar-EG', { timeZone: 'Africa/Cairo' });
    const guestName = (data.name || '').trim();
    const guestMessage = (data.message || '').trim();

    const params = [];
    if (guestName) params.push('name=' + encodeURIComponent(guestName));
    if (guestMessage) params.push('msg=' + encodeURIComponent(guestMessage));
    const keepsakeLink = params.length ? `${SITE_URL}?${params.join('&')}` : SITE_URL;

    sheet.appendRow([
      timestamp,
      guestName,
      guestMessage,
      keepsakeLink
    ]);

    if (NOTIFY_EMAIL) {
      const subject = `إهداء جديد في كتب الكتاب من: ${guestName || 'ضيف'}`;
      const body =
        `وصل إهداء جديد على صفحة الشكر والذكريات:\n\n` +
        `الاسم: ${guestName}\n` +
        `التاريخ: ${timestamp}\n\n` +
        `الإهداء / الدعاء:\n${guestMessage}\n\n` +
        `رابط العرض والطباعة كذكرى:\n${keepsakeLink}`;

      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: subject,
        body: body
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success', keepsakeLink: keepsakeLink }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}