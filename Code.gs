/**
 * WIE MATCH — direct registration to the existing WIE spreadsheet.
 * This site is served by Apps Script and saves to a private tab in the same file.
 * First run setup(), then Deploy > New deployment > Web app.
 * Execute as: Me; Who has access: Anyone.
 * The Google spreadsheet must stay PRIVATE.
 */
const WIE_SPREADSHEET_ID = '1xIl8JaV6KqW6remGpqr-GmOfAxSzOLgtsriW3ZcuU0A';
const WIE_SHEET = 'WIE MATCH Registrations';
const WIE_COLUMNS = [
  'Submitted At', 'Full Name', 'Email', 'Major', 'Year',
  'WhatsApp (optional)', 'IEEE Member', 'WIE Match',
  'Participation Pace', 'What I Want to Learn', 'Idea (optional)',
  'Follow-up Status', 'Favorite Activities', 'Preferred Role'
];
const WIE_MATCHES = ['Creator', 'Organizer', 'Innovator', 'Connector', 'Exploring'];
const WIE_ROLE_OPTIONS = ['Media and Creative', 'Events and Programs', 'Technical Activities', 'Membership and Outreach', 'Still exploring'];
const WIE_FAVORITES = ['Design and content', 'Event activities', 'Technical learning', 'People and community', 'Still exploring'];
const WIE_PACES = ['Explorer', 'Contributor', 'Core Team'];
const WIE_IEEE = ['Yes', 'No', 'Not sure'];
const WIE_YEARS = ['First', 'Second', 'Third', 'Fourth', 'Fifth', 'Graduate', 'Other'];

function setup() {
  // Opens the exact existing spreadsheet; does not modify its old tabs.
  const spreadsheet = SpreadsheetApp.openById(WIE_SPREADSHEET_ID);
  let sheet = spreadsheet.getSheetByName(WIE_SHEET);
  if (!sheet) sheet = spreadsheet.insertSheet(WIE_SHEET);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, WIE_COLUMNS.length).setValues([WIE_COLUMNS]);
    sheet.getRange(1, 1, 1, WIE_COLUMNS.length)
      .setBackground('#794687')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, WIE_COLUMNS.length, 165);
    sheet.setColumnWidth(2, 210);
    sheet.setColumnWidth(11, 300);
  } else {
    // Never overwrite or append to an unrelated existing table.
    const firstRow = sheet.getRange(1, 1, 1, WIE_COLUMNS.length).getDisplayValues()[0];
    if (WIE_COLUMNS.some((header, i) => firstRow[i] !== header)) {
      throw new Error('Existing tab headers do not match WIE MATCH. No changes made.');
    }
  }
  const statusColumn = sheet.getRange(2, 12, Math.max(1, sheet.getMaxRows() - 1), 1);
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['New', 'Contacted', 'Coffee Chat', 'Joined', 'Not Interested'], true)
    .setAllowInvalid(false).build();
  statusColumn.setDataValidation(statusRule);
  return 'Ready: saved submissions will appear in the ' + WIE_SHEET + ' tab.';
}
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('WIE MATCH | IEEE AQU WIE')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function submitApplication(data) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) {
    throw new Error('Invalid request.');
  }
  // Honeypot for automated submissions (real users cannot see this field).
  if (data.contact_ref) return {ok: false, error: "invalid"};

  const text = (value, maxLength) =>
    String(value == null ? '' : value).trim().slice(0, maxLength);

  // Prevent formula interpretation in Google Sheets for any free-text field.
  const sheetSafe = (value, maxLength) => {
    const valueText = text(value, maxLength);
    return /^[=+\-@\t\r]/.test(valueText) ? "'" + valueText : valueText;
  };

  const fullName = text(data.fullName, 100);
  const email = text(data.email, 150).toLowerCase();
  const major = text(data.major, 100);
  const academicYear = text(data.academicYear, 20);
  const whatsapp = text(data.whatsapp, 35);
  const ieee = text(data.ieee, 20);
  const match = text(data.match, 20);
  const pace = text(data.pace, 20);
  const preferredRole = text(data.preferredRole, 50);
  const learn = text(data.learn, 200);
  const idea = text(data.idea, 500);
  const favoritesInput = Array.isArray(data.favorites) ? data.favorites : [];
  if (favoritesInput.some(value => !WIE_FAVORITES.includes(value))) {
    throw new Error('يرجى اختيار اهتمامات من الخيارات المتاحة.');
  }
  const favorites = [...new Set(favoritesInput)].join(', ');

  if (!fullName || fullName.length < 2 || !major || !academicYear) {
    throw new Error('يرجى تعبئة الحقول الأساسية.');
  }
  if (!/^[A-Za-z0-9][^\s@]*@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('يرجى إدخال بريد إلكتروني صحيح.');
  }
  if (!WIE_YEARS.includes(academicYear)) {
    throw new Error('يرجى اختيار السنة الدراسية.');
  }
  if (!WIE_IEEE.includes(ieee)) {
    throw new Error('يرجى اختيار حالة عضوية IEEE.');
  }
  if (!WIE_MATCHES.includes(match)) {
    throw new Error('يرجى إكمال تجربة WIE MATCH أولاً.');
  }
  if (!WIE_ROLE_OPTIONS.includes(preferredRole)) {
    throw new Error('يرجى اختيار الفريق الذي تحبين الانضمام إليه.');
  }
  if (!WIE_PACES.includes(pace)) {
    throw new Error('يرجى اختيار مستوى المشاركة.');
  }
  if (whatsapp && !/^[+\d()\-\s]{6,35}$/.test(whatsapp)) {
    throw new Error('يرجى مراجعة رقم التواصل، أو تركه فارغاً.');
  }
  if (data.consent !== true) {
    throw new Error('يرجى الموافقة على استخدام بيانات التواصل لإرسال الطلب.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.openById(WIE_SPREADSHEET_ID).getSheetByName(WIE_SHEET);
    if (!sheet) throw new Error('WIE MATCH Registrations tab not found. Run setup first.');

    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const registeredEmails = sheet.getRange(2, 3, lastRow - 1, 1)
        .getDisplayValues().flat();
      if (registeredEmails.some(item => String(item).trim().toLowerCase() === email)) {
        return {ok: false, duplicate: true};
      }
    }

    sheet.appendRow([
      new Date(),
      sheetSafe(fullName, 100),
      sheetSafe(email, 150),
      sheetSafe(major, 100),
      academicYear,
      sheetSafe(whatsapp, 35),
      ieee,
      match,
      pace,
      sheetSafe(learn, 200),
      sheetSafe(idea, 500),
      'New',
      sheetSafe(favorites, 500),
      preferredRole
    ]);
    SpreadsheetApp.flush();
    return {ok: true};
  } finally {
    lock.releaseLock();
  }
}
