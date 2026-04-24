/**
 * =========================================================================
 * Sales Activity App - Backend (Google Apps Script)
 * =========================================================================
 * ID ของ Spreadsheet: 1xt5ynrfls3FsNDXtqRyGDZ1LyNe2K_zXDFy2gqfjxRI
 *
 * 📝 CHANGELOG:
 * - ลายเซ็น: เก็บเป็นไฟล์ PNG จริงใน Drive + URL ลงชีต 'Signatures'
 * - Chain notification 3 คน:
 *     1) Manager เซ็น → แจ้ง MD
 *     2) MD เซ็น → แจ้ง Receiver + auto ส่ง PDF
 *     3) Receiver รับ PDF + แนบลายเซ็น
 * - หลังส่ง PDF สำเร็จ → ลบไฟล์ลายเซ็น + แถวในชีต (เริ่มใหม่รอบถัดไป)
 */

const SPREADSHEET_ID = '1xt5ynrfls3FsNDXtqRyGDZ1LyNe2K_zXDFy2gqfjxRI';
const SHEET_DATA = 'Sales Activity App';
const SHEET_SETTINGS = 'Settings';
const SHEET_SIGNATURES = 'Signatures';
const FOLDER_NAME = 'SalesApp_Photos';
const SIGNATURE_SUBFOLDER = 'Signatures';

// 📧 Chain ของผู้ลงนาม (1 → 2 → 3)
const SIGNERS = {
  mgr: { name: 'Manager', email: 'natthakan-pha@rmutp.ac.th', order: 1 },
  md:  { name: 'MD',      email: 'natthakan8694@gmail.com',    order: 2 }
};
const PDF_RECIPIENT = { name: 'Receiver', email: 'sunnyeiei139@gmail.com', order: 3 };

/**
 * 1. doGet → serve HTML
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Sales Activity Check-in')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

/**
 * 2. Setup
 */
function setup() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  let dataSheet = ss.getSheetByName(SHEET_DATA);
  if (!dataSheet) {
    dataSheet = ss.insertSheet(SHEET_DATA);
    const headers = [
      'Date', 'Salesperson', 'Position', 'IN/OUT', 'Activity Type',
      'Customer Type', 'Company Name', 'Contact Name',
      'Project Name', 'Work Details', 'Photo URL', 'Distance (KM)',
      'Toll Fee', 'Total Amount', 'Timestamp'
    ];
    dataSheet.appendRow(headers);
    dataSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e2e8f0');
    dataSheet.setFrozenRows(1);
  }

  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
    settingsSheet.appendRow(['Setting Name', 'Value']);
    settingsSheet.appendRow(['GasRate', 5]);
    settingsSheet.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#e2e8f0');
  }

  let sigSheet = ss.getSheetByName(SHEET_SIGNATURES);
  if (!sigSheet) {
    sigSheet = ss.insertSheet(SHEET_SIGNATURES);
    sigSheet.appendRow(['Key', 'URL', 'SignerName', 'SignerEmail', 'Timestamp']);
    sigSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#e2e8f0');
    sigSheet.setColumnWidth(2, 350);
    sigSheet.setFrozenRows(1);
  }

  getOrCreateMainFolder();
  getOrCreateSignatureFolder();
}

/**
 * Helper: โฟลเดอร์หลัก
 */
function getOrCreateMainFolder() {
  let folders = DriveApp.getFoldersByName(FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  let folder = DriveApp.createFolder(FOLDER_NAME);
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return folder;
}

/**
 * Helper: โฟลเดอร์ย่อยลายเซ็น
 */
function getOrCreateSignatureFolder() {
  const main = getOrCreateMainFolder();
  const subs = main.getFoldersByName(SIGNATURE_SUBFOLDER);
  if (subs.hasNext()) return subs.next();
  const sub = main.createFolder(SIGNATURE_SUBFOLDER);
  sub.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return sub;
}

/**
 * 3. saveActivity
 */
function saveActivity(formData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_DATA);

    let photoUrl = formData.existingPhotoUrl || "";
    if (formData.photoData && formData.photoMimeType) {
      try {
        photoUrl = uploadFileToDrive(formData.photoData, formData.photoMimeType, formData.photoName, "Activity_");
      } catch (driveErr) {
        Logger.log('⚠️ Upload photo failed: ' + driveErr.message);
        photoUrl = "";
      }
    }

    const rowData = [
      formData.date, formData.salesperson, formData.position || '',
      formData.inOut, formData.activityType, formData.customerType,
      formData.companyName, formData.contactName, formData.projectName,
      formData.workDetails, photoUrl, formData.distance,
      formData.tollFee, formData.totalAmount, new Date()
    ];

    if (formData.rowId) {
      sheet.getRange(parseInt(formData.rowId), 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }
    return { status: 'success' };
  } catch (error) {
    throw new Error('Save Error: ' + error.message);
  }
}

/**
 * 4. getActivities
 */
function getActivities() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_DATA);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  return data.slice(1).map((row, index) => ({
    rowId: index + 2,
    date: row[0] instanceof Date ? Utilities.formatDate(row[0], Session.getScriptTimeZone(), 'yyyy-MM-dd') : row[0],
    salesperson: row[1],
    position: row[2],
    inOut: row[3],
    activityType: row[4],
    customerType: row[5],
    companyName: row[6],
    contactName: row[7],
    projectName: row[8],
    workDetails: row[9],
    photoUrl: row[10],
    distance: row[11],
    tollFee: row[12],
    totalAmount: row[13]
  })).reverse();
}

/**
 * 5. Upload ไฟล์ทั่วไป (รูปกิจกรรม)
 */
function uploadFileToDrive(base64Data, mimeType, fileName, prefix) {
  const mainFolder = getOrCreateMainFolder();
  const dateStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM");
  let subFolders = mainFolder.getFoldersByName(dateStr);
  let targetFolder = subFolders.hasNext() ? subFolders.next() : mainFolder.createFolder(dateStr);
  const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType, prefix + fileName);
  const file = targetFolder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

/**
 * 6. getGasRate
 */
function getGasRate(inputDate) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let targetDate = new Date();
    if (inputDate) targetDate = new Date(inputDate);
    const targetMonth = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'MMMM');
    const settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
    if (settingsSheet) {
      const data = settingsSheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        const monthInSetting = String(data[i][0]).trim();
        if (monthInSetting.toLowerCase() === targetMonth.toLowerCase()) {
          return parseFloat(data[i][1]) || 5;
        }
      }
    }
  } catch (e) {
    console.error('Error in getGasRate: ' + e.message);
  }
  return 0;
}

/**
 * 7. loadApprovalData
 */
function loadApprovalData(monthVal, yearVal) {
  try {
    const result = {};
    const sampleDate = new Date(parseInt(yearVal), parseInt(monthVal) - 1, 15);
    const dateStr = Utilities.formatDate(sampleDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    result.gasRate = getGasRate(dateStr);
    result.signatures = getSignaturesFromDrive(yearVal, monthVal);
    return result;
  } catch (e) {
    return { gasRate: 0, signatures: { mgr: null, md: null } };
  }
}

/**
 * 8. getUserProfile
 */
function getUserProfile() {
  try {
    const email = Session.getActiveUser().getEmail() || '';
    const name = email ? email.split('@')[0] : 'User';
    return { email: email, name: name };
  } catch (e) {
    return { email: '', name: 'U' };
  }
}

/* ========================================================================
 * 🆕 ระบบเซ็น Chain 3 คน — PNG ใน Drive + URL ในชีต
 * ========================================================================
 */

/**
 * 9. บันทึกลายเซ็นเป็น PNG ใน Drive + URL ลงชีต
 */
function saveSignatureToDrive(base64Data, type, year, month) {
  try {
    const signer = SIGNERS[type];
    if (!signer) throw new Error('ประเภทผู้ลงนามไม่ถูกต้อง: ' + type);

    const monthPadded = String(month).padStart(2, '0');
    const key = year + '_' + monthPadded + '_' + type;
    const fileName = 'Signature_' + type + '_' + year + '_' + monthPadded + '.png';

    // 1) อัปโหลด PNG ไป Drive (ลบไฟล์เก่าชื่อเดียวกัน)
    const sigFolder = getOrCreateSignatureFolder();
    const existingFiles = sigFolder.getFilesByName(fileName);
    while (existingFiles.hasNext()) existingFiles.next().setTrashed(true);

    const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/png', fileName);
    const file = sigFolder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileUrl = file.getUrl();

    // 2) บันทึก URL ลงชีต
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(SHEET_SIGNATURES);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_SIGNATURES);
      sheet.appendRow(['Key', 'URL', 'SignerName', 'SignerEmail', 'Timestamp']);
      sheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#e2e8f0');
      sheet.setColumnWidth(2, 350);
    }

    const data = sheet.getDataRange().getValues();
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === key) { rowIndex = i + 1; break; }
    }
    const row = [key, fileUrl, signer.name, signer.email, new Date()];
    if (rowIndex > 0) sheet.getRange(rowIndex, 1, 1, row.length).setValues([row]);
    else sheet.appendRow(row);

    // 🆕 ถ้า Manager เซ็นใหม่ → ลบแถว md ของรอบเดียวกัน เริ่มรอบใหม่ให้ MD เซ็นใหม่
    if (type === 'mgr') {
      const otherKey = year + '_' + monthPadded + '_md';
      const freshForReset = sheet.getDataRange().getValues();
      for (let i = freshForReset.length - 1; i >= 1; i--) {
        if (String(freshForReset[i][0]) === otherKey) {
          sheet.deleteRow(i + 1);
        }
      }
    }

    // 3) เช็คว่าอีกคนเซ็นครบหรือยัง
    const otherType = type === 'mgr' ? 'md' : 'mgr';
    const otherKey = year + '_' + monthPadded + '_' + otherType;
    const freshData = sheet.getDataRange().getValues();
    let otherSigned = false;
    for (let i = 1; i < freshData.length; i++) {
      if (String(freshData[i][0]) === otherKey && freshData[i][1]) { otherSigned = true; break; }
    }

    return {
      status: 'success',
      type: type,
      signerName: signer.name,
      url: fileUrl,
      bothSigned: otherSigned,
      isFirstSigner: !otherSigned,
      nextSigner: !otherSigned ? SIGNERS[otherType] : null
    };
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

/**
 * 10. ดึงลายเซ็นทั้ง 2 คน
 */
function getSignaturesFromDrive(year, month) {
  const result = { mgr: null, md: null, mgrSignerName: '', mdSignerName: '', mgrUrl: '', mdUrl: '' };
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_SIGNATURES);
    if (!sheet) return result;

    const monthPadded = String(month).padStart(2, '0');
    const mgrKey = year + '_' + monthPadded + '_mgr';
    const mdKey  = year + '_' + monthPadded + '_md';

    const data = sheet.getDataRange().getValues();
    let mgrUrl = '', mdUrl = '';
    for (let i = 1; i < data.length; i++) {
      const key = String(data[i][0]);
      if (key === mgrKey) { mgrUrl = data[i][1]; result.mgrSignerName = data[i][2] || ''; }
      else if (key === mdKey) { mdUrl = data[i][1]; result.mdSignerName = data[i][2] || ''; }
    }
    result.mgrUrl = mgrUrl;
    result.mdUrl = mdUrl;

    const sigFolder = getOrCreateSignatureFolder();
    const fetchDataUrl = function (prefix) {
      try {
        const fileName = 'Signature_' + prefix + '_' + year + '_' + monthPadded + '.png';
        const files = sigFolder.getFilesByName(fileName);
        if (files.hasNext()) {
          const f = files.next();
          return 'data:image/png;base64,' + Utilities.base64Encode(f.getBlob().getBytes());
        }
      } catch (err) {
        Logger.log('fetchDataUrl: ' + err.message);
      }
      return null;
    };

    if (mgrUrl) result.mgr = fetchDataUrl('mgr');
    if (mdUrl)  result.md  = fetchDataUrl('md');

    return result;
  } catch (e) {
    console.error('getSignaturesFromDrive: ' + e.message);
    return result;
  }
}

/**
 * 11. ส่งเมลแจ้งคนถัดไป (ใช้กับ Chain: 1→2 และ 2→3)
 * @param {string} toEmail  - อีเมลผู้รับ
 * @param {string} toRole   - 'md' หรือ 'receiver'
 * @param {string} fromName - ชื่อคนก่อนหน้า
 */
function notifyNextSigner(toEmail, toRole, fromName, month, year) {
  try {
    const monthThai = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
    const monthName = monthThai[parseInt(month) - 1];
    const yearBE = parseInt(year) + 543;

    let appUrl = '';
    try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

    let subject, roleText, bodyText, buttonText;
    if (toRole === 'md') {
      subject = '📝 [1/2] กรุณาลงลายมือชื่ออนุมัติ - ' + monthName + ' ' + yearBE;
      roleText = 'MD (กรรมการผู้จัดการ)';
      bodyText = '<p><strong>' + fromName + '</strong> ได้ลงลายมือชื่อเรียบร้อยแล้ว ✅</p>' +
                 '<p>ท่านในฐานะ <strong>' + roleText + '</strong> กรุณาเข้าระบบเพื่อลงลายมือชื่อต่อ</p>';
      buttonText = '🖊️ เปิดระบบลงนาม';
    } else if (toRole === 'receiver') {
      subject = '✅ [แจ้งเตือน] ใบเบิกค่าเดินทางลงนามครบแล้ว - ' + monthName + ' ' + yearBE;
      roleText = 'ผู้รับเอกสาร';
      bodyText = '<p><strong>' + fromName + '</strong> ได้ลงลายมือชื่อเป็นคนสุดท้ายเรียบร้อยแล้ว ✅</p>' +
                 '<p>ระบบจะส่งไฟล์ PDF ใบเบิกค่าเดินทาง (อนุมัติครบ 2 ลายเซ็น) ไปยังอีเมลของท่านในอีกสักครู่</p>' +
                 '<p style="color: #64748b; font-size: 13px;">หากไม่ได้รับ PDF ภายใน 5 นาที กรุณาแจ้งผู้ดูแลระบบ</p>';
      buttonText = '📂 เข้าระบบดูรายละเอียด';
    } else {
      return { status: 'error', message: 'toRole ไม่ถูกต้อง' };
    }

    const htmlBody =
      '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; color: #333;">' +
        '<div style="background: linear-gradient(135deg, #2563eb, #1e40af); color: white; padding: 20px; border-radius: 12px 12px 0 0;">' +
          '<h2 style="margin: 0;">' + (toRole === 'md' ? '📝 ขอเรียนเชิญลงลายมือชื่อ' : '✅ ลงนามเสร็จสมบูรณ์') + '</h2>' +
        '</div>' +
        '<div style="background: #f8fafc; padding: 25px; border-radius: 0 0 12px 12px; border: 1px solid #e2e8f0;">' +
          bodyText +
          (appUrl ?
            '<p style="text-align: center; margin: 30px 0;">' +
              '<a href="' + appUrl + '" style="background: #2563eb; color: white; padding: 14px 35px; text-decoration: none; border-radius: 8px; display: inline-block; font-weight: bold;">' +
                buttonText +
              '</a>' +
            '</p>' : ''
          ) +
          '<p style="background: #eff6ff; padding: 12px; border-radius: 6px; border-left: 4px solid #2563eb;">' +
            '📅 รอบการอนุมัติ: <strong>' + monthName + ' ' + yearBE + '</strong>' +
          '</p>' +
        '</div>' +
        '<p style="text-align: center; color: #94a3b8; font-size: 12px; margin-top: 15px;">' +
          'Sales Activity App - ระบบใบเบิกค่าเดินทาง' +
        '</p>' +
      '</div>';

    MailApp.sendEmail({ to: toEmail, subject: subject, htmlBody: htmlBody });
    return { status: 'success' };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

/**
 * 12. 🆕 ปิดรอบลายเซ็น — ลบแถวในชีต Signatures (เก็บไฟล์ PNG ใน Drive ไว้เป็น record)
 * เรียกหลังส่ง PDF สำเร็จ เพื่อให้รอบใหม่เริ่มได้
 * @param {string|number} year
 * @param {string|number} month
 * @returns {object} { status, deletedRows, errors }
 */
function clearSignatures(year, month) {
  const result = { deletedRows: 0, errors: [] };
  try {
    const monthPadded = String(month).padStart(2, '0');
    const mgrKey = year + '_' + monthPadded + '_mgr';
    const mdKey  = year + '_' + monthPadded + '_md';

    // ลบเฉพาะแถวในชีต Signatures — ไม่ลบไฟล์ PNG ใน Drive
    try {
      const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
      const sheet = ss.getSheetByName(SHEET_SIGNATURES);
      if (sheet) {
        const data = sheet.getDataRange().getValues();
        // ลบจากล่างขึ้นบน กัน index เลื่อน
        for (let i = data.length - 1; i >= 1; i--) {
          const key = String(data[i][0]);
          if (key === mgrKey || key === mdKey) {
            sheet.deleteRow(i + 1);
            result.deletedRows++;
          }
        }
      }
    } catch (e) {
      result.errors.push('Delete rows: ' + e.message);
    }

    result.status = 'success';
    Logger.log('🔄 Closed round ' + year + '-' + monthPadded + ': rows=' + result.deletedRows + ' (PNG files kept in Drive)');
    return result;
  } catch (e) {
    return { status: 'error', message: e.message };
  }
}

/* ========================================================================
 * อีเมล PDF
 * ========================================================================
 */

/**
 * 13. ส่งอีเมล PDF อนุมัติ + auto-delete signatures
 */
function sendApprovalPdfEmail(htmlContent, month, year, summaryText, totalAmount) {
  try {
    const monthThai = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
    const monthName = monthThai[parseInt(month) - 1];
    const yearBE = parseInt(year) + 543;

    const blob = Utilities.newBlob(htmlContent, 'text/html', 'ใบเบิกค่าเดินทาง_' + monthName + '_' + yearBE + '.html');
    const pdfBlob = blob.getAs('application/pdf').setName('ใบเบิกค่าเดินทาง_' + monthName + '_' + yearBE + '.pdf');

    const subject = '📑 ใบเบิกค่าเดินทางรอบ ' + monthName + ' ' + yearBE + ' (อนุมัติแล้ว)';
    const htmlBody = '<html><body style="font-family: sans-serif; color: #333;">' +
      '<h2 style="color: #1e40af;">📑 ใบเบิกค่าเดินทาง (อนุมัติแล้ว)</h2>' +
      '<p>ประจำรอบบิล: <b>' + monthName + ' ' + yearBE + '</b></p>' +
      '<div style="background: #f8fafc; border: 1px solid #e2e8f0; padding: 15px; border-radius: 8px; margin: 15px 0;">' +
      '<p style="margin-top: 0; font-weight: bold;">สรุปยอดเบิกรายบุคคล:</p>' +
      '<pre style="font-family: inherit; font-size: 14px;">' + summaryText + '</pre>' +
      '<p style="margin-bottom: 0; font-size: 16px; color: #1e40af;"><b>ยอดรวมทั้งสิ้น: ' + totalAmount.toLocaleString('en-US', { minimumFractionDigits: 2 }) + ' บาท</b></p>' +
      '</div>' +
      '</body></html>';

    MailApp.sendEmail({
      to: PDF_RECIPIENT.email,
      subject: subject,
      htmlBody: htmlBody,
      attachments: [pdfBlob]
    });

    // 🆕 หลังส่ง PDF สำเร็จ → ปิดรอบ (ลบแถวในชีต แต่เก็บไฟล์ PNG ใน Drive ไว้)
    let cleared = null;
    try {
      cleared = clearSignatures(year, month);
    } catch (clearErr) {
      Logger.log('⚠️ ส่ง PDF สำเร็จ แต่ปิดรอบไม่ได้: ' + clearErr.message);
    }

    return { status: 'success', cleared: cleared };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

/**
 * 14. [optional] แจ้งเตือนการลงนาม (เก็บไว้เผื่อ compat กับ frontend เก่า)
 */
function sendSignatureNotification(signerName, signerEmail, month, year, signDate) {
  try {
    const monthThai = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
    const monthName = monthThai[parseInt(month) - 1];
    const subject = '✅ ' + signerName + ' ลงลายเซ็นอนุมัติเสร็จแล้ว (' + monthName + ' ' + (parseInt(year) + 543) + ')';
    const htmlBody = '<html><body style="font-family: sans-serif;">' +
      '<h2>✅ แจ้งเตือนการลงลายเซ็นอนุมัติ</h2>' +
      '<p><b>' + signerName + '</b> ได้ลงลายเซ็นอนุมัติเสร็จแล้ว</p>' +
      '<p>ประจำเดือน: ' + monthName + ' ' + (parseInt(year) + 543) + '</p>' +
      '<p>วันที่ลงนาม: ' + (signDate || new Date().toISOString().split('T')[0]) + '</p>' +
      '</body></html>';
    MailApp.sendEmail(signerEmail, subject, "", { htmlBody: htmlBody });
    return { status: 'success' };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

/**
 * 15. 🧪 ทดสอบสิทธิ์ Drive
 */
function testDriveAccess() {
  try {
    const folder = getOrCreateMainFolder();
    const sigFolder = getOrCreateSignatureFolder();
    Logger.log('✅ Main folder: ' + folder.getName() + ' (' + folder.getId() + ')');
    Logger.log('✅ Signature folder: ' + sigFolder.getName() + ' (' + sigFolder.getId() + ')');
    return 'OK';
  } catch (e) {
    Logger.log('❌ ERROR: ' + e.message);
    throw e;
  }
}