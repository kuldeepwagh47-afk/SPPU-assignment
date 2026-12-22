// Replace with your Google Drive Folder ID
const FOLDER_ID = 'YOUR_DRIVE_FOLDER_ID_HERE';

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. STUDENT REGISTRATION
    if (data.action === 'register') {
      const sheet = ss.getSheetByName('Students');
      const rows = sheet.getDataRange().getValues();
      const rollNo = String(data.rollNo).trim().toUpperCase();

      // Check if Roll No already exists
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][2]).trim().toUpperCase() === rollNo) {
          return jsonResponse({
            status: 'exists',
            message: 'Roll number already registered! Logged you in.',
            student: {
              name: rows[i][1],
              rollNo: rows[i][2],
              email: rows[i][3],
              division: rows[i][5]
            }
          });
        }
      }

      // Save new student
      sheet.appendRow([
        new Date(),
        data.name,
        rollNo,
        data.email,
        data.mobile,
        data.division
      ]);

      return jsonResponse({
        status: 'success',
        message: 'Registration successful! Upload tab is now unlocked.',
        student: {
          name: data.name,
          rollNo: rollNo,
          email: data.email,
          division: data.division
        }
      });
    }

    // 2. ASSIGNMENT FILE UPLOAD
    if (data.action === 'upload') {
      const folder = DriveApp.getFolderById(FOLDER_ID);
      const decoded = Utilities.base64Decode(data.fileData);
      const cleanName = `${data.rollNo}_${data.subject}_${data.fileName}`.replace(/\s+/g, '_');
      const blob = Utilities.newBlob(decoded, data.mimeType, cleanName);
      const file = folder.createFile(blob);

      const subSheet = ss.getSheetByName('Submissions');
      subSheet.appendRow([
        new Date(),
        data.rollNo,
        data.studentName,
        data.subject,
        data.title,
        cleanName,
        file.getUrl()
      ]);

      return jsonResponse({
        status: 'success',
        message: 'Assignment uploaded successfully!',
        fileUrl: file.getUrl()
      });
    }

    return jsonResponse({ status: 'error', message: 'Invalid action' });

  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}