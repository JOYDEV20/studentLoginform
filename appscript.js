function getSheet() {
  return SpreadsheetApp.openById("1JM3pMonJLpGL4G9SBEbxRHm1skKjnj0SPfve-S_F_os").getSheetByName("Sheet1");
}

function doPost(e) {
  if (!e || !e.parameter || !e.parameter.data) {
    return ContentService.createTextOutput("❌ No data received").setMimeType(ContentService.MimeType.TEXT);
  }

  const sheet = getSheet();
  const data = JSON.parse(e.parameter.data);
  const phone = data.phone.trim();

  const existingPhones = sheet.getRange(2, 6, sheet.getLastRow() - 1).getValues().flat();
  if (existingPhones.includes(phone)) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: "📞 This phone number is already registered."
    })).setMimeType(ContentService.MimeType.JSON);
  }

  const regId = generateRegId(data.name, data.dob, data.phone);
  const password = generatePassword(data.name, data.dob);

  sheet.appendRow([
    new Date(),
    regId,
    password,
    data.name,
    data.guardianName,
    data.phone,
    data.email,
    data.address,
    data.dob,
    data.gender,
    data.course,
    data.duration,
    data.fees,
    data.imageName,
    data.imageBase64
  ]);

  return ContentService.createTextOutput(JSON.stringify({
    status: "success",
    regId,
    password
  })).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (!e || !e.parameter) {
    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: "❌ No parameters provided"
    })).setMimeType(ContentService.MimeType.JSON);
  }

  const sheet = getSheet();

  // ✅ 1. Student login
  if ((e.parameter.regId && e.parameter.password) || (e.parameter.loginRegId && e.parameter.loginPass)) {
    const regId = (e.parameter.regId || e.parameter.loginRegId).trim();
    const password = (e.parameter.password || e.parameter.loginPass).trim();
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const sheetRegId = (row[1] || "").toString().trim();
      const sheetPassword = (row[2] || "").toString().trim();

      if (sheetRegId === regId && sheetPassword === password) {
        return ContentService.createTextOutput(JSON.stringify({
          status: "success",
          student: {
            regId: row[i][1],
            password: row[i][2],
            name: row[3],
            guardian: row[4],
            phone: row[5],
            email: row[6],
            address: row[7],
            dob:row[8],
            gender:row[9],
            course: row[10],
            duration: row[11],
            fees: row[12],
            image: row[14]
          }
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: "error",
      message: "Invalid Reg ID or Password"
    })).setMimeType(ContentService.MimeType.JSON);
  }
  // ✅ 2. Phone duplication check
  if (e.parameter.phone) {
    const phoneToCheck = e.parameter.phone.toString().replace(/\D/g, '').trim();
    const phoneValues = sheet.getRange(2, 6, sheet.getLastRow() - 1).getValues();

    for (let i = 0; i < phoneValues.length; i++) {
      const normalized = (phoneValues[i][0] || "").toString().replace(/\D/g, '').trim();
      if (normalized === phoneToCheck) {
        return ContentService.createTextOutput(JSON.stringify({
          status: "success",
          exists: true
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }

    return ContentService.createTextOutput(JSON.stringify({
      status: "success",
      exists: false
    })).setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(JSON.stringify({
    status: "error",
    message: "❌ No valid query parameters"
  })).setMimeType(ContentService.MimeType.JSON);
}

function generateRegId(name, dob, phone) {
  if (!name || !dob || !phone) return "UNKNOWN_ID";
  const namePart = name.trim().replace(/\s+/g, '').substring(0, 3).toUpperCase();
  const phonePart = phone.trim().slice(-3);
  const yearPart = dob.trim().split("-")[0];
  return `${namePart}${phonePart}${yearPart}`;
}

function generatePassword(name, dob) {
  const parts = name.toLowerCase().split(' ');
  const initials = parts.map(p => p[0]).join('');
  return initials + '@' + dob.split('-').reverse().join('');
}
