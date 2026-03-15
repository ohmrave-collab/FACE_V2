// ============================================================
//  GOOGLE APPS SCRIPT — REST API Backend (Single Row Update)
//  วิธีใช้: Deploy > New deployment > Web App (Everyone access)
// ============================================================

function doGet(e) {
  const action = e.parameter.action;
  let result;
  if (action === 'getConfig') result = getConfig();
  else if (action === 'getKnownFaces') result = getKnownFaces();
  else result = { error: 'Unknown action' };

  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ error: 'Invalid JSON' })).setMimeType(ContentService.MimeType.JSON);
  }

  const action = data.action;
  let result;

  if (action === 'registerUser') result = registerUser(data.name, data.faceDescriptor);
  else if (action === 'logAttendance') result = logAttendance(data.name, data.lat, data.lng, data.type);
  else if (action === 'saveConfig') result = saveConfig(data.lat, data.lng, data.radius);
  else result = { error: 'Unknown action' };

  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

// --- บันทึกเวลา (Attendance) แบบแถวเดียวกัน ---
function logAttendance(name, lat, lng, type) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Attendance');
  
  if (!sheet) {
    sheet = ss.insertSheet('Attendance');
    // หัวข้อ: วันที่ | ชื่อพนักงาน | เวลาเข้างาน | เวลาออกงาน | ละติจูด | ลองจิจูด | แผนที่
    sheet.appendRow(['วันที่', 'ชื่อพนักงาน', 'เวลาเข้างาน', 'เวลาออกงาน', 'ละติจูด', 'ลองจิจูด', 'แผนที่']);
    sheet.setFrozenRows(1);
  }

  const now = new Date();
  const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  const timeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss');
  const mapLink = (lat && lng) ? `https://www.google.com/maps?q=${lat},${lng}` : '';

  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;

  // ค้นหาแถวที่มี "วันที่" และ "ชื่อพนักงาน" ตรงกัน (เริ่มหาจากแถวล่างสุดขึ้นบน)
  for (let i = data.length - 1; i >= 1; i--) {
    let rowDate = "";
    if (data[i][0] instanceof Date) {
      rowDate = Utilities.formatDate(data[i][0], Session.getScriptTimeZone(), 'dd/MM/yyyy');
    } else {
      rowDate = data[i][0].toString().replace(/'/g, ""); // ลบ ' กรณีใส่ไว้กัน Sheets เพี้ยน
    }

    if (rowDate === dateStr && data[i][1] === name) {
      rowIndex = i + 1; // สพิน index เป็น 1-based
      break;
    }
  }

  if (type === 'เข้างาน') {
    if (rowIndex === -1) {
      // ไม่พบข้อมูลวันนี้ -> สร้างแถวใหม่
      sheet.appendRow(["'" + dateStr, name, timeStr, "", lat, lng, mapLink]);
      return { success: true, message: 'ลงเวลาเข้างานสำเร็จ' };
    } else {
      // พบข้อมูลแล้ว -> ตรวจสอบว่ามีการลงเวลาเข้างานไปแล้วหรือยัง
      let existingInTime = data[rowIndex - 1][2]; // คอลัมน์ C (Index 2)
      
      if (existingInTime && existingInTime !== "") {
        let formattedTime = existingInTime;
        if (existingInTime instanceof Date) {
          formattedTime = Utilities.formatDate(existingInTime, Session.getScriptTimeZone(), 'HH:mm:ss');
        }
        
        let errorMessage = "บันทึกเข้าซ้ำ โปรดตรวจสอบ\n" + 
                           "ชื่อพนักงาน: " + name + "\n" +
                           "วันที่: " + dateStr + "\n" + 
                           "เวลาที่บันทึกไว้: " + formattedTime;
                           
        return { success: false, error: errorMessage };
      } else {
        // อัปเดตเวลาเข้า
        sheet.getRange(rowIndex, 3).setValue(timeStr);
        sheet.getRange(rowIndex, 5).setValue(lat);
        sheet.getRange(rowIndex, 6).setValue(lng);
        sheet.getRange(rowIndex, 7).setValue(mapLink);
        return { success: true, message: 'ลงเวลาเข้างานสำเร็จ' };
      }
    }
  } else {
    // โหมด "ออกงาน"
    // ตรวจสอบว่ามีแถวข้อมูลของวันนี้ และมีการลงเวลาเข้างานไว้แล้วหรือไม่
    if (rowIndex === -1 || !data[rowIndex - 1][2] || data[rowIndex - 1][2] === "") {
      return { 
        success: false, 
        error: "ยังไม่ได้กดเข้างาน กรุณากดเข้างานก่อน" 
      };
    } else {
      // พบข้อมูลเข้างาน -> อัปเดตช่องเวลาออก (Column D / Index 4)
      sheet.getRange(rowIndex, 4).setValue(timeStr);
      sheet.getRange(rowIndex, 5).setValue(lat); // อัปเดตพิกัดล่าสุดตอนออก
      sheet.getRange(rowIndex, 6).setValue(lng);
      sheet.getRange(rowIndex, 7).setValue(mapLink);
      return { success: true, message: 'ลงเวลาออกจากงานสำเร็จ' };
    }
  }
}

// --- ฟังก์ชันอื่นๆ คงเดิม ---
function registerUser(name, faceDescriptor) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Users') || ss.insertSheet('Users');
  sheet.appendRow([name, JSON.stringify(faceDescriptor), new Date()]);
  return { success: true, message: 'ลงทะเบียนสำเร็จ' };
}

function getKnownFaces() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Users');
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  return data.slice(1).map(r => ({ label: r[0], descriptor: JSON.parse(r[1]) }));
}

function saveConfig(lat, lng, radius) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Config') || ss.insertSheet('Config');
  sheet.getRange('A1:B4').setValues([['Parameter', 'Value'], ['Lat', lat], ['Lng', lng], ['Radius', radius]]);
  return { success: true };
}

function getConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Config');
  if (!sheet) return { lat: 0, lng: 0, radius: 0.5 };
  const v = sheet.getRange('B2:B4').getValues();
  return { lat: parseFloat(v[0][0]), lng: parseFloat(v[1][0]), radius: parseFloat(v[2][0]) };
}