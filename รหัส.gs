// รายชื่อ 7 ชีทบริษัทที่จะใช้อ่านและบันทึกข้อมูล
const COMPANY_SHEETS = [
  'BIC CORP',
  'BIC CORP-KPS',
  'BIC-BBT',
  'BIC-KPS',
  'JBF-BBT',
  'JBF-KPS',
  'PHT-RBR'
];

// ฟังก์ชันตรวจสอบช่วงเวลาปัจจุบันอัตโนมัติ
function getCurrentSession() {
  const MORNING_START = "05:00"; // ตี 5
  const MORNING_END   = "12:00"; // เที่ยง
  const EVENING_START = "13:00"; // บ่ายโมง
  const EVENING_END   = "18:00"; // 6 โมงเย็น

  const now = new Date();
  const currentTime = Utilities.formatDate(now, "GMT+7", "HH:mm");

  if (currentTime >= MORNING_START && currentTime <= MORNING_END) {
    return {
      name: "ช่วงเช้า",
      statusCol: 5, // คอลัมน์ E
      timeCol: 6,   // คอลัมน์ F
      logSheetName: "ลงทะเบียน_เช้า",
      now: now
    };
  } else if (currentTime >= EVENING_START && currentTime <= EVENING_END) {
    return {
      name: "ช่วงเย็น",
      statusCol: 7, // คอลัมน์ G
      timeCol: 8,   // คอลัมน์ H
      logSheetName: "ลงทะเบียน_เย็น",
      now: now
    };
  }
  return null;
}

// ฟังก์ชันช่วยดึงหรือสร้างชีทสรุปรายชื่อแยกตามช่วงเวลา (เช้า/เย็น)
function getOrCreateSessionLogSheet(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(["วัน-เวลา", "รหัสพนักงาน", "ชื่อ-สกุล", "บริษัท", "สถานที่"]);
  }
  return sheet;
}

function processCheckIn(userLat, userLon, empId) {
  console.log("ได้รับพิกัด: Lat=" + userLat + ", Lon=" + userLon);

  const session = getCurrentSession();
  if (!session) {
    return { 
      success: false, 
      message: "ยังไม่เปิดให้ลงทะเบียน (ช่วงเช้า 05:00-12:00 น. / ช่วงเย็น 13:00-18:00 น.)" 
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const locSheet = ss.getSheetByName('Locations');
  const locData = locSheet.getDataRange().getValues();
  
  let isWithinRange = false;
  let detectedLocation = "";

  // วนลูปเช็คพิกัด GPS
  for (let i = 1; i < locData.length; i++) {
    const targetLat = parseFloat(locData[i][1]);
    const targetLon = parseFloat(locData[i][2]);
    const radius = parseFloat(locData[i][3]);
    
    const dist = getDistance(userLat, userLon, targetLat, targetLon);
    if (dist <= radius) {
      isWithinRange = true;
      detectedLocation = locData[i][0];
      break; 
    }
  }
  
  if (!isWithinRange) {
    return { success: false, message: "อยู่นอกพื้นที่จัดงาน (ระยะ GPS ไม่ถึงบริเวณงาน)" };
  }

  const statusText = "ตรวจสอบแล้ว (" + session.name + ")";
  const formattedTime = Utilities.formatDate(session.now, "GMT+7", "dd/MM/yyyy HH:mm:ss");

  // วนลูปค้นหาและบันทึกใน 7 ชีทบริษัท
  for (let s = 0; s < COMPANY_SHEETS.length; s++) {
    const sheetName = COMPANY_SHEETS[s];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;
    
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === empId.toString().trim()) {
        // เช็คซ้ำเฉพาะช่วงเวลานั้นๆ (เช้าเช็คคอลัมน์ E / เย็นเช็คคอลัมน์ G)
        if (data[i][session.statusCol - 1] && data[i][session.statusCol - 1].toString().includes("ตรวจสอบแล้ว")) {
          return { success: false, message: "คุณลงทะเบียน" + session.name + "ไปแล้วค่ะ!" };
        }

        // 1. บันทึกลงชีทบริษัทของพนักงานคนนั้น (เช้า = E,F | เย็น = G,H)
        sheet.getRange(i + 1, session.statusCol).setValue(statusText);
        sheet.getRange(i + 1, session.timeCol).setValue(formattedTime);

        // 2. บันทึกรายชื่อแยกชีทตามช่วงเวลา (ลงทะเบียน_เช้า / ลงทะเบียน_เย็น)
        const sessionLogSheet = getOrCreateSessionLogSheet(ss, session.logSheetName);
        sessionLogSheet.appendRow([formattedTime, empId, data[i][1], sheetName, detectedLocation]);

        // 3. บันทึกลง CheckInLog รวม (ถ้ามีชีทนี้อยู่)
        const mainLog = ss.getSheetByName('CheckInLog');
        if (mainLog) {
          mainLog.appendRow([
            formattedTime, 
            empId, 
            "ลงทะเบียน" + session.name + " งานปีใหม่ 2027 สำเร็จ (" + detectedLocation + ")"
          ]);
        }

        return { 
          success: true, 
          message: "ลงทะเบียน" + session.name + "สำเร็จ! ยินดีต้อนรับสู่งานปีใหม่ 2027 🎉", 
          name: data[i][1] 
        };
      }
    }
  }
  return { success: false, message: "ไม่พบรหัสพนักงานนี้ในฐานข้อมูล" };
}

function getEmployeeName(empId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (let s = 0; s < COMPANY_SHEETS.length; s++) {
    const sheetName = COMPANY_SHEETS[s];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString().trim() === empId.toString().trim()) {
        return { 
          found: true, 
          name: data[i][1], 
          company: sheetName 
        };
      }
    }
  }
  return { found: false };
}

function getAllEmployees() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const list = [];
  for (let s = 0; s < COMPANY_SHEETS.length; s++) {
    const sheetName = COMPANY_SHEETS[s];
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] && data[i][1]) {
        list.push({
          id: data[i][0].toString().trim(),
          name: data[i][1].toString().trim(),
          company: sheetName
        });
      }
    }
  }
  return list;
}

function getDistance(lat1, lon1, lat2, lon2) {
  const R = 6371000;
  const dLat = (lat2 - lat1) * Math.PI / 180;
  const dLon = (lon2 - lon1) * Math.PI / 180;
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) * Math.sin(dLon / 2) ** 2;
  return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('ลงทะเบียนงานปีใหม่ 2027 | Anime Party')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
