function testConnection() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  Logger.log("Spreadsheet: " + ss.getName());

  const sheets = ss.getSheets();

  sheets.forEach(sheet => {
    Logger.log("Sheet name: " + sheet.getName());
  });
}


function getPlaces() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("ชีต1");

  // ตรวจสอบว่าพบชีตหรือไม่
  if (!sheet) {
    throw new Error('ไม่พบชีตชื่อ "ชีต1" กรุณาตรวจสอบชื่อแท็บ');
  }

  const lastRow = sheet.getLastRow();

  // กรณียังไม่มีข้อมูลสถานที่
  if (lastRow < 2) {
    Logger.log("No place data found.");
    return [];
  }

  // อ่านข้อมูล A ถึง AB (28 คอลัมน์)
  const data = sheet
    .getRange(2, 1, lastRow - 1, 28)
    .getDisplayValues();

  // แปลงข้อมูลแต่ละแถวให้เป็น Object
  const places = data
    .filter(row => String(row[0]).trim() !== "")
    .map(row => ({
      id: row[0],

      nameTh: row[1],
      nameEn: row[2],
      nameJa: row[3],

      categoryTh: row[4],
      categoryEn: row[5],
      categoryJa: row[6],

      subcategoryTh: row[7],
      subcategoryEn: row[8],
      subcategoryJa: row[9],

      address: row[10],
      distance: row[11],

      hours: {
        monday: row[12],
        tuesday: row[13],
        wednesday: row[14],
        thursday: row[15],
        friday: row[16],
        saturday: row[17],
        sunday: row[18]
      },

      mapsLink: row[19],

      descriptionTh: row[20],
      descriptionEn: row[21],
      descriptionJa: row[22],

      phone: row[23],

      priceTh: row[24],
      priceEn: row[25],
      priceJa: row[26],

      lastUpdated: row[27]
    }));

  Logger.log("Total places: " + places.length);

  // แสดงตัวอย่างข้อมูล 3 รายการแรกใน Execution log
  Logger.log(JSON.stringify(places.slice(0, 3), null, 2));

  return places;
}


function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Smart Multilingual Hotel Concierge')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function testPlaceHours() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("ชีต1");

  // เปลี่ยนเลข 2 เป็นเลขแถวของร้านที่มีปัญหา
  const rowNumber = 2;

  // อ่านคอลัมน์ M ถึง S (Monday - Sunday)
  const hours = sheet
    .getRange(rowNumber, 13, 1, 7)
    .getDisplayValues()[0];

  Logger.log("Place: " + sheet.getRange(rowNumber, 2).getDisplayValue());

  Logger.log(
    "Opening hours: " + JSON.stringify(hours)
  );
}


// ==========================================
// SMART HOTEL CONCIERGE - IMAGE SYSTEM
// STEP 1: CONFIGURATION & CONNECTION TEST
// ==========================================


const IMAGE_SYSTEM_CONFIG = {
  ADMIN_FOLDER_ID: "1fdSAw9tKGUiPHwpJrdlTCi_iFT45FKij",
  GUEST_FOLDER_ID: "16MDJjSavH28pOaE4fBVi6ANC9tF87JyI",

  PLACE_SHEET: "ชีต1",
  IMAGE_SHEET: "PlaceImages",
  REPORT_SHEET: "ImageReports",
  ACTIVITY_SHEET: "ImageActivity"
};


// ตรวจสอบชีตและโฟลเดอร์ทั้งหมด
function testImageSystemConnection() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const requiredSheets = [
    IMAGE_SYSTEM_CONFIG.PLACE_SHEET,
    IMAGE_SYSTEM_CONFIG.IMAGE_SHEET,
    IMAGE_SYSTEM_CONFIG.REPORT_SHEET,
    IMAGE_SYSTEM_CONFIG.ACTIVITY_SHEET
  ];

  const requiredFolders = [
    IMAGE_SYSTEM_CONFIG.ADMIN_FOLDER_ID,
    IMAGE_SYSTEM_CONFIG.GUEST_FOLDER_ID
  ];

  Logger.log("===== IMAGE SYSTEM CONNECTION TEST =====");
  Logger.log("Spreadsheet: " + ss.getName());

  // ตรวจสอบชีต
  requiredSheets.forEach(name => {
    const sheet = ss.getSheetByName(name);

    if (sheet) {
      Logger.log("SUCCESS - Sheet: " + name);
    } else {
      Logger.log("ERROR - Missing Sheet: " + name);
    }
  });

  // ตรวจสอบโฟลเดอร์
  requiredFolders.forEach(id => {
    try {
      const folder = DriveApp.getFolderById(id);
      Logger.log("SUCCESS - Folder: " + folder.getName());
    } catch (error) {
      Logger.log("ERROR - Folder ID: " + id);
      Logger.log(error.message);
    }
  });

  Logger.log("===== TEST COMPLETED =====");
}


function requestDrivePermission() {
  const folder = DriveApp.getFolderById(
    "1fdSAw9tKGUiPHwpJrdlTCi_iFT45FKij"
  );

  Logger.log("Drive access successful: " + folder.getName());
}
