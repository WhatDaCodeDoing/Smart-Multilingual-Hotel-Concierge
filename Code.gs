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
  ACTIVITY_SHEET: "ImageActivity",
  OWNER_SHEET: "ImageOwners"
};


// ตรวจสอบชีตและโฟลเดอร์ทั้งหมด
function testImageSystemConnection() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();

 const requiredSheets = [
  IMAGE_SYSTEM_CONFIG.PLACE_SHEET,
  IMAGE_SYSTEM_CONFIG.IMAGE_SHEET,
  IMAGE_SYSTEM_CONFIG.REPORT_SHEET,
  IMAGE_SYSTEM_CONFIG.ACTIVITY_SHEET,
  IMAGE_SYSTEM_CONFIG.OWNER_SHEET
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


// ==========================================
// IMAGE SYSTEM - STEP 2
// IMAGE DATABASE FUNCTIONS
// ==========================================

// ตรวจสอบว่ามีชีตสำหรับระบบภาพครบหรือไม่
function getImageSystemSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const imageSheet = ss.getSheetByName(IMAGE_SYSTEM_CONFIG.IMAGE_SHEET);
  const reportSheet = ss.getSheetByName(IMAGE_SYSTEM_CONFIG.REPORT_SHEET);
  const activitySheet = ss.getSheetByName(IMAGE_SYSTEM_CONFIG.ACTIVITY_SHEET);
  const ownerSheet = ss.getSheetByName(IMAGE_SYSTEM_CONFIG.OWNER_SHEET);

  if (!imageSheet || !reportSheet || !activitySheet || !ownerSheet) {
    throw new Error("ไม่พบชีตสำหรับระบบภาพ กรุณาตรวจสอบชื่อแท็บ");
  }

  return {
    images: imageSheet,
    reports: reportSheet,
    activities: activitySheet,
    owners: ownerSheet
  };
}


// ดึงเฉพาะภาพที่ได้รับอนุญาตให้เผยแพร่
function getPlaceImages(placeId) {

  if (!placeId) {
    throw new Error("กรุณาระบุ Place ID");
  }

  const sheets = getImageSystemSheets();
  const sheet = sheets.images;

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const data = sheet
    .getRange(2, 1, lastRow - 1, 8)
    .getDisplayValues();

  return data
    .filter(row =>
      String(row[1]).trim() === String(placeId).trim() &&
      String(row[4]).trim().toUpperCase() === "APPROVED"
    )
    .map(row => ({
      imageId: row[0],
      placeId: row[1],
      imageUrl: row[2],
      imageType: row[3],
      status: row[4],
      caption: row[6],
      uploadedAt: row[7]
    }));
}


// ทดสอบโครงสร้างระบบภาพ
function testImageDatabase() {

  const sheets = getImageSystemSheets();

  Logger.log("Image sheet: " + sheets.images.getName());
  Logger.log("Report sheet: " + sheets.reports.getName());
  Logger.log("Activity sheet: " + sheets.activities.getName());

  Logger.log("Image database connection successful!");
}


// ==========================================
// IMAGE SYSTEM - STEP 3
// ADMIN IMAGE UPLOAD
// ==========================================

function uploadAdminImage_(placeId, base64Data, mimeType, fileName, caption) {

  if (!placeId || !base64Data || !mimeType || !fileName) {
    throw new Error("ข้อมูลรูปภาพไม่ครบ");
  }

  const allowedTypes = [
    "image/jpeg",
    "image/png",
    "image/webp"
  ];

  if (!allowedTypes.includes(mimeType)) {
    throw new Error("รองรับเฉพาะ JPG, PNG และ WEBP");
  }

  const bytes = Utilities.base64Decode(base64Data);

  if (bytes.length > 5 * 1024 * 1024) {
    throw new Error("รูปภาพต้องมีขนาดไม่เกิน 5 MB");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const placeSheet = ss.getSheetByName("ชีต1");
  const imageSheet = ss.getSheetByName("PlaceImages");

  if (!placeSheet || !imageSheet) {
    throw new Error("ไม่พบชีตข้อมูลสถานที่หรือ PlaceImages");
  }

  // ตรวจสอบว่า Place ID มีอยู่จริง
  const placeData = placeSheet.getDataRange().getDisplayValues();
  const placeExists = placeData.slice(1).some(row =>
    String(row[0]).trim() === String(placeId).trim()
  );

  if (!placeExists) {
    throw new Error("ไม่พบ Place ID นี้ในฐานข้อมูล");
  }

  // บันทึกไฟล์ลงโฟลเดอร์ ADMIN
  const folder = DriveApp.getFolderById(
    IMAGE_SYSTEM_CONFIG.ADMIN_FOLDER_ID
  );

  const extension = mimeType === "image/jpeg" ? ".jpg" :
                    mimeType === "image/png" ? ".png" : ".webp";

  const safeName = fileName.replace(/[\\/:*?"<>|]/g, "_");

  const blob = Utilities.newBlob(
    bytes,
    mimeType,
    safeName + extension
  );

  const file = folder.createFile(blob);

  // อนุญาตให้ดูไฟล์ด้วยลิงก์
  file.setSharing(
    DriveApp.Access.ANYONE_WITH_LINK,
    DriveApp.Permission.VIEW
  );

  const imageId = "IMG-" + Utilities.getUuid();

  const imageUrl =
    "https://drive.google.com/uc?export=view&id=" + file.getId();

  // บันทึกข้อมูลลง PlaceImages
  imageSheet.appendRow([
    imageId,
    placeId,
    imageUrl,
    "ADMIN",
    "APPROVED",
    "ADMIN",
    caption || "",
    new Date()
  ]);

  // บันทึกกิจกรรม
  const activitySheet = ss.getSheetByName("ImageActivity");

  activitySheet.appendRow([
    "ACT-" + Utilities.getUuid(),
    imageId,
    placeId,
    "UPLOAD",
    "Admin uploaded image",
    new Date()
  ]);

  return {
    success: true,
    imageId: imageId,
    imageUrl: imageUrl,
    message: "อัปโหลดรูปภาพสำเร็จ"
  };
}


function testAdminImageUpload_() {

  const testImageUrl = "https://www.google.com/images/branding/googlelogo/2x/googlelogo_color_272x92dp.png";

  const response = UrlFetchApp.fetch(testImageUrl);
  const blob = response.getBlob();

  const mimeType = blob.getContentType();

  if (!["image/jpeg", "image/png", "image/webp"].includes(mimeType)) {
    throw new Error("URL นี้ไม่ใช่ไฟล์ภาพ JPG, PNG หรือ WEBP");
  }

  const base64Data = Utilities.base64Encode(blob.getBytes());

  const result = uploadAdminImage_(
    "P001",
    base64Data,
    mimeType,
    "admin-test-image",
    "ภาพทดสอบระบบ ADMIN"
  );

  Logger.log(JSON.stringify(result));
}


// ==========================================
// IMAGE SYSTEM - STEP 4
// ADMIN WEB UPLOAD
// ==========================================

// ตรวจสอบรหัส ADMIN
function verifyAdminUploadPin_(pin) {
  const cache = CacheService.getScriptCache();

  if (cache.get("ADMIN_UPLOAD_LOCK")) {
    throw new Error("ลองใส่รหัสใหม่อีกครั้งใน 10 นาที");
  }

  const savedHash = PropertiesService.getScriptProperties()
    .getProperty("ADMIN_UPLOAD_PIN_HASH");

  if (!savedHash) {
    throw new Error("ยังไม่ได้ตั้งรหัส ADMIN");
  }

  const inputHash = Utilities.base64Encode(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      String(pin || ""),
      Utilities.Charset.UTF_8
    )
  );

  if (inputHash !== savedHash) {
    const attempts = Number(cache.get("ADMIN_UPLOAD_FAILS") || 0) + 1;

    if (attempts >= 5) {
      cache.put("ADMIN_UPLOAD_LOCK", "1", 600);
      cache.remove("ADMIN_UPLOAD_FAILS");
    } else {
      cache.put("ADMIN_UPLOAD_FAILS", String(attempts), 600);
    }

    throw new Error("รหัส ADMIN ไม่ถูกต้อง");
  }

  cache.remove("ADMIN_UPLOAD_FAILS");
  cache.remove("ADMIN_UPLOAD_LOCK");

  return true;
}


function uploadAdminImageFromWeb(
  placeId,
  dataUrl,
  fileName,
  caption,
  adminPin
) {
  verifyAdminUploadPin_(adminPin);

  if (!placeId || !dataUrl || !fileName) {
    throw new Error("ข้อมูลรูปภาพไม่ครบ");
  }

  const match = String(dataUrl).match(
    /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/
  );

  if (!match) {
    throw new Error("ไฟล์ต้องเป็น JPG, PNG หรือ WEBP");
  }

  const mimeType = match[1];
  const bytes = Utilities.base64Decode(match[2]);

  if (bytes.length > 5 * 1024 * 1024) {
    throw new Error("รูปภาพต้องมีขนาดไม่เกิน 5 MB");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const placeSheet = ss.getSheetByName("ชีต1");
  const imageSheet = ss.getSheetByName("PlaceImages");
  const activitySheet = ss.getSheetByName("ImageActivity");

  if (!placeSheet || !imageSheet || !activitySheet) {
    throw new Error("ไม่พบชีตที่จำเป็นสำหรับระบบภาพ");
  }

  if (imageSheet.getMaxColumns() < 9) {
    throw new Error("กรุณาเพิ่มคอลัมน์ I: CloudinaryPublicId ก่อน");
  }

  const placeData = placeSheet.getDataRange().getDisplayValues();

  const placeExists = placeData.slice(1).some(row =>
    String(row[0]).trim() === String(placeId).trim()
  );

  if (!placeExists) {
    throw new Error("ไม่พบ Place ID นี้ในฐานข้อมูล");
  }

  const extension = {
    "image/jpeg": ".jpg",
    "image/png": ".png",
    "image/webp": ".webp"
  }[mimeType];

  const safeName = String(fileName)
    .replace(/[\\/:*?"<>|]/g, "_")
    .slice(0, 100);

  const imageId = "IMG-" + Utilities.getUuid();

  const blob = Utilities.newBlob(
    bytes,
    mimeType,
    safeName + extension
  );

  // อัปโหลดขึ้น Cloudinary
  const uploaded = uploadToCloudinary_(
    blob,
    "admin_" + imageId
  );

  const lock = LockService.getScriptLock();
  let imageRowNumber = null;

  try {
    lock.waitLock(10000);

    imageSheet.appendRow([
      imageId,
      placeId,
      uploaded.imageUrl,
      "ADMIN",
      "APPROVED",
      "ADMIN",
      caption || "",
      new Date(),
      uploaded.publicId
    ]);

    imageRowNumber = imageSheet.getLastRow();

    activitySheet.appendRow([
      "ACT-" + Utilities.getUuid(),
      imageId,
      placeId,
      "UPLOAD",
      "Admin uploaded image to Cloudinary",
      new Date()
    ]);

  } catch (error) {
    // คืนข้อมูลชีตหากบันทึกไม่สำเร็จ
    if (imageRowNumber !== null) {
      imageSheet.deleteRow(imageRowNumber);
    }

    // ลบไฟล์ Cloudinary ที่เพิ่งอัปโหลด
    try {
      deleteFromCloudinary_(uploaded.publicId);
    } catch (cleanupError) {
      Logger.log(
        "Cloudinary cleanup error: " + cleanupError.message
      );
    }

    throw new Error("บันทึกข้อมูลรูปไม่สำเร็จ: " + error.message);

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }

  return {
    success: true,
    imageId: imageId,
    imageUrl: uploaded.imageUrl,
    message: "อัปโหลดรูปภาพสำเร็จ"
  };
}


function testDriveCreatePermission() {
  const folder = DriveApp.getFolderById(
    IMAGE_SYSTEM_CONFIG.ADMIN_FOLDER_ID
  );

  // ทดลองสร้างไฟล์ชั่วคราว
  const testFile = folder.createFile(
    "drive_permission_test.txt",
    "Testing Drive create permission"
  );

  Logger.log("SUCCESS - Create file: " + testFile.getName());

  // ลบไฟล์ทดสอบทิ้ง
  testFile.setTrashed(true);

  Logger.log("SUCCESS - Test file moved to trash");
}


// ==========================================
// IMAGE SYSTEM - STEP 5
// IMAGE OWNER TOKEN SYSTEM
// ==========================================

// สร้างกุญแจลับสำหรับเจ้าของรูป
function createImageOwnerToken_() {
  return Utilities.getUuid() + "-" + Utilities.getUuid();
}


// แปลงกุญแจลับเป็น Hash ก่อนจัดเก็บ
function hashImageOwnerToken_(token) {
  return Utilities.base64Encode(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      String(token),
      Utilities.Charset.UTF_8
    )
  );
}


// บันทึกสิทธิ์เจ้าของภาพ
function saveImageOwner_(imageId, token) {
  if (!imageId || !token) {
    throw new Error("ข้อมูลเจ้าของภาพไม่ครบ");
  }

  const sheets = getImageSystemSheets();
  const ownerSheet = sheets.owners;

  if (!ownerSheet) {
    throw new Error("ไม่พบชีต ImageOwners");
  }

  ownerSheet.appendRow([
    imageId,
    hashImageOwnerToken_(token),
    new Date()
  ]);

  return true;
}


// ตรวจสอบว่า Token เป็นของรูปภาพนี้จริงหรือไม่
function verifyImageOwner_(imageId, token) {
  if (!imageId || !token) {
    return false;
  }

  const sheets = getImageSystemSheets();
  const ownerSheet = sheets.owners;
  const lastRow = ownerSheet.getLastRow();

  if (lastRow < 2) {
    return false;
  }

  const records = ownerSheet
    .getRange(2, 1, lastRow - 1, 2)
    .getDisplayValues();

  const inputHash = hashImageOwnerToken_(token);

  return records.some(row =>
    String(row[0]).trim() === String(imageId).trim() &&
    row[1] === inputHash
  );
}


// ==========================================
// IMAGE SYSTEM - STEP 6
// ADMIN IMAGE DELETE
// ==========================================

function deleteImageByAdmin(imageId, adminPin) {
  // ตรวจสอบ PIN ก่อนอนุญาตให้ลบ
  verifyAdminUploadPin_(adminPin);

  if (!imageId) {
    throw new Error("ไม่พบ Image ID");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const imageSheet = ss.getSheetByName("PlaceImages");
  const activitySheet = ss.getSheetByName("ImageActivity");

  if (!imageSheet || !activitySheet) {
    throw new Error("ไม่พบชีตระบบภาพ");
  }

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const lastRow = imageSheet.getLastRow();

    if (lastRow < 2) {
      throw new Error("ไม่พบข้อมูลรูปภาพ");
    }

    const records = imageSheet
      .getRange(2, 1, lastRow - 1, 8)
      .getDisplayValues();

    const index = records.findIndex(row =>
      String(row[0]).trim() === String(imageId).trim()
    );

    if (index === -1) {
      throw new Error("ไม่พบรูปภาพนี้ในฐานข้อมูล");
    }

    const rowNumber = index + 2;
    const record = records[index];

    if (String(record[4]).toUpperCase() === "DELETED") {
      throw new Error("รูปภาพนี้ถูกลบไปแล้ว");
    }

    // ดึง Google Drive File ID จาก URL
    const match = String(record[2]).match(
      /(?:[?&]id=|\/d\/)([a-zA-Z0-9_-]+)/
    );

    if (!match) {
      throw new Error("ไม่สามารถอ่าน File ID ของรูปภาพได้");
    }

    const file = DriveApp.getFileById(match[1]);

    // ตรวจสอบว่าไฟล์อยู่ในโฟลเดอร์รูปของระบบจริง
    const parents = file.getParents();
    let trustedFolder = false;

    while (parents.hasNext()) {
      const parentId = parents.next().getId();

      if (
        parentId === IMAGE_SYSTEM_CONFIG.ADMIN_FOLDER_ID ||
        parentId === IMAGE_SYSTEM_CONFIG.GUEST_FOLDER_ID
      ) {
        trustedFolder = true;
        break;
      }
    }

    if (!trustedFolder) {
      throw new Error("ไฟล์นี้ไม่ได้อยู่ในโฟลเดอร์ภาพของระบบ");
    }

    // ซ่อนภาพจาก Gallery ก่อน
    imageSheet.getRange(rowNumber, 5).setValue("DELETED");

    try {
      // นำไฟล์จริงไปถังขยะ
      file.setTrashed(true);
    } catch (error) {
      // หากลบไฟล์ไม่สำเร็จ ให้คืนสถานะเดิม
      imageSheet.getRange(rowNumber, 5).setValue(record[4]);
      throw new Error("ไม่สามารถลบไฟล์ใน Drive ได้: " + error.message);
    }

    // บันทึกประวัติ
    activitySheet.appendRow([
      "ACT-" + Utilities.getUuid(),
      imageId,
      record[1],
      "DELETE",
      "Admin deleted image",
      new Date()
    ]);

    return {
      success: true,
      imageId: imageId,
      message: "ลบรูปภาพสำเร็จ"
    };

  } finally {
    lock.releaseLock();
  }
}


function getAllImagesForAdmin(adminPin) {
  // ตรวจสอบ PIN ก่อนดูรายการรูป
  verifyAdminUploadPin_(adminPin);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const imageSheet = ss.getSheetByName("PlaceImages");

  if (!imageSheet) {
    throw new Error("ไม่พบชีต PlaceImages");
  }

  const lastRow = imageSheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const data = imageSheet
    .getRange(2, 1, lastRow - 1, 8)
    .getDisplayValues();

  return data
    .filter(row =>
      row[0] &&
      String(row[4]).toUpperCase() !== "DELETED"
    )
    .map(row => ({
      imageId: row[0],
      placeId: row[1],
      imageUrl: row[2],
      imageType: row[3],
      status: row[4],
      uploadedBy: row[5],
      caption: row[6],
      uploadedAt: row[7]
    }));
}


// ==========================================
// IMAGE SYSTEM - STEP 7
// GUEST IMAGE UPLOAD
// ==========================================

function uploadGuestImage(
  placeId,
  dataUrl,
  fileName,
  caption,
  guestSessionId
) {
  if (!placeId || !dataUrl || !fileName || !guestSessionId) {
    throw new Error("ข้อมูลการอัปโหลดไม่ครบ");
  }

  // ตรวจสอบชนิดไฟล์
  const match = String(dataUrl).match(
    /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/
  );

  if (!match) {
    throw new Error("รองรับเฉพาะ JPG, PNG และ WEBP");
  }

  const mimeType = match[1];
  const base64Data = match[2];
  const bytes = Utilities.base64Decode(base64Data);

  if (bytes.length > 5 * 1024 * 1024) {
    throw new Error("รูปภาพต้องมีขนาดไม่เกิน 5 MB");
  }

  // ตรวจสอบ Place ID
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const placeSheet = ss.getSheetByName(
    IMAGE_SYSTEM_CONFIG.PLACE_SHEET
  );

  if (!placeSheet) {
    throw new Error("ไม่พบชีตข้อมูลสถานที่");
  }

  const placeData = placeSheet.getDataRange().getDisplayValues();

  const placeExists = placeData.slice(1).some(row =>
    String(row[0]).trim() === String(placeId).trim()
  );

  if (!placeExists) {
    throw new Error("ไม่พบสถานที่นี้ในระบบ");
  }

  // จำกัดจำนวนอัปโหลดต่อเบราว์เซอร์
  const session = String(guestSessionId);

  if (!/^[a-zA-Z0-9_-]{16,100}$/.test(session)) {
    throw new Error("รหัสเซสชันไม่ถูกต้อง");
  }

  const sessionHash = hashImageOwnerToken_(session);
  const cache = CacheService.getScriptCache();
  const cacheKey = "GUEST_UPLOAD_" + sessionHash;

  const currentCount = Number(cache.get(cacheKey) || 0);

  if (currentCount >= 8) {
    throw new Error("อัปโหลดครบ 8 ภาพแล้ว กรุณาลองใหม่ภายหลัง");
  }

  const extension = {
    "image/jpeg": ".jpg",
    "image/png": ".png",
    "image/webp": ".webp"
  }[mimeType];

  const safeName = String(fileName)
    .replace(/[\\/:*?"<>|]/g, "_")
    .slice(0, 80);

  const blob = Utilities.newBlob(
    bytes,
    mimeType,
    safeName + extension
  );

  // สร้างสำเนาภาพในโฟลเดอร์ GUEST
  const folder = DriveApp.getFolderById(
    IMAGE_SYSTEM_CONFIG.GUEST_FOLDER_ID
  );

  const file = folder.createFile(blob);

  try {
    file.setSharing(
      DriveApp.Access.ANYONE_WITH_LINK,
      DriveApp.Permission.VIEW
    );

    const imageId = "IMG-" + Utilities.getUuid();
    const ownerToken = createImageOwnerToken_();

    const imageUrl =
      "https://drive.google.com/uc?export=view&id=" +
      file.getId();

    const sheets = getImageSystemSheets();
    const lock = LockService.getScriptLock();

    try {
      lock.waitLock(10000);

      // บันทึกภาพและเจ้าของภาพ
      sheets.images.appendRow([
        imageId,
        placeId,
        imageUrl,
        "GUEST",
        "APPROVED",
        "GUEST",
        String(caption || "").slice(0, 300),
        new Date()
      ]);

      sheets.owners.appendRow([
        imageId,
        hashImageOwnerToken_(ownerToken),
        new Date()
      ]);

      sheets.activities.appendRow([
        "ACT-" + Utilities.getUuid(),
        imageId,
        placeId,
        "UPLOAD",
        "Guest uploaded image",
        new Date()
      ]);

      cache.put(cacheKey, String(currentCount + 1), 21600);

    } finally {
      lock.releaseLock();
    }

    // ส่ง Owner Token กลับเพียงครั้งเดียว
    return {
      success: true,
      imageId: imageId,
      imageUrl: imageUrl,
      ownerToken: ownerToken,
      message: "ส่งภาพสำเร็จ ขอบคุณที่แบ่งปันภาพกับเรา"
    };

  } catch (error) {
    // หากบันทึกข้อมูลไม่สำเร็จ ให้นำไฟล์ที่สร้างไปถังขยะ
    try {
      file.setTrashed(true);
    } catch (trashError) {
      Logger.log("Cleanup error: " + trashError.message);
    }

    throw new Error("อัปโหลดไม่สำเร็จ: " + error.message);
  }
}


function testCloudinaryConnection() {
  const props = PropertiesService.getScriptProperties();

  const cloudName = props.getProperty("CLOUDINARY_CLOUD_NAME");
  const apiKey = props.getProperty("CLOUDINARY_API_KEY");
  const apiSecret = props.getProperty("CLOUDINARY_API_SECRET");

  if (!cloudName || !apiKey || !apiSecret) {
    throw new Error("กรุณาตรวจสอบ Script Properties ทั้ง 3 รายการ");
  }

  const url =
    "https://api.cloudinary.com/v1_1/" +
    cloudName +
    "/resources/image?max_results=1";

  const auth = Utilities.base64Encode(
    apiKey + ":" + apiSecret
  );

  const response = UrlFetchApp.fetch(url, {
    method: "get",
    headers: {
      Authorization: "Basic " + auth
    },
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();

  if (status === 200) {
    Logger.log("SUCCESS: Cloudinary connected!");
    return "เชื่อมต่อ Cloudinary สำเร็จ 🎉";
  }

  Logger.log("HTTP Status: " + status);
  Logger.log("Response: " + response.getContentText());

  throw new Error(
    "Cloudinary connection failed: HTTP " + status
  );
}


function checkCloudinaryProperties() {
  const props = PropertiesService.getScriptProperties();

  const names = [
    "CLOUDINARY_CLOUD_NAME",
    "CLOUDINARY_API_KEY",
    "CLOUDINARY_API_SECRET"
  ];

  names.forEach(name => {
    const value = props.getProperty(name);

    Logger.log(
      name + ": " + (value ? "พบค่าแล้ว" : "ไม่พบค่า")
    );
  });
}


// ==========================================
// CLOUDINARY - IMAGE UPLOAD HELPER
// ==========================================

function uploadToCloudinary_(blob, publicId) {
  const props = PropertiesService.getScriptProperties();

  const cloudName = props.getProperty("CLOUDINARY_CLOUD_NAME");
  const apiKey = props.getProperty("CLOUDINARY_API_KEY");
  const apiSecret = props.getProperty("CLOUDINARY_API_SECRET");

  if (!cloudName || !apiKey || !apiSecret) {
    throw new Error("ข้อมูล Cloudinary ไม่ครบ");
  }

  const url =
    "https://api.cloudinary.com/v1_1/" +
    encodeURIComponent(cloudName) +
    "/image/upload";

  const auth = Utilities.base64Encode(
    apiKey + ":" + apiSecret
  );

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    headers: {
      Authorization: "Basic " + auth
    },
    payload: {
      file: blob,
      public_id: publicId
    },
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();
  const result = JSON.parse(response.getContentText());

  if (status < 200 || status >= 300 || !result.secure_url) {
    throw new Error(
      "Cloudinary Upload Error: " +
      (result.error ? result.error.message : status)
    );
  }

  return {
    imageUrl: result.secure_url,
    publicId: result.public_id
  };
}


// ==========================================
// CLOUDINARY - DELETE HELPER
// ==========================================

function deleteFromCloudinary_(publicId) {
  const props = PropertiesService.getScriptProperties();

  const cloudName = props.getProperty("CLOUDINARY_CLOUD_NAME");
  const apiKey = props.getProperty("CLOUDINARY_API_KEY");
  const apiSecret = props.getProperty("CLOUDINARY_API_SECRET");

  if (!cloudName || !apiKey || !apiSecret) {
    throw new Error("ข้อมูล Cloudinary ไม่ครบ");
  }

  const timestamp = Math.floor(Date.now() / 1000);
  
  const signature = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_1,
    "invalidate=true&public_id=" + publicId +
    "&timestamp=" + timestamp +
    apiSecret,
    Utilities.Charset.UTF_8
  ).map(byte => {
    return ("0" + ((byte + 256) % 256).toString(16)).slice(-2);
  }).join("");


  const url =
    "https://api.cloudinary.com/v1_1/" +
    encodeURIComponent(cloudName) +
    "/image/destroy";

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    payload: {
      public_id: publicId,
      timestamp: timestamp,
      api_key: apiKey,
      signature: signature,
      invalidate: "true"
    },
    muteHttpExceptions: true
  });

  const status = response.getResponseCode();
  const result = JSON.parse(response.getContentText());

  if (
    status < 200 ||
    status >= 300 ||
    (result.result !== "ok" && result.result !== "not found")
  ) {
    throw new Error(
      "Cloudinary Delete Error: " +
      (result.error ? result.error.message : response.getContentText())
    );
  }

  return true;
}
