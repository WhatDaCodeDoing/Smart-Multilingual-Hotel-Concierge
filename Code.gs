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

  if (!sheet) {
    throw new Error('ไม่พบชีตชื่อ "ชีต1" กรุณาตรวจสอบชื่อแท็บ');
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No place data found.");
    return [];
  }

  // อ่านข้อมูล A ถึง AD (30 คอลัมน์)
  const data = sheet
    .getRange(2, 1, lastRow - 1, 30)
    .getDisplayValues();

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
      addressEn: row[12],
      addressJa: row[13],

      hours: {
        monday: row[14],
        tuesday: row[15],
        wednesday: row[16],
        thursday: row[17],
        friday: row[18],
        saturday: row[19],
        sunday: row[20]
      },

      mapsLink: row[21],

      descriptionTh: row[22],
      descriptionEn: row[23],
      descriptionJa: row[24],

      phone: row[25],

      priceTh: row[26],
      priceEn: row[27],
      priceJa: row[28],

      lastUpdated: row[29]
    }));

  Logger.log("Total places: " + places.length);
  Logger.log(JSON.stringify(places.slice(0, 3), null, 2));

  return places;
}


function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Smart Multilingual Hotel Concierge')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .addMetaTag(
      'google-site-verification',
      'HIakOyhontcOAr5z8Fw3qzzOnC_AmqesECkH9gDQnWc'
    );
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
// ADMIN IMAGE DELETE - DRIVE + CLOUDINARY
// ==========================================

function deleteImageByAdmin(imageId, adminPin) {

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

    // อ่านข้อมูลถึงคอลัมน์ I
    const records = imageSheet
      .getRange(2, 1, lastRow - 1, 9)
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

    const imageUrl = String(record[2]).trim();
    const cloudinaryPublicId = String(record[8]).trim();

    // ซ่อนภาพจาก Gallery ก่อน
    imageSheet.getRange(rowNumber, 5).setValue("DELETED");

    try {

      if (cloudinaryPublicId) {

        // ลบภาพจาก Cloudinary
        deleteFromCloudinary_(cloudinaryPublicId);

      } else {

        // ภาพเก่า: ลบจาก Google Drive
        const match = imageUrl.match(
          /(?:[?&]id=|\/d\/)([a-zA-Z0-9_-]+)/
        );

        if (!match) {
          throw new Error("ไม่สามารถอ่าน Google Drive File ID ได้");
        }

        const file = DriveApp.getFileById(match[1]);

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

        file.setTrashed(true);
      }

    } catch (error) {

      // คืนสถานะเดิมหากลบไฟล์ไม่สำเร็จ
      imageSheet.getRange(rowNumber, 5).setValue(record[4]);

      throw new Error(
        "ไม่สามารถลบรูปภาพได้: " + error.message
      );
    }

    // บันทึกประวัติการลบ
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

  if (!publicId) {
    throw new Error("ไม่พบ Cloudinary Public ID");
  }

  const props = PropertiesService.getScriptProperties();

  const cloudName = props.getProperty("CLOUDINARY_CLOUD_NAME");
  const apiKey = props.getProperty("CLOUDINARY_API_KEY");
  const apiSecret = props.getProperty("CLOUDINARY_API_SECRET");

  if (!cloudName || !apiKey || !apiSecret) {
    throw new Error("ข้อมูล Cloudinary ไม่ครบ");
  }

  const timestamp = String(
  Math.floor(Date.now() / 1000)
);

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
  const responseText = response.getContentText();

  let result;

  try {
    result = JSON.parse(responseText);
  } catch (error) {
    throw new Error("Cloudinary ส่งข้อมูลกลับมาไม่ถูกต้อง");
  }

  if (
  status < 200 ||
  status >= 300 ||
  (result.result !== "ok" && result.result !== "not found")
) {
  throw new Error(
    "Cloudinary Delete Error: " +
    (result.error
      ? result.error.message
      : responseText)
  );
}

  return true;
}


// ==========================================
// WEBSITE FEEDBACK SYSTEM
// STEP 1: SAVE WEBSITE FEEDBACK
// ==========================================

function saveWebsiteFeedback(data) {

  if (!data || typeof data !== "object") {
    throw new Error("ไม่พบข้อมูลแบบประเมิน");
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("WebsiteFeedback");

  if (!sheet) {
    throw new Error("ไม่พบชีต WebsiteFeedback");
  }

  // ตรวจสอบหัวตาราง
  const expectedHeaders = [
    "FeedbackID",
    "OverallRating",
    "EaseOfUse",
    "InformationQuality",
    "Comment",
    "Request",
    "Language",
    "SubmittedAt"
  ];

  const headers = sheet.getRange(1, 1, 1, 8).getDisplayValues()[0];

  if (headers.some((header, i) => header.trim() !== expectedHeaders[i])) {
    throw new Error("หัวตาราง WebsiteFeedback ไม่ตรงกับที่กำหนด");
  }

  // ตรวจสอบคะแนน 1-5
  function validateRating(value, fieldName) {
    const rating = Number(value);

    if (!Number.isInteger(rating) || rating < 1 || rating > 5) {
      throw new Error(fieldName + " ต้องเป็นคะแนน 1-5");
    }

    return rating;
  }

  const overallRating = validateRating(
    data.overallRating,
    "คะแนนความพึงพอใจ"
  );

  const easeOfUse = validateRating(
    data.easeOfUse,
    "คะแนนความง่ายในการใช้งาน"
  );

  const informationQuality = validateRating(
    data.informationQuality,
    "คะแนนคุณภาพข้อมูล"
  );

  // ตรวจสอบข้อความ
  const comment = String(data.comment || "").trim();
  const request = String(data.request || "").trim();

  if (comment.length > 1000 || request.length > 1000) {
    throw new Error("ข้อความต้องไม่เกิน 1,000 ตัวอักษร");
  }

  // ตรวจสอบภาษา
  const language = String(data.language || "").trim().toLowerCase();

  if (!["th", "en", "ja"].includes(language)) {
    throw new Error("ไม่รองรับภาษาที่เลือก");
  }

  const feedbackId = "FB-" + Utilities.getUuid();

  const lock = LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    sheet.appendRow([
      feedbackId,
      overallRating,
      easeOfUse,
      informationQuality,
      comment,
      request,
      language,
      new Date()
    ]);

  } finally {
    lock.releaseLock();
  }

  return {
    success: true,
    feedbackId: feedbackId,
    message: "บันทึกแบบประเมินเรียบร้อยแล้ว"
  };

}


function testWebsiteFeedback() {

  const result = saveWebsiteFeedback({
    overallRating: 5,
    easeOfUse: 4,
    informationQuality: 5,
    comment: "ทดสอบระบบประเมินเว็บไซต์",
    request: "ทดสอบระบบบันทึกข้อมูล",
    language: "th"
  });

  Logger.log(JSON.stringify(result));

}

// ==========================================
// CATEGORY COVER IMAGE SYSTEM
// MAIN + SUBCATEGORY
// ==========================================

// ตรวจสอบหัวตาราง CategoryImages
function getCategoryImageSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("CategoryImages");

  if (!sheet) {
    throw new Error("ไม่พบชีต CategoryImages");
  }

  const expectedHeaders = [
    "CategoryID",
    "CategoryType",
    "CategoryName",
    "Language",
    "ImageURL",
    "CloudinaryPublicId",
    "Status",
    "UpdatedAt"
  ];

  const headers = sheet.getRange(1, 1, 1, 8)
    .getDisplayValues()[0];

  if (headers.some((value, index) =>
    String(value).trim() !== expectedHeaders[index]
  )) {
    throw new Error("หัวตาราง CategoryImages ไม่ถูกต้อง");
  }

  return sheet;
}



// อ่านภาพปกหมวดหมู่
function getCategoryImages(categoryType, language) {
  const sheet = getCategoryImageSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  const type = String(categoryType || "").trim().toUpperCase();
  const lang = String(language || "all").trim().toLowerCase();

  const data = sheet.getRange(2, 1, lastRow - 1, 8)
    .getDisplayValues();

  return data
    .filter(row =>
      String(row[1]).trim().toUpperCase() === type &&
      String(row[6]).trim().toUpperCase() === "ACTIVE" &&
      (
        String(row[3]).trim().toLowerCase() === lang ||
        String(row[3]).trim().toLowerCase() === "all"
      )
    )
    .map(row => ({
      categoryId: row[0],
      categoryType: row[1],
      categoryName: row[2],
      language: row[3],
      imageUrl: row[4],
      publicId: row[5],
      status: row[6],
      updatedAt: row[7]
    }));
}


// โหลดรายการภาพปกทั้งหมดสำหรับแอดมิน
function getAdminCategoryCovers(adminPin) {
  verifyAdminUploadPin_(adminPin);

  const sheet = getCategoryImageSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 8)
    .getDisplayValues();

  return data
    .map((row, index) => ({
      rowNumber: index + 2,
      categoryId: row[0],
      categoryType: row[1],
      categoryName: row[2],
      language: row[3],
      imageUrl: row[4],
      publicId: row[5],
      status: row[6]
    }))
    .filter(item =>
      String(item.status).toUpperCase() === "ACTIVE"
    );
}


// อัปโหลดภาพปกหมวดหมู่ขึ้น Cloudinary
function uploadCategoryCoverImage(
  categoryId,
  categoryType,
  categoryName,
  language,
  dataUrl,
  fileName,
  adminPin
) {
  verifyAdminUploadPin_(adminPin);

  if (!categoryId || !categoryType ||
      !categoryName || !dataUrl || !fileName) {
    throw new Error("กรุณากรอกข้อมูลภาพปกให้ครบ");
  }

  const type = String(categoryType).trim().toUpperCase();
  const lang = String(language || "all").trim().toLowerCase();

  if (!["MAIN", "SUB"].includes(type)) {
    throw new Error("CategoryType ต้องเป็น MAIN หรือ SUB");
  }

  if (!["all", "th", "en", "ja"].includes(lang)) {
    throw new Error("Language ไม่ถูกต้อง");
  }

  const match = String(dataUrl).match(
    /^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/
  );

  if (!match) {
    throw new Error("รองรับเฉพาะ JPG, PNG และ WEBP");
  }

  const mimeType = match[1];
  const bytes = Utilities.base64Decode(match[2]);

  if (bytes.length > 5 * 1024 * 1024) {
    throw new Error("ภาพต้องมีขนาดไม่เกิน 5 MB");
  }

  const sheet = getCategoryImageSheet_();

  const safeName = String(fileName)
    .replace(/[\\/:*?"<>|]/g, "_")
    .slice(0, 100);

  const imageId = "CAT-" + Utilities.getUuid();

  const blob = Utilities.newBlob(
    bytes,
    mimeType,
    safeName
  );

  const uploaded = uploadToCloudinary_(
    blob,
    "category_" + imageId
  );

  const lock = LockService.getScriptLock();
  const changedRows = [];
  let newRowNumber = null;

  try {
    lock.waitLock(10000);

    const lastRow = sheet.getLastRow();

    if (lastRow >= 2) {
      const records = sheet
        .getRange(2, 1, lastRow - 1, 8)
        .getDisplayValues();

      records.forEach((row, index) => {
        if (
          String(row[0]).trim() === String(categoryId).trim() &&
          String(row[1]).trim().toUpperCase() === type &&
          String(row[3]).trim().toLowerCase() === lang &&
          String(row[6]).trim().toUpperCase() === "ACTIVE"
        ) {
          const rowNumber = index + 2;
          changedRows.push(rowNumber);

          sheet.getRange(rowNumber, 7).setValue("INACTIVE");
        }
      });
    }

    sheet.appendRow([
      categoryId,
      type,
      categoryName,
      lang,
      uploaded.imageUrl,
      uploaded.publicId,
      "ACTIVE",
      new Date()
    ]);

    newRowNumber = sheet.getLastRow();

    return {
      success: true,
      imageUrl: uploaded.imageUrl,
      message: "อัปโหลดภาพปกสำเร็จ"
    };

  } catch (error) {

    if (newRowNumber !== null) {
      sheet.deleteRow(newRowNumber);
    }

    changedRows.forEach(rowNumber => {
      sheet.getRange(rowNumber, 7).setValue("ACTIVE");
    });

    try {
      deleteFromCloudinary_(uploaded.publicId);
    } catch (cleanupError) {
      Logger.log(cleanupError.message);
    }

    throw new Error("บันทึกภาพปกไม่สำเร็จ: " + error.message);

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ==========================================
// DELETE CATEGORY COVER IMAGE - ADMIN
// ==========================================

function deleteCategoryCoverImage(rowNumber, adminPin) {
  verifyAdminUploadPin_(adminPin);

  const sheet = getCategoryImageSheet_();
  const row = Number(rowNumber);

  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    throw new Error("ไม่พบรายการภาพปก");
  }

  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const record = sheet.getRange(row, 1, 1, 8)
      .getDisplayValues()[0];

    if (String(record[6]).toUpperCase() !== "ACTIVE") {
      throw new Error("ภาพปกนี้ถูกปิดใช้งานแล้ว");
    }

    const publicId = String(record[5]).trim();

    // ปิดการแสดงภาพก่อน
    sheet.getRange(row, 7).setValue("INACTIVE");

    try {
      if (publicId) {
        deleteFromCloudinary_(publicId);
      }
    } catch (error) {
      // คืนสถานะหากลบไฟล์ไม่สำเร็จ
      sheet.getRange(row, 7).setValue("ACTIVE");
      throw new Error("ลบภาพจาก Cloudinary ไม่สำเร็จ: " + error.message);
    }

    return {
      success: true,
      message: "ลบภาพปกสำเร็จ"
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ==========================================
// PLACE CONTENT SYSTEM
// RICH TEXT CONTENT DATABASE
// ==========================================

// ตรวจสอบชีต PlaceContent
function getPlaceContentSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("PlaceContent");

  if (!sheet) {
    throw new Error("ไม่พบชีต PlaceContent");
  }

  const expectedHeaders = [
    "PlaceID",
    "Language",
    "Content",
    "UpdatedAt"
  ];

  const headers = sheet.getRange(1, 1, 1, 4)
    .getDisplayValues()[0];

  if (headers.some((value, index) =>
    String(value).trim() !== expectedHeaders[index]
  )) {
    throw new Error("หัวตาราง PlaceContent ไม่ถูกต้อง");
  }

  return sheet;
}


// โหลดเนื้อหาที่จัดรูปแบบแล้ว
function getPlaceContent(placeId, language) {

  if (!placeId) {
    throw new Error("กรุณาระบุ Place ID");
  }

  const lang = String(language || "").trim().toLowerCase();

  if (!["th", "en", "ja"].includes(lang)) {
    throw new Error("ภาษาไม่ถูกต้อง");
  }

  const sheet = getPlaceContentSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return "";
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 4)
    .getValues();

  const record = data.find(row =>
    String(row[0]).trim() === String(placeId).trim() &&
    String(row[1]).trim().toLowerCase() === lang
  );

  return record ? String(record[2] || "") : "";
}


// บันทึกเนื้อหาจากหน้าแอดมิน
function savePlaceContent(placeId, language, content, adminPin) {

  // ตรวจสอบ PIN ADMIN เดิม
  verifyAdminUploadPin_(adminPin);

  if (!placeId) {
    throw new Error("กรุณาระบุ Place ID");
  }

  const lang = String(language || "").trim().toLowerCase();
  const html = sanitizePlaceContentServer_(content || "");

  if (!["th", "en", "ja"].includes(lang)) {
    throw new Error("ภาษาไม่ถูกต้อง");
  }

  if (html.length > 30000) {
    throw new Error("เนื้อหาต้องมีขนาดไม่เกิน 30,000 ตัวอักษร");
  }

  // ตรวจสอบว่า Place ID มีอยู่จริง
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const placeSheet = ss.getSheetByName("ชีต1");

  if (!placeSheet) {
    throw new Error("ไม่พบชีตข้อมูลสถานที่");
  }

  const places = placeSheet.getRange(
    2, 1, Math.max(placeSheet.getLastRow() - 1, 0), 1
  ).getDisplayValues().flat();

  const exists = places.some(id =>
    String(id).trim() === String(placeId).trim()
  );

  if (!exists) {
    throw new Error("ไม่พบ Place ID นี้ในฐานข้อมูล");
  }

  const sheet = getPlaceContentSheet_();
  const lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    const lastRow = sheet.getLastRow();
    let targetRow = -1;

    if (lastRow >= 2) {
      const data = sheet.getRange(2, 1, lastRow - 1, 2)
        .getDisplayValues();

      const index = data.findIndex(row =>
        String(row[0]).trim() === String(placeId).trim() &&
        String(row[1]).trim().toLowerCase() === lang
      );

      if (index !== -1) {
        targetRow = index + 2;
      }
    }

    const values = [
      String(placeId).trim(),
      lang,
      html,
      new Date()
    ];

    if (targetRow !== -1) {
      sheet.getRange(targetRow, 1, 1, 4).setValues([values]);
    } else {
      sheet.appendRow(values);
    }

    return {
      success: true,
      message: "บันทึกเนื้อหาเรียบร้อยแล้ว"
    };

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}


// ==========================================
// SERVER-SIDE HTML SANITIZER
// ==========================================

function sanitizePlaceContentServer_(html) {

  let input = String(html || "");

  // ตัดเนื้อหาจากแท็กอันตรายทั้งชุด
  input = input.replace(
    /<(script|style|iframe|object|embed|svg|math|form|template)[^>]*>[\s\S]*?<\/\1\s*>/gi,
    ""
  );

  input = input.replace(/<!--[\s\S]*?-->/g, "");

  const allowed = [
    "p", "br", "strong", "b", "em", "i", "u",
    "h2", "h3", "ul", "ol", "li", "span",
    "div", "img"
  ];

  const voidTags = ["br", "img"];

  function escapeText(text) {
    return text.replace(/</g, "&lt;");
  }

  function cleanStyle(style) {
    const result = [];

    style.split(";").forEach(rule => {
      const parts = rule.split(":");
      if (parts.length < 2) return;

      const key = parts[0].trim().toLowerCase();
      const value = parts.slice(1).join(":").trim();

      if (
        key === "color" &&
        /^(#[0-9a-f]{3,8}|[a-z]{3,20})$/i.test(value)
      ) {
        result.push("color:" + value);
      }

      if (
        key === "font-size" &&
        /^(8|9|1[0-9]|2[0-4])(px|pt)$/.test(value)
      ) {
        result.push("font-size:" + value);
      }

      if (
        key === "text-align" &&
        /^(left|center|right|justify)$/i.test(value)
      ) {
        result.push("text-align:" + value);
      }
    });

    return result.join(";");
  }

  const tokens = input.match(
    /<\/?[a-zA-Z][^>]*>|[^<]+|</g
  ) || [];

  let output = "";

  tokens.forEach(token => {

    if (token === "<") {
      output += "&lt;";
      return;
    }

    if (!token.startsWith("<")) {
      output += escapeText(token);
      return;
    }

    const match = token.match(
      /^<\s*(\/?)\s*([a-zA-Z0-9]+)([\s\S]*?)>/
    );

    if (!match) return;

    const closing = match[1] === "/";
    const tag = match[2].toLowerCase();

    if (!allowed.includes(tag)) return;

    if (closing) {
      if (!voidTags.includes(tag)) {
        output += "</" + tag + ">";
      }
      return;
    }

    if (tag === "img") {
      const srcMatch = match[3].match(
        /\bsrc\s*=\s*["'](https:\/\/[^"']+)["']/i
      );

      if (!srcMatch) return;

      const altMatch = match[3].match(
        /\balt\s*=\s*["']([^"']*)["']/i
      );

      const src = srcMatch[1]
        .replace(/&/g, "&amp;")
        .replace(/"/g, "&quot;");

      const alt = altMatch
        ? altMatch[1].replace(/[<>"&]/g, "")
        : "";

      output += '<img src="' + src +
        '" alt="' + alt.slice(0, 200) + '">';

      return;
    }

    const styleMatch = match[3].match(
      /\bstyle\s*=\s*["']([^"']*)["']/i
    );

    const style = styleMatch
      ? cleanStyle(styleMatch[1])
      : "";

    output += "<" + tag +
      (style ? ' style="' + style + '"' : "") +
      ">";

  });

  return output;
}
