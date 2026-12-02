// ============================================================
//  Family Witness Dinner Plan - Google Apps Script Web App
//  Execute as: Me  |  Who has access: Anyone
// ============================================================

// --- ROUTER ------------------------------------------------------------------
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'all';
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var result = { status: 'ok' };

  // LockService: ล็อกเฉพาะ action ที่เขียน/สร้างชีต เพื่อกันเขียนชนกัน (การอ่านไม่ล็อก = ไม่ช้า)
  var WRITE_ACTIONS_GET = { rsvp:1, bless:1, format_budget:1, format_summary:1, format_all:1, update_summary:1, update_dashboard:1, update_summary_dashboard:1, fix_overview_time:1, rebuild_overview:1 };
  var _lock = null;

  try {
    if (WRITE_ACTIONS_GET[action]) { _lock = LockService.getScriptLock(); _lock.waitLock(20000); }
    if (action === 'ping') {
      result.message = 'connected';
    } else if (action === 'all') {
      result.expenses  = getExpenses(ss);
      result.contacts  = getContacts(ss);
      result.checklist = getChecklist(ss);
      result.guests    = getGuests(ss);
      result.budget    = getBudget(ss);
      result.donations = getDonations(ss);
    } else if (action === 'donations') {
      result.donations = getDonations(ss);
    } else if (action === 'expenses') {
      result.expenses  = getExpenses(ss);
    } else if (action === 'contacts') {
      result.contacts  = getContacts(ss);
    } else if (action === 'checklist') {
      result.checklist = getChecklist(ss);
    } else if (action === 'guests') {
      result.guests    = getGuests(ss);
    } else if (action === 'budget') {
      result.budget    = getBudget(ss);
    } else if (action === 'format_budget') {
      var r1 = formatBudgetSheet(ss);
      result.ok  = r1.ok;
      result.msg = r1.msg;
    } else if (action === 'format_summary') {
      var r2 = formatSummarySheet(ss);
      result.ok  = r2.ok;
      result.msg = r2.msg;
    } else if (action === 'format_all') {
      var rb = formatBudgetSheet(ss);
      var rs = formatSummarySheet(ss);
      result.budget_msg  = rb.msg;
      result.summary_msg = rs.msg;
    } else if (action === 'update_summary') {
      var rsum = fixDashboardSummaryFormulas(ss);
      result.ok  = rsum.ok;
      result.msg = rsum.msg;
    } else if (action === 'update_dashboard') {
      var rdash = fixDashboardSummaryFormulas(ss);
      result.ok  = rdash.ok;
      result.msg = rdash.msg;
    } else if (action === 'update_summary_dashboard') {
      var rfixed = fixDashboardSummaryFormulas(ss);
      result.ok            = rfixed.ok;
      result.summary_msg   = rfixed.msg;
      result.dashboard_msg = rfixed.msg;
    } else if (action === 'fix_overview_time') {
      // แก้เฉพาะข้อความเวลา 14:00 -> 16:00 ในชีต Summary/Dashboard (คงหน้าตาเดิม)
      var rft = fixOverviewTime_(ss);
      result.ok  = rft.ok;
      result.msg = rft.msg;
    } else if (action === 'rebuild_overview') {
      // ⚠️ สร้างชีต Summary + Dashboard ใหม่ทั้งหมด — ทับ layout เดิม
      var rov1 = updateSummarySheetGS(ss);
      var rov2 = updateDashboardSheetGS(ss);
      result.ok            = (rov1.ok !== false) && (rov2.ok !== false);
      result.summary_msg   = rov1.msg;
      result.dashboard_msg = rov2.msg;
    } else if (action === 'stats') {
      var sc = countSeatsBySide(ss);
      result.guestCount = sc.total;
      result.sideM      = sc.sideM;
      result.sideP      = sc.sideP;
      result.blessings  = getBlessings(ss);

    } else if (action === 'rsvp') {
      saveRsvpGuest(ss, e.parameter);
      var rc = countSeatsBySide(ss);
      result.guestCount = rc.total;
      result.sideM      = rc.sideM;
      result.sideP      = rc.sideP;

    } else if (action === 'bless') {
      saveBlessing(ss, e.parameter);

    } else if (action === 'blessings') {
      result.blessings = getBlessingsForPage(ss);

    } else if (action === 'links') {
      result.links = getLinks(ss);

    } else if (action === 'check_link') {
      var slug = e.parameter.slug || '';
      result   = checkLink(ss, slug);

    } else if (action === 'card_settings') {
      result.sections = getCardSettings(ss);
      result.meta     = CARD_SECTIONS;

    } else if (action === 'card_images') {
      result.images = getCardImages(ss);

    } else if (action === 'photos') {
      result.photos = getGuestPhotos();

    } else if (action === 'backup_photos') {
      // สั่งสำรองทันที (นอกเหนือจาก trigger อัตโนมัติ)
      result.backup = backupGuestPhotos();

    } else if (action === 'setup_backup') {
      // ติดตั้ง trigger อัตโนมัติ + สำรองรอบแรก (เรียกครั้งเดียว ผ่านเว็บ)
      result.backup = setupPhotoBackupCore();

    } else {
      result.message = 'unknown action';
    }
  } catch (err) {
    result.status = 'error';
    result.error  = err.toString();
  } finally {
    if (_lock) _lock.releaseLock();
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var result = { status: 'ok' };

  var _lock = null;
  try {
    var body = JSON.parse(e.postData.contents);
    var ss   = SpreadsheetApp.getActiveSpreadsheet();

    // LockService: ล็อกทุกการเขียน (ยกเว้น readSlip = OCR ล้วน ไม่แตะชีต) กันข้อมูลชนกัน
    if (body.action !== 'readSlip' && body.action !== 'guest_upload') { _lock = LockService.getScriptLock(); _lock.waitLock(20000); }

    // --- invite page actions ---
    if (body.action === 'rsvp') {
      saveRsvpGuest(ss, body);
      var rc2 = countSeatsBySide(ss);
      result.guestCount = rc2.total;
      result.sideM      = rc2.sideM;
      result.sideP      = rc2.sideP;
    } else if (body.action === 'bless') {
      saveBlessing(ss, body);

    } else if (body.action === 'links') {
      saveLinks(ss, body.links || []);

    } else if (body.action === 'card_settings') {
      saveCardSettings(ss, body.sections || {});
      result.sections = getCardSettings(ss);

    } else if (body.action === 'set_card_image') {
      var ci = setCardImage(ss, body.key, body.photoBase64 || '', body.pos, body.zoom);
      result.ok   = ci.ok;
      result.url  = ci.url;
      result.pos  = ci.pos;
      result.zoom = ci.zoom;
      if (ci.error) result.error = ci.error;

    } else if (body.action === 'set_bless_photo') {
      var bp = setBlessingPhoto(ss, body.row, body.photoBase64 || '');
      result.ok       = bp.ok;
      result.photoUrl = bp.photoUrl;
      if (bp.error) result.error = bp.error;

    } else if (body.action === 'guest_upload') {
      // แขกอัปรูปผ่านหน้า upload.html → เก็บเข้าโฟลเดอร์ฝากรูป (ใส่ชื่อ = เข้าโฟลเดอร์ย่อยชื่อนั้น)
      var gu = saveGuestUpload(body.name || '', body.photoBase64 || '', body.filename || '');
      result.ok  = gu.ok;
      result.url = gu.url;
      if (gu.error) result.error = gu.error;

    } else if (body.action === 'delete_bless') {
      var db = deleteBlessing(ss, body.row);
      result.ok = db.ok;
      if (db.error) result.error = db.error;

    } else if (body.action === 'delete_photos') {
      var dpr = deleteGuestPhotos(body.ids, body.folderIds);
      result.ok      = dpr.ok;
      result.trashed = dpr.trashed;
      result.skipped = dpr.skipped;
      if (dpr.error) result.error = dpr.error;

    } else if (body.action === 'update_donation') {
      var ud = updateDonation(ss, body.row, {
        name:   body.name,
        amount: body.amount,
        note:   body.note
      });
      result.ok = ud.ok;
      if (ud.error) result.error = ud.error;

    } else if (body.action === 'delete_donation') {
      var dd = deleteDonation(ss, body.row);
      result.ok = dd.ok;
      if (dd.error) result.error = dd.error;

    } else if (body.action === 'donation') {
      var donResult = saveDonation(ss, body);
      result.amount  = donResult.amount;
      result.slipUrl = donResult.slipUrl;

    } else if (body.action === 'readSlip') {
      // OCR เท่านั้น ไม่บันทึก
      var slipRes = readSlipDetailed(body.slipBase64 || '', body.slipMime || 'image/jpeg');
      result.amount   = slipRes.amount;
      result.ocrError = slipRes.error;      // ส่งสาเหตุกลับไปให้หน้าเว็บแสดง
      result.ocrModel = slipRes.model;
      result.ocrHttp   = slipRes.httpCode;
      result.ocrRaw    = slipRes.raw;          // คำตอบดิบจาก Gemini ไว้ debug
      result.ocrFinish = slipRes.finishReason;
      result.tokensIn  = slipRes.tokensIn;
      result.tokensOut = slipRes.tokensOut;

    // --- planner app actions ---
    } else {
      if (body.expenses  !== undefined) saveExpenses(ss, body.expenses);
      if (body.contacts  !== undefined) saveContacts(ss, body.contacts);
      if (body.checklist !== undefined) saveChecklist(ss, body.checklist);
      if (body.guests    !== undefined) saveGuests(ss, body.guests);
      if (body.budget    !== undefined) saveBudget(ss, body.budget);
    }
  } catch (err) {
    result.status = 'error';
    result.error  = err.toString();
  } finally {
    if (_lock) _lock.releaseLock();
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// --- COUNT SEATS — นับที่นั่งแยกตามฝั่ง --------------------------
function countAllSeats(ss) {
  return countSeatsBySide(ss).total;
}

function countSeatsBySide(ss) {
  var sheet = ss.getSheetByName('แขก');
  if (!sheet) return { total: 0, sideM: 0, sideP: 0 };
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { total: 0, sideM: 0, sideP: 0 };
  // อ่าน column B (ฝั่ง) และ E (ที่นั่ง)
  var data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var total = 0, sideM = 0, sideP = 0;
  for (var i = 0; i < data.length; i++) {
    var side  = String(data[i][1] || '').trim();  // column B
    var seats = parseInt(data[i][4]) || 0;         // column E
    if (seats <= 0) continue;
    total += seats;
    if (side.indexOf('เอ็ม') >= 0) sideM += seats;
    else if (side.indexOf('แป้ง') >= 0) sideP += seats;
  }
  return { total: total, sideM: sideM, sideP: sideP };
}

// --- SETUP — รันครั้งเดียวเพื่อสร้าง sheet ที่จำเป็น ----------------
var GUEST_HEADERS = [
  'ชื่อ','ฝั่ง','เบอร์โทร','ความสัมพันธ์',
  'ที่นั่ง','สถานะ','อีเมล','คำอวยพร','รูป URL','วันที่','หมายเหตุ'
];
var BLESS_HEADERS = ['วันที่','ชื่อ','ข้อความ','รูป URL','สถานะเข้าร่วม','ฝั่ง'];

// section ของการ์ดเชิญที่เปิด/ปิดได้จากหลังบ้าน (ไม่รวม sec-cover = ซองจดหมาย/จำเป็น)
// key ตรงกับ id ของ <section> ใน invite.html · label = ชื่อที่โชว์ในหน้าตั้งค่า
var CARD_SECTIONS = [
  { key: 'sec-story',         label: 'เรื่องราวของเรา' },
  { key: 'sec-couple',        label: 'คู่บ่าวสาว' },
  { key: 'sec-details',       label: 'นับถอยหลัง / รายละเอียดงาน' },
  { key: 'sec-itinerary',     label: 'กำหนดการ' },
  { key: 'sec-dresscode',     label: 'การแต่งกาย (Dress code)' },
  { key: 'sec-map',           label: 'แผนที่ / การเดินทาง' },
  { key: 'sec-tree',          label: 'ต้นไม้ผู้ร่วมงาน' },
  { key: 'sec-bless-display', label: 'โชว์คำอวยพร' },
  { key: 'sec-decision',      label: 'ตอบรับการเข้าร่วม (ปุ่มเลือก)' },
  { key: 'sec-rsvp',          label: 'ฟอร์มลงทะเบียน (RSVP)' },
  { key: 'sec-bless',         label: 'ฟอร์มส่งคำอวยพร' },
  { key: 'sec-donate',        label: 'ส่วนสนับสนุน (donate)' }
];

function doSetup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // สร้าง/อัปเดต sheet คำอวยพร
  var s = ss.getSheetByName('คำอวยพร') || ss.insertSheet('คำอวยพร');
  s.getRange(1, 1, 1, BLESS_HEADERS.length).setValues([BLESS_HEADERS])
    .setFontWeight('bold').setBackground('#f4d9d0');
  s.setFrozenRows(1);
  [150,160,420,200,140].forEach(function(w,i){ s.setColumnWidth(i+1,w); });

  // สร้าง/อัปเดต sheet แขก
  var g = ss.getSheetByName('แขก') || ss.insertSheet('แขก');
  g.getRange(1, 1, 1, GUEST_HEADERS.length).setValues([GUEST_HEADERS])
    .setFontWeight('bold').setBackground('#f4d9d0');
  g.setFrozenRows(1);

  // สร้าง folder รูปภาพ ใน Drive
  var folderName = 'Wedding Photos – Family Witness Dinner';
  if (!DriveApp.getFoldersByName(folderName).hasNext()) {
    DriveApp.createFolder(folderName);
  }

  SpreadsheetApp.getUi().alert(
    '✅ Setup เรียบร้อย!\n\n' +
    '• Sheet "แขก" — ' + GUEST_HEADERS.length + ' คอลัมน์\n' +
    '• Sheet "คำอวยพร" — ' + BLESS_HEADERS.length + ' คอลัมน์\n' +
    '• Google Drive folder "' + folderName + '"'
  );
}

// --- PHOTO: บันทึกรูปลง Google Drive → return URL ----------------
function savePictureToDrive(base64Data, filename, size) {
  try {
    if (!base64Data || base64Data.length < 100) return '';
    var folderName = 'Wedding Photos – Family Witness Dinner';
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    var contentType = 'image/jpeg';
    var raw = base64Data;
    if (raw.indexOf(',') >= 0) {
      var prefix = raw.split(',')[0];
      raw = raw.split(',')[1];
      if (prefix.indexOf('png')  >= 0) contentType = 'image/png';
      if (prefix.indexOf('webp') >= 0) contentType = 'image/webp';
      if (prefix.indexOf('gif')  >= 0) contentType = 'image/gif';
    }

    var bytes = Utilities.base64Decode(raw);
    var blob  = Utilities.newBlob(bytes, contentType, filename || 'photo.jpg');
    var file  = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var id = file.getId();
    return 'https://drive.google.com/thumbnail?id=' + id + '&sz=' + (size || 'w800');
  } catch(e) {
    Logger.log('savePictureToDrive error: ' + e);
    return '';
  }
}

// --- GUEST UPLOAD: แขกอัปรูปผ่านหน้า upload.html → เก็บเข้าโฟลเดอร์ฝากรูป ---
function saveGuestUpload(name, base64Data, filename) {
  try {
    if (!base64Data || base64Data.length < 100) return { ok: false, error: 'no data' };
    var root = DriveApp.getFolderById(GUEST_PHOTO_FOLDER_ID);
    var target = root;
    name = String(name || '').trim();
    if (name) {
      name = name.replace(/[\\\/\r\n\t]+/g, ' ').replace(/\s+/g, ' ').slice(0, 60); // ชื่อโฟลเดอร์ปลอดภัย
      var it = root.getFoldersByName(name);
      target = it.hasNext() ? it.next() : root.createFolder(name);
    }
    // ตรวจชนิดไฟล์จริงจาก data URL (รองรับทั้งรูปและวิดีโอ)
    var contentType = 'image/jpeg', raw = base64Data;
    if (raw.indexOf(',') >= 0) {
      var prefix = raw.split(',')[0]; raw = raw.split(',')[1];
      var mm = prefix.match(/data:([^;]+)/);
      if (mm && mm[1]) contentType = mm[1].toLowerCase();
    }
    var EXT = {
      'image/jpeg':'jpg','image/jpg':'jpg','image/png':'png','image/webp':'webp','image/gif':'gif','image/heic':'heic','image/heif':'heif',
      'video/mp4':'mp4','video/quicktime':'mov','video/webm':'webm','video/x-matroska':'mkv','video/3gpp':'3gp','video/x-msvideo':'avi','video/mpeg':'mpg'
    };
    var isVideo = contentType.indexOf('video/') === 0;
    var ext = EXT[contentType] || (isVideo ? 'mp4' : 'jpg');
    var bytes = Utilities.base64Decode(raw);
    var ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss') + '_' + Math.floor(Math.random() * 1000);
    var fname = (filename && String(filename).trim()) ? String(filename).trim().replace(/[\\\/\r\n\t]+/g, '_') : ((isVideo ? 'video_' : 'photo_') + ts + '.' + ext);
    if (!/\.[a-z0-9]{2,5}$/i.test(fname)) fname += '.' + ext;   // เติมนามสกุลเฉพาะตอนไม่มี (คงนามสกุลวิดีโอเดิมไว้)
    var file = target.createFile(Utilities.newBlob(bytes, contentType, fname));
    return { ok: true, url: 'https://drive.google.com/file/d/' + file.getId() + '/view', id: file.getId() };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

// --- RSVP (invite page — บันทึกแขกรายบุคคล) -------------------------
function saveRsvpGuest(ss, body) {
  var sheet = ss.getSheetByName('แขก');
  if (!sheet) {
    sheet = ss.insertSheet('แขก');
    sheet.getRange(1, 1, 1, GUEST_HEADERS.length).setValues([GUEST_HEADERS])
      .setFontWeight('bold').setBackground('#f4d9d0');
    sheet.setFrozenRows(1);
  }

  // อัปโหลดรูปถ้ามี
  var photoUrl = '';
  var photoBase64 = body.photoBase64 || body.photo || '';
  if (photoBase64 && photoBase64.length > 100) {
    var ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
    photoUrl = savePictureToDrive(photoBase64, 'rsvp_' + ts + '.jpg');
  }

  var dateStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm');
  var lastRow = sheet.getLastRow();
  // ชื่อ | ฝั่ง | เบอร์โทร | ความสัมพันธ์ | ที่นั่ง | สถานะ | อีเมล | คำอวยพร | รูป URL | วันที่ | หมายเหตุ
  sheet.getRange(lastRow + 1, 1, 1, 11).setValues([[
    body.name     || '',
    body.side     || '',
    body.phone    || '',
    body.relation || '',
    parseInt(body.count) || 1,
    'confirmed',
    body.email    || '',
    body.blessing || '',
    photoUrl,
    dateStr,
    body.note     || ''
  ]]);

  // บันทึกคำอวยพรลง sheet คำอวยพร ด้วย (ถ้ามี)
  var blessingText = String(body.blessing || '').trim();
  if (blessingText) {
    saveBlessingRow(ss, body.name, blessingText, photoUrl, 'confirmed', body.side || '');
  }

  // ส่ง Google Calendar invite + Email ถ้ามี email
  var guestEmail = String(body.email || '').trim();
  if (guestEmail) {
    // Step A: เพิ่มแขกเข้า Calendar event (แยก try-catch เพื่อไม่ให้ block Email)
    try {
      addGuestToWeddingEvent_(guestEmail);
    } catch(calErr) {
      Logger.log('addGuestToWeddingEvent error: ' + calErr);
    }

    // Step B: ส่ง HTML Email + .ics แนบ (ทำงานอิสระจาก Calendar)
    try {
      sendWeddingEmail_(guestEmail, body.name || '', parseInt(body.count) || 1);
    } catch(mailErr) {
      Logger.log('sendWeddingEmail error: ' + mailErr);
    }
  }
}

// --- CALENDAR INVITE (Hybrid) ------------------------------------------------
// ทำงาน 2 ขั้นตอนพร้อมกัน:
// 1) เพิ่มแขกเข้า event เดียวบนปฏิทินเอ็ม ผ่าน Calendar Advanced Service
//    → Gmail users ได้รับ invite อัตโนมัติ กด Accept ได้ทันที
// 2) ส่ง HTML email + .ics แนบ ให้ทุก email client
//    → มีปุ่ม Google Calendar / Apple Calendar / Outlook ให้กดชัดเจน
// -----------------------------------------------------------------------------

var WEDDING_EVENT_ID_KEY = 'WEDDING_EVENT_ID';
var WEDDING_CAL_ID       = 'primary';
var WEDDING_START_UTC    = '20261128T090000Z'; // 16:00 Bangkok
var WEDDING_END_UTC      = '20261128T130000Z'; // 20:00 Bangkok
var WEDDING_UID          = 'pmwedding-20261128@family-witness-dinner';

// สร้าง event ครั้งแรกหรือดึง event เดิม — คืนค่า eventId
// ลำดับการค้นหา: 1) Script Property → 2) ค้นหาจากชื่องานใน Calendar → 3) สร้างใหม่
function getOrCreateWeddingEvent_() {
  var props   = PropertiesService.getScriptProperties();
  var eventId = props.getProperty(WEDDING_EVENT_ID_KEY);

  // 1) ตรวจ Script Property ก่อน
  if (eventId) {
    try {
      Calendar.Events.get(WEDDING_CAL_ID, eventId);
      return eventId; // event ยังอยู่ — ใช้ได้เลย
    } catch(e) {
      Logger.log('getOrCreateWeddingEvent_: stored event not found, searching... ' + e);
      props.deleteProperty(WEDDING_EVENT_ID_KEY);
    }
  }

  // 2) ค้นหา event เดิมจากชื่องานและวันที่ (ป้องกันสร้างซ้ำ)
  try {
    var existing = Calendar.Events.list(WEDDING_CAL_ID, {
      timeMin:      '2026-11-28T00:00:00+07:00',
      timeMax:      '2026-11-28T23:59:59+07:00',
      singleEvents: true,
      maxResults:   20
    });
    var items = (existing && existing.items) ? existing.items : [];
    for (var i = 0; i < items.length; i++) {
      if (items[i].summary && items[i].summary.indexOf('Family Witness Dinner') >= 0) {
        Logger.log('getOrCreateWeddingEvent_: found existing event ' + items[i].id);
        props.setProperty(WEDDING_EVENT_ID_KEY, items[i].id);
        return items[i].id;
      }
    }
  } catch(searchErr) {
    Logger.log('getOrCreateWeddingEvent_: search error ' + searchErr);
  }

  // 3) ไม่พบ event เดิม — สร้างใหม่ครั้งเดียว
  var newEvent = Calendar.Events.insert({
    summary:     'เอ็ม x แป้ง — Family Witness Dinner',
    location:    'ธาราเทอเรส (TARA Terrace), นครปฐม',
    description: 'งานสักขีพยาน Family Witness Dinner\nเอ็ม & แป้ง\n28 พฤศจิกายน 2569 16:00-20:00 น.\nธาราเทอเรส นครปฐม',
    start:       { dateTime: '2026-11-28T16:00:00+07:00', timeZone: 'Asia/Bangkok' },
    end:         { dateTime: '2026-11-28T20:00:00+07:00', timeZone: 'Asia/Bangkok' },
    status:      'confirmed'
  }, WEDDING_CAL_ID, { sendUpdates: 'none' });

  props.setProperty(WEDDING_EVENT_ID_KEY, newEvent.id);
  Logger.log('getOrCreateWeddingEvent_: created new event ' + newEvent.id);
  return newEvent.id;
}

// ── ลบ event ซ้ำใน Calendar ของเจ้าของ (รันครั้งเดียวจาก Apps Script Editor) ──
// เก็บ event ที่มีแขกมากที่สุดไว้ ลบอันที่เหลือ
function cleanupDuplicateEvents() {
  try {
    var existing = Calendar.Events.list(WEDDING_CAL_ID, {
      timeMin:      '2026-11-28T00:00:00+07:00',
      timeMax:      '2026-11-28T23:59:59+07:00',
      singleEvents: true,
      maxResults:   50
    });
    var items = (existing && existing.items) ? existing.items : [];
    var matches = items.filter(function(ev) {
      return ev.summary && ev.summary.indexOf('Family Witness Dinner') >= 0;
    });

    if (matches.length <= 1) {
      Logger.log('cleanupDuplicateEvents: ไม่มี event ซ้ำ (พบ ' + matches.length + ' event)');
      SpreadsheetApp.getUi().alert('✅ ไม่มี event ซ้ำ พบ ' + matches.length + ' event เท่านั้น');
      return;
    }

    // เรียงให้ event ที่มีแขกมากสุดอยู่ก่อน — เก็บอันนั้นไว้
    matches.sort(function(a, b) {
      return ((b.attendees || []).length) - ((a.attendees || []).length);
    });

    var keepEvent = matches[0];
    var props     = PropertiesService.getScriptProperties();
    props.setProperty(WEDDING_EVENT_ID_KEY, keepEvent.id);
    Logger.log('cleanupDuplicateEvents: เก็บ event ' + keepEvent.id +
               ' (แขก ' + (keepEvent.attendees || []).length + ' คน)');

    var deleted = [];
    for (var i = 1; i < matches.length; i++) {
      try {
        Calendar.Events.remove(WEDDING_CAL_ID, matches[i].id);
        deleted.push(matches[i].id);
        Logger.log('cleanupDuplicateEvents: ลบ event ' + matches[i].id);
      } catch(delErr) {
        Logger.log('cleanupDuplicateEvents: ลบไม่ได้ ' + matches[i].id + ' — ' + delErr);
      }
    }

    SpreadsheetApp.getUi().alert(
      '✅ ล้าง event ซ้ำเสร็จ\n\n' +
      '• เก็บไว้: 1 event (แขก ' + (keepEvent.attendees || []).length + ' คน)\n' +
      '• ลบออก: ' + deleted.length + ' event\n\n' +
      'Event ID ที่ใช้งาน:\n' + keepEvent.id
    );
  } catch(err) {
    Logger.log('cleanupDuplicateEvents error: ' + err);
    SpreadsheetApp.getUi().alert('❌ เกิดข้อผิดพลาด: ' + err);
  }
}

// เพิ่มแขกเข้า event เดิม + ส่ง invite อัตโนมัติ (Gmail)
function addGuestToWeddingEvent_(toEmail) {
  var eventId = getOrCreateWeddingEvent_();

  // ดึง attendees ปัจจุบัน
  var ev         = Calendar.Events.get(WEDDING_CAL_ID, eventId);
  var attendees  = ev.attendees || [];

  // ตรวจไม่ให้ซ้ำ
  var alreadyIn  = attendees.some(function(a) { return a.email === toEmail; });
  if (!alreadyIn) {
    attendees.push({ email: toEmail });
    Calendar.Events.patch(
      { attendees: attendees },
      WEDDING_CAL_ID,
      eventId,
      { sendUpdates: 'none' }
      // 'none' = ไม่ให้ Calendar ส่ง email ของตัวเอง — ใช้ sendWeddingEmail_ แทน
    );
  }
}

// สร้างเนื้อหา .ics — ใช้ UID เดิมเสมอ เพื่อให้บันทึกทับ event เดิมในปฏิทินแขก
function buildIcs_(guestName, seats) {
  var seatsLabel = seats > 1 ? guestName + ' +' + (seats - 1) : guestName;
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//PM Wedding//Family Witness Dinner//TH',
    'METHOD:REQUEST',
    'BEGIN:VEVENT',
    'UID:' + WEDDING_UID,
    'DTSTART:' + WEDDING_START_UTC,
    'DTEND:'   + WEDDING_END_UTC,
    'SUMMARY:เอ็ม x แป้ง — Family Witness Dinner',
    'LOCATION:ธาราเทอเรส (TARA Terrace)\\, นครปฐม',
    'DESCRIPTION:ยินดีต้อนรับคุณ ' + seatsLabel + '\\n' +
      'งานสักขีพยาน Family Witness Dinner\\n' +
      'ลงทะเบียน 16:00 น. · เริ่มงาน 16:00-20:00 น.\\n' +
      'ธาราเทอเรส (TARA Terrace) นครปฐม',
    'STATUS:CONFIRMED',
    'SEQUENCE:0',
    'END:VEVENT',
    'END:VCALENDAR'
  ].join('\r\n');
}

// Google Calendar link (เปิดหน้าเพิ่มลง calendar โดยตรง)
function buildGoogleCalLink_() {
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE' +
    '&text=' + encodeURIComponent('เอ็ม x แป้ง — Family Witness Dinner') +
    '&dates=' + WEDDING_START_UTC + '/' + WEDDING_END_UTC +
    '&details=' + encodeURIComponent('งานสักขีพยาน Family Witness Dinner\nเอ็ม & แป้ง\n28 พฤศจิกายน 2569 16:00-20:00 น.\nธาราเทอเรส นครปฐม') +
    '&location=' + encodeURIComponent('ธาราเทอเรส (TARA Terrace), นครปฐม') +
    '&sf=true&output=xml';
}

// sendCalendarInvite ยังคงไว้เพื่อ backward-compat (ไม่มีใครเรียกแล้ว แต่เผื่อ)
function sendCalendarInvite(toEmail, guestName, seats) {
  try { addGuestToWeddingEvent_(toEmail); } catch(e) { Logger.log(e); }
  try { sendWeddingEmail_(toEmail, guestName, seats); } catch(e) { Logger.log(e); }
}

// ── ส่ง HTML Email + .ics แนบ ────────────────────────────────────────────────
function sendWeddingEmail_(toEmail, guestName, seats) {
  var seatsLabel   = seats > 1 ? guestName + ' และอีก ' + (seats - 1) + ' ท่าน' : guestName;
  var googleCalUrl = buildGoogleCalLink_();

  // ── สร้าง .ics สำหรับแนบ email ───────────────────────────────────────────
  var icsContent = buildIcs_(guestName, seats);
  var icsBlob    = Utilities.newBlob(icsContent, 'text/calendar;method=REQUEST', 'PM_Wedding_Invite.ics');

  // ── Step 3: ส่ง HTML email ──────────────────────────────────────────────
  var htmlBody =
    '<div style="background:#f4f4f4;padding:24px 0;font-family:Arial,sans-serif;">' +
    '<div style="background:#ffffff;border-radius:16px;overflow:hidden;box-shadow:0 4px 24px rgba(0,0,0,0.12);max-width:560px;margin:0 auto;">' +

    // Header
    '<div style="background:linear-gradient(135deg,#4a7fa5 0%,#6b9bbe 50%,#8fb5d0 100%);padding:36px 32px 28px;text-align:center;color:#fff;">' +
    '<div style="font-family:Georgia,serif;font-size:26px;font-style:italic;font-weight:bold;letter-spacing:1px;margin-bottom:4px;">เอ็ม &amp; แป้ง</div>' +
    '<div style="font-size:11px;letter-spacing:4px;opacity:0.85;text-transform:uppercase;">Family Witness Dinner</div>' +
    '<div style="margin-top:16px;background:rgba(255,255,255,0.18);border-radius:20px;display:inline-block;padding:5px 18px;font-size:12px;letter-spacing:1px;">28 พฤศจิกายน 2569</div>' +
    '</div>' +

    // Body
    '<div style="padding:28px 32px 0;">' +
    '<p style="font-size:15px;color:#2c3a4a;margin:0 0 6px;">เรียน คุณ <strong>' + seatsLabel + '</strong>,</p>' +
    '<p style="color:#5a7080;font-size:14px;line-height:1.8;margin:0 0 24px;">' +
    'ขอบคุณมากที่ยืนยันร่วมงานสักขีพยาน Family Witness Dinner ของเรา<br>' +
    'เราตั้งตารอพบคุณในวันงานอย่างยิ่งค่ะ' +
    '</p>' +

    // Event Details
    '<div style="background:#f0f6fb;border-radius:12px;padding:20px 22px;margin-bottom:22px;border-left:4px solid #4a7fa5;">' +
    '<div style="font-weight:700;color:#2c3a4a;font-size:14px;margin-bottom:12px;">รายละเอียดงาน</div>' +
    '<table style="width:100%;border-collapse:collapse;font-size:13.5px;">' +
    '<tr><td style="padding:5px 0;color:#7a9ab0;width:90px;vertical-align:top;">วันที่</td>' +
    '<td style="padding:5px 0;color:#2c3a4a;font-weight:600;">วันเสาร์ที่ 28 พฤศจิกายน 2569<br>' +
    '<span style="font-size:11px;color:#999;font-weight:normal;">Saturday, 28 November 2026</span></td></tr>' +
    '<tr><td style="padding:5px 0;color:#7a9ab0;vertical-align:top;">เวลา</td>' +
    '<td style="padding:5px 0;color:#2c3a4a;font-weight:600;">16:00 – 20:00 น.<br>' +
    '<span style="font-size:11px;color:#999;font-weight:normal;">ลงทะเบียน 16:00 น.</span></td></tr>' +
    '<tr><td style="padding:5px 0;color:#7a9ab0;vertical-align:top;">สถานที่</td>' +
    '<td style="padding:5px 0;color:#2c3a4a;font-weight:600;">ธาราเทอเรส (TARA Terrace)<br>' +
    '<span style="font-size:11px;color:#999;font-weight:normal;">นครปฐม</span></td></tr>' +
    '<tr><td style="padding:5px 0;color:#7a9ab0;vertical-align:top;">จำนวน</td>' +
    '<td style="padding:5px 0;color:#2c3a4a;font-weight:600;">' + seats + ' ท่าน</td></tr>' +
    '</table>' +
    '</div>' +

    // Calendar Section
    '<div style="background:#fff8f0;border:1.5px solid #f0dcc8;border-radius:14px;padding:22px;margin-bottom:24px;text-align:center;">' +
    '<div style="font-size:13px;color:#7a6050;font-weight:700;margin-bottom:4px;">บันทึกลงปฏิทินของคุณ</div>' +
    '<div style="font-size:12px;color:#aaa;margin-bottom:18px;">เลือกวิธีที่สะดวกสำหรับคุณได้เลยค่ะ</div>' +

    // Button row: Google + Apple
    '<table style="width:100%;border-collapse:collapse;margin-bottom:10px;"><tr>' +
    '<td style="padding:0 5px 0 0;width:50%;">' +
    '<a href="' + googleCalUrl + '" target="_blank" ' +
    'style="display:block;background:#4285F4;color:#fff;text-decoration:none;padding:11px 10px;border-radius:8px;font-size:13px;font-weight:600;text-align:center;">' +
    'Google Calendar</a></td>' +
    '<td style="padding:0 0 0 5px;width:50%;">' +
    '<a href="cid:wedding.ics" ' +
    'style="display:block;background:#1c1c1e;color:#fff;text-decoration:none;padding:11px 10px;border-radius:8px;font-size:13px;font-weight:600;text-align:center;">' +
    'Apple Calendar</a></td>' +
    '</tr></table>' +

    // Outlook button
    '<a href="cid:wedding.ics" ' +
    'style="display:block;background:#0078d4;color:#fff;text-decoration:none;padding:11px 20px;border-radius:8px;font-size:13px;font-weight:600;text-align:center;max-width:300px;margin:0 auto;">' +
    'Outlook / ปฏิทินอื่น — เปิดไฟล์แนบ .ics</a>' +

    '<div style="margin-top:14px;font-size:11.5px;color:#bbb;line-height:1.6;">' +
    'ไฟล์ <strong>PM_Wedding_Invite.ics</strong> แนบมาใน email นี้ด้วยค่ะ<br>' +
    'เปิดไฟล์แนบเพื่อเพิ่มลงปฏิทินได้เลย' +
    '</div>' +
    '</div>' + // end calendar section
    '</div>' + // end body

    // Footer
    '<div style="padding:0 32px 28px;text-align:center;border-top:1px solid #f5efe9;padding-top:22px;">' +
    '<img src="https://drive.google.com/thumbnail?id=148E0apdHMhde4NV87DZFym-LutL8Mt3z&sz=w300" ' +
    'alt="เอ็ม x แป้ง" style="width:160px;height:auto;border-radius:10px;margin-bottom:16px;display:block;margin-left:auto;margin-right:auto;" />' +
    '<div style="color:#c9a97a;font-size:15px;margin-bottom:8px;">ด้วยความรักและตั้งตารอ</div>' +
    '<div style="font-family:Georgia,serif;font-size:20px;font-style:italic;color:#4a7fa5;font-weight:bold;">เอ็ม &amp; แป้ง</div>' +
    '<div style="font-size:11px;color:#bbb;margin-top:10px;letter-spacing:1px;">FAMILY WITNESS DINNER · 28.11.2569</div>' +
    '</div>' +

    '</div>' + // end email container
    '</div>';  // end outer wrapper

  GmailApp.sendEmail(
    toEmail,
    'ยืนยันร่วมงาน Family Witness Dinner — เอ็ม x แป้ง',
    'ขอบคุณที่ยืนยันร่วมงานสักขีพยาน Family Witness Dinner\nวันเสาร์ที่ 28 พ.ย. 2569 | 16:00-20:00 น. | ธาราเทอเรส นครปฐม\nบันทึกลงปฏิทิน: ' + googleCalUrl,
    {
      htmlBody:    htmlBody,
      attachments: [icsBlob]
    }
  );
}

// --- BLESSINGS -------------------------------------------------------
function getBlessings(ss) {
  var sheet = ss.getSheetByName('คำอวยพร');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var cols = Math.max(sheet.getLastColumn(), 6);
  var data = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
  var list = [];
  for (var i = data.length - 1; i >= 0; i--) {
    if (!data[i][1]) continue;
    list.push({
      date:       data[i][0] instanceof Date ? Utilities.formatDate(data[i][0], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : String(data[i][0] || ''),
      name:       String(data[i][1] || ''),
      message:    String(data[i][2] || ''),
      photoUrl:   String(data[i][3] || ''),
      attendance: String(data[i][4] || ''),
      side:       String(data[i][5] || '')
    });
  }
  return list.slice(0, 50);
}

// คืนข้อมูลทั้งหมดสำหรับหน้า blessings (ไม่จำกัด 50)
function getBlessingsForPage(ss) {
  var sheet = ss.getSheetByName('คำอวยพร');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var cols = Math.max(sheet.getLastColumn(), 6);
  var data = sheet.getRange(2, 1, lastRow - 1, cols).getValues();
  var list = [];
  for (var i = data.length - 1; i >= 0; i--) {
    if (!data[i][1]) continue;
    list.push({
      row:        i + 2,   // แถวจริงใน sheet (ใช้อ้างอิงตอนอัป/แก้รูปจากหลังบ้าน)
      date:       data[i][0] instanceof Date ? Utilities.formatDate(data[i][0], 'Asia/Bangkok', 'dd/MM/yyyy HH:mm') : String(data[i][0] || ''),
      name:       String(data[i][1] || ''),
      message:    String(data[i][2] || ''),
      photoUrl:   String(data[i][3] || ''),
      attendance: String(data[i][4] || ''),
      side:       String(data[i][5] || '')
    });
  }
  return list;
}

// อัป/เปลี่ยน/ลบรูปของคำอวยพรแถวที่ระบุ (ใช้จากหลังบ้าน index.html)
// photoBase64 ว่าง = ลบรูป · มีค่า = อัปขึ้น Drive แล้วเขียน URL ลงคอลัมน์ 4
function setBlessingPhoto(ss, row, photoBase64) {
  var sheet = ss.getSheetByName('คำอวยพร');
  if (!sheet) return { ok: false, photoUrl: '', error: 'ไม่พบ sheet คำอวยพร' };
  var r = parseInt(row, 10);
  var lastRow = sheet.getLastRow();
  if (!(r >= 2 && r <= lastRow)) return { ok: false, photoUrl: '', error: 'แถวไม่ถูกต้อง: ' + row };

  var photoUrl = '';
  if (photoBase64 && String(photoBase64).length > 100) {
    var ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
    photoUrl = savePictureToDrive(photoBase64, 'bless_admin_' + ts + '.jpg');
    if (!photoUrl) return { ok: false, photoUrl: '', error: 'อัปโหลดรูปไม่สำเร็จ' };
  }
  sheet.getRange(r, 4).setValue(photoUrl);   // '' = ลบรูป
  return { ok: true, photoUrl: photoUrl };
}

// ลบคำอวยพรแถวที่ระบุ (ใช้จากหลังบ้าน index.html) — หลังลบ row ของอันอื่นจะเลื่อน จึงควร reload ใหม่ทุกครั้ง
function deleteBlessing(ss, row) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(8000); } catch (e) {}
  try {
    var sheet = ss.getSheetByName('คำอวยพร');
    if (!sheet) return { ok: false, error: 'ไม่พบ sheet คำอวยพร' };
    var r = parseInt(row, 10);
    var lastRow = sheet.getLastRow();
    if (!(r >= 2 && r <= lastRow)) return { ok: false, error: 'แถวไม่ถูกต้อง: ' + row };
    sheet.deleteRow(r);
    return { ok: true };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// helper: เขียน row ลง sheet คำอวยพร
function saveBlessingRow(ss, name, message, photoUrl, attendance, side) {
  var sheet = ss.getSheetByName('คำอวยพร');
  if (!sheet) {
    sheet = ss.insertSheet('คำอวยพร');
    sheet.getRange(1, 1, 1, BLESS_HEADERS.length).setValues([BLESS_HEADERS])
      .setFontWeight('bold').setBackground('#f4d9d0');
    sheet.setFrozenRows(1);
    [150,160,420,200,140,120].forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
  }
  var dateStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm');
  var lastRow = sheet.getLastRow();
  sheet.getRange(lastRow + 1, 1).setNumberFormat('@');
  sheet.getRange(lastRow + 1, 1, 1, 6).setValues([[
    dateStr,
    String(name    || '').substring(0, 80),
    String(message || '').substring(0, 500),
    String(photoUrl || ''),
    String(attendance || ''),
    String(side || '')
  ]]);
}

function saveBlessing(ss, body) {
  // อัปโหลดรูปถ้ามี
  var photoUrl = '';
  var photoBase64 = body.photoBase64 || body.photo || '';
  if (photoBase64 && photoBase64.length > 100) {
    var ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
    photoUrl = savePictureToDrive(photoBase64, 'bless_' + ts + '.jpg');
  }

  // บันทึกลง sheet คำอวยพร
  saveBlessingRow(ss, body.name, body.message, photoUrl, 'declined', body.side || '');

  // บันทึกลง sheet แขก ด้วย (สถานะ = declined, ที่นั่ง = 0)
  var gSheet = ss.getSheetByName('แขก');
  if (!gSheet) {
    gSheet = ss.insertSheet('แขก');
    gSheet.getRange(1, 1, 1, GUEST_HEADERS.length).setValues([GUEST_HEADERS])
      .setFontWeight('bold').setBackground('#f4d9d0');
    gSheet.setFrozenRows(1);
  }
  var dateStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm');
  var lastRow = gSheet.getLastRow();
  gSheet.getRange(lastRow + 1, 1, 1, 11).setValues([[
    String(body.name    || ''),
    String(body.side    || ''),   // ฝั่ง
    '',   // เบอร์
    '',   // ความสัมพันธ์
    0,    // ที่นั่ง = 0
    'declined',
    '',   // อีเมล
    String(body.message || ''),
    photoUrl,
    dateStr,
    ''
  ]]);
}

// --- EXPENSES ----------------------------------------------------------------
function getExpenses(ss) {
  var sheet = ss.getSheetByName('บันทึกค่าใช้จ่าย');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 4) return [];

  var data = sheet.getRange(4, 1, lastRow - 3, 5).getValues();
  var expenses = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (!row[0] && !row[2]) continue;
    var dateStr = '';
    if (row[0] instanceof Date) {
      dateStr = Utilities.formatDate(row[0], 'Asia/Bangkok', 'yyyy-MM-dd');
    } else if (row[0]) {
      dateStr = String(row[0]).substring(0, 10);
    }
    expenses.push({
      id:     i + 1,
      date:   dateStr,
      cat:    String(row[1] || '').trim(),
      item:   String(row[2] || '').trim(),
      amount: parseFloat(row[3]) || 0,
      note:   String(row[4] || '').trim()
    });
  }
  return expenses.filter(function(e) { return e.date || e.item; });
}

function saveExpenses(ss, expenses) {
  var sheet = ss.getSheetByName('บันทึกค่าใช้จ่าย');
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  if (lastRow >= 4) sheet.getRange(4, 1, lastRow - 3, 5).clearContent();
  if (!expenses || !expenses.length) return;

  var rows = [];
  for (var i = 0; i < expenses.length; i++) {
    var exp = expenses[i];
    rows.push([exp.date, exp.cat, exp.item, exp.amount, exp.note]);
  }
  sheet.getRange(4, 1, rows.length, 5).setValues(rows);
}

// --- CONTACTS ----------------------------------------------------------------
function getContacts(ss) {
  var sheet = ss.getSheetByName('Contact ทีมงาน');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var contacts = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (!row[0] && !row[1]) continue;
    contacts.push({
      id:          i + 1,
      role:        String(row[0] || '').trim(),
      name:        String(row[1] || '').trim(),
      phone:       String(row[2] || '').trim(),
      email:       String(row[3] || '').trim(),
      social:      String(row[4] || '').trim(),
      contactedBy: String(row[5] || '').trim(),
      note:        ''
    });
  }
  return contacts;
}

function saveContacts(ss, contacts) {
  var sheet = ss.getSheetByName('Contact ทีมงาน');
  if (!sheet) return;
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) sheet.getRange(2, 1, lastRow - 1, 6).clearContent();
  if (!contacts || !contacts.length) return;

  // ตรวจสอบ / สร้าง header row 1
  var h1 = String(sheet.getRange(1, 6).getValue()).trim();
  if (!h1) {
    sheet.getRange(1, 6).setValue('ติดต่อโดย').setFontWeight('bold');
  }

  var rows = [];
  for (var i = 0; i < contacts.length; i++) {
    var c = contacts[i];
    rows.push([c.role, c.name, c.phone, c.email, c.social, c.contactedBy || '']);
  }
  sheet.getRange(2, 1, rows.length, 6).setValues(rows);
}

// --- CHECKLIST ---------------------------------------------------------------
var CHECKLIST_ROWS = [3,4,5,6,7,8,9,10, 12,13,14,15,16,17, 19,20,21,22, 24,25,26,27, 29,30,31,32];

function getChecklist(ss) {
  var sheet = ss.getSheetByName('Check List');
  if (!sheet) return {};
  var result = {};

  // อ่านคอลัมน์ A แถว 3..32 ครั้งเดียว (เลิก N+1: เดิมเรียก getValue ทีละเซลล์ 26 ครั้งต่อการโหลด 'all')
  var colA = sheet.getRange(3, 1, 30, 1).getValues();
  for (var i = 0; i < CHECKLIST_ROWS.length; i++) {
    var cell = String(colA[CHECKLIST_ROWS[i] - 3][0] || '').trim();
    var status = 'none';
    if (cell === '✓') status = 'done';
    else if (cell === '✗') status = 'skipped';
    result['c' + (i + 1)] = status;
  }
  return result;
}

function saveChecklist(ss, checklist) {
  var sheet = ss.getSheetByName('Check List');
  if (!sheet) return;

  var statusMap = {};
  if (Array.isArray(checklist)) {
    for (var pi = 0; pi < checklist.length; pi++) {
      var period = checklist[pi];
      for (var ii = 0; ii < period.items.length; ii++) {
        var item = period.items[ii];
        statusMap[item.id] = item.status;
      }
    }
  } else if (typeof checklist === 'object') {
    statusMap = checklist;
  }

  for (var i = 0; i < CHECKLIST_ROWS.length; i++) {
    var row = CHECKLIST_ROWS[i];
    var id  = 'c' + (i + 1);
    var appStatus = statusMap[id];
    if (appStatus === undefined) continue;
    var symbol = '';
    if (appStatus === 'done')    symbol = '✓';
    if (appStatus === 'skipped') symbol = '✗';
    sheet.getRange(row, 1).setValue(symbol);
  }
}

// --- BUDGET ------------------------------------------------------------------
// Layout หลัง format_budget:
//   Row 1=Title  Row 2=Info  Row 3=Sep  Row 4=Headers  Row 5+=Data
// Columns: A=category  B=catBudget  C=itemName  D=itemBudget  E=actual(formula)  F=remain(formula)
// แถวหมวดหมู่: A=cat, B=catBudget, C='', D=''
// แถวรายการ:   A=cat, B='',        C=item, D=itemBudget

function budgetDataStart(sheet) {
  if (!sheet) return 2;
  var last = sheet.getLastRow();
  if (last >= 4) {
    var a4 = String(sheet.getRange(4, 1).getValue()).trim();
    if (a4 === 'หมวดหมู่') return 5;
  }
  return 2;
}

// แปลง raw rows → โครงสร้าง {cat, budget, items[]}
function parseBudgetRows(rawRows) {
  var catMap   = {};
  var catOrder = [];
  for (var i = 0; i < rawRows.length; i++) {
    var row        = rawRows[i];
    var cat        = String(row[0] || '').trim();
    var catBudget  = parseFloat(row[1]) || 0;
    var itemName   = String(row[2] || '').trim();
    var itemBudget = parseFloat(row[3]) || 0;
    if (!cat) continue;
    if (!catMap[cat]) {
      catMap[cat] = { cat: cat, budget: catBudget, items: [] };
      catOrder.push(cat);
    } else if (catBudget > 0 && catMap[cat].budget === 0) {
      catMap[cat].budget = catBudget;
    }
    if (itemName) {
      catMap[cat].items.push({ name: itemName, budget: itemBudget });
    }
  }
  return catOrder.map(function(c) { return catMap[c]; });
}

function getBudget(ss) {
  var sheet = ss.getSheetByName('งบประมาณ');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var dataRow = budgetDataStart(sheet);
  if (lastRow < dataRow) return [];

  var rawRows = sheet.getRange(dataRow, 1, lastRow - dataRow + 1, 4).getValues();
  return parseBudgetRows(rawRows);
}

function saveBudget(ss, budget) {
  if (!budget || !Array.isArray(budget) || !budget.length) return;

  var sheet = ss.getSheetByName('งบประมาณ');

  // ── สร้าง sheet ใหม่ ──────────────────────────────────────────────────────
  if (!sheet) {
    sheet = ss.insertSheet('งบประมาณ');
    // simple header (ใช้ format_budget ตกแต่งทีหลัง)
    sheet.getRange(1, 1, 1, 4)
      .setValues([['หมวดหมู่','งบรวมหมวด','รายการ','งบรายการ']])
      .setFontWeight('bold');
    sheet.setFrozenRows(1);

    var newRows = [];
    for (var ni = 0; ni < budget.length; ni++) {
      var nc = budget[ni];
      newRows.push([nc.cat, nc.budget, '', '']);           // category header
      for (var nj = 0; nj < nc.items.length; nj++) {
        newRows.push([nc.cat, '', nc.items[nj].name, nc.items[nj].budget]);
      }
    }
    if (newRows.length) sheet.getRange(2, 1, newRows.length, 4).setValues(newRows);
    return;
  }

  // ── อัปเดตเฉพาะตัวเลข col B (catBudget) และ D (itemBudget) ──────────────
  // ไม่แตะ col A, C, E (formula จ่ายจริง), F (formula คงเหลือ)
  var dataRow = budgetDataStart(sheet);
  var lastRow = sheet.getLastRow();
  if (lastRow < dataRow) return;

  var data = sheet.getRange(dataRow, 1, lastRow - dataRow + 1, 4).getValues();

  var catBudgetMap  = {};
  var itemBudgetMap = {};
  for (var bi = 0; bi < budget.length; bi++) {
    var bc = budget[bi];
    catBudgetMap[bc.cat] = bc.budget;
    for (var bj = 0; bj < bc.items.length; bj++) {
      itemBudgetMap[bc.cat + '|' + bc.items[bj].name] = bc.items[bj].budget;
    }
  }

  var newColB = [];
  var newColD = [];

  for (var i = 0; i < data.length; i++) {
    var row      = data[i];
    var cat      = String(row[0] || '').trim();
    var curB     = row[1];
    var itemName = String(row[2] || '').trim();
    var curD     = row[3];

    // col B: อัปเดตเฉพาะแถวหมวดหมู่ (C ว่าง = header row)
    if (cat && !itemName && catBudgetMap.hasOwnProperty(cat)) {
      newColB.push([catBudgetMap[cat]]);
    } else {
      newColB.push([curB]);
    }

    // col D: อัปเดตแถว item
    var key = cat + '|' + itemName;
    if (cat && itemName && itemBudgetMap.hasOwnProperty(key)) {
      newColD.push([itemBudgetMap[key]]);
    } else {
      newColD.push([curD]);
    }
  }

  sheet.getRange(dataRow, 2, newColB.length, 1).setValues(newColB);
  sheet.getRange(dataRow, 4, newColD.length, 1).setValues(newColD);
}

// ─────────────────────────────────────────────────────────────────────────────
// FORMAT BUDGET SHEET
// Columns: A=หมวดหมู่  B=งบหมวด  C=รายการ  D=งบรายการ  E=จ่ายจริง(SUMIF)  F=คงเหลือ
// ─────────────────────────────────────────────────────────────────────────────
function formatBudgetSheet(ss) {
  var sheet = ss.getSheetByName('งบประมาณ');
  if (!sheet) return { ok: false, msg: 'ไม่พบ sheet งบประมาณ — sync ข้อมูลก่อน' };

  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return { ok: false, msg: 'sheet ว่างเปล่า — sync ข้อมูลก่อน' };

  // ── 1. อ่าน + parse ข้อมูล ──────────────────────────────────────────────
  var dataStart = budgetDataStart(sheet);
  var rawRows   = [];
  if (lastRow >= dataStart) {
    rawRows = sheet.getRange(dataStart, 1, lastRow - dataStart + 1, 4).getValues();
  }
  var cats = parseBudgetRows(rawRows);
  if (cats.length === 0) return { ok: false, msg: 'ไม่มีข้อมูลงบประมาณ — sync ข้อมูลก่อน' };

  // ── 2. สร้าง newRows โครงสร้างใหม่ (header row + item rows) ─────────────
  var newRows = [];
  for (var ci = 0; ci < cats.length; ci++) {
    var c = cats[ci];
    newRows.push([c.cat, c.budget, '', '']);              // category header
    for (var ii = 0; ii < c.items.length; ii++) {
      newRows.push([c.cat, '', c.items[ii].name, c.items[ii].budget]);
    }
  }

  // ── 3. ล้าง sheet ────────────────────────────────────────────────────────
  sheet.clear();
  sheet.clearFormats();
  try { sheet.getRange(1, 1, 1, 6).breakApart(); } catch(ex) {}

  // ── 4. Column widths (6 คอลัมน์) ─────────────────────────────────────────
  sheet.setColumnWidth(1, 195);   // A หมวดหมู่
  sheet.setColumnWidth(2, 140);   // B งบหมวด
  sheet.setColumnWidth(3, 235);   // C รายการ
  sheet.setColumnWidth(4, 140);   // D งบรายการ
  sheet.setColumnWidth(5, 130);   // E จ่ายจริง
  sheet.setColumnWidth(6, 130);   // F คงเหลือ

  // ── 5. Row heights ───────────────────────────────────────────────────────
  sheet.setRowHeight(1, 48);
  sheet.setRowHeight(2, 32);
  sheet.setRowHeight(3, 6);
  sheet.setRowHeight(4, 30);

  // ── 6. Row 1: Title ───────────────────────────────────────────────────────
  sheet.getRange(1, 1, 1, 6).merge()
    .setValue('💍  งบประมาณการจัดงานสักขีพยาน  ·  Family Witness Dinner')
    .setBackground('#7a3f4a').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(14)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(false);

  // ── 7. Row 2: Event info + งบรวม ─────────────────────────────────────────
  var totalBudget = 0;
  for (var ti = 0; ti < cats.length; ti++) totalBudget += cats[ti].budget;
  sheet.getRange(2, 1, 1, 6).merge()
    .setValue('📅  28 พฤศจิกายน 2569  ·  TARA Terrace  ·  16:00 น.  ·  งบรวม ' +
              totalBudget.toLocaleString() + ' บาท')
    .setBackground('#b5838d').setFontColor('#ffffff')
    .setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(false);

  // ── 8. Row 3: เส้นคั่น ────────────────────────────────────────────────────
  sheet.getRange(3, 1, 1, 6).merge().setBackground('#e8c4c4');

  // ── 9. Row 4: หัวคอลัมน์ ──────────────────────────────────────────────────
  sheet.getRange(4, 1, 1, 6)
    .setValues([['หมวดหมู่', 'งบประมาณหมวด', 'รายการ', 'งบประมาณรายการ', 'จ่ายจริง', 'คงเหลือ']])
    .setBackground('#c9a84c').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(11)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setFrozenRows(4);

  // ── 10. เขียนข้อมูล row 5+ ────────────────────────────────────────────────
  sheet.getRange(5, 1, newRows.length, 4).setValues(newRows);

  // ── 11. สีและ formula แต่ละแถว ────────────────────────────────────────────
  var C_CAT_BG   = '#f4d9d0';
  var C_TEXT     = '#3d2c2c';
  var C_ODD      = '#ffffff';
  var C_EVEN     = '#fdf8f6';
  var C_ACT_CAT  = '#fef3d0';   // จ่ายจริง แถวหมวด
  var C_ACT_ITEM = '#f9f9f9';   // จ่ายจริง แถว item
  var C_REM_POS  = '#d4f5e2';   // คงเหลือ > 0
  var C_REM_NEG  = '#fde8e8';   // คงเหลือ < 0 (สูตรแสดงสีอัตโนมัติ)
  var C_BORDER   = '#d4a0a8';
  var SN         = "'บันทึกค่าใช้จ่าย'";  // ชื่อ sheet ค่าใช้จ่าย

  var itemIdx = 0;

  for (var i = 0; i < newRows.length; i++) {
    var rn   = i + 5;
    var row  = newRows[i];
    var cat  = String(row[0] || '').trim();
    var item = String(row[2] || '').trim();

    sheet.setRowHeight(rn, 22);

    // ── สูตร จ่ายจริง (col E) ──────────────────────────────────────────────
    // แถวหมวด: SUMIFS category เท่านั้น
    // แถว item: SUMIFS category + item
    var fActual, fRemain;
    if (!item) {
      // category header row
      fActual = '=IFERROR(SUMIFS(' + SN + '!$D:$D,' + SN + '!$B:$B,$A' + rn + '),0)';
      fRemain = '=$B' + rn + '-$E' + rn;
    } else {
      // item row
      fActual = '=IFERROR(SUMIFS(' + SN + '!$D:$D,' + SN + '!$B:$B,$A' + rn + ',' + SN + '!$C:$C,$C' + rn + '),0)';
      fRemain = '=$D' + rn + '-$E' + rn;
    }
    sheet.getRange(rn, 5).setFormula(fActual);
    sheet.getRange(rn, 6).setFormula(fRemain);

    // ── สีแต่ละแถว ────────────────────────────────────────────────────────
    if (!item) {
      // category header
      sheet.getRange(rn, 1, 1, 4)
        .setBackground(C_CAT_BG).setFontColor(C_TEXT).setFontWeight('bold').setFontSize(10);
      sheet.getRange(rn, 5)
        .setBackground(C_ACT_CAT).setFontColor(C_TEXT).setFontWeight('bold').setFontSize(10)
        .setHorizontalAlignment('right').setNumberFormat('#,##0');
      sheet.getRange(rn, 6)
        .setBackground(C_CAT_BG).setFontColor(C_TEXT).setFontWeight('bold').setFontSize(10)
        .setHorizontalAlignment('right').setNumberFormat('#,##0');
      sheet.getRange(rn, 1).setHorizontalAlignment('left');
      sheet.getRange(rn, 2).setHorizontalAlignment('right').setNumberFormat('#,##0');
      sheet.getRange(rn, 3).setHorizontalAlignment('left');
      sheet.getRange(rn, 4).setHorizontalAlignment('right').setNumberFormat('#,##0');
      itemIdx = 0;
    } else {
      // item row
      var bg = (itemIdx % 2 === 0) ? C_ODD : C_EVEN;
      sheet.getRange(rn, 1, 1, 4)
        .setBackground(bg).setFontColor(C_TEXT).setFontWeight('normal').setFontSize(10);
      sheet.getRange(rn, 5)
        .setBackground(C_ACT_ITEM).setFontColor(C_TEXT).setFontWeight('normal').setFontSize(10)
        .setHorizontalAlignment('right').setNumberFormat('#,##0');
      sheet.getRange(rn, 6)
        .setBackground(bg).setFontColor(C_TEXT).setFontWeight('normal').setFontSize(10)
        .setHorizontalAlignment('right').setNumberFormat('#,##0');
      sheet.getRange(rn, 1).setHorizontalAlignment('left');
      sheet.getRange(rn, 2).setHorizontalAlignment('right').setNumberFormat('#,##0');
      sheet.getRange(rn, 3).setHorizontalAlignment('left');
      sheet.getRange(rn, 4).setHorizontalAlignment('right').setNumberFormat('#,##0');
      itemIdx++;
    }
  }

  // ── 12. เส้นกรอบ ──────────────────────────────────────────────────────────
  sheet.getRange(4, 1, newRows.length + 1, 6)
    .setBorder(true, true, true, true, true, true,
               C_BORDER, SpreadsheetApp.BorderStyle.SOLID);

  // ── 13. แถวสรุปรวม ────────────────────────────────────────────────────────
  var sumRow = newRows.length + 5;
  sheet.setRowHeight(sumRow, 28);
  var sumRange = sheet.getRange(sumRow, 1, 1, 6);
  sumRange.setBackground('#7a3f4a').setFontColor('#ffffff').setFontWeight('bold').setFontSize(11);

  // สูตรรวมทั้งหมด (ใช้ SUMPRODUCT กรองเฉพาะแถว category header ที่ C="")
  var dataRange5  = 5;
  var dataRangeN  = newRows.length + 4;
  var fTotalBudget = totalBudget;  // ค่าตรง (เร็วกว่า)
  var fTotalActual = '=IFERROR(SUM(' + SN + '!D4:D10000),0)';
  var fTotalRemain = '=' + fTotalBudget + '-' + 'F' + sumRow;

  sheet.getRange(sumRow, 1).setValue('💰  รวมทั้งหมด').setHorizontalAlignment('left');
  sheet.getRange(sumRow, 2).setValue(fTotalBudget).setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(sumRow, 3).setValue('');
  sheet.getRange(sumRow, 4).setValue('');
  sheet.getRange(sumRow, 5).setFormula(fTotalActual).setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(sumRow, 6).setFormula('=B' + sumRow + '-E' + sumRow)
    .setHorizontalAlignment('right').setNumberFormat('#,##0');

  return {
    ok:  true,
    msg: '✅ จัดรูปแบบ sheet งบประมาณ เสร็จสมบูรณ์ (' + newRows.length + ' แถวข้อมูล + SUMIF จ่ายจริง)'
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// FORMAT SUMMARY SHEET  (สรุปภาพรวม)
// ─────────────────────────────────────────────────────────────────────────────
function formatSummarySheet(ss) {
  var budgetSheet = ss.getSheetByName('งบประมาณ');
  var expSheet    = ss.getSheetByName('บันทึกค่าใช้จ่าย');

  if (!budgetSheet) return { ok: false, msg: 'ไม่พบ sheet งบประมาณ — รัน format_budget ก่อน' };
  if (!expSheet)    return { ok: false, msg: 'ไม่พบ sheet บันทึกค่าใช้จ่าย' };

  // อ่าน budget categories
  var dataStart = budgetDataStart(budgetSheet);
  var lastRow   = budgetSheet.getLastRow();
  if (lastRow < dataStart) return { ok: false, msg: 'sheet งบประมาณว่างเปล่า — sync ข้อมูลก่อน' };

  var rawRows = budgetSheet.getRange(dataStart, 1, lastRow - dataStart + 1, 4).getValues();
  var cats    = parseBudgetRows(rawRows);
  if (cats.length === 0) return { ok: false, msg: 'ไม่มีข้อมูลงบประมาณ' };

  // ── สร้าง / ล้าง sheet สรุปภาพรวม ────────────────────────────────────────
  var sheet = ss.getSheetByName('สรุปภาพรวม');
  if (!sheet) {
    sheet = ss.insertSheet('สรุปภาพรวม');
  } else {
    sheet.clear();
    sheet.clearFormats();
  }

  // ── column widths ─────────────────────────────────────────────────────────
  sheet.setColumnWidth(1, 215);   // A หมวดหมู่
  sheet.setColumnWidth(2, 145);   // B งบประมาณ
  sheet.setColumnWidth(3, 145);   // C จ่ายจริง
  sheet.setColumnWidth(4, 145);   // D คงเหลือ
  sheet.setColumnWidth(5, 100);   // E % ใช้ไป
  sheet.setColumnWidth(6, 110);   // F สถานะ

  // ── Row 1: Title ──────────────────────────────────────────────────────────
  sheet.setRowHeight(1, 48);
  sheet.getRange(1, 1, 1, 6).merge()
    .setValue('📊  สรุปภาพรวมงบประมาณ  ·  Family Witness Dinner')
    .setBackground('#7a3f4a').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(14)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  // ── Row 2: Event info ─────────────────────────────────────────────────────
  sheet.setRowHeight(2, 32);
  sheet.getRange(2, 1, 1, 6).merge()
    .setValue('📅  28 พฤศจิกายน 2569  ·  TARA Terrace  ·  16:00 น.')
    .setBackground('#b5838d').setFontColor('#ffffff')
    .setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle');

  // ── Row 3: เส้นคั่น ───────────────────────────────────────────────────────
  sheet.setRowHeight(3, 6);
  sheet.getRange(3, 1, 1, 6).merge().setBackground('#e8c4c4');

  // ── Rows 4-7: กล่องสรุปภาพรวม ─────────────────────────────────────────────
  var SN_B = "'งบประมาณ'";
  var SN_E = "'บันทึกค่าใช้จ่าย'";
  var totalBudget = 0;
  for (var ti = 0; ti < cats.length; ti++) totalBudget += cats[ti].budget;

  sheet.setRowHeight(4, 26);
  sheet.getRange(4, 1, 1, 6).merge()
    .setValue('💡 ภาพรวมทั้งหมด')
    .setBackground('#9a6472').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('left');

  // Row 5: Labels
  sheet.setRowHeight(5, 22);
  sheet.getRange(5, 1, 1, 3)
    .setValues([['งบประมาณรวม (บาท)', 'จ่ายจริงรวม (บาท)', 'คงเหลือ (บาท)']])
    .setBackground('#f4d9d0').setFontColor('#3d2c2c')
    .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');
  sheet.getRange(5, 4, 1, 3)
    .setValues([['% ใช้งบแล้ว', 'รายการค่าใช้จ่าย', 'อัปเดตล่าสุด']])
    .setBackground('#f4d9d0').setFontColor('#3d2c2c')
    .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');

  // Row 6: Values with formulas
  sheet.setRowHeight(6, 28);
  sheet.getRange(6, 1).setValue(totalBudget)
    .setBackground('#fdf8f6').setFontColor('#3d2c2c').setFontWeight('bold').setFontSize(13)
    .setHorizontalAlignment('center').setNumberFormat('#,##0');
  sheet.getRange(6, 2).setFormula('=IFERROR(SUM(' + SN_E + '!D4:D10000),0)')
    .setBackground('#fef3d0').setFontColor('#3d2c2c').setFontWeight('bold').setFontSize(13)
    .setHorizontalAlignment('center').setNumberFormat('#,##0');
  sheet.getRange(6, 3).setFormula('=A6-B6')
    .setBackground('#fdf8f6').setFontColor('#3d2c2c').setFontWeight('bold').setFontSize(13)
    .setHorizontalAlignment('center').setNumberFormat('#,##0');
  sheet.getRange(6, 4).setFormula('=IFERROR(B6/A6,0)')
    .setBackground('#fef3d0').setFontColor('#3d2c2c').setFontWeight('bold').setFontSize(13)
    .setHorizontalAlignment('center').setNumberFormat('0.0%');
  sheet.getRange(6, 5).setFormula('=IFERROR(COUNTA(' + SN_E + '!C4:C10000),0)')
    .setBackground('#fdf8f6').setFontColor('#3d2c2c').setFontWeight('bold').setFontSize(13)
    .setHorizontalAlignment('center');
  sheet.getRange(6, 6).setValue(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm'))
    .setBackground('#fef3d0').setFontColor('#7a5c5c').setFontSize(10)
    .setHorizontalAlignment('center');

  // Row 7: เส้นคั่น
  sheet.setRowHeight(7, 10);
  sheet.getRange(7, 1, 1, 6).merge().setBackground('#e8c4c4');

  // ── Row 8: หัวตาราง category ─────────────────────────────────────────────
  sheet.setRowHeight(8, 28);
  sheet.getRange(8, 1, 1, 6)
    .setValues([['หมวดหมู่', 'งบประมาณ', 'จ่ายจริง', 'คงเหลือ', '% ใช้ไป', 'สถานะ']])
    .setBackground('#c9a84c').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');

  sheet.setFrozenRows(8);

  // ── Row 9+: ข้อมูลแต่ละหมวดหมู่ ──────────────────────────────────────────
  var C_BORDER = '#d4a0a8';
  var C_ODD    = '#ffffff';
  var C_EVEN   = '#fdf8f6';

  for (var ci = 0; ci < cats.length; ci++) {
    var c  = cats[ci];
    var rn = ci + 9;
    sheet.setRowHeight(rn, 24);

    var bg = (ci % 2 === 0) ? C_ODD : C_EVEN;
    sheet.getRange(rn, 1, 1, 6)
      .setBackground(bg).setFontColor('#3d2c2c').setFontSize(10);

    // A: ชื่อหมวด
    sheet.getRange(rn, 1).setValue(c.cat)
      .setFontWeight('bold').setHorizontalAlignment('left');

    // B: งบประมาณ (ค่าตรงจาก cats ที่อ่านมาแล้ว)
    sheet.getRange(rn, 2).setValue(c.budget)
      .setHorizontalAlignment('right').setNumberFormat('#,##0');

    // C: จ่ายจริง → SUMIF จาก บันทึกค่าใช้จ่าย
    var fAct = '=IFERROR(SUMIFS(' + SN_E + '!$D:$D,' + SN_E + '!$B:$B,"' + c.cat + '"),0)';
    sheet.getRange(rn, 3).setFormula(fAct)
      .setHorizontalAlignment('right').setNumberFormat('#,##0');

    // D: คงเหลือ = B - C
    sheet.getRange(rn, 4).setFormula('=B' + rn + '-C' + rn)
      .setHorizontalAlignment('right').setNumberFormat('#,##0');

    // E: % ใช้ไป = C / B
    sheet.getRange(rn, 5).setFormula('=IFERROR(C' + rn + '/B' + rn + ',0)')
      .setHorizontalAlignment('center').setNumberFormat('0.0%');

    // F: สถานะ → ข้อความตามเปอร์เซ็นต์
    sheet.getRange(rn, 6)
      .setFormula('=IF(E' + rn + '>1,"🔴 เกินงบ",IF(E' + rn + '>0.9,"⚠️ ใกล้เต็ม","✅ ปกติ"))')
      .setHorizontalAlignment('center').setFontSize(10);
  }

  // ── แถวรวม ────────────────────────────────────────────────────────────────
  var totalRow = cats.length + 9;
  sheet.setRowHeight(totalRow, 26);
  sheet.getRange(totalRow, 1, 1, 6)
    .setBackground('#9a6472').setFontColor('#ffffff').setFontWeight('bold').setFontSize(11);
  sheet.getRange(totalRow, 1).setValue('💰  รวมทั้งหมด').setHorizontalAlignment('left');
  sheet.getRange(totalRow, 2).setValue(totalBudget).setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(totalRow, 3)
    .setFormula('=SUM(C9:C' + (totalRow - 1) + ')')
    .setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(totalRow, 4)
    .setFormula('=B' + totalRow + '-C' + totalRow)
    .setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(totalRow, 5)
    .setFormula('=IFERROR(C' + totalRow + '/B' + totalRow + ',0)')
    .setHorizontalAlignment('center').setNumberFormat('0.0%');
  sheet.getRange(totalRow, 6).setValue('');

  // ── เส้นกรอบ ──────────────────────────────────────────────────────────────
  sheet.getRange(8, 1, cats.length + 2, 6)
    .setBorder(true, true, true, true, true, true,
               C_BORDER, SpreadsheetApp.BorderStyle.SOLID);

  // ── กล่อง summary row 5-6 border ─────────────────────────────────────────
  sheet.getRange(5, 1, 2, 6)
    .setBorder(true, true, true, true, true, false,
               C_BORDER, SpreadsheetApp.BorderStyle.SOLID);

  return {
    ok:  true,
    msg: '✅ จัดรูปแบบ sheet สรุปภาพรวม เสร็จสมบูรณ์ (' + cats.length + ' หมวดหมู่)'
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// UPDATE "Summary" AND "Dashboard" SHEETS
// ทั้งสองใช้ layout เดียวกัน: KPI รวม (row 5-6) + ตารางแยกหมวด (row 9+)
// สูตร SUMIF ดึงตรงจาก 'บันทึกค่าใช้จ่าย' — ไม่ขึ้นกับโครงสร้าง งบประมาณ
// ─────────────────────────────────────────────────────────────────────────────
function updateSummarySheetGS(ss) {
  return rebuildOverviewSheet(ss, 'Summary',
    '📊  Summary – งบประมาณ vs ค่าใช้จ่ายจริง  ·  Family Witness Dinner');
}

function updateDashboardSheetGS(ss) {
  return rebuildOverviewSheet(ss, 'Dashboard',
    '📊  Dashboard – ภาพรวมค่าใช้จ่าย  ·  Family Witness Dinner');
}

function rebuildOverviewSheet(ss, sheetName, title) {
  var expSheet = ss.getSheetByName('บันทึกค่าใช้จ่าย');
  if (!expSheet) return { ok: false, msg: 'ไม่พบ sheet บันทึกค่าใช้จ่าย' };

  var cats = getBudget(ss);
  if (!cats.length) return { ok: false, msg: 'ไม่มีข้อมูลงบประมาณ — sync ข้อมูลก่อน' };

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
    sheet.clearFormats();
    try { sheet.getRange(1, 1, 1, 6).breakApart(); } catch(ex) {}
  }

  var SN_E = "'บันทึกค่าใช้จ่าย'";
  var totalBudget = 0;
  for (var ti = 0; ti < cats.length; ti++) totalBudget += cats[ti].budget;

  // ── คอลัมน์ ─────────────────────────────────────────────────────────────
  sheet.setColumnWidth(1, 215);  // หมวดหมู่
  sheet.setColumnWidth(2, 145);  // งบประมาณ
  sheet.setColumnWidth(3, 145);  // จ่ายจริง
  sheet.setColumnWidth(4, 145);  // คงเหลือ
  sheet.setColumnWidth(5, 100);  // %
  sheet.setColumnWidth(6, 120);  // สถานะ

  // ── Row 1: Title ──────────────────────────────────────────────────────────
  sheet.setRowHeight(1, 48);
  sheet.getRange(1, 1, 1, 6).merge()
    .setValue(title)
    .setBackground('#7a3f4a').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(14)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  // ── Row 2: Event info ─────────────────────────────────────────────────────
  sheet.setRowHeight(2, 32);
  sheet.getRange(2, 1, 1, 6).merge()
    .setValue('📅  28 พฤศจิกายน 2569  ·  TARA Terrace  ·  16:00 น.  ·  งบรวม ' +
              totalBudget.toLocaleString() + ' บาท')
    .setBackground('#b5838d').setFontColor('#ffffff')
    .setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle');

  // ── Row 3: Separator ──────────────────────────────────────────────────────
  sheet.setRowHeight(3, 6);
  sheet.getRange(3, 1, 1, 6).merge().setBackground('#e8c4c4');

  // ── Row 4: KPI section label ──────────────────────────────────────────────
  sheet.setRowHeight(4, 26);
  sheet.getRange(4, 1, 1, 6).merge()
    .setValue('💡 ภาพรวมทั้งหมด')
    .setBackground('#9a6472').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('left');

  // ── Row 5: KPI labels ─────────────────────────────────────────────────────
  sheet.setRowHeight(5, 22);
  sheet.getRange(5, 1, 1, 6)
    .setValues([['งบประมาณรวม (บาท)', 'จ่ายจริงรวม (บาท)', 'คงเหลือ (บาท)',
                 '% ใช้งบแล้ว', 'จำนวนรายการ', 'อัปเดต']])
    .setBackground('#f4d9d0').setFontColor('#3d2c2c')
    .setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');

  // ── Row 6: KPI values ─────────────────────────────────────────────────────
  sheet.setRowHeight(6, 30);
  sheet.getRange(6, 1).setValue(totalBudget)
    .setBackground('#fdf8f6').setFontColor('#7a3f4a').setFontWeight('bold').setFontSize(15)
    .setHorizontalAlignment('center').setNumberFormat('#,##0');
  sheet.getRange(6, 2).setFormula('=IFERROR(SUM(' + SN_E + '!D4:D10000),0)')
    .setBackground('#fef3d0').setFontColor('#9a6472').setFontWeight('bold').setFontSize(15)
    .setHorizontalAlignment('center').setNumberFormat('#,##0');
  sheet.getRange(6, 3).setFormula('=A6-B6')
    .setBackground('#fdf8f6').setFontColor('#5a9e6f').setFontWeight('bold').setFontSize(15)
    .setHorizontalAlignment('center').setNumberFormat('#,##0');
  sheet.getRange(6, 4).setFormula('=IFERROR(B6/A6,0)')
    .setBackground('#fef3d0').setFontColor('#c9a84c').setFontWeight('bold').setFontSize(15)
    .setHorizontalAlignment('center').setNumberFormat('0.0%');
  sheet.getRange(6, 5).setFormula('=IFERROR(COUNTA(' + SN_E + '!C4:C10000),0)')
    .setBackground('#fdf8f6').setFontColor('#3d2c2c').setFontWeight('bold').setFontSize(13)
    .setHorizontalAlignment('center');
  sheet.getRange(6, 6)
    .setValue(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm'))
    .setBackground('#fef3d0').setFontColor('#7a5c5c').setFontSize(10)
    .setHorizontalAlignment('center');

  // ── Row 7: Separator ──────────────────────────────────────────────────────
  sheet.setRowHeight(7, 10);
  sheet.getRange(7, 1, 1, 6).merge().setBackground('#e8c4c4');

  // ── Row 8: ตารางหัวคอลัมน์ ────────────────────────────────────────────────
  sheet.setRowHeight(8, 28);
  sheet.getRange(8, 1, 1, 6)
    .setValues([['หมวดหมู่', 'งบประมาณ', 'จ่ายจริง', 'คงเหลือ', '% ใช้ไป', 'สถานะ']])
    .setBackground('#c9a84c').setFontColor('#ffffff')
    .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center');
  sheet.setFrozenRows(8);

  // ── Row 9+: ข้อมูลแต่ละหมวดหมู่ ──────────────────────────────────────────
  var C_ODD    = '#ffffff';
  var C_EVEN   = '#fdf8f6';
  var C_BORDER = '#d4a0a8';

  for (var ci = 0; ci < cats.length; ci++) {
    var c  = cats[ci];
    var rn = ci + 9;
    sheet.setRowHeight(rn, 24);

    var bg = (ci % 2 === 0) ? C_ODD : C_EVEN;
    sheet.getRange(rn, 1, 1, 6).setBackground(bg).setFontColor('#3d2c2c').setFontSize(10);

    sheet.getRange(rn, 1).setValue(c.cat).setFontWeight('bold').setHorizontalAlignment('left');
    sheet.getRange(rn, 2).setValue(c.budget).setHorizontalAlignment('right').setNumberFormat('#,##0');

    // จ่ายจริง: SUMIF จาก บันทึกค่าใช้จ่าย ตรงๆ
    var fAct = '=IFERROR(SUMIFS(' + SN_E + '!$D:$D,' + SN_E + '!$B:$B,"' + c.cat + '"),0)';
    sheet.getRange(rn, 3).setFormula(fAct).setHorizontalAlignment('right').setNumberFormat('#,##0');

    // คงเหลือ = งบ - จ่ายจริง
    sheet.getRange(rn, 4).setFormula('=B' + rn + '-C' + rn)
      .setHorizontalAlignment('right').setNumberFormat('#,##0');

    // % ใช้ไป
    sheet.getRange(rn, 5).setFormula('=IFERROR(C' + rn + '/B' + rn + ',0)')
      .setHorizontalAlignment('center').setNumberFormat('0.0%');

    // สถานะ
    sheet.getRange(rn, 6)
      .setFormula('=IF(E' + rn + '>1,"🔴 เกินงบ",IF(E' + rn + '>0.9,"⚠️ ใกล้เต็ม","✅ ปกติ"))')
      .setHorizontalAlignment('center').setFontSize(10);
  }

  // ── แถวรวม ────────────────────────────────────────────────────────────────
  var totalRow = cats.length + 9;
  sheet.setRowHeight(totalRow, 26);
  sheet.getRange(totalRow, 1, 1, 6)
    .setBackground('#9a6472').setFontColor('#ffffff').setFontWeight('bold').setFontSize(11);
  sheet.getRange(totalRow, 1).setValue('💰  รวมทั้งหมด').setHorizontalAlignment('left');
  sheet.getRange(totalRow, 2).setValue(totalBudget)
    .setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(totalRow, 3)
    .setFormula('=SUM(C9:C' + (totalRow - 1) + ')')
    .setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(totalRow, 4)
    .setFormula('=B' + totalRow + '-C' + totalRow)
    .setHorizontalAlignment('right').setNumberFormat('#,##0');
  sheet.getRange(totalRow, 5)
    .setFormula('=IFERROR(C' + totalRow + '/B' + totalRow + ',0)')
    .setHorizontalAlignment('center').setNumberFormat('0.0%');
  sheet.getRange(totalRow, 6).setValue('');

  // ── เส้นกรอบ ──────────────────────────────────────────────────────────────
  sheet.getRange(8, 1, cats.length + 2, 6)
    .setBorder(true, true, true, true, true, true,
               C_BORDER, SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(5, 1, 2, 6)
    .setBorder(true, true, true, true, true, false,
               C_BORDER, SpreadsheetApp.BorderStyle.SOLID);

  return {
    ok:  true,
    msg: '✅ อัปเดต sheet "' + sheetName + '" เสร็จ (' + cats.length +
         ' หมวดหมู่ + SUMIF จ่ายจริง/คงเหลือ)'
  };
}

// ── Trigger จาก Apps Script Editor ───────────────────────────────────────────
function doFormatBudget() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r  = formatBudgetSheet(ss);
  Logger.log(r.msg);
  SpreadsheetApp.getUi().alert(r.msg);
}

function doFormatSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r  = formatSummarySheet(ss);
  Logger.log(r.msg);
  SpreadsheetApp.getUi().alert(r.msg);
}

function doFormatAll() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rb = formatBudgetSheet(ss);
  var rs = formatSummarySheet(ss);
  Logger.log(rb.msg);
  Logger.log(rs.msg);
  SpreadsheetApp.getUi().alert(rb.msg + '\n' + rs.msg);
}

function doUpdateSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r  = fixDashboardSummaryFormulas(ss);
  Logger.log(r.msg);
  SpreadsheetApp.getUi().alert(r.msg);
}

function doUpdateDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r  = fixDashboardSummaryFormulas(ss);
  Logger.log(r.msg);
  SpreadsheetApp.getUi().alert(r.msg);
}

function doUpdateSummaryDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r  = fixDashboardSummaryFormulas(ss);
  Logger.log(r.msg);
  SpreadsheetApp.getUi().alert(r.msg);
}

// ─────────────────────────────────────────────────────────────────────────────
// FIX FORMULAS ใน "Dashboard" และ "Summary" — ไม่ rebuild, scan & patch เท่านั้น
// แก้: งบประมาณ (SUMIF จาก งบประมาณ!B), จ่ายจริง (SUMIF จาก บันทึกค่าใช้จ่าย!D),
//       คงเหลือ (งบ-จ่าย), % (จ่าย/งบ), สถานะ (IF)
// ─────────────────────────────────────────────────────────────────────────────
function fixDashboardSummaryFormulas(ss) {
  var SN_B = "'งบประมาณ'";
  var SN_E = "'บันทึกค่าใช้จ่าย'";
  var cats = [
    'สถานที่จัดงานและอาหาร','ชุดและความงาม','ผู้แลงาน',
    'งานภาพและวีดีโอ','การ์ดและของขวัญ','ความบันเทิง'
  ];

  function colLetter(n) {
    var s = '';
    while (n > 0) { s = String.fromCharCode(64+(n%26||26))+s; n=Math.floor((n-1)/26); }
    return s;
  }

  // งบรวม = SUMIF หมวดหมู่จาก งบประมาณ!B (เฉพาะ category header row ที่ C='')
  var fTotalBudget = '=IFERROR(' + cats.map(function(c) {
    return 'SUMIF('+SN_B+'!$A:$A,"'+c+'",'+SN_B+'!$B:$B)';
  }).join('+') + ',0)';

  // จ่ายจริงรวม = SUM จาก บันทึกค่าใช้จ่าย
  var fTotalActual = '=IFERROR(SUM('+SN_E+'!D4:D10000),0)';

  var results = [];

  ['Dashboard','Summary'].forEach(function(sheetName) {
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) { results.push(sheetName+': ไม่พบ sheet'); return; }

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (!lastRow || !lastCol) { results.push(sheetName+': ว่างเปล่า'); return; }

    var data = sheet.getRange(1,1,lastRow,lastCol).getValues();

    // ── A: แก้ KPI section (Dashboard: งบประมาณรวม / จ่ายไปแล้ว / คงเหลือ / %) ──
    if (sheetName === 'Dashboard') {
      var kpi = {};
      for (var r=0; r<data.length; r++) {
        for (var c=0; c<data[r].length; c++) {
          var v = String(data[r][c]).trim();
          if (v.indexOf('งบประมาณรวม') >= 0)  kpi.budget = {r:r,c:c};
          if (v.indexOf('จ่ายไปแล้ว')  >= 0)  kpi.actual = {r:r,c:c};
          if (v.indexOf('คงเหลือ')     >= 0 && v.indexOf('(บาท)') >= 0) kpi.remain = {r:r,c:c};
          if (v.indexOf('% งบที่ใช้ไป') >= 0) kpi.pct    = {r:r,c:c};
        }
      }
      if (kpi.budget) {
        var vCol   = kpi.budget.c + 2;   // 1-based column ของ value cell
        var vLet   = colLetter(vCol);
        var budR   = kpi.budget.r + 1;
        sheet.getRange(budR, vCol).setFormula(fTotalBudget).setNumberFormat('#,##0');
        if (kpi.actual) {
          var actR = kpi.actual.r + 1;
          sheet.getRange(actR, vCol).setFormula(fTotalActual).setNumberFormat('#,##0');
          if (kpi.remain) {
            var remR = kpi.remain.r + 1;
            sheet.getRange(remR, vCol)
              .setFormula('='+vLet+budR+'-'+vLet+actR).setNumberFormat('#,##0');
          }
          if (kpi.pct) {
            var pctR = kpi.pct.r + 1;
            sheet.getRange(pctR, vCol)
              .setFormula('=IFERROR('+vLet+actR+'/'+vLet+budR+',0)').setNumberFormat('0.0%');
          }
        }
      }
    }

    // ── B: หา header row ของตารางงบประมาณ (มี หมวดหมู่/งบประมาณ/จ่ายจริง/คงเหลือ) ──
    var headerRow=-1, ci=-1, bi=-1, ai=-1, ri=-1, pi=-1, si=-1;
    for (var r2=0; r2<data.length; r2++) {
      var tc=-1,tb=-1,ta=-1,tr=-1,tp=-1,ts=-1;
      for (var c2=0; c2<data[r2].length; c2++) {
        var v2 = String(data[r2][c2]).trim();
        if (v2==='หมวดหมู่')                        tc=c2;
        if (v2==='งบประมาณ')                        tb=c2;
        if (v2==='จ่ายจริง')                        ta=c2;
        if (v2==='คงเหลือ'||v2==='ส่วนต่าง')       tr=c2;
        if (v2.indexOf('%')>=0 && v2.length<=15)    tp=c2;
        if (v2==='สถานะ')                            ts=c2;
      }
      if (tc>=0 && tb>=0 && ta>=0 && tr>=0) {
        headerRow=r2; ci=tc; bi=tb; ai=ta; ri=tr; pi=tp; si=ts; break;
      }
    }
    if (headerRow<0) { results.push(sheetName+': ไม่พบหัวตาราง'); return; }

    var budL=colLetter(bi+1), actL=colLetter(ai+1), remL=colLetter(ri+1);
    var pctL=pi>=0?colLetter(pi+1):null, statL=si>=0?colLetter(si+1):null;
    var catL=colLetter(ci+1);
    var updated=0;

    // ── C: วนแต่ละแถวข้อมูลใต้ header ──────────────────────────────────────
    for (var r3=headerRow+1; r3<data.length; r3++) {
      var catVal = String(data[r3][ci]).trim();
      var isTotal = (catVal==='รวมทั้งหมด');
      var isCat   = (cats.indexOf(catVal)>=0);
      if (!isTotal && !isCat) continue;

      var rn = r3+1;
      var catRef = catL+rn;

      // งบประมาณ
      sheet.getRange(rn, bi+1)
        .setFormula(isTotal ? fTotalBudget :
          '=IFERROR(SUMIF('+SN_B+'!$A:$A,'+catRef+','+SN_B+'!$B:$B),0)')
        .setNumberFormat('#,##0');

      // จ่ายจริง
      sheet.getRange(rn, ai+1)
        .setFormula(isTotal ? fTotalActual :
          '=IFERROR(SUMIF('+SN_E+'!$B:$B,'+catRef+','+SN_E+'!$D:$D),0)')
        .setNumberFormat('#,##0');

      // คงเหลือ
      sheet.getRange(rn, ri+1)
        .setFormula('='+budL+rn+'-'+actL+rn)
        .setNumberFormat('#,##0');

      // %
      if (pi>=0) {
        sheet.getRange(rn, pi+1)
          .setFormula('=IFERROR('+actL+rn+'/'+budL+rn+',0)')
          .setNumberFormat('0.0%');
      }

      // สถานะ
      if (si>=0 && pi>=0) {
        sheet.getRange(rn, si+1)
          .setFormula('=IF('+pctL+rn+'>1,"🔴 เกินงบ",IF('+pctL+rn+'>0.9,"⚠ ใกล้เต็ม","✅ ปกติ"))');
      }

      updated++;
    }

    results.push(sheetName+': อัปเดตสูตร '+updated+' แถว ✅');
  });

  return { ok:true, msg: results.join('\n') };
}

// --- GUESTS ------------------------------------------------------------------
function getGuests(ss) {
  var sheet = ss.getSheetByName('แขก');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var data   = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  var guests = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    // คอลัมน์: ชื่อ(1) ฝั่ง(2) เบอร์(3) ความสัมพันธ์(4) ที่นั่ง(5) สถานะ(6) อีเมล(7) คำอวยพร(8) รูป(9) วันที่(10) หมายเหตุ(11)
    guests.push({
      id:       i + 1,
      name:     String(row[0] || ''),
      side:     String(row[1] || 'เอ็ม'),
      phone:    String(row[2] || ''),
      relation: String(row[3] || ''),
      seats:    parseInt(row[4]) || 1,
      status:   String(row[5] || 'pending'),
      email:    String(row[6] || ''),
      blessing: String(row[7] || ''),
      photoURL: String(row[8] || ''),
      date:     String(row[9] || ''),
      note:     String(row[10] || '')
    });
  }
  return guests;
}

function saveGuests(ss, guests) {
  var sheet = ss.getSheetByName('แขก');
  if (!sheet) {
    sheet = ss.insertSheet('แขก');
    sheet.getRange(1, 1, 1, GUEST_HEADERS.length).setValues([GUEST_HEADERS])
      .setFontWeight('bold').setBackground('#f4d9d0');
    sheet.setFrozenRows(1);
  }

  var lastRow = sheet.getLastRow();
  var lastCol = Math.max(sheet.getLastColumn(), 11);
  if (lastRow >= 2) sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  if (!guests || !guests.length) return;

  var rows = [];
  for (var i = 0; i < guests.length; i++) {
    var g = guests[i];
    // เขียน 11 คอลัมน์ — เก็บ อีเมล/คำอวยพร/รูป/วันที่ ของ RSVP ไว้ (มาจาก object ที่ getGuests ส่งมา)
    rows.push([
      g.name || '', g.side || '', g.phone || '', g.relation || '',
      g.seats || 1, g.status || 'pending',
      g.email || '', g.blessing || '', g.photoURL || '', g.date || '', g.note || ''
    ]);
  }
  sheet.getRange(2, 1, rows.length, 11).setValues(rows);
}

// --- INVITE LINKS -------------------------------------------------------
var LINK_HEADERS = ['slug', 'ชื่อกลุ่ม', 'สถานะ', 'วันที่สร้าง'];

function getLinks(ss) {
  var sheet = ss.getSheetByName('ลิงก์เชิญ');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  var links = [];
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    links.push({
      slug:      String(row[0] || '').trim(),
      name:      String(row[1] || '').trim(),
      active:    String(row[2] || '').trim() === 'open',
      createdAt: String(row[3] || '')
    });
  }
  return links;
}

function saveLinks(ss, links) {
  var sheet = ss.getSheetByName('ลิงก์เชิญ');
  if (!sheet) {
    sheet = ss.insertSheet('ลิงก์เชิญ');
    sheet.getRange(1, 1, 1, LINK_HEADERS.length)
      .setValues([LINK_HEADERS])
      .setFontWeight('bold')
      .setBackground('#f4d9d0');
    sheet.setFrozenRows(1);
    [160, 200, 80, 180].forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
  }
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) sheet.getRange(2, 1, lastRow - 1, 4).clearContent();
  if (!links || !links.length) return;
  var rows = links.map(function(lk) {
    return [
      lk.slug || '',
      lk.name || '',
      lk.active ? 'open' : 'closed',
      lk.createdAt || ''
    ];
  });
  sheet.getRange(2, 1, rows.length, 4).setValues(rows);
}

// ตรวจสอบ slug เดียว — ใช้จาก invite.html ผ่าน ?action=check_link&slug=xxx
function checkLink(ss, slug) {
  if (!slug) return { status: 'ok', active: false, reason: 'no_slug' };
  var links = getLinks(ss);
  var found = null;
  for (var i = 0; i < links.length; i++) {
    if (links[i].slug === slug) { found = links[i]; break; }
  }
  if (!found)        return { status: 'ok', active: false, reason: 'not_found' };
  if (!found.active) return { status: 'ok', active: false, reason: 'closed', name: found.name };
  return { status: 'ok', active: true, name: found.name };
}

// ============================================================
//  DONATION — รับสลิปโอนเงิน + OCR ด้วย Gemini
// ============================================================

var DONATE_HEADERS = ['วันที่', 'ชื่อผู้โอน', 'ยอด (บาท)', 'ลิงก์สลิป', 'หมายเหตุ'];
// ── อ่านยอดจากสลิปด้วย Gemini Vision ──────────────────────────
// ลำดับ model ที่จะลอง (เจอ 404 = ลองตัวถัดไป)
// 25 ส.ค. 2569: ทดสอบกับ key จริงแล้ว gemini-flash-latest ใช้ได้
//   ส่วน gemini-2.5-flash-lite / 2.5-flash ถูก Google ปิดสำหรับ user ใหม่
//   ("no longer available to new users ... use models/gemini-3.5-flash-lite")
// ถ้าเปลี่ยน key แล้วอ่านไม่ได้ ให้รันเมนู "📋 ดู model ที่ key นี้ใช้ได้"
var GEMINI_MODELS = [
  'gemini-flash-latest',
  'gemini-3.5-flash-lite',
  'gemini-3.5-flash',
  'gemini-flash-lite-latest'
];

// model ที่เพิ่งใช้สำเร็จ — จำไว้ลองก่อนเป็นตัวแรก ไม่ต้องเสีย request ไปกับตัวที่ 404
var GEMINI_MODEL_CACHE_KEY = 'GEMINI_MODEL_OK';

function getGeminiApiKey_() {
  return PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '';
}

// เรียง model ให้ตัวที่เคยสำเร็จมาก่อน
function geminiModelOrder_() {
  var cached = PropertiesService.getScriptProperties().getProperty(GEMINI_MODEL_CACHE_KEY);
  if (!cached) return GEMINI_MODELS.slice();
  var rest = GEMINI_MODELS.filter(function(m) { return m !== cached; });
  return [cached].concat(rest);
}

var SLIP_PROMPT =
  'Look at this Thai bank transfer slip image. Find the transfer amount (ยอดโอนเงิน). ' +
  'It is the large prominent number on the slip (NOT account number, NOT date, NOT reference number, ' +
  'NOT the fee/ค่าธรรมเนียม which is usually 0.00). ' +
  'Reply with ONLY a plain number using a dot for the decimal point and NO thousands separators. ' +
  'Do not add currency, words, spaces or commas. ' +
  'Examples: a slip showing "399.00" -> 399.00 ; a slip showing "2,000.00" -> 2000.00 ; ' +
  'a slip showing "65.40" -> 65.40';

// ── แปลงข้อความยอดเป็นตัวเลข รองรับตัวคั่นหลักพันหลายแบบ ─────
// "2,000.00" | "2 000,00" | "2.000,00" | "1'234.50"  →  2000 / 2000 / 2000 / 1234.5
function parseSlipAmount_(raw) {
  if (!raw) return NaN;

  // ตัดตัวคั่นหลักพันที่ไม่ใช่ , และ . ออกก่อน (space, thin space, nbsp, apostrophe)
  var s = String(raw)
    .replace(/[\s   '’]/g, '')
    .replace(/[^\d.,]/g, ' ')
    .trim();

  // เก็บทุกก้อนตัวเลข แล้วเลือกก้อนที่มีจำนวนหลักมากที่สุด
  // (ยอดจริงมักยาวกว่าค่าธรรมเนียม 0.00 ที่อาจหลุดมาด้วย)
  var chunks = s.split(/\s+/).filter(function(c) { return /\d/.test(c); });
  if (!chunks.length) return NaN;

  var best = NaN, bestLen = -1;
  for (var i = 0; i < chunks.length; i++) {
    var c = chunks[i], n = NaN;

    if (/^\d{1,3}(,\d{3})+(\.\d{1,2})?$/.test(c)) {
      n = parseFloat(c.replace(/,/g, ''));                     // 2,000.00 (คอมมา = หลักพัน)
    } else if (/^\d{1,3}(\.\d{3})+(,\d{1,2})?$/.test(c)) {
      n = parseFloat(c.replace(/\./g, '').replace(',', '.'));  // 2.000,00 (แบบยุโรป)
    } else if (/^\d+,\d{1,2}$/.test(c)) {
      n = parseFloat(c.replace(',', '.'));                     // 65,40 (คอมมา = ทศนิยม)
    } else {
      n = parseFloat(c.replace(/,/g, ''));                     // 2000.00 / 399 / อื่น ๆ
    }

    var digits = c.replace(/\D/g, '').length;
    if (isFinite(n) && n > 0 && digits > bestLen) { best = n; bestLen = digits; }
  }
  return best;
}

// คืน { amount, error, model, httpCode, raw, finishReason, tokensIn, tokensOut }
// ไม่กลืน error เงียบ ๆ — ส่งสาเหตุกลับไปให้หน้าเว็บ/log ได้
function readSlipDetailed(base64, mimeType) {
  var out = { amount: '', error: '', model: '', httpCode: 0,
              raw: '', finishReason: '', tokensIn: 0, tokensOut: 0 };

  var apiKey = getGeminiApiKey_();
  if (!apiKey) {
    out.error = 'ยังไม่ได้ตั้ง GEMINI_API_KEY — เปิดชีต > เมนู "🤖 Gemini" > "ตั้งค่า API Key"';
    return out;
  }
  if (apiKey.indexOf('REPLACE_WITH') >= 0) {
    out.error = 'GEMINI_API_KEY ยังเป็นค่าตัวอย่าง (placeholder) — ตั้งค่า key จริงก่อน';
    return out;
  }
  if (!base64 || base64.length < 100) {
    out.error = 'ไม่ได้รับไฟล์รูปสลิป หรือรูปเล็กเกินไป';
    return out;
  }

  var payload = {
    contents: [{
      parts: [
        { inline_data: { mime_type: mimeType || 'image/jpeg', data: base64 } },
        { text: SLIP_PROMPT }
      ]
    }],
    generationConfig: {
      temperature: 0,
      // ต้องเผื่อไว้เยอะ — model รุ่นใหม่นับ thinking token รวมในลิมิตนี้ด้วย
      // ของเดิมตั้ง 64 ทำให้คำตอบถูกตัดกลาง ("2,000.00" กลายเป็น "2,")
      maxOutputTokens: 1024,
      thinkingConfig: { thinkingBudget: 0 }   // ขอให้ปิด thinking (บาง model อาจไม่รองรับ)
    }
  };

  var models = geminiModelOrder_();
  var errs   = [];

  for (var i = 0; i < models.length; i++) {
    var model = models[i];
    var url = 'https://generativelanguage.googleapis.com/v1beta/models/' +
              model + ':generateContent?key=' + encodeURIComponent(apiKey);

    var resp;
    try {
      resp = UrlFetchApp.fetch(url, {
        method: 'POST',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
    } catch (e) {
      errs.push(model + ': เชื่อมต่อไม่ได้ (' + e + ')');
      continue;
    }

    var code = resp.getResponseCode();
    var text = resp.getContentText();
    out.httpCode = code;
    out.model    = model;
    Logger.log('[' + model + '] HTTP ' + code);

    if (code === 200) {
      var json;
      try { json = JSON.parse(text); }
      catch (e) { errs.push(model + ': ตอบกลับไม่ใช่ JSON'); continue; }

      var cand = json.candidates && json.candidates[0];
      var u    = json.usageMetadata;
      if (u) {
        out.tokensIn  = u.promptTokenCount     || 0;
        out.tokensOut = u.candidatesTokenCount || 0;
        Logger.log('[' + model + '] tokens in=' + out.tokensIn + ' out=' + out.tokensOut +
                   ' thinking=' + (u.thoughtsTokenCount || 0) +
                   ' total=' + (u.totalTokenCount || 0));
      }

      out.finishReason = (cand && cand.finishReason) ? cand.finishReason : '';

      var raw = '';
      if (cand && cand.content && cand.content.parts) {
        for (var p = 0; p < cand.content.parts.length; p++) {
          if (cand.content.parts[p].text) raw += cand.content.parts[p].text;
        }
      }
      raw = raw.trim();
      out.raw = raw;
      Logger.log('[' + model + '] raw: [' + raw + '] finishReason=' + out.finishReason);

      if (!raw) {
        errs.push(model + ': ไม่มีข้อความตอบกลับ (finishReason: ' +
                  (out.finishReason || 'ไม่ทราบ') + ')');
        continue;
      }
      if (out.finishReason === 'MAX_TOKENS') {
        errs.push(model + ': คำตอบถูกตัดกลาง (MAX_TOKENS) raw="' + raw + '"');
        continue;                                   // ไม่เอาเลขที่อาจไม่ครบ
      }

      var num = parseSlipAmount_(raw);
      if (!(isFinite(num) && num > 0)) {
        errs.push(model + ': อ่านตัวเลขจากคำตอบไม่ได้ raw="' + raw + '"');
        continue;
      }

      // เก็บสตางค์ไว้ ไม่ปัดทิ้ง (399.50 ต้องไม่กลายเป็น 400)
      out.amount = String(Math.round(num * 100) / 100);
      out.error  = '';
      PropertiesService.getScriptProperties()
        .setProperty(GEMINI_MODEL_CACHE_KEY, model);   // จำไว้ใช้ก่อนรอบหน้า
      return out;
    }

    // ── ไม่ใช่ 200 → แปลง error ให้อ่านรู้เรื่อง ──
    var msg = '';
    try {
      var ej = JSON.parse(text);
      msg = (ej.error && ej.error.message) ? ej.error.message : text.substring(0, 200);
    } catch (e) { msg = text.substring(0, 200); }
    Logger.log('[' + model + '] error: ' + msg);

    if (code === 400 && /API key not valid/i.test(msg)) {
      out.error = 'API key ไม่ถูกต้อง — ตั้งค่า key ใหม่จากเมนู "🤖 Gemini"';
      return out;                                  // ลอง model อื่นก็ไม่ช่วย
    }
    if (code === 403) {
      out.error = 'key ไม่มีสิทธิ์เรียก Generative Language API — เปิด API ใน Google Cloud project ของ key นี้ก่อน (' + msg + ')';
      return out;
    }
    if (code === 429) {
      out.error = 'โดน rate limit / quota หมดชั่วคราว — รอสักครู่แล้วลองใหม่ (' + msg + ')';
      return out;
    }
    errs.push(model + ' (HTTP ' + code + '): ' + msg);
  }

  // รวม error ของทุก model ไม่ให้ตัวสุดท้ายกลบสาเหตุจริง
  out.error = errs.length ? errs.join(' | ') : 'อ่านสลิปไม่สำเร็จ (ไม่ทราบสาเหตุ)';
  return out;
}

// เวอร์ชันเดิม — คืนเฉพาะสตริงยอด เพื่อให้โค้ดเก่าที่เรียกอยู่ยังทำงานได้
function readAmountFromSlip(base64, mimeType) {
  return readSlipDetailed(base64, mimeType).amount;
}


// ── บันทึกการโอนเงิน ──────────────────────────────────────────
function saveDonation(ss, body) {
  // 1. OCR ยอด (ถ้ายังไม่มี) — ทำก่อนเพื่อใช้ตั้งชื่อไฟล์
  var amount = String(body.amount || '').trim();
  if (!amount && body.slipBase64 && body.slipBase64.length > 100) {
    amount = readAmountFromSlip(body.slipBase64, body.slipMime || 'image/jpeg');
  }

  // 2. อัปโหลดสลิปลง Drive — ตั้งชื่อตามผู้โอน + ยอด + วันที่
  var slipUrl = '';
  if (body.slipBase64 && body.slipBase64.length > 100) {
    var ts  = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
    var ext = (body.slipMime || '').indexOf('png') >= 0 ? 'png' : 'jpg';
    // ทำชื่อให้ปลอดภัยสำหรับชื่อไฟล์ (ตัดอักขระต้องห้าม)
    var safeName = String(body.name || 'ไม่ระบุชื่อ').replace(/[\\\/:*?"<>|]/g, '').trim() || 'ไม่ระบุชื่อ';
    var amtPart  = amount ? '_' + amount + 'บาท' : '';
    var fileName = safeName + amtPart + '_' + ts + '.' + ext;
    slipUrl = savePictureToDrive(body.slipBase64, fileName);
  }

  // 3. บันทึกลง sheet "โอนเงิน"
  var sheet = ss.getSheetByName('โอนเงิน');
  if (!sheet) {
    sheet = ss.insertSheet('โอนเงิน');
    sheet.getRange(1, 1, 1, DONATE_HEADERS.length).setValues([DONATE_HEADERS])
      .setFontWeight('bold').setBackground('#c8e6d4');
    sheet.setFrozenRows(1);
    [160, 200, 120, 340, 200].forEach(function(w, i) { sheet.setColumnWidth(i + 1, w); });
  }

  // วันที่/เวลา: บันทึกเวลาที่ส่งเข้ามาอัตโนมัติเสมอ (เขตเวลาไทย) — ไม่ให้ผู้ใช้กรอกเอง
  var dateStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm');
  var lastRow = sheet.getLastRow();
  var amountNum = parseFloat(String(amount).replace(/[,\s]/g,'')) || '';

  sheet.getRange(lastRow + 1, 1, 1, 5).setValues([[
    dateStr,
    String(body.name || ''),
    amountNum,
    slipUrl,
    String(body.note || '')
  ]]);
  // เก็บวันที่เป็นข้อความ (format @) กันชีตแปลงเป็น Date แล้วเวลาเพี้ยนตาม timezone ชีต
  sheet.getRange(lastRow + 1, 1).setNumberFormat('@').setValue(dateStr);

  // ตั้ง hyperlink สลิป
  if (slipUrl) {
    sheet.getRange(lastRow + 1, 4)
      .setFormula('=HYPERLINK("' + slipUrl + '","ดูสลิป")');
  }

  return { amount: String(amountNum || ''), slipUrl: slipUrl };
}

// ── ดึงรายการการโอนเงินทั้งหมด (สำหรับ Dashboard) ─────────────
function getDonations(ss) {
  var sheet = ss.getSheetByName('โอนเงิน');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var values   = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var formulas = sheet.getRange(2, 4, lastRow - 1, 1).getFormulas();
  var list = [];

  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    var name = String(row[1] || '').trim();
    var amt  = parseFloat(row[2]) || 0;
    if (!name && !amt) continue;

    // ดึง URL จริงจากสูตร HYPERLINK ถ้ามี
    var slipUrl = '';
    var f = formulas[i][0] || '';
    var mm = f.match(/HYPERLINK\("([^"]+)"/i);
    if (mm) slipUrl = mm[1];
    else if (String(row[3] || '').indexOf('http') === 0) slipUrl = String(row[3]);

    var dateVal = row[0];
    var dateStr = (dateVal instanceof Date)
      ? Utilities.formatDate(dateVal, 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
      : String(dateVal || '');

    list.push({
      row:     i + 2,   // แถวจริงใน sheet (getDonations ข้ามบางแถว index≠row)
      date:    dateStr,
      name:    name,
      amount:  amt,
      slipUrl: slipUrl,
      note:    String(row[4] || '')
    });
  }
  return list;
}

// แก้ไขรายการแจ้งโอนแถวที่ระบุ (ชื่อ/ยอด/หมายเหตุ) — ไม่แตะคอลัมน์ 4 (สลิป=สูตร HYPERLINK)
function updateDonation(ss, row, fields) {
  var sheet = ss.getSheetByName('โอนเงิน');
  if (!sheet) return { ok: false, error: 'ไม่พบ sheet โอนเงิน' };
  var r = parseInt(row, 10);
  var lastRow = sheet.getLastRow();
  if (!(r >= 2 && r <= lastRow)) return { ok: false, error: 'แถวไม่ถูกต้อง: ' + row };

  fields = fields || {};
  if (fields.name !== undefined)   sheet.getRange(r, 2).setValue(String(fields.name || ''));
  if (fields.amount !== undefined) {
    var amt = parseFloat(String(fields.amount).replace(/,/g, ''));
    sheet.getRange(r, 3).setValue(isFinite(amt) ? amt : '');
  }
  if (fields.note !== undefined)   sheet.getRange(r, 5).setValue(String(fields.note || ''));
  return { ok: true };
}

// ลบรายการแจ้งโอนแถวที่ระบุ (ไฟล์สลิปใน Drive ยังอยู่ — ลบเฉพาะบรรทัดในชีต)
function deleteDonation(ss, row) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(8000); } catch (e) {}
  try {
    var sheet = ss.getSheetByName('โอนเงิน');
    if (!sheet) return { ok: false, error: 'ไม่พบ sheet โอนเงิน' };
    var r = parseInt(row, 10);
    var lastRow = sheet.getLastRow();
    if (!(r >= 2 && r <= lastRow)) return { ok: false, error: 'แถวไม่ถูกต้อง: ' + row };
    sheet.deleteRow(r);
    return { ok: true };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ── ตั้งค่าการ์ดเชิญ (เปิด/ปิด section) ────────────────────────
// เก็บใน sheet "ตั้งค่าการ์ด" : [คีย์, ชื่อ section, แสดง]  (แสดง = TRUE/FALSE)
function getCardSettingsSheet_(ss) {
  var sheet = ss.getSheetByName('ตั้งค่าการ์ด');
  if (!sheet) {
    sheet = ss.insertSheet('ตั้งค่าการ์ด');
    sheet.getRange(1, 1, 1, 3).setValues([['คีย์', 'ชื่อ section', 'แสดง']])
      .setFontWeight('bold').setBackground('#f4d9d0');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160); sheet.setColumnWidth(2, 260); sheet.setColumnWidth(3, 90);
    var rows = CARD_SECTIONS.map(function(s) { return [s.key, s.label, true]; });
    sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  }
  return sheet;
}

function getCardSettings(ss) {
  var sheet = getCardSettingsSheet_(ss);
  var map = {};
  CARD_SECTIONS.forEach(function(s) { map[s.key] = true; });  // default ทุกอัน = เปิด
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    data.forEach(function(r) {
      var key = String(r[0] || '').trim();
      if (!key) return;
      map[key] = (r[2] === true || String(r[2]).toUpperCase() === 'TRUE');
    });
  }
  return map;
}

function saveCardSettings(ss, settings) {
  var sheet = getCardSettingsSheet_(ss);
  settings = settings || {};
  // เขียนใหม่ทั้งตารางตามลำดับ CARD_SECTIONS (เผื่อ key เพิ่ม/ลด)
  var rows = CARD_SECTIONS.map(function(s) {
    var v = settings[s.key];
    var on = (v === undefined) ? true : (v === true || String(v).toUpperCase() === 'TRUE');
    return [s.key, s.label, on];
  });
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).clearContent();
  }
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  return { ok: true };
}

// ── รูปพื้นหลังการ์ด (cover/countdown) — อัปจาก bg-editor ตรงขึ้นการ์ด ──
// เก็บใน sheet "ตั้งค่ารูปการ์ด": [key, url, ตำแหน่ง]  (key = cover | countdown)
// invite.html อ่านแล้วใส่แทนรูป default ใน repo (ถ้าไม่มี = ใช้ default)
var CARD_IMAGE_KEYS = ['cover', 'countdown', 'groom', 'bride'];
function getCardImagesSheet_(ss) {
  var sheet = ss.getSheetByName('ตั้งค่ารูปการ์ด');
  if (!sheet) {
    sheet = ss.insertSheet('ตั้งค่ารูปการ์ด');
    sheet.getRange(1, 1, 1, 4).setValues([['key', 'url', 'ตำแหน่ง', 'zoom']])
      .setFontWeight('bold').setBackground('#f4d9d0');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 120); sheet.setColumnWidth(2, 420); sheet.setColumnWidth(3, 120); sheet.setColumnWidth(4, 80);
  }
  return sheet;
}
function getCardImages(ss) {
  var sheet = getCardImagesSheet_(ss);
  var out = {};
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var data = sheet.getRange(2, 1, lastRow - 1, Math.max(sheet.getLastColumn(), 4)).getValues();
    data.forEach(function(r) {
      var key = String(r[0] || '').trim();
      if (!key) return;
      var z = parseFloat(r[3]);
      out[key] = { url: String(r[1] || ''), pos: String(r[2] || ''), zoom: (isFinite(z) && z > 0) ? z : 1 };
    });
  }
  return out;
}
// upsert รูป 1 ช่อง — ถ้ามี base64 อัปใหม่ (w1600) ไม่งั้นคงรูปเดิม อัปเดตแค่ตำแหน่ง
function setCardImage(ss, key, photoBase64, pos, zoom) {
  key = String(key || '').trim();
  if (CARD_IMAGE_KEYS.indexOf(key) < 0) return { ok: false, error: 'key ไม่ถูกต้อง: ' + key };
  var sheet = getCardImagesSheet_(ss);
  var cur = getCardImages(ss)[key] || { url: '', pos: '', zoom: 1 };

  // CLEAR = ลบ override กลับไปใช้รูป default ใน repo
  if (String(photoBase64) === 'CLEAR') {
    var lr0 = sheet.getLastRow();
    if (lr0 >= 2) {
      var ks = sheet.getRange(2, 1, lr0 - 1, 1).getValues();
      for (var j = 0; j < ks.length; j++) {
        if (String(ks[j][0]).trim() === key) { sheet.getRange(j + 2, 1, 1, 4).setValues([[key, '', '', '']]); break; }
      }
    }
    return { ok: true, url: '', pos: '', zoom: 1 };
  }

  var url = cur.url;
  if (photoBase64 && String(photoBase64).length > 100) {
    var ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
    url = savePictureToDrive(photoBase64, 'card_' + key + '_' + ts + '.jpg', 'w1600');
    if (!url) return { ok: false, error: 'อัปโหลดรูปไม่สำเร็จ' };
  }
  var newPos = (pos !== undefined && pos !== null && String(pos) !== '') ? String(pos) : cur.pos;
  var zn = parseFloat(zoom);
  var newZoom = (isFinite(zn) && zn > 0) ? zn : (cur.zoom || 1);

  // หาแถวเดิมของ key นี้
  var lastRow = sheet.getLastRow();
  var rowIdx = -1;
  if (lastRow >= 2) {
    var keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) { if (String(keys[i][0]).trim() === key) { rowIdx = i + 2; break; } }
  }
  if (rowIdx < 0) rowIdx = lastRow + 1;
  sheet.getRange(rowIdx, 1, 1, 4).setValues([[key, url, newPos, newZoom]]);
  return { ok: true, url: url, pos: newPos, zoom: newZoom };
}

// ── ตั้ง Gemini API Key (รันครั้งเดียวจาก Script Editor) ──────
// ── เมนูในชีต ─────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🤖 Gemini')
    .addItem('🔑 ตั้งค่า API Key', 'setGeminiApiKey')
    .addItem('🔍 ตรวจสถานะ / ทดสอบการเชื่อมต่อ', 'testGeminiConnection')
    .addItem('📋 ดู model ที่ key นี้ใช้ได้', 'listGeminiModels')
    .addSeparator()
    .addItem('🧾 ทดสอบอ่านสลิปจาก Drive', 'testReadSlipFromDrive')
    .addItem('🗑️ ลบ API Key ที่เก็บไว้', 'clearGeminiApiKey')
    .addToUi();

  SpreadsheetApp.getUi()
    .createMenu('📊 ชีตสรุป')
    .addItem('🎨 จัดรูปแบบ งบประมาณ + สรุปภาพรวม', 'doFormatAll')
    .addItem('🕑 แก้เวลาในชีต Summary/Dashboard → 16:00 (คงหน้าตาเดิม)', 'doFixOverviewTime')
    .addSeparator()
    .addItem('⚠️ สร้าง Summary + Dashboard ใหม่ (ทับหน้าตาเดิม)', 'doRebuildOverview')
    .addToUi();
}

// แก้เฉพาะ "ข้อความเวลา" ในชีต Summary/Dashboard โดยไม่แตะ layout/สี/สูตร
// ใช้ TextFinder แทนที่ 14:00 -> 16:00 ในเซลล์ (คงหน้าตาเดิมทุกอย่าง)
function fixOverviewTime_(ss) {
  var out = [];
  ['Summary', 'Dashboard'].forEach(function(name) {
    var sh = ss.getSheetByName(name);
    if (!sh) { out.push(name + ': ไม่พบชีต'); return; }
    var n = sh.createTextFinder('14:00').matchEntireCell(false).replaceAllWith('16:00');
    out.push(name + ': แก้ ' + n + ' จุด');
  });
  return { ok: true, msg: out.join('  |  ') };
}

function doFixOverviewTime() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r  = fixOverviewTime_(ss);
  SpreadsheetApp.getUi().alert('🕑 แก้เวลาในชีตสรุป (คงหน้าตาเดิม)\n\n' + r.msg);
}

// ⚠️ สร้างใหม่ทั้งชีต — ทับ layout เดิม (ใช้เมื่อชีตพังหรือยังไม่เคยมี เท่านั้น)
function doRebuildOverview() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var ok = ui.alert('⚠️ ยืนยัน',
    'จะลบหน้าตาเดิมของชีต Summary + Dashboard แล้วสร้างใหม่ทั้งหมด\nถ้าอยากแก้แค่เวลาให้ใช้ "🕑 แก้เวลา..." แทน\n\nยืนยันสร้างใหม่?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  var r1 = updateSummarySheetGS(ss);
  var r2 = updateDashboardSheetGS(ss);
  ui.alert((r1.msg || 'Summary: -') + '\n' + (r2.msg || 'Dashboard: -'));
}

// ── ตั้ง Gemini API Key ───────────────────────────────────────
// ใส่ผ่านกล่อง prompt ไม่ hardcode ในไฟล์ เพราะ code.gs ถูก push ขึ้น GitHub (public)
function setGeminiApiKey() {
  var ui = SpreadsheetApp.getUi();
  var cur = getGeminiApiKey_();
  var hint = cur
    ? '\n\n(ปัจจุบันเก็บไว้แล้ว: ' + cur.substring(0, 8) + '…' + cur.slice(-4) + ')'
    : '\n\n(ยังไม่ได้ตั้งค่า)';

  var res = ui.prompt(
    'ตั้งค่า Gemini API Key',
    'วาง API Key จาก https://aistudio.google.com/apikey' + hint,
    ui.ButtonSet.OK_CANCEL);

  if (res.getSelectedButton() !== ui.Button.OK) return;

  var key = String(res.getResponseText() || '').trim();
  if (!key) { ui.alert('❌ ไม่ได้ใส่ key'); return; }
  if (key.indexOf('AIza') !== 0) {
    ui.alert('⚠️ key ปกติขึ้นต้นด้วย "AIza" — ตรวจว่าวางครบไหม\n\nที่ใส่มา: ' + key.substring(0, 12) + '…');
    return;
  }

  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', key);

  // ทดสอบทันทีว่า key ใช้ได้จริง ไม่ต้องรอไปเจอปัญหาตอนอัปโหลดสลิป
  var t = pingGemini_();
  if (t.ok) {
    ui.alert('✅ บันทึก key แล้ว และทดสอบเรียก Gemini สำเร็จ\n\nmodel ที่ใช้ได้: ' + t.model);
  } else {
    ui.alert('⚠️ บันทึก key แล้ว แต่ทดสอบเรียกไม่ผ่าน\n\n' + t.error);
  }
}

function clearGeminiApiKey() {
  PropertiesService.getScriptProperties().deleteProperty('GEMINI_API_KEY');
  SpreadsheetApp.getUi().alert('🗑️ ลบ key เรียบร้อย');
}

// ── ping Gemini ด้วย prompt สั้น ๆ (ไม่เปลืองโควตา) ───────────
function pingGemini_() {
  var apiKey = getGeminiApiKey_();
  if (!apiKey) return { ok: false, error: 'ยังไม่ได้ตั้ง GEMINI_API_KEY' };

  var payload = {
    contents: [{ parts: [{ text: 'Reply with only: OK' }] }],
    generationConfig: { temperature: 0, maxOutputTokens: 16, thinkingConfig: { thinkingBudget: 0 } }
  };

  var lastErr = '';
  for (var i = 0; i < GEMINI_MODELS.length; i++) {
    var model = GEMINI_MODELS[i];
    var resp = UrlFetchApp.fetch(
      'https://generativelanguage.googleapis.com/v1beta/models/' + model +
      ':generateContent?key=' + encodeURIComponent(apiKey),
      { method: 'POST', contentType: 'application/json',
        payload: JSON.stringify(payload), muteHttpExceptions: true });

    var code = resp.getResponseCode();
    if (code === 200) return { ok: true, model: model };

    var msg = '';
    try { var ej = JSON.parse(resp.getContentText());
          msg = (ej.error && ej.error.message) || ''; } catch (e) {}
    lastErr = 'HTTP ' + code + ' (' + model + '): ' + msg;
    if (code === 400 || code === 403 || code === 429) break;  // ปัญหาที่ key ไม่ใช่ที่ model
  }
  return { ok: false, error: lastErr };
}

// ── ตรวจสถานะแบบละเอียด ──────────────────────────────────────
function testGeminiConnection() {
  var ui  = SpreadsheetApp.getUi();
  var key = getGeminiApiKey_();

  var lines = ['── สถานะ Gemini ──', ''];
  if (!key) {
    lines.push('❌ GEMINI_API_KEY: ยังไม่ได้ตั้งค่า');
    lines.push('');
    lines.push('→ เมนู "🤖 Gemini" > "🔑 ตั้งค่า API Key"');
    ui.alert(lines.join('\n'));
    return;
  }

  lines.push('✅ GEMINI_API_KEY: ' + key.substring(0, 8) + '…' + key.slice(-4) + ' (ยาว ' + key.length + ' ตัว)');
  if (key.indexOf('REPLACE_WITH') >= 0) {
    lines.push('❌ ยังเป็นค่าตัวอย่าง (placeholder) — ต้องตั้ง key จริง');
    ui.alert(lines.join('\n'));
    return;
  }

  var t = pingGemini_();
  lines.push('');
  if (t.ok) {
    lines.push('✅ เรียก Gemini สำเร็จ — model: ' + t.model);
    lines.push('');
    lines.push('ตัวอ่านสลิปพร้อมใช้งาน 🎉');
  } else {
    lines.push('❌ เรียก Gemini ไม่ผ่าน');
    lines.push('');
    lines.push(t.error);
    lines.push('');
    lines.push('วิธีแก้ที่พบบ่อย:');
    lines.push('• API key not valid → key ผิด/วางไม่ครบ ตั้งใหม่');
    lines.push('• 403 → เปิด "Generative Language API" ใน Cloud project ของ key นี้');
    lines.push('• 429 → quota หมดชั่วคราว รอแล้วลองใหม่');
    lines.push('• 404 ทุก model → ดูเมนู "📋 ดู model ที่ key นี้ใช้ได้"');
  }
  ui.alert(lines.join('\n'));
}

// ── list model ที่ key นี้เรียกได้จริง ────────────────────────
function listGeminiModels() {
  var ui  = SpreadsheetApp.getUi();
  var key = getGeminiApiKey_();
  if (!key) { ui.alert('❌ ยังไม่ได้ตั้ง GEMINI_API_KEY'); return; }

  var resp = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models?key=' + encodeURIComponent(key),
    { muteHttpExceptions: true });

  if (resp.getResponseCode() !== 200) {
    ui.alert('❌ HTTP ' + resp.getResponseCode() + '\n\n' + resp.getContentText().substring(0, 500));
    return;
  }

  var models = (JSON.parse(resp.getContentText()).models || [])
    .filter(function(m) {
      return (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0;
    })
    .map(function(m) { return '• ' + String(m.name).replace('models/', ''); });

  Logger.log(models.join('\n'));
  ui.alert('model ที่รองรับ generateContent (' + models.length + ' ตัว):\n\n' +
           models.slice(0, 30).join('\n') +
           (models.length > 30 ? '\n… (ดูทั้งหมดใน Executions log)' : ''));
}

// ── ทดสอบอ่านสลิปจริงจากไฟล์ใน Drive ─────────────────────────
// วาง URL หรือ File ID ของรูปสลิปที่อัปโหลดไว้แล้ว เพื่อทดสอบ end-to-end
function testReadSlipFromDrive() {
  var ui  = SpreadsheetApp.getUi();
  var res = ui.prompt('ทดสอบอ่านสลิป',
    'วาง URL หรือ File ID ของรูปสลิปใน Drive', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  var input = String(res.getResponseText() || '').trim();
  if (!input) return;

  var m  = input.match(/[-\w]{25,}/);
  var id = m ? m[0] : input;

  var file, blob;
  try {
    file = DriveApp.getFileById(id);
    blob = file.getBlob();
  } catch (e) {
    ui.alert('❌ เปิดไฟล์ไม่ได้: ' + e);
    return;
  }

  var b64 = Utilities.base64Encode(blob.getBytes());
  var r   = readSlipDetailed(b64, blob.getContentType());

  if (r.amount) {
    ui.alert('✅ อ่านยอดได้: ' + r.amount + ' บาท\n\n' +
             'ไฟล์: ' + file.getName() + '\nmodel: ' + r.model);
  } else {
    ui.alert('❌ อ่านไม่ได้\n\nไฟล์: ' + file.getName() +
             '\nHTTP: ' + r.httpCode + '\n\n' + r.error);
  }
}


// ===========================================================================
// อีเมลเตือนแขกที่ตอบรับ (Guest Reminder) — ส่ง 2 รอบ: 23 + 27 พ.ย. 2569 18:00 น.
// ---------------------------------------------------------------------------
// ส่งอีเมลเตือนถึงแขกที่ RSVP "มาร่วมงาน" (status=confirmed) และมีอีเมล
// + คู่บ่าวสาว (REMINDER_EXTRA_RECIPIENTS) · ส่งผ่าน Gmail ของเจ้าของสคริปต์
// อ่านรายชื่อจากชีตสด ๆ ตอนส่ง → ใครลงทะเบียนเพิ่มก่อนเวลาส่ง ได้รับอัตโนมัติ
// แต่ละรอบ (วัน) ส่งใหม่ครบทุกคน (กันส่งซ้ำเฉพาะภายในวันเดียวกัน)
//
// วิธีใช้ (รันจาก Apps Script editor → เลือกฟังก์ชัน → กด Run):
//   1) previewGuestReminders()   -> แสดงรายชื่อผู้รับ (ยังไม่ส่ง) ตรวจก่อน
//   2) sendReminderTestToMe()    -> ส่งทดสอบ 1 ฉบับเข้าอีเมลตัวเอง (ดูของจริง)
//   3) installReminderTrigger()  -> ตั้งเวลายิงจริง 2 รอบ: 23 + 27 พ.ย. 18:00 น.
//   - removeReminderTrigger()    -> ยกเลิกการตั้งเวลาทั้งหมด
//   - sendGuestReminders()       -> ส่งจริงทันที (ปกติ trigger เรียกให้เอง)
//   - resetReminderSentLog()     -> ล้างบันทึกกันส่งซ้ำ (เผื่ออยากส่งรอบใหม่ในวันเดิม)
// ===========================================================================

// -- ตั้งค่า (แก้ได้) --------------------------------------------------------
var REMINDER_COVER_URL    = 'https://worawut33824-alt.github.io/Family-Witness-Dinner-Plan/%E0%B8%A3%E0%B8%B9%E0%B8%9B%E0%B8%9B%E0%B8%A3%E0%B8%B0%E0%B8%81%E0%B8%AD%E0%B8%9A%E0%B8%81%E0%B8%B2%E0%B8%A3%E0%B9%8C%E0%B8%94%E0%B9%80%E0%B8%8A%E0%B8%B4%E0%B8%8D/couple-reminder.jpg';
var REMINDER_LOGO_URL     = 'https://worawut33824-alt.github.io/Family-Witness-Dinner-Plan/logo.png';
var REMINDER_INVITE_URL   = 'https://worawut33824-alt.github.io/Family-Witness-Dinner-Plan/invite.html';
var REMINDER_MAP_URL      = 'https://www.google.com/maps/place/tara+terrace+%E0%B8%98%E0%B8%B2%E0%B8%A3%E0%B8%B2+%E0%B9%80%E0%B8%97%E0%B8%AD%E0%B8%A3%E0%B9%8C%E0%B9%80%E0%B8%A3%E0%B8%8B/data=!4m2!3m1!1s0x30e2956cb4a86887:0x10b33033622a9040';
var REMINDER_SEND_DATES   = [                              // เวลายิง trigger (เวลาไทย) - ส่งหลายรอบได้
  '2026-11-23T18:00:00+07:00',   // รอบ 1
  '2026-11-27T18:00:00+07:00'    // รอบ 2 (ก่อนวันงาน 1 วัน)
];
var REMINDER_EVENT_DATE   = '2026-11-28';                  // วันงาน (คำนวณ "อีก N วัน")
var REMINDER_SENDER_NAME  = 'แป้ง & เอ็ม';                 // ชื่อผู้ส่งที่โชว์
var REMINDER_SUBJECT_TAIL = ' วัน เจอกันนะครับ! งานแป้ง × เอ็ม · เสาร์ 28 พ.ย. · ธาราเทอเรส';  // (เดิม — ไม่ใช้แล้ว)
// หัวข้ออีเมล 2 แบบ ตามรอบส่ง (คู่บ่าวสาวเขียนเอง) — A ใช้ปกติ, B ใช้วันก่อนงาน (เหลือ <=1 วัน)
var REMINDER_SUBJECT_A = 'ใกล้ถึงวันสำคัญที่เรานัดกันไว้นะครับ อย่าลืมมาร่วมเป็นสักขีพยานในวันพิเศษของเรา แป้งและเอ็ม ในวันที่ 28 พ.ย.69';
var REMINDER_SUBJECT_B = 'พรุ่งนี้เจอกันครับ มาร่วมเป็นสักขีพยานในวันพิเศษของแป้งกับเอ็ม ที่ธาราเทอเรส เวลา 16.00 น. เป็นต้นไปครับ';
var REMINDER_SENT_PREFIX  = 'reminder_sent_';             // prefix key กันส่งซ้ำ (ต่อท้ายด้วยวันที่ส่ง)

// -- ผู้รับเพิ่มเติม (นอกเหนือจากในชีต เช่น คู่บ่าวสาว) ----------------------
var REMINDER_EXTRA_RECIPIENTS = [
  { name: 'เอ็ม', email: 'worawut33824@gmail.com' },
  { name: 'แป้ง', email: 'pitchaon.kai@gmail.com' }
];

// -- font stacks (แยกเป็นตัวแปรเพื่อเลี่ยง escape) ---------------------------
var RF_UI = "'Sarabun', Arial, sans-serif";
var RF_DP = "'Cormorant Garamond', Georgia, serif";
var RF_IMPORT = "<style>@import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@400;600;700&family=Sarabun:wght@400;600;700;800&display=swap');</style>";

function reminderEsc_(s){
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// นับจำนวนวันถึงวันงาน (ตามเวลาไทย)
function reminderDaysLeft_(){
  var today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  var a = new Date(today + 'T00:00:00+07:00');
  var b = new Date(REMINDER_EVENT_DATE + 'T00:00:00+07:00');
  return Math.round((b.getTime() - a.getTime()) / 86400000);
}

// เลือกหัวข้ออีเมลตามจำนวนวันที่เหลือ: เหลือ <=1 วัน (วันก่อนงาน เช่น 27 พ.ย.) ใช้ B, นอกนั้นใช้ A
function reminderSubject_(days){
  return (days <= 1) ? REMINDER_SUBJECT_B : REMINDER_SUBJECT_A;
}

// รายชื่อแขกที่ "มาร่วมงาน" + มีอีเมล (กันอีเมลซ้ำ) + ผู้รับพิเศษ
function reminderRecipients_(){
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('แขก');
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var width = sheet.getLastColumn();
  var rows = sheet.getRange(2, 1, lastRow - 1, width).getValues();
  var out = [], seen = {};
  for (var i = 0; i < rows.length; i++){
    var name  = String(rows[i][0] == null ? '' : rows[i][0]).trim();   // ชื่อ
    var st    = String(rows[i][5] == null ? '' : rows[i][5]).trim();   // สถานะ
    var email = String(rows[i][6] == null ? '' : rows[i][6]).trim();   // อีเมล
    if (!email || email.indexOf('@') < 1) continue;
    var stl = st.toLowerCase();
    var attending = (stl === 'confirmed') ||
                    (st.indexOf('มาร่วมงาน') >= 0 && st.indexOf('ไม่') < 0) ||
                    st === 'มา';
    if (!attending) continue;
    var key = email.toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;
    out.push({ name: name, email: email });
  }
  // เพิ่มผู้รับพิเศษ (คู่บ่าวสาว ฯลฯ) - กันซ้ำกับในชีต
  for (var k = 0; k < REMINDER_EXTRA_RECIPIENTS.length; k++){
    var ex = REMINDER_EXTRA_RECIPIENTS[k];
    var exEmail = String(ex.email == null ? '' : ex.email).trim();
    if (!exEmail || exEmail.indexOf('@') < 1) continue;
    var exKey = exEmail.toLowerCase();
    if (seen[exKey]) continue;
    seen[exKey] = true;
    out.push({ name: ex.name || '', email: exEmail });
  }
  return out;
}

// สร้าง HTML อีเมล (ธีมฟ้า-ขาว + โลโก้) - personalize ชื่อ + "อีก N วัน"
// หมายเหตุ: ใช้ HTML entity แทนอีโมจิ (กันเพี้ยนตอนส่ง Gmail)
function buildReminderEmailHtml_(guestName, days){
  var nm = String(guestName == null ? '' : guestName).trim().replace(/^คุณ\s*/, '');  // กัน "คุณคุณ"
  var greetWho = nm ? ('คุณ' + reminderEsc_(nm)) : 'แขกผู้มีเกียรติ';
  var d = days;
  return '' +
  '<div style="margin:0;padding:0;background:#eaf1f6;">' +
  RF_IMPORT +
  '<div style="display:none;max-height:0;overflow:hidden;opacity:0;">อีก ' + d + ' วันเราจะได้พบกัน เสาร์ที่ 28 พ.ย. 16:00 น. ที่ธาราเทอเรส นครปฐม</div>' +
  '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#eaf1f6;padding:30px 12px;"><tr><td align="center">' +
    '<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="width:600px;max-width:600px;background:#ffffff;border-radius:22px;overflow:hidden;box-shadow:0 18px 50px rgba(44,74,106,.18);">' +
      '<tr><td style="height:7px;background:linear-gradient(90deg,#B8CEDF 0%,#6B9DC2 45%,#3d6a91 100%);font-size:0;line-height:0;">&nbsp;</td></tr>' +
      '<tr><td align="center" style="padding:30px 44px 0;"><img src="' + REMINDER_LOGO_URL + '" alt="โลโก้ แป้ง และ เอ็ม" width="104" style="width:104px;height:auto;display:block;margin:0 auto;"></td></tr>' +
      '<tr><td align="center" style="padding:10px 44px 8px;">' +
        '<div style="font-family:' + RF_UI + ';font-size:12px;letter-spacing:4px;color:#6b9bbe;font-weight:700;text-transform:uppercase;">Save&nbsp;the&nbsp;Date&nbsp;&middot;&nbsp;Reminder</div>' +
        '<div style="font-family:' + RF_DP + ';font-size:48px;font-weight:600;color:#2c4a6a;line-height:1.1;margin:8px 0 2px;">แป้ง <span style="color:#7B9CBF;font-weight:400;">&times;</span> เอ็ม</div>' +
        '<div style="font-family:' + RF_DP + ';font-style:italic;font-size:16px;letter-spacing:1px;color:#5a7fa8;">Family Witness Dinner</div>' +
      '</td></tr>' +
      '<tr><td align="center" style="padding:18px 44px 6px;">' +
        '<img src="' + REMINDER_COVER_URL + '" alt="แป้ง และ เอ็ม" width="230" style="width:230px;max-width:70%;height:auto;border-radius:18px;border:1px solid #cfe0ec;box-shadow:0 10px 30px rgba(44,74,106,.20);display:block;margin:0 auto;">' +
        '<div style="margin-top:14px;"><span style="font-family:' + RF_UI + ';font-size:13px;letter-spacing:2px;color:#3d6a91;font-weight:700;background:#eef4f9;border:1px solid #cfe0ec;border-radius:999px;padding:6px 18px;display:inline-block;">&#9203; อีกเพียง <span style="color:#4a7fa5;">' + d + '</span> วัน</span></div>' +
      '</td></tr>' +
      '<tr><td style="padding:20px 48px 4px;font-family:' + RF_UI + ';color:#2c3a4a;">' +
        '<p style="font-size:17px;font-weight:600;margin:0 0 12px;">เรียน ' + greetWho + ' ที่เคารพรักครับ</p>' +
        '<p style="font-size:15px;line-height:1.85;color:#4a5a6a;margin:0 0 14px;">ขอบคุณมากที่ตอบรับคำเชิญ มาร่วมเป็น<b>สักขีพยานแห่งความรัก</b>ในวันสำคัญของเรา อีกเพียง <b style="color:#4a7fa5;">' + d + ' วัน</b> เราก็จะได้พบกันแล้วครับ — ขอส่งรายละเอียดงานมาเตือนความทรงจำอีกครั้งนะครับ เผื่อเตรียมตัวเดินทางกันล่วงหน้า</p>' +
      '</td></tr>' +
      '<tr><td style="padding:6px 48px 8px;">' +
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f0f6fb;border:1px solid #d4e3ef;border-radius:16px;"><tr><td style="padding:22px 26px;font-family:' + RF_UI + ';">' +
          '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td width="34" valign="top" style="font-size:20px;padding:6px 0;">&#128197;</td><td style="padding:6px 0;"><div style="font-size:12px;letter-spacing:1px;color:#5a7fa8;font-weight:700;text-transform:uppercase;">วันที่</div><div style="font-size:16px;color:#2c3a4a;font-weight:600;">วันเสาร์ที่ 28 พฤศจิกายน 2569</div></td></tr></table>' +
          '<div style="border-top:1px dashed #d0e0ec;margin:4px 0;"></div>' +
          '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td width="34" valign="top" style="font-size:20px;padding:6px 0;">&#128339;</td><td style="padding:6px 0;"><div style="font-size:12px;letter-spacing:1px;color:#5a7fa8;font-weight:700;text-transform:uppercase;">เวลา</div><div style="font-size:16px;color:#2c3a4a;font-weight:600;">16:00 น. <span style="font-weight:400;color:#6b7c8d;">(เริ่มลงทะเบียน)</span></div></td></tr></table>' +
          '<div style="border-top:1px dashed #d0e0ec;margin:4px 0;"></div>' +
          '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr><td width="34" valign="top" style="font-size:20px;padding:6px 0;">&#128205;</td><td style="padding:6px 0;"><div style="font-size:12px;letter-spacing:1px;color:#5a7fa8;font-weight:700;text-transform:uppercase;">สถานที่</div><div style="font-size:16px;color:#2c3a4a;font-weight:600;">ธาราเทอเรส (Tara Terrace)</div><div style="font-size:14px;color:#6b7c8d;">จังหวัดนครปฐม</div></td></tr></table>' +
        '</td></tr></table>' +
      '</td></tr>' +
      '<tr><td style="padding:18px 48px 6px;">' +
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>' +
          '<td width="50%" style="padding:0 6px 0 0;"><a href="' + REMINDER_INVITE_URL + '" target="_blank" style="display:block;text-align:center;font-family:' + RF_UI + ';font-size:15px;font-weight:700;color:#ffffff;text-decoration:none;background:linear-gradient(90deg,#4a7fa5,#3d6a91);padding:14px 10px;border-radius:12px;">&#128140; ดูการ์ดเชิญ</a></td>' +
          '<td width="50%" style="padding:0 0 0 6px;"><a href="' + REMINDER_MAP_URL + '" target="_blank" style="display:block;text-align:center;font-family:' + RF_UI + ';font-size:15px;font-weight:700;color:#3d6a91;text-decoration:none;background:#ffffff;border:1.5px solid #4a7fa5;padding:12.5px 10px;border-radius:12px;">&#128506;&#65039; เปิดแผนที่นำทาง</a></td>' +
        '</tr></table>' +
      '</td></tr>' +
      '<tr><td style="padding:14px 48px 4px;"><div style="font-family:' + RF_UI + ';font-size:13.5px;line-height:1.7;color:#5a6b7a;background:#eef4f9;border-left:3px solid #4a7fa5;border-radius:8px;padding:12px 16px;">&#9200; รบกวนเผื่อเวลาเดินทาง และมาถึงก่อนเวลาเล็กน้อยเพื่อลงทะเบียนนะครับ — เราตั้งใจรอต้อนรับทุกท่านด้วยความยินดีจริง ๆ</div></td></tr>' +
      '<tr><td align="center" style="padding:26px 48px 8px;"><div style="font-family:' + RF_UI + ';font-size:14px;color:#6b7c8d;">ด้วยรักและความตั้งใจ</div><div style="font-family:' + RF_DP + ';font-size:30px;font-weight:600;color:#2c4a6a;margin-top:4px;">แป้ง &amp; เอ็ม</div></td></tr>' +
      '<tr><td align="center" style="padding:6px 48px 0;"><table role="presentation" cellpadding="0" cellspacing="0"><tr><td style="width:90px;border-top:1px solid #cfe0ec;font-size:0;line-height:0;">&nbsp;</td><td style="padding:0 12px;color:#6b9bbe;font-size:14px;">&#10022;</td><td style="width:90px;border-top:1px solid #cfe0ec;font-size:0;line-height:0;">&nbsp;</td></tr></table></td></tr>' +
      '<tr><td align="center" style="padding:16px 48px 34px;"><div style="font-family:' + RF_DP + ';font-size:17px;letter-spacing:2px;color:#5a7fa8;">28 &middot; 11 &middot; 2569 &nbsp;&#10022;&nbsp; TARA Terrace</div><div style="font-family:' + RF_UI + ';font-size:11.5px;color:#9fb0c0;margin-top:10px;line-height:1.6;">อีเมลฉบับนี้ส่งถึงผู้ที่ตอบรับเข้าร่วมเป็นสักขีพยานของแป้งและเอ็ม<br>หากมีข้อสงสัยหรือต้องการแจ้งเปลี่ยนแปลง ตอบกลับอีเมลนี้ได้เลยครับ</div></td></tr>' +
    '</table>' +
    '<div style="font-family:' + RF_UI + ';font-size:11px;color:#9fb3c4;margin-top:18px;">Family Witness Dinner · แป้ง × เอ็ม · 2569</div>' +
  '</td></tr></table>' +
  '</div>';
}

// แสดงรายชื่อผู้รับ (ยังไม่ส่ง) - ตรวจก่อนส่งจริง
function previewGuestReminders(){
  var NL = String.fromCharCode(10);
  var days = reminderDaysLeft_();
  var list = reminderRecipients_();
  var lines = [];
  for (var i = 0; i < list.length; i++){
    lines.push((i + 1) + '. ' + (list[i].name || '(ไม่มีชื่อ)') + '  <' + list[i].email + '>');
  }
  var msg = 'อีก ' + days + ' วันถึงวันงาน' + NL +
            'จะส่งอีเมลเตือนถึง ' + list.length + ' คน:' + NL + NL +
            (lines.length ? lines.join(NL) : '(ไม่พบผู้รับที่เข้าเกณฑ์)');
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert('รายชื่อผู้รับอีเมลเตือน (ยังไม่ส่ง)' + NL + NL + msg); } catch (e) {}
  return msg;
}

// ส่งอีเมลทดสอบ 1 ฉบับเข้าอีเมลของผู้รันสคริปต์ (ขึ้นชื่อตามผู้รันจริง)
function sendReminderTestToMe(){
  var email = Session.getEffectiveUser().getEmail();
  if (!email) { Logger.log('ไม่พบอีเมลผู้ใช้'); return 'ไม่พบอีเมลผู้ใช้'; }
  var days = reminderDaysLeft_();
  var list = reminderRecipients_();
  var testName = '';
  for (var i = 0; i < list.length; i++){
    if (list[i].email && list[i].email.toLowerCase() === String(email).toLowerCase()){ testName = list[i].name; break; }
  }
  if (!testName) testName = 'เอ็ม';
  var html = buildReminderEmailHtml_(testName, days);
  var NL = String.fromCharCode(10);
  var plain = 'เรียน คุณ ' + testName + NL + NL +
    'อีก ' + days + ' วัน เจอกันนะครับ งานสักขีพยาน แป้ง & เอ็ม' + NL +
    'วันเสาร์ที่ 28 พฤศจิกายน 2569 · 16:00 น. (เริ่มลงทะเบียน)' + NL +
    'ธาราเทอเรส (Tara Terrace) · นครปฐม' + NL + NL +
    'ดูการ์ดเชิญ: ' + REMINDER_INVITE_URL + NL + 'แผนที่: ' + REMINDER_MAP_URL;
  GmailApp.sendEmail(email,
    reminderSubject_(days),
    plain,
    { htmlBody: html, name: REMINDER_SENDER_NAME });
  var m = 'ส่งอีเมล (รูปแบบจริง ไม่มี [ทดสอบ]) ไปที่ ' + email + ' แล้ว (ขึ้นชื่อ: คุณ' + testName + ')';
  Logger.log(m);
  try { SpreadsheetApp.getUi().alert(m); } catch (e) {}
  return m;
}

// ส่งจริงถึงแขกทุกคนที่เข้าเกณฑ์ (ปกติให้ trigger เรียก)
// กันส่งซ้ำแยกตามวัน -> แต่ละรอบ (23/27) ส่งใหม่ครบทุกคน
function sendGuestReminders(){
  var NL = String.fromCharCode(10);
  var days = reminderDaysLeft_();
  var list = reminderRecipients_();
  var sentKey = REMINDER_SENT_PREFIX + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  var props = PropertiesService.getScriptProperties();
  var sentArr = [];
  try { sentArr = JSON.parse(props.getProperty(sentKey) || '[]'); } catch (e) { sentArr = []; }
  var sentSet = {};
  for (var s = 0; s < sentArr.length; s++){ sentSet[String(sentArr[s]).toLowerCase()] = true; }

  var subject = reminderSubject_(days);
  var ok = 0, skip = 0, fail = 0;

  for (var i = 0; i < list.length; i++){
    var g = list[i];
    var key = g.email.toLowerCase();
    if (sentSet[key]) { skip++; continue; }
    try {
      var html = buildReminderEmailHtml_(g.name, days);
      var plain = 'เรียน คุณ ' + (g.name || 'แขกผู้มีเกียรติ') + NL + NL +
        'อีก ' + days + ' วัน เจอกันนะครับ งานสักขีพยาน แป้ง & เอ็ม' + NL +
        'วันเสาร์ที่ 28 พฤศจิกายน 2569 · 16:00 น. (เริ่มลงทะเบียน)' + NL +
        'ธาราเทอเรส (Tara Terrace) · นครปฐม' + NL + NL +
        'ดูการ์ดเชิญ: ' + REMINDER_INVITE_URL + NL +
        'แผนที่: ' + REMINDER_MAP_URL;
      GmailApp.sendEmail(g.email, subject, plain, { htmlBody: html, name: REMINDER_SENDER_NAME });
      sentSet[key] = true; sentArr.push(g.email); ok++;
      Utilities.sleep(400);
    } catch (err) {
      fail++;
      Logger.log('reminder fail ' + g.email + ': ' + err);
    }
  }
  props.setProperty(sentKey, JSON.stringify(sentArr));
  var msg = 'ส่งอีเมลเตือนเสร็จ (' + sentKey + ') - สำเร็จ ' + ok + ' · ข้าม(เคยส่งวันนี้) ' + skip + ' · พลาด ' + fail +
            ' (ผู้รับที่เข้าเกณฑ์ ' + list.length + ')';
  Logger.log(msg);
  return msg;
}

// ตั้ง trigger แบบครั้งเดียว ให้ยิง sendGuestReminders ตามเวลาใน REMINDER_SEND_DATES (ทุกรอบ)
function installReminderTrigger(){
  var NL = String.fromCharCode(10);
  var trgs = ScriptApp.getProjectTriggers();
  for (var i = 0; i < trgs.length; i++){
    if (trgs[i].getHandlerFunction() === 'sendGuestReminders') ScriptApp.deleteTrigger(trgs[i]);
  }
  var created = [], skipped = [];
  for (var k = 0; k < REMINDER_SEND_DATES.length; k++){
    var when = new Date(REMINDER_SEND_DATES[k]);
    var label = Utilities.formatDate(when, 'Asia/Bangkok', 'EEE d MMM yyyy HH:mm') + ' น.';
    if (when.getTime() <= Date.now()){ skipped.push(label + ' (ผ่านไปแล้ว)'); continue; }
    ScriptApp.newTrigger('sendGuestReminders').timeBased().at(when).create();
    created.push(label);
  }
  var msg = 'ตั้งเวลาส่งอีเมลเตือนแล้ว ' + created.length + ' รอบ (เวลาไทย):' + NL +
            (created.length ? ('- ' + created.join(NL + '- ')) : '(ไม่มี)');
  if (skipped.length) msg += NL + 'ข้าม: ' + skipped.join(', ');
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}

// ยกเลิก trigger อีเมลเตือนทั้งหมด
function removeReminderTrigger(){
  var n = 0, trgs = ScriptApp.getProjectTriggers();
  for (var i = 0; i < trgs.length; i++){
    if (trgs[i].getHandlerFunction() === 'sendGuestReminders'){ ScriptApp.deleteTrigger(trgs[i]); n++; }
  }
  var msg = 'ลบ trigger อีเมลเตือนแล้ว ' + n + ' ตัว';
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}

// ล้างบันทึกกันส่งซ้ำทั้งหมด (ให้ส่งรอบใหม่ได้)
function resetReminderSentLog(){
  var props = PropertiesService.getScriptProperties();
  var all = props.getKeys(), n = 0;
  for (var i = 0; i < all.length; i++){
    if (all[i].indexOf(REMINDER_SENT_PREFIX) === 0 || all[i] === 'reminder_2026_11_23_sent'){ props.deleteProperty(all[i]); n++; }
  }
  Logger.log('ล้างบันทึกกันส่งซ้ำแล้ว ' + n + ' รายการ - ส่งรอบใหม่ได้');
  try { SpreadsheetApp.getUi().alert('ล้างบันทึกกันส่งซ้ำแล้ว ' + n + ' รายการ'); } catch (e) {}
}

// ============================================================
//  คลังรูปจากแขก (GUEST PHOTOS) + ออโต้แบ็กอัป
//  โฟลเดอร์ที่แขกสแกน QR เข้ามาฝากรูป (สิทธิ์ Editor) — ไล่อ่านทั้งต้นไม้
//  รองรับทุกเคส: ไฟล์ในโฟลเดอร์หลัก / โฟลเดอร์ย่อย / ซ้อนหลายชั้น / วิดีโอ /
//  ไฟล์อื่น / โฟลเดอร์ว่าง  และสำรองรูปใหม่ไปโฟลเดอร์ส่วนตัวที่แขกเข้าไม่ถึง
// ============================================================
var GUEST_PHOTO_FOLDER_ID   = '1DRpHPg3CCVsdRqR3Tea1-JYOke41hwpU';
var PHOTO_BACKUP_FOLDER_ID  = '12oAxPtIcUfO1TviClL8pv5_Ay3t5nIGo'; // โฟลเดอร์สำรองที่กำหนดเอง (ถ้าเว้นว่าง '' = สร้างใหม่อัตโนมัติ)
var PHOTO_BACKUP_FOLDER_NAME = 'Backup รูปจากแขก (ส่วนตัว ห้ามแชร์)';
var PHOTO_BACKUP_LOG_SHEET   = 'PhotoBackupLog';
var PHOTO_BACKUP_PROP_KEY    = 'PHOTO_BACKUP_FOLDER_ID';
var PHOTO_MAX_FILES = 2000;   // กันลูปนานเกินไป (พอสำหรับงานแต่ง)
var PHOTO_MAX_DEPTH = 8;      // กันโฟลเดอร์ซ้อนลึกผิดปกติ

// ---- LIST (recursive) → JSON สำหรับหน้าแกลเลอรี -------------------------------
function getGuestPhotos() {
  var out = {
    ok: true,
    folderId: GUEST_PHOTO_FOLDER_ID,
    folderUrl: 'https://drive.google.com/drive/folders/' + GUEST_PHOTO_FOLDER_ID,
    items: [], folders: [], truncated: false, scannedAt: new Date().toISOString()
  };
  var root;
  try { root = DriveApp.getFolderById(GUEST_PHOTO_FOLDER_ID); }
  catch (e) { return { ok: false, error: 'เปิดโฟลเดอร์ไม่ได้ (ตรวจสิทธิ์/ไอดีโฟลเดอร์): ' + e, folderId: GUEST_PHOTO_FOLDER_ID }; }

  var count = { n: 0 };
  _walkGuestFolder(root, [], 0, out, count);

  // สถานะแบ็กอัป (ไฟล์ไหนสำรองแล้ว)
  try {
    var done = _backupDoneSet();
    out.backedUp = 0;
    for (var i = 0; i < out.items.length; i++) {
      if (done[out.items[i].id]) { out.items[i].backed = true; out.backedUp++; }
    }
    out.backupFolderUrl = _backupFolderUrlOrNull();
  } catch (e) { out.backupError = String(e); }
  return out;
}

function _walkGuestFolder(folder, path, depth, out, count) {
  if (count.n >= PHOTO_MAX_FILES) { out.truncated = true; return; }
  // ไฟล์ในโฟลเดอร์นี้
  var fi = folder.getFiles();
  while (fi.hasNext()) {
    if (count.n >= PHOTO_MAX_FILES) { out.truncated = true; return; }
    out.items.push(_guestFileMeta(fi.next(), path));
    count.n++;
  }
  // บันทึกโครงโฟลเดอร์ (รวมโฟลเดอร์ย่อยที่ว่าง เพื่อให้แสดงได้)
  if (path.length) out.folders.push({ name: path[path.length - 1], path: path.slice(), id: folder.getId() });
  // โฟลเดอร์ย่อย (recurse)
  if (depth < PHOTO_MAX_DEPTH) {
    var sub = folder.getFolders();
    while (sub.hasNext()) {
      if (count.n >= PHOTO_MAX_FILES) { out.truncated = true; return; }
      var sf = sub.next();
      if (PHOTO_BACKUP_FOLDER_ID && sf.getId() === PHOTO_BACKUP_FOLDER_ID) continue; // กันไล่เข้าโฟลเดอร์สำรอง
      _walkGuestFolder(sf, path.concat([sf.getName()]), depth + 1, out, count);
    }
  }
}

function _guestFileMeta(f, path) {
  var id = f.getId();
  var mime = ''; try { mime = f.getMimeType(); } catch (e) {}
  var kind = 'other';
  if (mime.indexOf('image/') === 0) kind = 'image';
  else if (mime.indexOf('video/') === 0) kind = 'video';
  else if (mime.indexOf('audio/') === 0) kind = 'audio';
  else if (mime.indexOf('pdf') >= 0) kind = 'pdf';
  var created = ''; try { created = f.getDateCreated().toISOString(); } catch (e) {}
  // หมายเหตุประสิทธิภาพ: ตัด getOwner()/getSize() ออก — เรียก Drive เพิ่มต่อไฟล์
  // ทำให้ช้ามาก (656 ไฟล์ ~112 วิ จนหน้าแกลเลอรีหมดเวลาโหลด)
  // id/name/mime/created ได้ฟรีจาก iterator อยู่แล้ว ส่วนรูปแขกทุกไฟล์เจ้าของ
  // เดียว (บัญชีสคริปต์) การจัดกลุ่มจริงใช้ "โฟลเดอร์" ไม่ใช่เจ้าของไฟล์
  return {
    id: id, name: f.getName(), mime: mime, kind: kind,
    owner: '', ownerEmail: '', created: created, size: 0,
    path: path.slice(),
    thumb: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w400',
    view:  'https://drive.google.com/file/d/' + id + '/view'
  };
}

// ---- DELETE (ย้ายลงถังขยะ Drive — กู้คืนได้ ~30 วัน) --------------------------
// ความปลอดภัย: ลบได้เฉพาะไฟล์/โฟลเดอร์ที่อยู่ "ภายใต้โฟลเดอร์ฝากรูปของแขก" เท่านั้น
// (ไล่ parent ขึ้นไปจนเจอโฟลเดอร์แขก) และห้ามแตะโฟลเดอร์สำรองหรือโฟลเดอร์หลักเด็ดขาด
function _isInsideGuestFolder(node) {
  var guard = 0, queue = [];
  try { var ps = node.getParents(); while (ps.hasNext()) queue.push(ps.next()); }
  catch (e) { return false; }
  while (queue.length && guard++ < 300) {
    var p = queue.shift(), pid;
    try { pid = p.getId(); } catch (e) { continue; }
    if (pid === PHOTO_BACKUP_FOLDER_ID) return false;   // อยู่ใต้โฟลเดอร์สำรอง = ห้ามลบ
    if (pid === GUEST_PHOTO_FOLDER_ID)  return true;     // อยู่ใต้โฟลเดอร์แขก = ลบได้
    try { var pp = p.getParents(); while (pp.hasNext()) queue.push(pp.next()); } catch (e) {}
  }
  return false;
}

function deleteGuestPhotos(ids, folderIds) {
  ids       = (ids && ids.length) ? ids : [];
  folderIds = (folderIds && folderIds.length) ? folderIds : [];
  var trashed = 0, skipped = 0, errs = [];
  // 1) ลบไฟล์ทีละไฟล์ (เลือกหลายรูป / ลบทั้งกลุ่มผู้อัป)
  for (var i = 0; i < ids.length && i < 3000; i++) {
    try {
      var f = DriveApp.getFileById(String(ids[i]));
      if (_isInsideGuestFolder(f)) { f.setTrashed(true); trashed++; }
      else skipped++;
    } catch (e) { skipped++; if (errs.length < 5) errs.push(String(e)); }
  }
  // 2) ลบทั้งโฟลเดอร์ย่อย (โฟลเดอร์ + ไฟล์ข้างในทั้งหมด) — กันลบโฟลเดอร์หลัก/สำรอง
  for (var j = 0; j < folderIds.length && j < 500; j++) {
    var fid = String(folderIds[j]);
    if (fid === GUEST_PHOTO_FOLDER_ID || fid === PHOTO_BACKUP_FOLDER_ID) { skipped++; continue; }
    try {
      var fo = DriveApp.getFolderById(fid);
      if (_isInsideGuestFolder(fo)) { fo.setTrashed(true); trashed++; }
      else skipped++;
    } catch (e) { skipped++; if (errs.length < 5) errs.push(String(e)); }
  }
  return { ok: true, trashed: trashed, skipped: skipped, error: errs.length ? errs.join(' | ') : '' };
}

// ---- BACKUP (สำรองไปโฟลเดอร์ส่วนตัว) -----------------------------------------
function _getOrCreateBackupFolder() {
  var props = PropertiesService.getScriptProperties();
  // 1) ใช้โฟลเดอร์ที่กำหนด ID ไว้ (แนะนำ) — ไม่ยุ่งกับการแชร์ของพี่ (พี่ตั้งเป็นส่วนตัวเอง)
  if (PHOTO_BACKUP_FOLDER_ID) {
    try {
      var f = DriveApp.getFolderById(PHOTO_BACKUP_FOLDER_ID);
      props.setProperty(PHOTO_BACKUP_PROP_KEY, PHOTO_BACKUP_FOLDER_ID);
      return f;
    } catch (e) { /* เข้าโฟลเดอร์ที่กำหนดไม่ได้ → ตกไปสร้างใหม่ */ }
  }
  // 2) เคยสร้าง/ใช้ไว้แล้ว
  var id = props.getProperty(PHOTO_BACKUP_PROP_KEY);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  // 3) สร้างใหม่ (ส่วนตัว ไม่แชร์)
  var it = DriveApp.getFoldersByName(PHOTO_BACKUP_FOLDER_NAME);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_BACKUP_FOLDER_NAME);
  try { folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); } catch (e) {}
  props.setProperty(PHOTO_BACKUP_PROP_KEY, folder.getId());
  return folder;
}
function _backupFolderUrlOrNull() {
  var id = PHOTO_BACKUP_FOLDER_ID || PropertiesService.getScriptProperties().getProperty(PHOTO_BACKUP_PROP_KEY);
  return id ? 'https://drive.google.com/drive/folders/' + id : null;
}
function _backupLogSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(PHOTO_BACKUP_LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PHOTO_BACKUP_LOG_SHEET);
    sh.getRange(1, 1, 1, 6).setValues([['originalId', 'backupId', 'name', 'owner', 'path', 'backedAt']])
      .setFontWeight('bold').setBackground('#f4d9d0');
    sh.setFrozenRows(1);
  }
  return sh;
}
function _backupDoneSet() {
  var sh = _backupLogSheet();
  var last = sh.getLastRow();
  var set = {};
  if (last >= 2) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) { if (ids[i][0]) set[String(ids[i][0])] = true; }
  }
  return set;
}
// สร้างโฟลเดอร์ย่อยใน backup ให้ตรงกับ path ต้นทาง (mirror โครงสร้าง)
function _ensureBackupPath(backupRoot, path) {
  var cur = backupRoot;
  for (var i = 0; i < path.length; i++) {
    var it = cur.getFoldersByName(path[i]);
    cur = it.hasNext() ? it.next() : cur.createFolder(path[i]);
  }
  return cur;
}
// งานหลัก: สำรองไฟล์ใหม่ (ที่ยังไม่เคยสำรอง) — เรียกโดย trigger หรือปุ่ม
function backupGuestPhotos() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, msg: 'กำลังสำรองอยู่ ลองใหม่ภายหลัง' };
  try {
    var root;
    try { root = DriveApp.getFolderById(GUEST_PHOTO_FOLDER_ID); }
    catch (e) { return { ok: false, error: String(e) }; }
    var backupRoot = _getOrCreateBackupFolder();
    var sh = _backupLogSheet();
    var done = _backupDoneSet();
    var out = { items: [], folders: [], truncated: false };
    var count = { n: 0 };
    _walkGuestFolder(root, [], 0, out, count);

    var added = 0, rows = [];
    for (var i = 0; i < out.items.length; i++) {
      var it = out.items[i];
      if (done[it.id]) continue;
      try {
        var src = DriveApp.getFileById(it.id);
        var dest = _ensureBackupPath(backupRoot, it.path);
        var copy = src.makeCopy(it.name, dest);
        rows.push([it.id, copy.getId(), it.name, it.owner || it.ownerEmail || '', it.path.join(' / '), new Date()]);
        added++;
      } catch (e) {
        rows.push([it.id, 'ERROR', it.name, String(e).slice(0, 120), it.path.join(' / '), new Date()]);
      }
    }
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
    return { ok: true, scanned: out.items.length, added: added, truncated: out.truncated };
  } finally { lock.releaseLock(); }
}
var PHOTO_BACKUP_EVERY_MIN = 5; // ความถี่สำรอง (นาที) — Apps Script รองรับ 1,5,10,15,30
// ติดตั้ง trigger อัตโนมัติ + สำรองรอบแรก — ลบของเดิมแล้วสร้างใหม่ (เปลี่ยน interval ได้) ใช้ได้ทั้ง editor และ web action
function setupPhotoBackupCore() {
  _getOrCreateBackupFolder();
  _backupLogSheet();
  var trigs = ScriptApp.getProjectTriggers(), removed = 0;
  for (var i = 0; i < trigs.length; i++) {
    if (trigs[i].getHandlerFunction() === 'backupGuestPhotos') { ScriptApp.deleteTrigger(trigs[i]); removed++; }
  }
  ScriptApp.newTrigger('backupGuestPhotos').timeBased().everyMinutes(PHOTO_BACKUP_EVERY_MIN).create();
  var r = backupGuestPhotos();
  r.everyMin = PHOTO_BACKUP_EVERY_MIN; r.removedOldTriggers = removed; r.backupFolderUrl = _backupFolderUrlOrNull();
  return r;
}
// ตั้งค่าครั้งเดียว (รันจาก editor — มี popup สรุป)
function setupPhotoBackup() {
  var r = setupPhotoBackupCore();
  try {
    SpreadsheetApp.getUi().alert(
      '✅ ตั้งค่าแบ็กอัปรูปจากแขกเรียบร้อย!\n\n' +
      '• โฟลเดอร์สำรอง (ส่วนตัว ไม่แชร์ให้แขก):\n' +
      '  ' + (r.backupFolderUrl || '-') + '\n' +
      '• สำรองอัตโนมัติทุก ' + PHOTO_BACKUP_EVERY_MIN + ' นาที (คัดลอกทุกไฟล์ที่ยังไม่เคยสำรอง)\n' +
      '• สำรองรอบแรก: ' + (r.added || 0) + ' ไฟล์ (สแกนเจอ ' + (r.scanned || 0) + ')'
    );
  } catch (e) {}
  return r;
}
