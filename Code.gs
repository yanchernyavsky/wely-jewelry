/**
 * WelyChart — Jewelry inventory API (Google Apps Script)
 *
 * Sheet: "Jewelry"
 * Headers: ID | Item | Category | ListPrice | Status | SaleDate | SalePrice | Buyer | Notes
 *
 * Deploy: Extensions → Apps Script → Deploy → New deployment → Web app
 *   Execute as: Me
 *   Who has access: Anyone
 * Copy the /exec URL into API_URL inside index.html.
 */

// Password is stored in Script Properties (APP_PASSWORD), not in code.
const PASSWORD_PROPERTY = 'APP_PASSWORD';
const SHEET_NAME = 'Jewelry';
const PHOTO_FOLDER_NAME = 'Wely Jewelry Photos';
const BACKUP_FOLDER_NAME = 'Wely Jewelry Backups';
const BACKUP_KEEP_DAYS = 30;
const PUBLIC_CACHE_KEY = 'publicItemsV1';
const PUBLIC_CACHE_SECONDS = 120;

const HEADERS = ['ID', 'Item', 'Category', 'ListPrice', 'Status', 'SaleDate', 'SalePrice', 'Buyer', 'Notes', 'PhotoURL'];

const COL = {
  ID: 1,
  ITEM: 2,
  CATEGORY: 3,
  LIST_PRICE: 4,
  STATUS: 5,
  SALE_DATE: 6,
  SALE_PRICE: 7,
  BUYER: 8,
  NOTES: 9,
  PHOTO_URL: 10
};

/* ------------------------------------------------------------------ */
/* Web app entry points                                                */
/* ------------------------------------------------------------------ */

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = str_(params.action).toLowerCase();

    // Public showcase: no password, only items with photo, only safe fields.
    if (action === 'public') {
      return json_(getPublicItems_());
    }

    if (!isAuthorized_(params.password)) return json_({ error: 'Unauthorized' });

    ensureDailyMaintenance_();

    return json_(readItems_(getSheet_()));
  } catch (err) {
    return json_({ error: errorMessage_(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return json_({ error: 'Empty request body' });
    }

    let body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return json_({ error: 'Invalid JSON' });
    }

    if (!isAuthorized_(body.password)) return json_({ error: 'Unauthorized' });

    lock.waitLock(10000);
    locked = true;

    const action = String(body.action || '').trim().toLowerCase();
    const sheet = getSheet_();

    ensureDailyMaintenance_();

    switch (action) {
      case 'add':
        invalidatePublicCache_();
        return json_(withItems_(sheet, addItem_(sheet, body)));
      case 'sell':
        invalidatePublicCache_();
        return json_(withItems_(sheet, sellItem_(sheet, body)));
      case 'update':
        invalidatePublicCache_();
        return json_(withItems_(sheet, updateItem_(sheet, body)));
      case 'delete':
        invalidatePublicCache_();
        return json_(withItems_(sheet, deleteItem_(sheet, body)));
      case 'restore':
        invalidatePublicCache_();
        return json_(withItems_(sheet, restoreItem_(sheet, body)));
      case 'upload_photo':
        invalidatePublicCache_();
        return json_(uploadPhoto_(body));
      case 'backup':
        return json_(backupNow_());
      default:
        return json_({ error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return json_({ error: errorMessage_(err) });
  } finally {
    if (locked) {
      try {
        lock.releaseLock();
      } catch (_) {}
    }
  }
}

/* ------------------------------------------------------------------ */
/* Public cache                                                        */
/* ------------------------------------------------------------------ */

/**
 * The showcase is read by anyone and changes rarely, so keep its safe
 * projection in the script cache for a couple of minutes. Any admin
 * mutation invalidates it immediately.
 */
function getPublicItems_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(PUBLIC_CACHE_KEY);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (_) {}
  }

  const items = readItems_(getSheet_())
    .filter(function (item) {
      return str_(item.PhotoURL) && str_(item.Status) !== 'Sold';
    })
    .map(function (item) {
      return {
        ID: item.ID,
        Item: item.Item,
        Category: item.Category,
        ListPrice: item.ListPrice,
        Status: item.Status,
        PhotoURL: item.PhotoURL
      };
    });

  try {
    cache.put(PUBLIC_CACHE_KEY, JSON.stringify(items), PUBLIC_CACHE_SECONDS);
  } catch (err) {
    Logger.log('Public cache skipped: ' + errorMessage_(err));
  }
  return items;
}

function invalidatePublicCache_() {
  try {
    CacheService.getScriptCache().remove(PUBLIC_CACHE_KEY);
  } catch (err) {
    Logger.log('Public cache invalidation skipped: ' + errorMessage_(err));
  }
}

/* ------------------------------------------------------------------ */
/* Actions                                                             */
/* ------------------------------------------------------------------ */

function addItem_(sheet, body) {
  const itemName = str_(body.item);
  if (!itemName) throw new Error('Item is required');

  const category = str_(body.category) || 'Другое';
  const listPrice = toNumber_(body.listPrice);
  const notes = str_(body.notes);
  const photoURL = normalizePhotoURL_(body.photoURL);
  const status = normalizeStatus_(body.status || 'In Stock');
  if (status === 'Sold') throw new Error('Use sell action for sold items');
  const id = generateId_(sheet);

  sheet.appendRow([id, itemName, category, listPrice, status, '', '', '', notes, photoURL]);

  return { success: true, id: id };
}

function sellItem_(sheet, body) {
  if (!isPresent_(body.id)) throw new Error('ID is required');

  const rowIndex = findRowIndex_(sheet, body.id);
  if (rowIndex === -1) throw new Error('Item not found');

  const timezone = sheet.getParent().getSpreadsheetTimeZone();
  const current = sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0];

  const saleDate = normalizeDate_(body.saleDate, timezone) || today_(timezone);
  const salePrice = isPresent_(body.salePrice)
    ? toNumber_(body.salePrice)
    : toNumber_(current[COL.LIST_PRICE - 1]);
  const buyer = str_(body.buyer);

  // Columns: Status | SaleDate | SalePrice | Buyer
  sheet.getRange(rowIndex, COL.STATUS, 1, 4).setValues([['Sold', saleDate, salePrice, buyer]]);

  return { success: true, id: current[COL.ID - 1] };
}

function updateItem_(sheet, body) {
  if (!isPresent_(body.id)) throw new Error('ID is required');

  const rowIndex = findRowIndex_(sheet, body.id);
  if (rowIndex === -1) throw new Error('Item not found');

  const timezone = sheet.getParent().getSpreadsheetTimeZone();
  const current = sheet.getRange(rowIndex, 1, 1, HEADERS.length).getValues()[0];
  const wasSold = str_(current[COL.STATUS - 1]) === 'Sold';
  const row = current.slice();

  const has = function (key) {
    return Object.prototype.hasOwnProperty.call(body, key);
  };

  if (has('item')) {
    const value = str_(body.item);
    if (!value) throw new Error('Item cannot be empty');
    row[COL.ITEM - 1] = value;
  }
  if (has('category')) row[COL.CATEGORY - 1] = str_(body.category) || 'Другое';
  if (has('listPrice')) row[COL.LIST_PRICE - 1] = toNumber_(body.listPrice);
  if (has('notes')) row[COL.NOTES - 1] = str_(body.notes);
  if (has('photoURL')) row[COL.PHOTO_URL - 1] = normalizePhotoURL_(body.photoURL);
  if (has('buyer')) row[COL.BUYER - 1] = str_(body.buyer);
  if (has('salePrice')) {
    row[COL.SALE_PRICE - 1] = isPresent_(body.salePrice) ? toNumber_(body.salePrice) : '';
  }
  if (has('saleDate')) row[COL.SALE_DATE - 1] = normalizeDate_(body.saleDate, timezone);

  if (has('status')) {
    row[COL.STATUS - 1] = normalizeStatus_(body.status);
  } else {
    row[COL.STATUS - 1] = wasSold ? 'Sold' : 'In Stock';
  }

  const nowSold = str_(row[COL.STATUS - 1]) === 'Sold';
  const saleFieldsTouched =
    has('saleDate') || has('salePrice') || has('buyer');

  // Returning an item to stock clears sale info (unless the caller supplied it on purpose).
  if (!nowSold && !saleFieldsTouched) {
    row[COL.SALE_DATE - 1] = '';
    row[COL.SALE_PRICE - 1] = '';
    row[COL.BUYER - 1] = '';
  }

  // Editing status → "Sold" fills missing sale details with sensible defaults.
  if (nowSold && !wasSold) {
    if (!isPresent_(row[COL.SALE_DATE - 1])) row[COL.SALE_DATE - 1] = today_(timezone);
    if (!isPresent_(row[COL.SALE_PRICE - 1]) && !isPresent_(current[COL.SALE_PRICE - 1])) {
      row[COL.SALE_PRICE - 1] = toNumber_(row[COL.LIST_PRICE - 1]);
    }
  }

  sheet.getRange(rowIndex, 1, 1, HEADERS.length).setValues([row]);

  const oldPhoto = str_(current[COL.PHOTO_URL - 1]);
  if (oldPhoto && oldPhoto !== str_(row[COL.PHOTO_URL - 1])) {
    trashPhoto_(oldPhoto);
  }

  return { success: true, id: current[COL.ID - 1] };
}

function deleteItem_(sheet, body) {
  if (!isPresent_(body.id)) throw new Error('ID is required');

  const rowIndex = findRowIndex_(sheet, body.id);
  if (rowIndex === -1) throw new Error('Item not found');

  sheet.deleteRow(rowIndex);

  // The photo stays on Drive for now, so "Отменить" can bring the item back.
  // Unused photos are moved to the trash by the daily maintenance.

  return { success: true, id: body.id };
}

/**
 * Brings back a deleted item (undo). The client sends the snapshot it had before delete.
 * Accepts both the API field names (ID, Item, ...) and lowercase ones.
 */
function restoreItem_(sheet, body) {
  const source = body && body.item && typeof body.item === 'object' ? body.item : (body || {});
  const pick = function (caps, lower) {
    return source[caps] !== undefined ? source[caps] : source[lower];
  };

  const itemName = str_(pick('Item', 'item'));
  if (!itemName) throw new Error('Item is required');

  let id = pick('ID', 'id');
  if (!isPresent_(id)) id = generateId_(sheet);
  if (findRowIndex_(sheet, id) !== -1) throw new Error('Item already exists');

  const timezone = sheet.getParent().getSpreadsheetTimeZone();
  const status = normalizeStatus_(pick('Status', 'status') || 'In Stock');
  const saleDateRaw = pick('SaleDate', 'saleDate');
  const saleDate = isPresent_(saleDateRaw) ? normalizeDate_(saleDateRaw, timezone) : '';
  const salePriceRaw = pick('SalePrice', 'salePrice');

  const row = [
    id,
    itemName,
    str_(pick('Category', 'category')) || 'Другое',
    toNumber_(pick('ListPrice', 'listPrice')),
    status,
    saleDate,
    isPresent_(salePriceRaw) ? toNumber_(salePriceRaw) : '',
    str_(pick('Buyer', 'buyer')),
    str_(pick('Notes', 'notes')),
    normalizePhotoURL_(pick('PhotoURL', 'photoURL'))
  ];

  sheet.appendRow(row);

  return { success: true, id: id };
}

function uploadPhoto_(body) {
  const data = str_(body.data);
  if (!data) throw new Error('Photo data is required');

  const mimeType = str_(body.mimeType) || 'image/jpeg';
  const allowed = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/gif': 'gif', 'image/heic': 'heic', 'image/heif': 'heif' };
  if (!allowed[mimeType]) throw new Error('Unsupported photo type');

  const ext = allowed[mimeType];
  const baseName = str_(body.name).replace(/\.[^.]+$/, '').replace(/[^a-zA-Z0-9а-яА-ЯёЁ._ -]/g, '').slice(0, 60) || 'photo';
  const fileName = baseName + '_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'UTC', 'yyyyMMdd-HHmmss') + '.' + ext;

  const bytes = Utilities.base64Decode(data);
  if (!bytes || !bytes.length) throw new Error('Photo is empty');
  const maxBytes = 8 * 1024 * 1024;
  if (bytes.length > maxBytes) throw new Error('Photo is too large (max 8 MB)');

  const blob = Utilities.newBlob(bytes, mimeType, fileName);
  const folder = getOrCreatePhotoFolder_();
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // If sharing fails (e.g. domain policy), still return file URL.
  }

  const id = file.getId();
  const url = 'https://lh3.googleusercontent.com/d/' + id;
  return { success: true, url: url, id: id, name: fileName };
}

function getOrCreatePhotoFolder_() {
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

function getPhotoFolderIfExists_() {
  const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : null;
}

/* ------------------------------------------------------------------ */
/* Photo cleanup                                                       */
/* ------------------------------------------------------------------ */

function extractDriveFileId_(url) {
  const text = str_(url);
  if (!text) return '';

  let match = text.match(/lh3\.googleusercontent\.com\/(?:u\/\d+\/)?d\/([a-zA-Z0-9_-]{10,})/);
  if (match) return match[1];

  match = text.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]{10,})/);
  if (match) return match[1];

  match = text.match(/drive\.google\.com\/(?:open|uc|thumbnail)\?(?:[^#]*&)?id=([a-zA-Z0-9_-]{10,})/);
  if (match) return match[1];

  return '';
}

function trashPhoto_(url) {
  const fileId = extractDriveFileId_(url);
  if (!fileId) return false;

  try {
    const file = DriveApp.getFileById(fileId);

    // Only touch files inside our own upload folder.
    const folder = getPhotoFolderIfExists_();
    if (!folder) return false;
    const parents = file.getParents();
    let ours = false;
    while (parents.hasNext()) {
      if (parents.next().getId() === folder.getId()) {
        ours = true;
        break;
      }
    }
    if (!ours || file.isTrashed()) return false;

    file.setTrashed(true);
    return true;
  } catch (err) {
    Logger.log('Photo cleanup skipped: ' + errorMessage_(err));
    return false;
  }
}

/**
 * Moves photos that no item points to into the Drive trash.
 * Runs in the daily maintenance; files younger than a day are kept,
 * because an upload may still sit in an unsaved form.
 */
function cleanupOrphanPhotos_() {
  const folder = getPhotoFolderIfExists_();
  if (!folder) return;

  const used = {};
  readItems_(getSheet_()).forEach(function (item) {
    const fileId = extractDriveFileId_(item.PhotoURL);
    if (fileId) used[fileId] = true;
  });

  const dayMs = 24 * 60 * 60 * 1000;
  const now = Date.now();
  const files = folder.getFiles();

  while (files.hasNext()) {
    const file = files.next();
    if (file.isTrashed() || used[file.getId()]) continue;
    if (now - file.getDateCreated().getTime() < dayMs) continue;

    try {
      file.setTrashed(true);
    } catch (err) {
      Logger.log('Orphan photo skipped: ' + errorMessage_(err));
    }
  }
}

/* ------------------------------------------------------------------ */
/* Daily backup                                                        */
/* ------------------------------------------------------------------ */

function ensureDailyMaintenance_() {
  const props = PropertiesService.getScriptProperties();
  const timezone = getTimezone_();
  const today = Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');

  if (props.getProperty('maintenanceDay') === today) return;

  props.setProperty('maintenanceDay', today);
  try {
    createDailyBackup_(today);
    cleanupOrphanPhotos_();
  } catch (err) {
    props.deleteProperty('maintenanceDay');
    Logger.log('Daily maintenance failed: ' + errorMessage_(err));
  }
}

function createDailyBackup_(today) {
  const folder = getOrCreateBackupFolder_();
  const name = 'Wely Jewelry ' + today;

  if (!folder.getFilesByName(name).hasNext()) {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) throw new Error('No spreadsheet is bound to this script');
    DriveApp.getFileById(spreadsheet.getId()).makeCopy(name, folder);
  }

  pruneBackups_(folder, today);
  return name;
}

function pruneBackups_(folder, today) {
  const parts = today.split('-').map(Number);
  const cutoff = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  cutoff.setUTCDate(cutoff.getUTCDate() - BACKUP_KEEP_DAYS);
  const cutoffIso = cutoff.toISOString().slice(0, 10);

  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const match = file.getName().match(/^Wely Jewelry (\d{4}-\d{2}-\d{2})$/);
    if (!match || match[1] >= cutoffIso) continue;

    try {
      if (!file.isTrashed()) file.setTrashed(true);
    } catch (err) {
      Logger.log('Backup cleanup skipped: ' + errorMessage_(err));
    }
  }
}

function getOrCreateBackupFolder_() {
  const folders = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(BACKUP_FOLDER_NAME);
}

function backupNow_() {
  const today = Utilities.formatDate(new Date(), getTimezone_(), 'yyyy-MM-dd');
  const name = createDailyBackup_(today);
  PropertiesService.getScriptProperties().setProperty('maintenanceDay', today);
  return { success: true, file: name };
}

function getTimezone_() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (spreadsheet) return spreadsheet.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  } catch (_) {}
  return Session.getScriptTimeZone() || 'UTC';
}

/* ------------------------------------------------------------------ */
/* Sheet helpers                                                       */
/* ------------------------------------------------------------------ */

function getSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('No spreadsheet is bound to this script');

  let sheet = spreadsheet.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else {
    // Gentle migration: add PhotoURL header if the sheet still uses the old 9-column schema.
    const lastCol = Math.max(sheet.getLastColumn(), HEADERS.length);
    const headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    if (str_(headerRow[COL.PHOTO_URL - 1]) !== 'PhotoURL') {
      sheet.getRange(1, COL.PHOTO_URL).setValue('PhotoURL');
      sheet.getRange(1, COL.PHOTO_URL).setFontWeight('bold');
    }
  }

  return sheet;
}

function readItems_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const timezone = sheet.getParent().getSpreadsheetTimeZone();
  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

  return values
    .filter(function (row) {
      return isPresent_(row[COL.ID - 1]);
    })
    .map(function (row) {
      return rowToItem_(row, timezone);
    });
}

function rowToItem_(row, timezone) {
  const statusRaw = str_(row[COL.STATUS - 1]).toLowerCase();
  const salePriceRaw = row[COL.SALE_PRICE - 1];
  const status = statusRaw === 'sold' ? 'Sold' : statusRaw === 'order' ? 'Order' : 'In Stock';

  return {
    ID: row[COL.ID - 1],
    Item: str_(row[COL.ITEM - 1]),
    Category: str_(row[COL.CATEGORY - 1]),
    ListPrice: toNumber_(row[COL.LIST_PRICE - 1]),
    Status: status,
    SaleDate: formatDateValue_(row[COL.SALE_DATE - 1], timezone),
    SalePrice: isPresent_(salePriceRaw) ? toNumber_(salePriceRaw) : null,
    Buyer: str_(row[COL.BUYER - 1]),
    Notes: str_(row[COL.NOTES - 1]),
    PhotoURL: str_(row[COL.PHOTO_URL - 1])
  };
}

function findRowIndex_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  const ids = sheet.getRange(2, COL.ID, lastRow - 1, 1).getValues();
  const target = String(id).trim();

  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === target) return i + 2;
  }

  return -1;
}

function generateId_(sheet) {
  let id = Date.now();
  while (findRowIndex_(sheet, id) !== -1) id += 1;
  return id;
}

/* ------------------------------------------------------------------ */
/* Value helpers                                                       */
/* ------------------------------------------------------------------ */

function getExpectedPassword_() {
  return str_(PropertiesService.getScriptProperties().getProperty(PASSWORD_PROPERTY));
}

function isAuthorized_(password) {
  const expected = getExpectedPassword_();
  return !!expected && String(password == null ? '' : password) === expected;
}

function isPresent_(value) {
  return value !== null && value !== undefined && String(value).trim() !== '';
}

function str_(value) {
  return value == null ? '' : String(value).trim();
}

function normalizePhotoURL_(value) {
  const url = str_(value);
  if (!url) return '';
  if (!/^https?:\/\//i.test(url)) {
    throw new Error('PhotoURL must start with http:// or https://');
  }
  return url;
}

function toNumber_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : 0;
  if (!isPresent_(value)) return 0;

  const cleaned = String(value)
    .replace(/\s/g, '')
    .replace(',', '.')
    .replace(/[^0-9.\-]/g, '');

  const number = Number(cleaned);
  return isFinite(number) ? number : 0;
}

function normalizeStatus_(value) {
  const status = str_(value).toLowerCase();
  if (status === 'sold') return 'Sold';
  if (status === 'order') return 'Order';
  if (status === 'in stock') return 'In Stock';
  throw new Error('Status must be "In Stock", "Order" or "Sold"');
}

/**
 * Converts a date from the sheet or request into a plain "YYYY-MM-DD" string.
 * Using the spreadsheet timezone prevents the classic one-day timezone shift.
 */
function formatDateValue_(value, timezone) {
  if (!isPresent_(value)) return '';

  if (Object.prototype.toString.call(value) === '[object Date]') {
    return Utilities.formatDate(value, timezone, 'yyyy-MM-dd');
  }

  const text = String(value).trim();
  const match = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) {
    return match[1] + '-' + pad2_(match[2]) + '-' + pad2_(match[3]);
  }

  const parsed = new Date(text);
  if (!isNaN(parsed.getTime())) {
    return Utilities.formatDate(parsed, timezone, 'yyyy-MM-dd');
  }

  return text;
}

function normalizeDate_(value, timezone) {
  if (!isPresent_(value)) return '';

  const formatted = formatDateValue_(value, timezone);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(formatted)) {
    throw new Error('SaleDate must be in YYYY-MM-DD format');
  }

  return formatted;
}

function today_(timezone) {
  return Utilities.formatDate(new Date(), timezone, 'yyyy-MM-dd');
}

function pad2_(value) {
  return String(value).length === 1 ? '0' + value : String(value);
}

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function withItems_(sheet, result) {
  if (result && result.success) {
    result.items = readItems_(sheet);
  }
  return result;
}

function errorMessage_(err) {
  return err && err.message ? err.message : String(err);
}


function authorizeDrive() { /* force */ DriveApp.getRootFolder(); return getOrCreatePhotoFolder_().getName(); }
