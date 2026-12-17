/**
 * Student Photo Capture API
 * Frontend: GitHub Pages (HTTPS) | Backend: Google Apps Script
 * Spreadsheet tab: main-table | Drive folder: CAPTURE
 * Run setup() once, authorize access, and copy the API token from the execution log.
 */
const APP = {
  SPREADSHEET_ID: '1mknPbCRu-uzwo8RQ7u4eiM1TG1jlMb_MUgMZNAa6XMQ',
  SHEET_NAME: 'main_table',
  FOLDER_ID: '1u8IlCSPDKmiL8I9IXMIKFqEuSL2jMN8H',
  IMAGE_WIDTH: 600,
  IMAGE_HEIGHT: 750,
  DPI: 300,
  PAGE_SIZE: 10,
  TOKEN_PROPERTY: 'STUDENT_PHOTO_API_TOKEN',
  HEADERS: {
    id: ['id'],
    m_usl: ['m_usl'],
    name: ['student name', 'name', 'student_name'],
    rollno: ['rollno', 'roll no', 'roll number', 'roll_no'],
    className: ['class', 'classname', 'class name'],
    section: ['section', 'sec'],
    photo: ['photo', 'photo filename', 'photofilename']
  }
};

/** Run manually once from the Apps Script editor. */
function setup() {
  const sheet = getStudentSheet_();
  const folder = getPhotoFolder_();
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty(APP.TOKEN_PROPERTY);
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty(APP.TOKEN_PROPERTY, token);
  }
  Logger.log('API TOKEN (keep private; enter it in your camera app): ' + token);
  Logger.log('Spreadsheet: ' + APP.SPREADSHEET_ID + ' | Tab: ' + sheet.getName() + ' | Drive folder: ' + folder.getName());
  return {ok:true, sheet:sheet.getName(), folder:folder.getName(), message:'Setup successful. Copy the API TOKEN from the execution log.'};
}

/** JSONP GET API. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || '');
  let result;
  try {
    requireToken_(p.token);
    switch (p.action) {
      case 'ping':
        result = {ok:true, message:'API connection successful.'};
        break;
      case 'filters':
        result = getFilterOptions_(p.classFilter || '');
        result.ok = true;
        break;
      case 'list':
        result = getStudents_(p.page, p.pageSize, p.search, p.classFilter, p.sectionFilter, p.sortBy, p.sortDir);
        result.ok = true;
        break;
      default:
        result = {ok:false, error:'Unknown API action.'};
    }
  } catch (err) {
    result = {ok:false, error:err && err.message ? err.message : String(err)};
  }
  const json = JSON.stringify(result).replace(/</g, '\\u003c');
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/** Form POST endpoint. The GitHub Pages page submits to this endpoint in a hidden iframe. */
function doPost(e) {
  try {
    const p = (e && e.parameter) || {};
    requireToken_(p.token);
    const result = saveStudentPhoto_(p.studentId, p.dataUrl);
    return HtmlService.createHtmlOutput('<!doctype html><html><body>Upload completed: ' + escapeHtml_(result.fileName) + '</body></html>')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return HtmlService.createHtmlOutput('<!doctype html><html><body>Upload error: ' + escapeHtml_(err && err.message ? err.message : String(err)) + '</body></html>')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

function requireToken_(provided) {
  const expected = PropertiesService.getScriptProperties().getProperty(APP.TOKEN_PROPERTY);
  if (!expected) throw new Error('API is not initialized. Run setup() in Apps Script first.');
  if (!provided || String(provided) !== expected) throw new Error('Access denied. Check the API token entered in the camera app.');
}

function getStudents_(page, pageSize, search, classFilter, sectionFilter, sortBy, sortDir) {
  const sheet = getStudentSheet_();
  const values = sheet.getDataRange().getDisplayValues();
  if (!values.length) throw new Error('The main-table sheet is empty.');
  const idx = getColumnIndexes_(values[0], false);
  if (values.length < 2) return {students:[], total:0, page:1, pageSize:Number(pageSize) || APP.PAGE_SIZE, pages:1};

  // Build an ID-to-file map so the UI can show photo status and verify replacements.
  const photoFiles = {};
  const files = getPhotoFolder_().getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (/\.png$/i.test(f.getName())) photoFiles[f.getName()] = f.getId();
  }

  let students = values.slice(1).filter(row => String(row[idx.id] || '').trim() !== '').map(row => {
    const id = String(row[idx.id]).trim();
    const photoFileId = photoFiles[id + '.png'] || '';
    return {
      id:id,
      m_usl:String(row[idx.m_usl] || ''),
      name:String(row[idx.name] || ''),
      rollno:String(row[idx.rollno] || ''),
      className:String(row[idx.className] || ''),
      section:String(row[idx.section] || ''),
      photo:String(idx.photo >= 0 ? row[idx.photo] : '').trim(),
      // The name color is based on the sheet's photo field, not just Drive file existence.
      hasPhoto:String(idx.photo >= 0 ? row[idx.photo] : '').trim() !== '',
      // Used separately to verify that the uploaded Drive file is the new replacement.
      photoFileId:photoFileId
    };
  });

  const selectedClass = String(classFilter || '').trim();
  const selectedSection = String(sectionFilter || '').trim();
  if (selectedClass) students = students.filter(s => s.className.trim().toLowerCase() === selectedClass.toLowerCase());
  if (selectedSection) students = students.filter(s => s.section.trim().toLowerCase() === selectedSection.toLowerCase());

  const q = String(search || '').trim().toLowerCase();
  if (q) students = students.filter(s => [s.id,s.name,s.rollno,s.className,s.section].some(v => String(v).toLowerCase().includes(q)));

  const allowedSort = ['m_usl','id','name','rollno','className','section'];
  if (allowedSort.indexOf(sortBy) >= 0) {
    const direction = sortDir === 'desc' ? -1 : 1;
    students.sort((a,b) => {
      const av = String(a[sortBy] == null ? '' : a[sortBy]).trim();
      const bv = String(b[sortBy] == null ? '' : b[sortBy]).trim();
      // Keep blank m_usl values at the end; compare numeric-looking values numerically.
      if (sortBy === 'm_usl') {
        if (!av && !bv) return 0;
        if (!av) return 1;
        if (!bv) return -1;
        const an = Number(av), bn = Number(bv);
        if (Number.isFinite(an) && Number.isFinite(bn)) return (an - bn) * direction;
      }
      return av.localeCompare(bv, undefined, {numeric:true,sensitivity:'base'}) * direction;
    });
  }

  const size = Math.min(Math.max(parseInt(pageSize,10) || APP.PAGE_SIZE,1),100);
  const total = students.length;
  const pages = Math.max(1, Math.ceil(total / size));
  const current = Math.min(Math.max(parseInt(page,10) || 1,1), pages);
  return {students:students.slice((current-1)*size,current*size), total:total, page:current, pageSize:size, pages:pages};
}

function getFilterOptions_(classFilter) {
  const values = getStudentSheet_().getDataRange().getDisplayValues();
  if (!values.length) return {classes:[], sections:[]};
  const idx = getColumnIndexes_(values[0], false);
  const rows = values.slice(1).filter(r => String(r[idx.id] || '').trim());
  const classes = uniqueSorted_(rows.map(r => r[idx.className]));
  const cls = String(classFilter || '').trim().toLowerCase();
  const sections = uniqueSorted_(rows.filter(r => !cls || String(r[idx.className] || '').trim().toLowerCase() === cls).map(r => r[idx.section]));
  return {classes:classes, sections:sections};
}

function uniqueSorted_(values) {
  const map = {};
  values.forEach(v => { const s = String(v || '').trim(); if (s) map[s] = true; });
  return Object.keys(map).sort((a,b) => a.localeCompare(b, undefined, {numeric:true,sensitivity:'base'}));
}

function saveStudentPhoto_(studentId, dataUrl) {
  studentId = String(studentId || '').trim();
  if (!studentId) throw new Error('Student ID is missing.');
  if (typeof dataUrl !== 'string' || !dataUrl.startsWith('data:image/png;base64,')) throw new Error('The uploaded image is not a PNG data URL.');

  const sheet = getStudentSheet_();
  const values = sheet.getDataRange().getDisplayValues();
  if (!values.length) throw new Error('The student sheet is empty.');
  const idx = getColumnIndexes_(values[0], true);
  const matchingIndex = values.slice(1).findIndex(row => String(row[idx.id] || '').trim() === studentId);
  if (matchingIndex < 0) throw new Error('Student ID ' + studentId + ' was not found in ' + APP.SHEET_NAME + '.');

  const raw = dataUrl.replace(/^data:image\/png;base64,/, '');
  let bytes = Utilities.base64Decode(raw);
  const dimensions = getPngDimensions_(bytes);
  if (dimensions.width !== APP.IMAGE_WIDTH || dimensions.height !== APP.IMAGE_HEIGHT) {
    throw new Error('Image must be exactly ' + APP.IMAGE_WIDTH + ' × ' + APP.IMAGE_HEIGHT + ' pixels. Received ' + dimensions.width + ' × ' + dimensions.height + '.');
  }
  bytes = addPngDpi_(bytes, APP.DPI);
  const blob = Utilities.newBlob(bytes, 'image/png', studentId + '.png');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const folder = getPhotoFolder_();
    const oldFiles = folder.getFilesByName(studentId + '.png');
    while (oldFiles.hasNext()) oldFiles.next().setTrashed(true);
    const file = folder.createFile(blob);
    sheet.getRange(matchingIndex + 2, idx.photo + 1).setValue(file.getName());
    return {ok:true, fileName:file.getName(), fileId:file.getId(), url:file.getUrl(), width:APP.IMAGE_WIDTH, height:APP.IMAGE_HEIGHT, dpi:APP.DPI};
  } finally {
    lock.releaseLock();
  }
}

function getStudentSheet_() {
  const ss = SpreadsheetApp.openById(APP.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(APP.SHEET_NAME);
  if (!sheet) throw new Error('Worksheet tab "' + APP.SHEET_NAME + '" was not found. Check the tab name exactly, including the hyphen.');
  return sheet;
}

function getPhotoFolder_() {
  try { return DriveApp.getFolderById(APP.FOLDER_ID); }
  catch (e) { throw new Error('Cannot access the CAPTURE folder. Check its ID and permissions. ' + e.message); }
}

function getColumnIndexes_(headerRow, ensurePhoto) {
  const headers = headerRow.map(h => String(h).trim().toLowerCase());
  const idx = {};
  ['id','m_usl','name','rollno','className','section'].forEach(key => {
    idx[key] = findHeader_(headers, APP.HEADERS[key]);
    if (idx[key] < 0) throw new Error('Missing required column for "' + key + '". Found headers: ' + headerRow.join(', '));
  });
  idx.photo = findHeader_(headers, APP.HEADERS.photo);
  if (idx.photo < 0 && ensurePhoto) {
    idx.photo = headerRow.length;
    getStudentSheet_().getRange(1, idx.photo + 1).setValue('photo');
  }
  return idx;
}

function findHeader_(headers, candidates) {
  for (let i=0;i<candidates.length;i++) {
    const found = headers.indexOf(String(candidates[i]).toLowerCase());
    if (found >= 0) return found;
  }
  return -1;
}

function getPngDimensions_(bytes) {
  const b = bytes.map(v => v & 255);
  const signature = [137,80,78,71,13,10,26,10];
  for (let i=0;i<8;i++) if (b[i] !== signature[i]) throw new Error('Uploaded file is not a valid PNG.');
  const width = ((b[16]<<24)>>>0) + (b[17]<<16) + (b[18]<<8) + b[19];
  const height = ((b[20]<<24)>>>0) + (b[21]<<16) + (b[22]<<8) + b[23];
  return {width:width, height:height};
}

/** Inserts a PNG pHYs chunk: 300 DPI = 11811 pixels per metre. */
function addPngDpi_(input, dpi) {
  const bytes = input.map(b => b & 255);
  let pos = 8, ihdrEnd = -1;
  while (pos + 12 <= bytes.length) {
    const len = (((bytes[pos]<<24)>>>0) + (bytes[pos+1]<<16) + (bytes[pos+2]<<8) + bytes[pos+3]);
    const type = String.fromCharCode(bytes[pos+4],bytes[pos+5],bytes[pos+6],bytes[pos+7]);
    const end = pos + 12 + len;
    if (end > bytes.length) throw new Error('Invalid PNG chunk.');
    if (type === 'pHYs') { bytes.splice(pos, 12 + len); continue; }
    if (type === 'IHDR') { ihdrEnd = end; break; }
    pos = end;
  }
  if (ihdrEnd < 0) throw new Error('PNG header not found.');
  const ppm = Math.round(dpi / 0.0254);
  const data = [(ppm>>>24)&255,(ppm>>>16)&255,(ppm>>>8)&255,ppm&255,(ppm>>>24)&255,(ppm>>>16)&255,(ppm>>>8)&255,ppm&255,1];
  const typeBytes = [112,72,89,115];
  const crc = crc32_(typeBytes.concat(data));
  const chunk = [0,0,0,9].concat(typeBytes,data,[(crc>>>24)&255,(crc>>>16)&255,(crc>>>8)&255,crc&255]);
  bytes.splice(ihdrEnd,0,...chunk);
  return bytes.map(b => b > 127 ? b - 256 : b);
}

function crc32_(arr) {
  let crc = 0xFFFFFFFF;
  for (let i=0;i<arr.length;i++) {
    crc ^= arr[i];
    for (let j=0;j<8;j++) crc = (crc>>>1) ^ ((crc&1) ? 0xEDB88320 : 0);
  }
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

function escapeHtml_(value) {
  return String(value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
