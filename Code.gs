/**
 * Student Photo Capture API for an external HTTPS frontend (e.g. GitHub Pages).
 * Spreadsheet tab: main_table | Drive folder: CAPTURE
 * Run setup() once, then copy the API token from the execution log.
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
    id: ['id'], name: ['student name', 'name', 'student_name'],
    rollno: ['rollno', 'roll no', 'roll number', 'roll_no'],
    className: ['class', 'classname', 'class name'], section: ['section', 'sec'], photo: ['photo']
  }
};

/** Run once from Apps Script editor. Authorize access and copy the logged API token. */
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
  Logger.log('Spreadsheet tab: ' + sheet.getName() + ' | Drive folder: ' + folder.getName());
  return {ok:true, sheet:sheet.getName(), folder:folder.getName(), message:'Copy API TOKEN from the execution log.'};
}

/** JSONP endpoint used by the GitHub Pages frontend. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || '');
  let result;
  try {
    requireToken_(p.token);
    if (p.action === 'list') {
      result = getStudents(p.page, p.pageSize, p.search, p.sortBy, p.sortDir);
      result.ok = true;
    } else if (p.action === 'ping') {
      result = {ok:true, message:'API connection successful.'};
    } else {
      result = {ok:false, error:'Unknown API action.'};
    }
  } catch (err) {
    result = {ok:false, error:err.message || String(err)};
  }
  const json = JSON.stringify(result).replace(/</g, '\\u003c');
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/** Form POST endpoint. The frontend submits to a hidden iframe to avoid cross-origin fetch restrictions. */
function doPost(e) {
  try {
    const p = (e && e.parameter) || {};
    requireToken_(p.token);
    const result = saveStudentPhoto(p.studentId, p.dataUrl);
    return HtmlService.createHtmlOutput('<!doctype html><meta charset="utf-8"><title>Saved</title><p>Upload completed.</p>').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    const safe = String(err.message || err).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
    return HtmlService.createHtmlOutput('<!doctype html><meta charset="utf-8"><title>Upload error</title><p>' + safe + '</p>').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

function requireToken_(provided) {
  const expected = PropertiesService.getScriptProperties().getProperty(APP.TOKEN_PROPERTY);
  if (!expected) throw new Error('API is not initialized. Run setup() in Apps Script first.');
  if (!provided || String(provided) !== expected) throw new Error('Access denied. Check the API token entered in the camera app.');
}

function getStudents(page, pageSize, search, sortBy, sortDir) {
  const sheet = getStudentSheet_();
  const values = sheet.getDataRange().getDisplayValues();
  if (!values.length) throw new Error('The main_table sheet is empty.');
  const idx = getColumnIndexes_(values[0]);
  if (values.length < 2) return {students:[], total:0, page:1, pageSize:pageSize || APP.PAGE_SIZE, pages:1};
  const folder = getPhotoFolder_();
  const existing = {};
  const files = folder.getFiles();
  while (files.hasNext()) existing[files.next().getName()] = true;
  let students = values.slice(1).filter(row => String(row[idx.id] || '').trim() !== '').map(row => {
    const id = String(row[idx.id]).trim();
    return {id:id, name:String(row[idx.name] || ''), rollno:String(row[idx.rollno] || ''),
      className:String(row[idx.className] || ''), section:String(row[idx.section] || ''), hasPhoto:!!existing[id + '.png']};
  });
  const q = String(search || '').trim().toLowerCase();
  if (q) students = students.filter(s => [s.id,s.name,s.rollno,s.className,s.section].some(v => String(v).toLowerCase().includes(q)));
  const allowedSort = ['id','name','rollno','className','section'];
  if (allowedSort.indexOf(sortBy) >= 0) {
    const direction = sortDir === 'desc' ? -1 : 1;
    students.sort((a,b) => String(a[sortBy]).localeCompare(String(b[sortBy]), undefined, {numeric:true,sensitivity:'base'}) * direction);
  }
  const size = Math.min(Math.max(parseInt(pageSize,10) || APP.PAGE_SIZE,1),100);
  const total = students.length, pages = Math.max(1,Math.ceil(total/size));
  const current = Math.min(Math.max(parseInt(page,10) || 1,1),pages);
  return {students:students.slice((current-1)*size,current*size),total:total,page:current,pageSize:size,pages:pages};
}

function saveStudentPhoto(studentId, dataUrl) {
  studentId = String(studentId || '').trim();
  if (!studentId) throw new Error('Student ID is missing.');
  if (typeof dataUrl !== 'string' || !dataUrl.startsWith('data:image/png;base64,')) throw new Error('The uploaded image is not a PNG data URL.');
  const sheet = getStudentSheet_();
  const values = sheet.getDataRange().getDisplayValues();
  if (!values.length) throw new Error('The student sheet is empty.');
  const idx = getColumnIndexes_(values[0]);
  const matchingIndex = values.slice(1).findIndex(row => String(row[idx.id] || '').trim() === studentId);
  if (matchingIndex < 0) throw new Error('Student ID ' + studentId + ' was not found in main_table.');
  const raw = dataUrl.replace(/^data:image\/png;base64,/, '');
  let bytes = Utilities.base64Decode(raw);
  bytes = addPngDpi_(bytes, APP.DPI);
  const blob = Utilities.newBlob(bytes, 'image/png', studentId + '.png');
  const folder = getPhotoFolder_();
  const oldFiles = folder.getFilesByName(studentId + '.png');
  while (oldFiles.hasNext()) oldFiles.next().setTrashed(true);
  const file = folder.createFile(blob);
  sheet.getRange(matchingIndex + 2, idx.photo + 1).setValue(file.getName());
  return {ok:true,fileName:file.getName(),fileId:file.getId(),url:file.getUrl(),width:APP.IMAGE_WIDTH,height:APP.IMAGE_HEIGHT,dpi:APP.DPI};
}

function getStudentSheet_() {
  const ss = SpreadsheetApp.openById(APP.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(APP.SHEET_NAME);
  if (!sheet) throw new Error('Worksheet tab "' + APP.SHEET_NAME + '" was not found.');
  return sheet;
}
function getPhotoFolder_() {
  try { return DriveApp.getFolderById(APP.FOLDER_ID); }
  catch (e) { throw new Error('Cannot access the CAPTURE folder. Check its ID and permissions. ' + e.message); }
}
function getColumnIndexes_(headerRow) {
  const headers = headerRow.map(h => String(h).trim().toLowerCase()), idx = {};
  Object.keys(APP.HEADERS).forEach(key => {
    idx[key] = findHeader_(headers, APP.HEADERS[key]);
    if (idx[key] < 0) throw new Error('Missing required column "' + key + '". Found headers: ' + headerRow.join(', '));
  });
  return idx;
}
function findHeader_(headers, candidates) {
  for (let i=0;i<candidates.length;i++) { const found=headers.indexOf(String(candidates[i]).toLowerCase()); if(found>=0)return found; }
  return -1;
}
/** Adds PNG pHYs metadata at the requested DPI (pixels/metre). */
function addPngDpi_(input, dpi) {
  const sig=[137,80,78,71,13,10,26,10];
  for(let i=0;i<8;i++) if((input[i]&255)!==sig[i]) throw new Error('Uploaded data is not a valid PNG.');
  const bytes=input.map(b=>b&255); let pos=8, ihdrEnd=-1;
  while(pos+12<=bytes.length) {
    const len=((bytes[pos]<<24)>>>0)+(bytes[pos+1]<<16)+(bytes[pos+2]<<8)+bytes[pos+3];
    const type=String.fromCharCode(bytes[pos+4],bytes[pos+5],bytes[pos+6],bytes[pos+7]);
    const end=pos+12+len; if(end>bytes.length)throw new Error('Invalid PNG chunk.');
    if(type==='pHYs'){bytes.splice(pos,12+len);continue;}
    if(type==='IHDR'){ihdrEnd=end;break;} pos=end;
  }
  if(ihdrEnd<0)throw new Error('PNG header not found.');
  const ppm=Math.round(dpi/0.0254), data=[(ppm>>>24)&255,(ppm>>>16)&255,(ppm>>>8)&255,ppm&255,(ppm>>>24)&255,(ppm>>>16)&255,(ppm>>>8)&255,ppm&255,1];
  const typeBytes=[112,72,89,115], crc=crc32_(typeBytes.concat(data));
  const chunk=[0,0,0,9,...typeBytes,...data,(crc>>>24)&255,(crc>>>16)&255,(crc>>>8)&255,crc&255];
  bytes.splice(ihdrEnd,0,...chunk); return bytes.map(b=>b>127?b-256:b);
}
function crc32_(arr) {
  let crc=0xFFFFFFFF;
  for(let i=0;i<arr.length;i++){crc^=arr[i];for(let j=0;j<8;j++)crc=(crc>>>1)^((crc&1)?0xEDB88320:0);}
  return (crc^0xFFFFFFFF)>>>0;
}
