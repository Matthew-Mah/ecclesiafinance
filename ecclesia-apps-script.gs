// ================================================
//  Ecclesia Finance — Full Backend API v2
//  Google Apps Script Web App
//
//  ★ 설정값 (본인 것으로 변경)
// ================================================
var DRIVE_FOLDER_ID = 'YOUR_FOLDER_ID';  // Google Drive 폴더 ID

// ─── 연도별 시트명 자동 설정 ───
function getCurrentYear() {
  return new Date().getFullYear().toString();
}
function getSheetName(type) {
  // type: 'Config' | 'Ledger' | 'Requests'
  var year = getCurrentYear();
  if (type === 'Config') return 'Config';          // Config는 연도 무관 공통
  return year + '_' + type;                        // 예: 2025_Ledger, 2025_Requests
}

// ================================================
//  CORS
// ================================================
function setCORSHeaders(output) {
  return output
    .setHeader('Access-Control-Allow-Origin', '*')
    .setHeader('Access-Control-Allow-Methods', 'GET, POST')
    .setHeader('Access-Control-Allow-Headers', 'Content-Type');
}
function doOptions(e) {
  return setCORSHeaders(ContentService.createTextOutput(''));
}

// ================================================
//  라우터
// ================================================
function doPost(e) {
  try {
    var params = JSON.parse(e.postData.contents);
    var action = params.action || '';
    var result = {};
    switch(action) {
      case 'getConfig':      result = getConfig();               break;
      case 'saveConfig':     result = saveConfig(params);        break;
      case 'savePassword':   result = savePassword(params);      break;
      case 'saveDeposit':    result = saveDeposit(params);       break;
      case 'getDeposits':    result = getDeposits(params.year);  break;
      case 'saveRequest':    result = saveRequest(params);       break;
      case 'getRequests':    result = getRequests(params.year);  break;
      case 'updateRequest':  result = updateRequest(params);     break;
      case 'saveAvatar':     result = saveAvatar(params);        break;
      case 'newYear':        result = initNewYear(params);       break;
      case 'getYears':       result = getAvailableYears();       break;
      default:
        result = { success: false, error: '알 수 없는 action: ' + action };
    }
    return setCORSHeaders(
      ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON)
    );
  } catch(err) {
    return setCORSHeaders(
      ContentService.createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
        .setMimeType(ContentService.MimeType.JSON)
    );
  }
}

function doGet(e) {
  var action = e.parameter.action || '';
  var result = action === 'getConfig'   ? getConfig()
             : action === 'getDeposits' ? getDeposits(e.parameter.year)
             : action === 'getRequests' ? getRequests(e.parameter.year)
             : action === 'getYears'    ? getAvailableYears()
             : { status: 'ok', message: 'Ecclesia Finance API v2 정상 작동 중' };
  return setCORSHeaders(
    ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON)
  );
}

// ================================================
//  새해 시작 — initNewYear
//  웹 앱에서 "새해 시작" 버튼 누르면 호출
// ================================================
function initNewYear(params) {
  var year = params.year || new Date().getFullYear().toString();
  var ss   = SpreadsheetApp.getActiveSpreadsheet();

  // Ledger 시트 생성
  var ledgerName = year + '_Ledger';
  if (!ss.getSheetByName(ledgerName)) {
    var ls = ss.insertSheet(ledgerName);
    ls.appendRow(['id', '날짜', '금액', '메모', '등록시각']);
    ls.getRange(1,1,1,5).setBackground('#059669').setFontColor('#fff').setFontWeight('bold');
    ls.setFrozenRows(1);
  }

  // Requests 시트 생성
  var reqName = year + '_Requests';
  if (!ss.getSheetByName(reqName)) {
    var rs = ss.insertSheet(reqName);
    rs.appendRow([
      'id','신청일자','영수증일자','이름','카테고리',
      '금액','사유','상태','체크번호','체크날짜','디파짓날짜','영수증URL','등록시각'
    ]);
    rs.getRange(1,1,1,13).setBackground('#2B3D9E').setFontColor('#fff').setFontWeight('bold');
    rs.setFrozenRows(1);
  }

  // Config에 현재 연도 저장
  saveConfig({ key: 'current_year', value: year });

  // Drive에 연도 폴더 생성
  var rootFolder  = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  var yearFolders = rootFolder.getFoldersByName(year + '년');
  if (!yearFolders.hasNext()) {
    rootFolder.createFolder(year + '년');
  }

  return { success: true, message: year + '년 장부가 시작되었습니다.' };
}

// ================================================
//  사용 가능한 연도 목록 반환
// ================================================
function getAvailableYears() {
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var sheets  = ss.getSheets();
  var years   = [];
  sheets.forEach(function(s) {
    var name = s.getName();
    var m    = name.match(/^(\d{4})_Ledger$/);
    if (m) years.push(m[1]);
  });
  years.sort(function(a,b){ return b - a; }); // 최신 연도 먼저
  var currentYear = getCurrentYear();
  // Config에서 current_year 읽기
  try {
    var cfg = getConfig();
    if (cfg.config && cfg.config.current_year) currentYear = cfg.config.current_year;
  } catch(e) {}
  return { success: true, years: years, currentYear: currentYear };
}

// ================================================
//  CONFIG
// ================================================
function getConfigSheet() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Config');
  if (!sheet) {
    sheet = ss.insertSheet('Config');
    // 시트 순서를 맨 앞으로
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(1);
    sheet.appendRow(['key', 'value']);
    sheet.appendRow(['pw_pastor',      '1q2w3e']);
    sheet.appendRow(['pw_finance',     'ecclesialove']);
    sheet.appendRow(['name_pastor',    '']);
    sheet.appendRow(['name_finance',   '']);
    sheet.appendRow(['annual_budget',  '0']);
    sheet.appendRow(['sheets_id',      '']);
    sheet.appendRow(['avatar_pastor',  '']);
    sheet.appendRow(['avatar_finance', '']);
    sheet.appendRow(['current_year',   new Date().getFullYear().toString()]);
    sheet.getRange(1,1,1,2).setBackground('#1E2A5E').setFontColor('#fff').setFontWeight('bold');
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 300);
    // 현재 연도 시트도 자동 초기화
    initNewYear({ year: new Date().getFullYear().toString() });
  }
  return sheet;
}

function getConfig() {
  var sheet  = getConfigSheet();
  var data   = sheet.getDataRange().getValues();
  var config = {};
  for (var i = 1; i < data.length; i++) {
    config[data[i][0]] = data[i][1];
  }
  return { success: true, config: config };
}

function saveConfig(params) {
  var sheet = getConfigSheet();
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === params.key) {
      sheet.getRange(i + 1, 2).setValue(params.value);
      return { success: true };
    }
  }
  sheet.appendRow([params.key, params.value]);
  return { success: true };
}

function savePassword(params) {
  var sheet  = getConfigSheet();
  var data   = sheet.getDataRange().getValues();
  var pwKey  = 'pw_' + params.role;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === pwKey) {
      if (data[i][1] !== params.oldPw) {
        return { success: false, error: '현재 비밀번호가 올바르지 않습니다' };
      }
      sheet.getRange(i + 1, 2).setValue(params.newPw);
      return { success: true };
    }
  }
  return { success: false, error: '계정을 찾을 수 없습니다' };
}

// ================================================
//  DEPOSITS — 연도별
// ================================================
function getLedgerSheet(year) {
  var y     = year || getCurrentYear();
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var name  = y + '_Ledger';
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    // 시트 없으면 새해 초기화
    initNewYear({ year: y });
    sheet = ss.getSheetByName(name);
  }
  return sheet;
}

function getDeposits(year) {
  var sheet    = getLedgerSheet(year);
  var data     = sheet.getDataRange().getValues();
  var deposits = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    deposits.push({
      id:   String(data[i][0]),
      date: data[i][1],
      amt:  Number(data[i][2]),
      memo: data[i][3]
    });
  }
  return { success: true, deposits: deposits };
}

function saveDeposit(params) {
  var sheet = getLedgerSheet(params.year);
  var id    = 'd' + new Date().getTime();
  sheet.appendRow([id, params.date, params.amt, params.memo, new Date()]);
  sheet.getRange(sheet.getLastRow(), 3).setNumberFormat('$#,##0.00');
  return { success: true, id: id };
}

// ================================================
//  REQUESTS — 연도별
// ================================================
function getRequestsSheet(year) {
  var y     = year || getCurrentYear();
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var name  = y + '_Requests';
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    initNewYear({ year: y });
    sheet = ss.getSheetByName(name);
  }
  return sheet;
}

function getRequests(year) {
  var sheet    = getRequestsSheet(year);
  var data     = sheet.getDataRange().getValues();
  var requests = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    requests.push({
      id:          String(data[i][0]),
      date:        data[i][1],
      receiptDate: data[i][2],
      name:        data[i][3],
      cat:         data[i][4],
      amt:         Number(data[i][5]),
      reason:      data[i][6],
      status:      data[i][7],
      chk:         data[i][8],
      chkDate:     data[i][9],
      tx:          data[i][10],
      img:         data[i][11]
    });
  }
  return { success: true, requests: requests };
}

function saveRequest(params) {
  var year  = params.date ? params.date.split('-')[0] : getCurrentYear();
  var sheet = getRequestsSheet(year);
  var id    = new Date().getTime();
  var receiptUrl = '';
  if (params.imageData) {
    var monthFolder = getOrCreateMonthFolder(params.receiptDate || params.date, year);
    receiptUrl = saveReceiptToDrive(params.imageData, params.name, params.receiptDate, monthFolder);
  }
  sheet.appendRow([
    id, params.date||'', params.receiptDate||'',
    params.name||'', params.category||'',
    Number(params.amount||0), params.reason||'',
    'pending', '','','', receiptUrl, new Date()
  ]);
  sheet.getRange(sheet.getLastRow(), 6).setNumberFormat('$#,##0.00');
  return { success: true, id: id, receiptUrl: receiptUrl };
}

function updateRequest(params) {
  var year  = params.year || getCurrentYear();
  var sheet = getRequestsSheet(year);
  var data  = sheet.getDataRange().getValues();
  var id    = String(params.id);
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === id) {
      var row = i + 1;
      if (params.status  !== undefined) sheet.getRange(row, 8).setValue(params.status);
      if (params.chk     !== undefined) sheet.getRange(row, 9).setValue(params.chk);
      if (params.chkDate !== undefined) sheet.getRange(row,10).setValue(params.chkDate);
      if (params.tx      !== undefined) sheet.getRange(row,11).setValue(params.tx);
      return { success: true };
    }
  }
  return { success: false, error: '신청 내역을 찾을 수 없습니다' };
}

// ================================================
//  AVATAR
// ================================================
function saveAvatar(params) {
  try {
    var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
    var data   = params.imageData;
    var role   = params.role;
    var files  = folder.getFilesByName('avatar_' + role + '.jpg');
    while (files.hasNext()) files.next().setTrashed(true);
    var mimeType = 'image/jpeg';
    if (data.indexOf('data:') === 0) {
      var h    = data.indexOf(',');
      mimeType = data.substring(5, data.indexOf(';'));
      data     = data.substring(h + 1);
    }
    var blob = Utilities.newBlob(Utilities.base64Decode(data), mimeType);
    blob.setName('avatar_' + role + '.jpg');
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    saveConfig({ key: 'avatar_' + role, value: file.getUrl() });
    return { success: true, url: file.getUrl() };
  } catch(err) {
    return { success: false, error: err.toString() };
  }
}

// ================================================
//  유틸
// ================================================
function getOrCreateMonthFolder(dateStr, year) {
  var rootFolder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  var parts  = dateStr ? dateStr.split('-') : [];
  var y      = parts[0] || year || getCurrentYear();
  var m      = parts[1] || String(new Date().getMonth()+1).padStart(2,'0');

  // 연도 폴더 찾기/생성
  var yearFolders = rootFolder.getFoldersByName(y + '년');
  var yearFolder  = yearFolders.hasNext() ? yearFolders.next() : rootFolder.createFolder(y + '년');

  // 월 폴더 찾기/생성
  var monthName    = m + '월';
  var monthFolders = yearFolder.getFoldersByName(monthName);
  return monthFolders.hasNext() ? monthFolders.next() : yearFolder.createFolder(monthName);
}

function saveReceiptToDrive(base64Data, name, dateStr, folder) {
  try {
    var mimeType = 'image/jpeg';
    if (base64Data.indexOf('data:') === 0) {
      var h    = base64Data.indexOf(',');
      mimeType = base64Data.substring(5, base64Data.indexOf(';'));
      base64Data = base64Data.substring(h + 1);
    }
    var ext  = mimeType.split('/')[1] || 'jpg';
    var blob = Utilities.newBlob(Utilities.base64Decode(base64Data), mimeType);
    blob.setName(dateStr + '_' + name + '_영수증.' + ext);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch(err) {
    Logger.log('영수증 저장 오류: ' + err.toString());
    return '';
  }
}
