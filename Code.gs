/**
 * 국산 정품 임플란트 24만원 이벤트 리드폼 -> Google Sheets 저장 & 텐핑 자동 추출 스크립트
 */
var TENPING_SHEET_NAME = '텐핑접수양식';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('텐핑 관리')
    .addItem('신규 DB .xlsx 다운로드 (자동 등록완료)', 'exportNewTenpingDb')
    .addItem('직전 추출본 .xlsx 다시 받기', 'redownloadLastTenpingDb')
    .addToUi();
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({ result: 'error', message: '요청 데이터가 없습니다.' });
    }

    var data = JSON.parse(e.postData.contents);
    var userName = (data.userName || '').trim();
    var userPhone = (data.userPhone || '').trim();

    if (!userName || !userPhone) {
      return createJsonResponse({ result: 'error', message: '필수 정보(이름, 전화번호)가 누락되었습니다.' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var mainSheet = ss.getSheets()[0];

    // 1번 탭 헤더 자동 생성 (11열: 마지막 열에 텐핑등록상태 포함)
    if (mainSheet.getLastRow() === 0) {
      mainSheet.appendRow([
        '접수일시',
        '이름',
        '전화번호',
        '나이',
        '거주지역',
        '치료필요개수',
        'UTM(소스/미디움/콘텐츠)',
        'IP주소',
        '기기정보',
        '불량이용기록',
        '텐핑등록상태'
      ]);
      mainSheet.getRange(1, 1, 1, 11).setFontWeight('bold').setBackground('#f3f4f6');
      mainSheet.setFrozenRows(1);
    }

    var now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    var safePhone = "'" + userPhone;
    var ageStr = String(data.age || '').trim();
    var regionStr = String(data.region || '').trim();
    var countStr = String(data.implantCount || '').trim();

    // UTM(소스/미디움/콘텐츠) 한 칸 포맷
    var utmSource = (data.utm_source || '').trim();
    var utmMedium = (data.utm_medium || '').trim();
    var utmContent = (data.utm_content || '').trim();
    var utmCombined = (data.utm_summary || '').trim();
    if (!utmCombined && (utmSource || utmMedium || utmContent)) {
      utmCombined = (utmSource || '-') + '/' + (utmMedium || '-') + '/' + (utmContent || '-');
    }

    var clientIp = (data.clientIp || '').trim() || '미확인';
    var deviceInfo = (data.deviceInfo || '').trim();

    // 서버 측 중복 접수 체크 (동일 번호 / 동일 IP)
    var abuseFlags = [];
    if (data.abuseLog && String(data.abuseLog).trim() && String(data.abuseLog).trim() !== '정상') {
      abuseFlags.push(String(data.abuseLog).trim());
    }

    var lastRow = mainSheet.getLastRow();
    if (lastRow > 1) {
      var checkCount = Math.min(lastRow - 1, 300);
      var startRow = lastRow - checkCount + 1;
      var recentRows = mainSheet.getRange(startRow, 1, checkCount, 10).getValues();
      var phoneDupCount = 0;
      var ipDupCount = 0;

      for (var i = 0; i < recentRows.length; i++) {
        var rowPhone = String(recentRows[i][2] || '').replace(/^'/, '').trim();
        var rowIp = String(recentRows[i][7] || '').trim();
        if (rowPhone && rowPhone === userPhone) {
          phoneDupCount++;
        }
        if (clientIp !== '미확인' && rowIp && rowIp === clientIp) {
          ipDupCount++;
        }
      }

      if (phoneDupCount > 0) {
        abuseFlags.push('동일번호 중복(' + (phoneDupCount + 1) + '회)');
      }
      if (ipDupCount >= 2) {
        abuseFlags.push('동일IP 다수접수(' + (ipDupCount + 1) + '회)');
      }
    }

    var finalAbuseLog = abuseFlags.length > 0 ? abuseFlags.join(' / ') : '정상';

    // 1번 탭에 전체 내역 + '미등록' 상태 기록
    mainSheet.appendRow([
      now,
      userName,
      safePhone,
      ageStr,
      regionStr,
      countStr,
      utmCombined,
      clientIp,
      deviceInfo,
      finalAbuseLog,
      '미등록'
    ]);

    // 2번 탭('텐핑접수양식') 미리 준비
    ensureTenpingSheet(ss);

    return createJsonResponse({ result: 'success', message: '상담 신청이 정상적으로 접수되었습니다.' });

  } catch (err) {
    return createJsonResponse({ result: 'error', message: err.toString() });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/**
 * 2번 탭('텐핑접수양식') 준비 및 헤더 생성
 */
function ensureTenpingSheet(ss) {
  var sheet = ss.getSheetByName(TENPING_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(TENPING_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 5).setNumberFormat('@').setValues([[
      '이름_64870',
      '전화번호_64871',
      '나이_64872',
      '거주지역_64873',
      '치료필요개수_64874'
    ]]);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#eef5ff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/**
 * [텐핑 관리] -> 신규 DB .xlsx 다운로드 (자동 등록완료)
 */
function exportNewTenpingDb() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var mainSheet = ss.getSheets()[0];
  var lastRow = mainSheet.getLastRow();

  if (lastRow <= 1) {
    ui.alert('아직 접수된 DB가 없습니다.');
    return;
  }

  var values = mainSheet.getRange(2, 1, lastRow - 1, 11).getValues();
  var newRows = [];
  var targetRowNumbers = [];

  for (var i = 0; i < values.length; i++) {
    var name = String(values[i][1] || '').trim();
    var phone = String(values[i][2] || '').replace(/^'/, '').trim();
    var age = String(values[i][3] || '').trim();
    var region = String(values[i][4] || '').trim();
    var count = String(values[i][5] || '').trim();
    var status = String(values[i][10] || '').trim();

    if ((status === '' || status === '미등록') && name && phone) {
      newRows.push([name, phone, age, region, count]);
      targetRowNumbers.push(i + 2);
    }
  }

  if (newRows.length === 0) {
    ui.alert('새로 접수된 미등록 DB가 없습니다.');
    return;
  }

  var tenpingSheet = ensureTenpingSheet(ss);
  var tLastRow = tenpingSheet.getLastRow();
  if (tLastRow > 1) {
    tenpingSheet.getRange(2, 1, tLastRow - 1, 5).clearContent();
  }

  tenpingSheet.getRange(2, 1, newRows.length, 5).setNumberFormat('@').setValues(newRows);

  // 1번 탭 상태를 자동으로 '등록완료'로 업데이트
  var doneLabel = '등록완료 (' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ')';
  for (var j = 0; j < targetRowNumbers.length; j++) {
    mainSheet.getRange(targetRowNumbers[j], 11).setValue(doneLabel);
  }

  SpreadsheetApp.flush();
  showXlsxDownloadDialog(ss, tenpingSheet, newRows.length, false);
}

/**
 * [텐핑 관리] -> 직전 추출본 .xlsx 다시 받기
 */
function redownloadLastTenpingDb() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tenpingSheet = ss.getSheetByName(TENPING_SHEET_NAME);
  if (!tenpingSheet || tenpingSheet.getLastRow() <= 1) {
    ui.alert('직전에 추출된 DB가 없습니다.');
    return;
  }
  showXlsxDownloadDialog(ss, tenpingSheet, tenpingSheet.getLastRow() - 1, true);
}

function showXlsxDownloadDialog(ss, tenpingSheet, count, isRedownload) {
  var exportUrl = 'https://docs.google.com/spreadsheets/d/' + ss.getId()
    + '/export?format=xlsx&gid=' + tenpingSheet.getSheetId();
  var title = isRedownload ? '직전 추출본 다시 받기' : '신규 DB 추출 및 등록완료 처리됨';
  var html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;padding:8px 4px;line-height:1.5;">'
    + '<p style="margin:0 0 12px;font-size:14px;color:#111827;">'
    + '총 <b>' + count + '건</b>이 <b>' + TENPING_SHEET_NAME + '</b> 탭에 준비되었습니다.'
    + (isRedownload ? '' : '<br><span style="color:#2563eb;font-size:12.5px;">(1번 탭 상태도 자동으로 등록완료로 변경되었습니다)</span>')
    + '</p>'
    + '<a href="' + exportUrl + '" target="_blank" onclick="setTimeout(function(){google.script.host.close();}, 500);" '
    + 'style="display:block;text-align:center;padding:12px 16px;background:#2563eb;color:#fff;text-decoration:none;border-radius:8px;font-weight:bold;font-size:14px;">'
    + '텐핑 양식 (.xlsx) 다운로드</a>'
    + '</div>'
  ).setWidth(360).setHeight(165);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

function doGet(e) {
  return createJsonResponse({ result: 'ok', message: 'Implant Event Webhook is running.' });
}

function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
