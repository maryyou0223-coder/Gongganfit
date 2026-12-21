/**
 * 공간핏(GongganFit) 무료 비교견적 접수 API
 * - POST(JSON, text/plain): 견적 신청 1건을 구글 시트에 기록하고 운영자에게 메일 알림을 보냅니다.
 * - GET : 상태 확인. key 파라미터가 맞으면 최근 접수 내역(최대 5건)을 함께 돌려줍니다.
 * 시트 「공간핏 비교견적 접수 명단」은 첫 접수 때 자동으로 만들어집니다.
 */
var CONFIG = {
  NOTIFY_EMAIL: 'maryyou0223@gmail.com',
  SHEET_NAME: '공간핏 비교견적 접수 명단',
  TAB_NAME: 'quotes',
  OPS_KEY: 'ggf-op-9f4c2e7a61b04d'
};

var HEADERS = ['접수시각(KST)', '시공 유형', '지역', '예상 평수', '희망 예산대', '연락처', '요청사항', '유입 경로', '처리 상태'];

var ALLOWED = {
  type: ['파티룸·스튜디오', '무인매장', '카페·소형매장', '사무실·학원', '원상복구·철거'],
  region: ['대구·경북', '대전·충청', '서울·경기', '부산·경남', '기타'],
  size: ['10평 이하', '11~20평', '21~30평', '31평 이상'],
  budget: ['500만 원 이하', '500~1,000만 원', '1,000~2,000만 원', '2,000만 원 이상', '상담 후 결정']
};

function json_(obj, cb) {
  var text = JSON.stringify(obj);
  if (cb) {
    return ContentService.createTextOutput(cb + '(' + text + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  var ss, sh;
  if (id) {
    ss = SpreadsheetApp.openById(id);
    sh = ss.getSheetByName(CONFIG.TAB_NAME);
    if (!sh) sh = ss.insertSheet(CONFIG.TAB_NAME);
  } else {
    ss = SpreadsheetApp.create(CONFIG.SHEET_NAME);
    sh = ss.getSheets()[0];
    sh.setName(CONFIG.TAB_NAME);
    props.setProperty('SHEET_ID', ss.getId());
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, HEADERS.length, 170);
    sh.getRange(2, 6, 1000, 1).setNumberFormat('@');
  }
  return { ss: ss, sh: sh };
}

function safe_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]/g, ' ').trim();
  if (s.length > max) s = s.substring(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function textCell_(s) {
  return s.charAt(0) === "'" ? s : "'" + s;
}

function kst_(d) {
  return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = p.callback ? String(p.callback).replace(/[^A-Za-z0-9_]/g, '') : '';
  if (p.key && p.key === CONFIG.OPS_KEY) {
    var info = sheet_();
    var last = info.sh.getLastRow();
    var start = Math.max(2, last - 4);
    var rows = last >= 2 ? info.sh.getRange(start, 1, last - start + 1, HEADERS.length).getDisplayValues() : [];
    return json_({ ok: true, service: 'gongganfit-quotes', count: Math.max(0, last - 1), sheetUrl: info.ss.getUrl(), rows: rows }, cb);
  }
  return json_({ ok: true, service: 'gongganfit-quotes' }, cb);
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    var data = JSON.parse(raw || '{}');

    // 허니팟(스팸 봇)에 걸린 경우에는 저장하지 않고 조용히 성공 응답
    if (data.website) return json_({ ok: true });

    var type = safe_(data.type, 40);
    var region = safe_(data.region, 40);
    var size = safe_(data.size, 40);
    var budget = safe_(data.budget, 40);
    var contact = safe_(data.contact, 120);
    var message = safe_(data.message, 1000);
    var source = safe_(data.source, 120);

    var errors = [];
    if (ALLOWED.type.indexOf(type) < 0) errors.push('type');
    if (ALLOWED.region.indexOf(region) < 0) errors.push('region');
    if (ALLOWED.size.indexOf(size) < 0) errors.push('size');
    if (ALLOWED.budget.indexOf(budget) < 0) errors.push('budget');
    if (contact.length < 5) errors.push('contact');
    if (data.consent !== true) errors.push('consent');
    if (errors.length) return json_({ ok: false, error: 'invalid', fields: errors });

    var lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) return json_({ ok: false, error: 'busy' });
    try {
      var info = sheet_();
      var stamp = kst_(new Date());
      info.sh.appendRow([stamp, type, region, size, budget, textCell_(contact), message, source, '신규']);
      var row = info.sh.getLastRow();

      var mailed = true;
      try {
        var body = [
          '공간핏 사이트에 새 비교견적 신청이 접수되었습니다.',
          '',
          '접수 시각: ' + stamp + ' (KST)',
          '시공 유형: ' + type,
          '지역: ' + region,
          '예상 평수: ' + size,
          '희망 예산대: ' + budget,
          '연락처: ' + contact,
          '요청사항: ' + (message || '(없음)'),
          '유입 경로: ' + (source || '(직접 방문)'),
          '',
          '명단 시트: ' + info.ss.getUrl()
        ].join('\n');
        MailApp.sendEmail({
          to: CONFIG.NOTIFY_EMAIL,
          subject: '[공간핏 견적] ' + type + ' · ' + region + ' · ' + size,
          body: body
        });
      } catch (mailErr) {
        mailed = false;
      }
      return json_({ ok: true, row: row, mailed: mailed });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
