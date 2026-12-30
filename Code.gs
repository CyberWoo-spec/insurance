/**
 * 보상체크 · 내 보험 청구 도우미 — Google Sheets + Apps Script DB (Code.gs)
 * ==========================================================================
 * 사용법 (4단계)
 *  1) 새 구글 시트 만들기 → https://sheets.new
 *  2) 시트 상단 메뉴  확장 프로그램 → Apps Script  열기
 *  3) 이 코드 전체를 붙여넣고 저장(Ctrl+S). 아래 ADMIN_PIN 을 관리자 비밀번호로 바꾸세요.
 *     (편집기에서 setAdminPin('내비밀번호') 를 한 번 실행해 Script Properties에 저장해도 됩니다.
 *      Script Properties의 ADMIN_PIN 이 항상 우선합니다.)
 *  4) 오른쪽 위  배포 → 새 배포 → 유형: 웹 앱
 *        · 설명: insurance-claim-db
 *        · 실행 계정: 나
 *        · 액세스 권한: 모든 사용자
 *     → 배포 → 나온 웹 앱 URL(…/exec)을 admin.html ‘DB 연결 · 설정’ 입력칸에 붙여넣기!
 *
 * 시트 탭은 처음 호출 때 자동으로 만들어지고, 예시 샘플 약관 2건이 기본으로 들어갑니다.
 *   · policies : id, identifier, insurer, product, year, file_name, file_type, file_meta, clause_text, keywords, is_sample, updated_at
 *   · cases    : id, created_at, name, birth6, phone, insurers, reason, signature, poa_status, poa_expires_at, poa_used_at, status, answer_json, updated_at
 *
 * API
 *  GET  ?action=ping                          → { ok:true, service:"insurance-claim-db", policiesCount, casesCount }
 *  GET  ?action=policies&identifier=...       → 공개 약관 목록 (식별자 매칭 약관 + 공통·예시 약관)
 *  GET  ?action=case&code=INS-YYYYMMDD-XXXX    → 접수 코드 1건의 공개 상태 (서명 이미지·연락처 제외)
 *  GET  ?action=all&pin=...                   → PIN 일치 시 약관 + 접수 전체
 *  POST (Content-Type: text/plain · JSON 본문)
 *       action=case_create   (공개 · 1회 위임장 접수 · INS-YYYYMMDD-XXXX 발급 · 14일 자동 만료)
 *       action=poa_revoke    (공개 · 접수 코드의 유효한 위임 철회)
 *       action=policy_save   (PIN 필수)
 *       action=policy_delete (PIN 필수)
 *       action=case_status   (PIN 필수 · 상태 변경, '1회 확인 완료' 시 위임 자동 만료)
 *       action=case_answer   (PIN 필수 · 개인별 맞춤 답변 저장)
 *       action=case_complete (PIN 필수 · 1회 확인 완료 + 위임 자동 만료)
 *       action=case_delete   (PIN 필수)
 */

const ADMIN_PIN = 'CHANGE_ME_2027'; // ← 관리자 비밀번호로 바꾸세요! (Script Properties의 ADMIN_PIN이 있으면 그 값이 우선)

const TZ = 'Asia/Seoul';
const POLICIES_SHEET = 'policies';
const CASES_SHEET = 'cases';
const POLICIES_HEADERS = ['id', 'identifier', 'insurer', 'product', 'year', 'file_name', 'file_type', 'file_meta', 'clause_text', 'keywords', 'is_sample', 'updated_at'];
const CASES_HEADERS = ['id', 'created_at', 'name', 'birth6', 'phone', 'insurers', 'reason', 'signature', 'poa_status', 'poa_expires_at', 'poa_used_at', 'status', 'answer_json', 'updated_at'];
const CASE_STATUSES = ['접수', '약관 분석 중', '추가서류 요청', '1회 확인 완료'];
const POA_STATUSES = ['유효', '만료됨(1회 사용 완료)', '기간만료', '철회됨'];
const REASONS = ['청구 가능 문의', '지급액 누락·과소 확인'];
const POA_DAYS = 14;
const MAX_SIGNATURE_CHARS = 50000; // 구글 시트 셀 최대 50,000자 (관리자 화면은 45,000자 이하로 자동 압축)
const MAX_CLAUSE_CHARS = 45000;
const MAX_ANSWER_JSON_CHARS = 45000;

var SAMPLE_POLICY_1_TEXT = [
  '[예시 샘플 약관] 실제 보험사의 약관이 아닙니다. 화면과 기능 확인용으로 작성된 예시입니다.',
  '',
  '제1조(보상하는 손해) 회사는 피보험자가 질병 또는 상해로 병원에 입원하거나 통원한 경우 약관에 정한 금액을 보상합니다.',
  '',
  '제3조(실손의료비 · 급여) 국민건강보험법에 따라 본인이 부담한 급여 본인부담금에 대해 자기부담률을 적용하여 보상합니다. 외래 진료의 자기부담률은 20%(의원 30%)로 합니다.',
  '',
  '제4조(실손의료비 · 비급여) 비급여 의료비는 별도의 비급여 특약에서 보상하며 자기부담률 30%, 자기부담금 최소금액 2만원을 적용합니다.',
  '',
  '제5조(비급여 특약 한도) 도수치료·체외충격파 치료·증식치료는 연간 350만원을 한도로 보상합니다. 한도를 초과한 금액은 보상하지 아니합니다. 도수치료는 의사의 처방에 따라 치료가 필요한 경우에 한하여 보상합니다.',
  '',
  '제6조(면책) 다음 각 호의 손해는 보상하지 아니합니다. ① 건강검진 목적의 검사, 예방·미용 목적의 치료와 시술 ② 시력교정을 위한 라식·라섹 ③ 비처방 의약품·건강기능식품 ④ 산업재해보상보험 또는 자동차보험에서 보상받을 수 있는 손해 ⑤ 한도 초과분',
  '',
  '제8조(응급실 진료비) 응급환자가 응급실에 내원하여 진료받은 경우 응급의료관리료는 비급여로 보상합니다.',
  '',
  '제9조(영상검사) 질병의 진단을 위하여 의사가 의뢰한 MRI·CT 검사비는 급여 또는 비급여로 보상합니다. 다만 건강검진을 목적으로 한 검사는 제6조에 따라 보상하지 아니합니다.',
  '',
  '제10조(처방조제 약제비) 의사의 처방전에 따라 약국에서 조제받은 약제비는 실손의료비로 보상합니다.',
  '',
  '제12조(청구) 보험금 청구는 진료받은 날부터 3년 이내에 하여야 합니다. 청구 서류는 진료비 영수증, 세부내역서, 진단서 또는 진료기록지입니다.'
].join('\n');

var SAMPLE_POLICY_2_TEXT = [
  '[예시 샘플 약관] 실제 보험사의 약관이 아닙니다. 화면과 기능 확인용으로 작성된 예시입니다.',
  '',
  '제2조(수술비 보장) 피보험자가 질병 또는 상해로 수술을 받은 경우 수술비 특약에서 정한 금액을 1회의 수술에 대하여 1회 지급합니다.',
  '',
  '제3조(수술의 정의) 수술이란 병원에서 의사의 책임 아래 시행되는 치료 행위로서 약관 별표의 수술 분류표에 등재된 것을 말합니다. 내시경을 이용한 용종(폴립) 제거술은 수술 분류표에 포함되며, 단순 검진 목적의 내시경은 수술에서 제외합니다.',
  '',
  '제4조(입원일당) 입원 1일당 정한 금액을 지급합니다. 입원일수는 입원한 날을 포함하고 퇴원한 날을 포함하지 아니합니다. 1일이란 24시간을 말합니다.',
  '',
  '제5조(백내장 수술) 백내장 수술은 수술비 특약에서 정한 수술비를 지급합니다. 다만 비급여 인공수정체(다초점·난시교정)를 사용한 경우에는 약관에서 정한 한도 내에서 보상하며, 시력교정 목적의 라식·라섹은 보상하지 아니합니다.',
  '',
  '제6조(면책) 미용 목적의 수술, 건강증진 목적의 시술, 치아 교정 및 심미 목적의 크라운·임플란트, 산업재해보상보험에서 보상받을 수 있는 손해는 보상하지 아니합니다.',
  '',
  '제7조(한방 치료) 한의원 치료 중 추나·약침·첩약은 1일당 10만원을 한도로 보상합니다.',
  '',
  '제8조(청구 서류) 보험금을 청구할 때에는 진료비 영수증, 세부내역서, 수술 확인서 또는 진단서를 제출하여야 합니다.'
].join('\n');

// ------------------------------------------------------------
//  PIN · 유틸
// ------------------------------------------------------------
function getAdminPin_() {
  try {
    var p = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
    if (p && String(p).trim() !== '') return String(p).trim();
  } catch (err) {}
  return String(ADMIN_PIN);
}

/** Script Properties에 ADMIN_PIN을 저장하고 싶을 때 편집기에서 한 번 실행: setAdminPin('내비밀번호') */
function setAdminPin(pin) {
  if (!pin) throw new Error('pin is required');
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', String(pin).trim());
}

function pinOk_(pin) {
  var given = String(pin == null ? '' : pin).trim();
  var expect = getAdminPin_();
  return given !== '' && given === expect;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  var s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
  if (max && s.length > max) s = s.slice(0, max);
  return s;
}

function formatPhone_(digits) {
  var d = String(digits || '').replace(/\D/g, '');
  if (d.length === 11) return d.slice(0, 3) + '-' + d.slice(3, 7) + '-' + d.slice(7);
  if (d.length === 10) return d.slice(0, 3) + '-' + d.slice(3, 6) + '-' + d.slice(6);
  return d;
}

function sheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  var lastRow = sh.getLastRow();
  if (lastRow === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    var first = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    var empty = true;
    for (var i = 0; i < first.length; i++) {
      if (String(first[i] == null ? '' : first[i]).trim() !== '') { empty = false; break; }
    }
    if (empty) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

function policiesSheet_() {
  var sh = sheet_(POLICIES_SHEET, POLICIES_HEADERS);
  seedSamplesIfNeeded_(sh);
  return sh;
}

function casesSheet_() {
  return sheet_(CASES_SHEET, CASES_HEADERS);
}

/** 편집기에서 한 번 실행해 두면 두 시트를 미리 만들어 둡니다. */
function initSheets() {
  policiesSheet_();
  casesSheet_();
  return 'policies / cases 시트 준비 완료';
}

/** 첫 생성 때 예시 샘플 약관 2건을 한 번만 넣습니다. (이미 약관이 있거나 한 번 넣었으면 건너뜀) */
function seedSamplesIfNeeded_(sh) {
  try {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty('INS_SEEDED') === '1') return;
    if (sh.getLastRow() > 1) { props.setProperty('INS_SEEDED', '1'); return; }
    var now = new Date().toISOString();
    var rows = [
      ['1', '', '예시손해보험', '실손의료비보험(4세대) 예시', '2022', 'sample_실손4세대_예시약관.txt', 'txt', '예시 샘플 약관 · 내장', SAMPLE_POLICY_1_TEXT, '도수치료, 체외충격파, 응급실, MRI, CT, 입원, 약제비, 건강검진, 실손4세대', 'Y', now],
      ['2', '', '예시생명', '건강보장·수술비 특약 예시', '2021', 'sample_건강수술비_예시약관.txt', 'txt', '예시 샘플 약관 · 내장', SAMPLE_POLICY_2_TEXT, '용종제거, 수술비, 백내장, 입원일당, 한방, 치과, 임플란트', 'Y', now]
    ];
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, POLICIES_HEADERS.length).setValues(rows);
    props.setProperty('INS_SEEDED', '1');
  } catch (err) {}
}

function objectsFromSheet_(sh, headers) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, headers.length).getValues();
  var out = [];
  for (var r = 0; r < values.length; r++) {
    var row = values[r];
    var o = {};
    var blank = true;
    for (var c = 0; c < headers.length; c++) {
      var v = row[c];
      if (v instanceof Date) v = v.toISOString();
      if (typeof v === 'string') v = v.trim();
      if (v !== '' && v !== null && v !== undefined) blank = false;
      o[headers[c]] = v;
    }
    if (blank) continue;
    o.__row = r + 2;
    out.push(o);
  }
  return out;
}

function yes_(v) {
  var s = String(v == null ? '' : v).trim().toLowerCase();
  return v === true || s === 'y' || s === 'true' || s === '1' || s === 'yes';
}

function policyOut_(p) {
  return {
    id: String(p.id == null ? '' : p.id),
    identifier: String(p.identifier == null ? '' : p.identifier),
    insurer: String(p.insurer == null ? '' : p.insurer),
    product: String(p.product == null ? '' : p.product),
    year: String(p.year == null ? '' : p.year),
    file_name: String(p.file_name == null ? '' : p.file_name),
    file_type: String(p.file_type == null ? '' : p.file_type),
    file_meta: String(p.file_meta == null ? '' : p.file_meta),
    clause_text: String(p.clause_text == null ? '' : p.clause_text),
    keywords: String(p.keywords == null ? '' : p.keywords),
    is_sample: yes_(p.is_sample),
    updated_at: String(p.updated_at == null ? '' : p.updated_at)
  };
}

function readPolicies_() {
  return objectsFromSheet_(policiesSheet_(), POLICIES_HEADERS).map(policyOut_).sort(function (a, b) {
    if (a.is_sample !== b.is_sample) return a.is_sample ? 1 : -1;
    return (Number(a.id) || 0) - (Number(b.id) || 0);
  });
}

function identMatch_(a, b) {
  var x = String(a == null ? '' : a).toLowerCase().replace(/\s+/g, '');
  var y = String(b == null ? '' : b).toLowerCase().replace(/\s+/g, '');
  if (!x || !y) return false;
  return x.indexOf(y) >= 0 || y.indexOf(x) >= 0;
}

/** 공개 약관: identifier 토큰과 매칭되는 약관 + 공통(식별자 없음)·예시 샘플 약관 */
function publicPolicies_(identifierRaw) {
  var all = readPolicies_();
  var tokens = String(identifierRaw == null ? '' : identifierRaw).split(/[,\n]/).map(function (t) { return t.trim(); }).filter(function (t) { return t !== ''; });
  var general = all.filter(function (p) { return !p.identifier; });
  if (!tokens.length) return general;
  var specific = all.filter(function (p) {
    if (!p.identifier) return false;
    for (var i = 0; i < tokens.length; i++) {
      if (identMatch_(p.identifier, tokens[i])) return true;
    }
    return false;
  });
  return specific.length ? specific.concat(general) : general;
}

function caseOut_(o) {
  var answer = {};
  try { answer = o.answer_json ? JSON.parse(String(o.answer_json)) : {}; } catch (err) { answer = {}; }
  if (!answer || typeof answer !== 'object') answer = {};
  var insurers = [];
  try {
    var parsed = JSON.parse(String(o.insurers == null ? '[]' : o.insurers));
    if (Object.prototype.toString.call(parsed) === '[object Array]') insurers = parsed;
  } catch (err) {
    insurers = String(o.insurers == null ? '' : o.insurers).split(/[|,]/).map(function (x) { return x.trim(); }).filter(function (x) { return x !== ''; });
  }
  var poa = POA_STATUSES.indexOf(String(o.poa_status)) >= 0 ? String(o.poa_status) : '유효';
  var exp = String(o.poa_expires_at == null ? '' : o.poa_expires_at);
  if (poa === '유효' && exp) {
    var t = new Date(exp).getTime();
    if (isFinite(t) && t < new Date().getTime()) poa = '기간만료';
  }
  var status = CASE_STATUSES.indexOf(String(o.status)) >= 0 ? String(o.status) : '접수';
  return {
    id: String(o.id == null ? '' : o.id),
    created_at: String(o.created_at == null ? '' : o.created_at),
    name: String(o.name == null ? '' : o.name),
    birth6: String(o.birth6 == null ? '' : o.birth6),
    phone: String(o.phone == null ? '' : o.phone),
    insurers: insurers,
    reason: String(o.reason == null ? '' : o.reason),
    signature: String(o.signature == null ? '' : o.signature),
    poa_status: poa,
    poa_expires_at: exp,
    poa_used_at: String(o.poa_used_at == null ? '' : o.poa_used_at),
    status: status,
    answer: answer,
    updated_at: String(o.updated_at == null ? '' : o.updated_at)
  };
}

function publicCase_(c) {
  return {
    id: c.id,
    created_at: c.created_at,
    name: c.name,
    insurers: c.insurers,
    reason: c.reason,
    poa_status: c.poa_status,
    poa_expires_at: c.poa_expires_at,
    poa_used_at: c.poa_used_at,
    status: c.status,
    answer: c.answer,
    updated_at: c.updated_at
  };
}

function readCases_() {
  return objectsFromSheet_(casesSheet_(), CASES_HEADERS).map(caseOut_).sort(function (a, b) {
    return String(b.created_at).localeCompare(String(a.created_at));
  });
}

function findCaseRow_(code) {
  var want = String(code == null ? '' : code).trim().toUpperCase();
  if (!want) return null;
  var rows = objectsFromSheet_(casesSheet_(), CASES_HEADERS);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i].id).toUpperCase() === want) return { row: rows[i].__row, rec: caseOut_(rows[i]), raw: rows[i] };
  }
  return null;
}

function persistPoaStatus_(rowIndex, poaStatus) {
  var col = CASES_HEADERS.indexOf('poa_status') + 1;
  casesSheet_().getRange(rowIndex, col, 1, 1).setValue(poaStatus);
}

function persistCaseStatus_(rowIndex, status) {
  var col = CASES_HEADERS.indexOf('status') + 1;
  casesSheet_().getRange(rowIndex, col, 1, 1).setValue(status);
}

// ------------------------------------------------------------
//  GET
// ------------------------------------------------------------
function doGet(e) {
  try {
    var p = (e && e.parameter) ? e.parameter : {};
    var action = String(p.action || '').trim();

    if (action === 'ping') {
      var ps = policiesSheet_();
      var cs = casesSheet_();
      return json_({
        ok: true,
        service: 'insurance-claim-db',
        policiesCount: Math.max(0, ps.getLastRow() - 1),
        casesCount: Math.max(0, cs.getLastRow() - 1),
        time: new Date().toISOString()
      });
    }

    if (action === 'policies') {
      return json_({ ok: true, policies: publicPolicies_(p.identifier) });
    }

    if (action === 'case') {
      var found = findCaseRow_(p.code);
      if (!found) return json_({ ok: false, error: 'not_found' });
      var c = found.rec;
      if (c.poa_status !== String(found.raw.poa_status)) persistPoaStatus_(found.row, c.poa_status);
      return json_({ ok: true, case: publicCase_(c) });
    }

    if (action === 'all') {
      if (!pinOk_(p.pin)) return json_({ ok: false, error: 'unauthorized' });
      var cases = readCases_();
      // 읽으면서 기간 만료된 위임장은 시트에도 '기간만료'로 반영합니다.
      var rawRows = objectsFromSheet_(casesSheet_(), CASES_HEADERS);
      for (var i = 0; i < rawRows.length; i++) {
        var eff = caseOut_(rawRows[i]).poa_status;
        if (eff !== String(rawRows[i].poa_status)) persistPoaStatus_(rawRows[i].__row, eff);
      }
      return json_({ ok: true, policies: readPolicies_(), cases: cases });
    }

    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: 'server_error', message: String((err && err.message) || err) });
  }
}

// ------------------------------------------------------------
//  POST
// ------------------------------------------------------------
function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    locked = lock.tryLock(10000);
    if (!locked) return json_({ ok: false, error: 'busy' });

    var body = {};
    try {
      body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    } catch (err) {
      return json_({ ok: false, error: 'bad_json' });
    }
    if (!body || typeof body !== 'object') return json_({ ok: false, error: 'bad_json' });

    var action = String(body.action || '').trim();

    // 공개: 소비자 위임장 접수 · 위임 철회
    if (action === 'case_create') return json_(handleCaseCreate_(body));
    if (action === 'poa_revoke') return json_(handlePoaRevoke_(body));

    // 관리자 전용: PIN 필수
    if (action === 'policy_save' || action === 'policy_delete' || action === 'case_status' || action === 'case_answer' || action === 'case_complete' || action === 'case_delete') {
      if (!pinOk_(body.pin)) return json_({ ok: false, error: 'unauthorized' });
      if (action === 'policy_save') return json_(handlePolicySave_(body));
      if (action === 'policy_delete') return json_(handlePolicyDelete_(body));
      if (action === 'case_status') return json_(handleCaseStatus_(body));
      if (action === 'case_answer') return json_(handleCaseAnswer_(body));
      if (action === 'case_complete') return json_(handleCaseComplete_(body));
      if (action === 'case_delete') return json_(handleCaseDelete_(body));
    }

    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: 'server_error', message: String((err && err.message) || err) });
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (err) {} }
  }
}

// ------------------------------------------------------------
//  위임장 접수 (공개 · 1회 한정 · 14일 자동 만료)
// ------------------------------------------------------------
function nextCaseId_(d) {
  var stamp = Utilities.formatDate(d, TZ, 'yyyyMMdd');
  var prefix = 'INS-' + stamp + '-';
  var max = 0;
  var rows = objectsFromSheet_(casesSheet_(), CASES_HEADERS);
  for (var i = 0; i < rows.length; i++) {
    var cid = String(rows[i].id == null ? '' : rows[i].id);
    if (cid.indexOf(prefix) === 0) {
      var n = parseInt(cid.slice(prefix.length), 10);
      if (isFinite(n) && n > max) max = n;
    }
  }
  return prefix + ('0000' + (max + 1)).slice(-4);
}

function handleCaseCreate_(body) {
  var name = clean_(body.name, 30);
  if (name.length < 1) return { ok: false, error: 'invalid_name' };

  var birth6 = String(body.birth6 == null ? '' : body.birth6).replace(/\D/g, '');
  if (birth6.length !== 6) return { ok: false, error: 'invalid_birth6' };

  var phoneDigits = String(body.phone == null ? '' : body.phone).replace(/\D/g, '');
  if (phoneDigits.length < 9 || phoneDigits.length > 11) return { ok: false, error: 'invalid_phone' };

  var insurers = [];
  if (Object.prototype.toString.call(body.insurers) === '[object Array]') {
    for (var i = 0; i < body.insurers.length && insurers.length < 10; i++) {
      var ins = clean_(body.insurers[i], 30);
      if (ins) insurers.push(ins);
    }
  }
  if (!insurers.length) return { ok: false, error: 'invalid_insurers' };

  var reason = String(body.reason == null ? '' : body.reason).trim();
  if (REASONS.indexOf(reason) < 0) return { ok: false, error: 'invalid_reason' };

  if (body.consents !== true) return { ok: false, error: 'consent_required' };

  var sig = String(body.signature == null ? '' : body.signature);
  if (sig.indexOf('data:image/png;base64,') !== 0) return { ok: false, error: 'invalid_signature' };
  if (sig.length > MAX_SIGNATURE_CHARS) return { ok: false, error: 'signature_too_large' };

  var now = new Date();
  var expires = new Date(now.getTime() + POA_DAYS * 24 * 60 * 60 * 1000);

  var rec = {
    id: nextCaseId_(now),
    created_at: now.toISOString(),
    name: name,
    birth6: birth6,
    phone: formatPhone_(phoneDigits),
    insurers: JSON.stringify(insurers),
    reason: reason,
    signature: sig,
    poa_status: '유효',
    poa_expires_at: expires.toISOString(),
    poa_used_at: '',
    status: '접수',
    answer_json: '',
    updated_at: now.toISOString()
  };

  casesSheet_().appendRow(CASES_HEADERS.map(function (h) { return rec[h] == null ? '' : rec[h]; }));

  return { ok: true, case: publicCase_(caseOut_(rec)) };
}

function handlePoaRevoke_(body) {
  var found = findCaseRow_(body.code);
  if (!found) return { ok: false, error: 'not_found' };
  if (found.rec.poa_status !== '유효') return { ok: false, error: 'not_active', poa_status: found.rec.poa_status };
  persistPoaStatus_(found.row, '철회됨');
  var col = CASES_HEADERS.indexOf('updated_at') + 1;
  casesSheet_().getRange(found.row, col, 1, 1).setValue(new Date().toISOString());
  var c = caseOut_(found.raw);
  c.poa_status = '철회됨';
  return { ok: true, case: publicCase_(c) };
}

// ------------------------------------------------------------
//  약관 저장 / 삭제 (PIN 필수)
// ------------------------------------------------------------
function handlePolicySave_(body) {
  var p = body.policy || {};
  var sh = policiesSheet_();
  var rows = objectsFromSheet_(sh, POLICIES_HEADERS);
  var id = (p.id == null) ? '' : String(p.id).trim();

  var existing = null;
  var existingRow = -1;
  if (id !== '') {
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i].id) === id) { existing = policyOut_(rows[i]); existingRow = rows[i].__row; break; }
    }
  }

  var insurer = clean_(p.insurer == null ? (existing ? existing.insurer : '') : p.insurer, 40);
  if (!insurer) return { ok: false, error: 'invalid_insurer' };
  var product = clean_(p.product == null ? (existing ? existing.product : '') : p.product, 80);
  if (!product) return { ok: false, error: 'invalid_product' };
  var identifier = clean_(p.identifier == null ? (existing ? existing.identifier : '') : p.identifier, 80);
  var year = clean_(p.year == null ? (existing ? existing.year : '') : p.year, 10);
  var file_name = clean_(p.file_name == null ? (existing ? existing.file_name : '') : p.file_name, 120);
  var file_type = String(p.file_type == null ? (existing ? existing.file_type : '') : p.file_type).trim().toLowerCase();
  if (['txt', 'md', 'json', 'pdf', ''].indexOf(file_type) < 0) file_type = '';
  var file_meta = clean_(p.file_meta == null ? (existing ? existing.file_meta : '') : p.file_meta, 300);
  var clause_text = String(p.clause_text == null ? (existing ? existing.clause_text : '') : p.clause_text).trim();
  if (clause_text.length < 10) return { ok: false, error: 'clause_too_short' };
  if (clause_text.length > MAX_CLAUSE_CHARS) return { ok: false, error: 'clause_too_long', max: MAX_CLAUSE_CHARS };
  var keywords = String(p.keywords == null ? (existing ? existing.keywords : '') : p.keywords).replace(/\s*,\s*/g, ', ').replace(/\s+/g, ' ').trim().slice(0, 300);
  var is_sample = (p.is_sample == null) ? (existing ? existing.is_sample : false) : yes_(p.is_sample);

  var updated_at = new Date().toISOString();
  var rec;

  if (existing) {
    rec = {
      id: existing.id, identifier: identifier, insurer: insurer, product: product, year: year,
      file_name: file_name, file_type: file_type, file_meta: file_meta, clause_text: clause_text,
      keywords: keywords, is_sample: is_sample ? 'Y' : '', updated_at: updated_at
    };
    sh.getRange(existingRow, 1, 1, POLICIES_HEADERS.length).setValues([POLICIES_HEADERS.map(function (h) { return rec[h]; })]);
  } else {
    var maxId = 0;
    for (var j = 0; j < rows.length; j++) {
      var n = parseInt(String(rows[j].id), 10);
      if (isFinite(n) && n > maxId) maxId = n;
    }
    rec = {
      id: String(maxId + 1), identifier: identifier, insurer: insurer, product: product, year: year,
      file_name: file_name, file_type: file_type, file_meta: file_meta, clause_text: clause_text,
      keywords: keywords, is_sample: is_sample ? 'Y' : '', updated_at: updated_at
    };
    sh.appendRow(POLICIES_HEADERS.map(function (h) { return rec[h]; }));
  }

  return { ok: true, policy: policyOut_(rec) };
}

function handlePolicyDelete_(body) {
  var id = String(body.id == null ? '' : body.id).trim();
  if (id === '') return { ok: false, error: 'missing_id' };
  var sh = policiesSheet_();
  var rows = objectsFromSheet_(sh, POLICIES_HEADERS);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i].id) === id) {
      sh.deleteRow(rows[i].__row);
      return { ok: true, id: id };
    }
  }
  return { ok: false, error: 'not_found' };
}

// ------------------------------------------------------------
//  가입자 접수 상태 · 맞춤 답변 (PIN 필수)
// ------------------------------------------------------------
function handleCaseStatus_(body) {
  var found = findCaseRow_(body.code);
  if (!found) return { ok: false, error: 'not_found' };
  var status = String(body.status == null ? '' : body.status).trim();
  if (CASE_STATUSES.indexOf(status) < 0) return { ok: false, error: 'invalid_status' };

  var nowIso = new Date().toISOString();
  persistCaseStatus_(found.row, status);

  var poa = found.rec.poa_status;
  var used = found.rec.poa_used_at;
  if (status === '1회 확인 완료' && poa === '유효') {
    poa = '만료됨(1회 사용 완료)';
    persistPoaStatus_(found.row, poa);
    used = used || nowIso;
    casesSheet_().getRange(found.row, CASES_HEADERS.indexOf('poa_used_at') + 1, 1, 1).setValue(used);
  }
  casesSheet_().getRange(found.row, CASES_HEADERS.indexOf('updated_at') + 1, 1, 1).setValue(nowIso);

  var c = found.rec;
  c.status = status; c.poa_status = poa; c.poa_used_at = used; c.updated_at = nowIso;
  return { ok: true, case: c };
}

function handleCaseComplete_(body) {
  var found = findCaseRow_(body.code);
  if (!found) return { ok: false, error: 'not_found' };
  var nowIso = new Date().toISOString();
  var poa = found.rec.poa_status;
  var used = found.rec.poa_used_at;
  if (poa === '유효') {
    poa = '만료됨(1회 사용 완료)';
    persistPoaStatus_(found.row, poa);
    used = used || nowIso;
    casesSheet_().getRange(found.row, CASES_HEADERS.indexOf('poa_used_at') + 1, 1, 1).setValue(used);
  }
  persistCaseStatus_(found.row, '1회 확인 완료');
  casesSheet_().getRange(found.row, CASES_HEADERS.indexOf('updated_at') + 1, 1, 1).setValue(nowIso);
  var c = found.rec;
  c.status = '1회 확인 완료'; c.poa_status = poa; c.poa_used_at = used; c.updated_at = nowIso;
  return { ok: true, case: c };
}

function sanitizeAnswer_(ans) {
  ans = (ans && typeof ans === 'object') ? ans : {};
  var items = [];
  if (Object.prototype.toString.call(ans.items) === '[object Array]') {
    for (var i = 0; i < ans.items.length && items.length < 20; i++) {
      var it = ans.items[i] || {};
      var nm = clean_(it.name, 80);
      if (!nm) continue;
      var amt = Number(it.amount);
      if (!isFinite(amt) || amt < 0) amt = 0;
      items.push({ name: nm, amount: Math.round(amt), note: clean_(it.note, 120) });
    }
  }
  return {
    items: items,
    expected: clean_(ans.expected, 2000),
    docs: clean_(ans.docs, 2000),
    exclusions: clean_(ans.exclusions, 2000),
    memo: clean_(ans.memo, 2000),
    updated_at: new Date().toISOString()
  };
}

function handleCaseAnswer_(body) {
  var found = findCaseRow_(body.code);
  if (!found) return { ok: false, error: 'not_found' };
  var answer = sanitizeAnswer_(body.answer);
  var jsonStr = JSON.stringify(answer);
  if (jsonStr.length > MAX_ANSWER_JSON_CHARS) return { ok: false, error: 'answer_too_long', max: MAX_ANSWER_JSON_CHARS };

  var nowIso = new Date().toISOString();
  casesSheet_().getRange(found.row, CASES_HEADERS.indexOf('answer_json') + 1, 1, 1).setValue(jsonStr);
  casesSheet_().getRange(found.row, CASES_HEADERS.indexOf('updated_at') + 1, 1, 1).setValue(nowIso);

  var c = found.rec;
  c.answer = answer; c.updated_at = nowIso;
  return { ok: true, case: c };
}

function handleCaseDelete_(body) {
  var found = findCaseRow_(body.code);
  if (!found) return { ok: false, error: 'not_found' };
  casesSheet_().deleteRow(found.row);
  return { ok: true, code: String(body.code) };
}
