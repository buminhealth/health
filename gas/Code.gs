// ════════════════════════════════════════════════════════════════
// 부민병원 MSDS 통합시스템 - GAS Code.gs v2 (1단계: 서버 인증 + 비공개 저장소)
//
// 변경 요약 (v1 → v2)
//  · 부서 PIN / 관리자 비밀번호 로그인 → 서버 서명 토큰(12시간) 발급
//  · 직원목록(emp)·기록 저장/조회·설정 변경은 토큰 필수, 부서 토큰은 자기 부서만
//  · GitHub 저장소 대체: 구글 드라이브 비공개 폴더에 같은 경로 구조로 저장
//    (HTML은 GitHub API 형식 그대로 호출 → 화면 쪽 프록시가 이 서버로 전달)
//  · 버그 수정: 날짜 하루 당김(UTC), 동시 제출 순번 꼬임(LockService), 수식 주입
//  · deleteRecords 구현 (앱에서 삭제한 기록을 시트에서도 삭제)
//
// 최초 설정: 시트 새로고침 → 상단 메뉴 [보건관리 시스템] → [① 초기 설정]
// ════════════════════════════════════════════════════════════════

const SS = SpreadsheetApp.getActiveSpreadsheet();
const SERVER_VERSION = 'v21.107 (2026-12-28)';   // 관리자 화면에 표시 — 배포된 서버가 최신인지 확인용
const PROPS = PropertiesService.getScriptProperties();
const TZ = 'Asia/Seoul';

const TOKEN_TTL_MS = 12 * 60 * 60 * 1000;   // 로그인 유지 12시간
const LOCK_MAX_FAILS = 5;                    // PIN/비밀번호 5회 오류 시
const LOCK_SECONDS = 15 * 60;                // 15분 잠금
const INLINE_LIMIT = 1024 * 1024;            // 1MB 초과 파일은 분할 다운로드 (GitHub API와 동일 기준)
const CHUNK_CHARS = 4 * 1024 * 1024;         // 분할 단위 (base64 문자 수, 4의 배수)
const AUTH_SHEET = '부서인증';

// 부서 토큰이 쓸 수 있는 기록 파일 (key: 경로, value: 배열 위치)
const RECORD_FILES = {
  'records/edu_records.json':  'array',
  'records/ppe_records.json':  'records',
  'records/chem_records.json': 'array',
};
// 부서 토큰이 파일을 올리고 받을 수 있는 폴더
const DEPT_FILE_PREFIXES = ['교육일지/', '보호구/', '화학물질/', 'records/chem_msds/'];

// ════════════════════════════════════════════════════════════════
// 시트 메뉴 (최초 설정 · 관리자 비밀번호)
// ════════════════════════════════════════════════════════════════
function onOpen() {
  SpreadsheetApp.getUi().createMenu('보건관리 시스템')
    .addItem('① 초기 설정', 'setupSystem')
    .addItem('② 관리자 비밀번호 변경', 'changeAdminPassword')
    .addItem('③ 모든 로그인 강제 해제', 'revokeAllSessions')
    .addSeparator()
    .addItem('④ 인사 사이트(Firebase) 연결·자동 로그인 설정', 'saveHrCredentials')
    .addItem('④-1 인사 사이트 자동 로그인 정보 삭제', 'clearHrCredentials')
    .addItem('⑤ 매일 아침 자동 확인 켜기', 'enableDailyCheck')
    .addItem('⑤-1 매일 아침 자동 확인 끄기', 'disableDailyCheck')
    .addSeparator()
    .addItem('⑥ AI(Gemini) 키 저장', 'saveGeminiKey')
    .addItem('⑦ 안전보건공단 API 인증키 저장', 'saveKoshaKey')
    .addSeparator()
    .addItem('⑧ 월별 백업 지금 실행', 'monthlyBackup')
    .addItem('⑨ 계정 이전: 옛 계정 데이터를 이 계정 드라이브로 옮기기', 'migrateData')
    .addToUi();
}

function setupSystem() {
  const ui = SpreadsheetApp.getUi();
  if (!PROPS.getProperty('TOKEN_SECRET')) {
    PROPS.setProperty('TOKEN_SECRET', Utilities.getUuid() + Utilities.getUuid());
  }
  if (!PROPS.getProperty('DATA_ROOT_ID')) {
    const folder = DriveApp.createFolder('부민보건관리_데이터 (비공개)');
    PROPS.setProperty('DATA_ROOT_ID', folder.getId());
  }
  let sheet = SS.getSheetByName(AUTH_SHEET);
  if (!sheet) {
    sheet = SS.insertSheet(AUTH_SHEET);
    sheet.appendRow(['부서', 'PIN', '담당자', '사용(Y/N)', '부서장 이메일', '비고']);   // 이메일: 신규입사 알림(5단계)용
    sheet.getRange('B:B').setNumberFormat('@');   // PIN 앞자리 0 유지
    sheet.setFrozenRows(1);
    const depts = getEmployeeDepts_();
    depts.forEach(d => sheet.appendRow([d, '', '', 'N', '', 'PIN 입력 후 사용을 Y로 변경']));
  }
  deptMapSheet_();
  if (!PROPS.getProperty('ADMIN_PW_HASH')) changeAdminPassword();
  // 신규입사 알림 기본값 (관리자설정 시트에서 수정 가능)
  const cfg = getAdminCfg().data || {};
  if (!cfg['앱주소']) setAdminCfg({ key: '앱주소', value: 'https://buminhealth.github.io/health/' + encodeURI('부민병원_MSDS_통합시스템_v5 - 2026-04-17T095042.287.html') });
  if (!cfg['보건관리자이메일']) setAdminCfg({ key: '보건관리자이메일', value: 'clover8477@bumin.co.kr' });
  if (!cfg['신규입사기준일수']) setAdminCfg({ key: '신규입사기준일수', value: '7' });
  if (!cfg['재알림간격일']) setAdminCfg({ key: '재알림간격일', value: '3' });
  const root = DriveApp.getFolderById(PROPS.getProperty('DATA_ROOT_ID'));
  ui.alert('초기 설정 완료',
    '1) [' + AUTH_SHEET + '] 시트에 부서별 PIN(4~6자리)을 넣고 사용을 Y로 바꾸세요.\n' +
    '   부서 이름은 직원목록 시트의 부서 이름과 같아야 합니다.\n' +
    '2) 기존 GitHub 자료(records, 교육일지, 보호구, 화학물질 폴더)를 아래 드라이브 폴더에 그대로 올리세요.\n' +
    '   ' + root.getUrl() + '\n' +
    '3) 배포 → 배포 관리 → 새 버전으로 웹 앱을 다시 배포하세요.', ui.ButtonSet.OK);
}

function changeAdminPassword() {
  const ui = SpreadsheetApp.getUi();
  const r1 = ui.prompt('관리자 비밀번호 설정', '새 관리자 비밀번호 (8자 이상)', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const pw = r1.getResponseText().trim();
  if (pw.length < 8) { ui.alert('8자 이상이어야 합니다.'); return; }
  const r2 = ui.prompt('관리자 비밀번호 확인', '한 번 더 입력하세요', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK || r2.getResponseText().trim() !== pw) {
    ui.alert('두 입력이 일치하지 않습니다.'); return;
  }
  const salt = Utilities.getUuid();
  PROPS.setProperty('ADMIN_PW_SALT', salt);
  PROPS.setProperty('ADMIN_PW_HASH', sha256Hex_(salt + pw));
  ui.alert('관리자 비밀번호가 변경되었습니다. 기존 관리자 로그인은 모두 해제됩니다.');
}

// 권한 다시 승인: Apps Script 편집기 위쪽에서 이 함수(authorizeAll)를 고르고 ▶ 실행
// (드라이브·메일·외부 사이트(Firebase) 접속·자동 실행 권한을 한 번에 요청)
function authorizeAll() {
  SS.getName();
  DriveApp.getRootFolder();
  MailApp.getRemainingDailyQuota();
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  ScriptApp.getProjectTriggers();
  Logger.log('실행 계정: ' + meEmail_());
  Logger.log('권한 승인 완료 — 시트 메뉴 ④를 다시 실행하세요');
}

function revokeAllSessions() {
  PROPS.setProperty('TOKEN_SECRET', Utilities.getUuid() + Utilities.getUuid());
  SpreadsheetApp.getUi().alert('모든 기기의 로그인이 해제되었습니다.');
}

// ════════════════════════════════════════════════════════════════
// 진입점
// ════════════════════════════════════════════════════════════════

// GET (JSONP) — 기존 HTML 호출 호환. 보호 대상은 t=토큰 필요
function doGet(e) {
  DEPT_ALIAS_CACHE = null;
  const p = e.parameter || {};
  const cb = /^[A-Za-z0-9_$.]+$/.test(p.callback || '') ? p.callback : 'callback';
  let result;
  try {
    const s = verifyToken_(p.t);
    switch (p.action) {
      // 공개 (개인정보 없음)
      case 'chems':    result = getChemicals();   break;
      case 'edutpl':   result = getEduTemplate(); break;
      case 'ppeItems': result = getPpeItems();    break;
      // 로그인 필요
      case 'emp':        result = requireLogin_(s) || getEmployees(s);  break;
      case 'record':     result = requireLogin_(s) || saveRecord(p, s); break;
      case 'records':    result = requireLogin_(s) || getRecords(p, s); break;
      case 'allRecords': result = requireLogin_(s) || getAllRecords(p, s); break;
      case 'adminCfg':
        result = requireLogin_(s) ||
          (p.method === 'set' ? (requireAdmin_(s) || setAdminCfg(p)) : getAdminCfg());
        break;
      case 'deleteRecords': result = requireAdmin_(s) || deleteSheetRecords(p); break;
      default: result = { success: false, error: 'unknown action: ' + p.action };
    }
  } catch (err) {
    result = { success: false, error: String(err && err.message || err) };
  }
  return ContentService
    .createTextOutput(cb + '(' + JSON.stringify(result) + ')')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

// POST (JSON) — 로그인 · 파일 저장소
function doPost(e) {
  DEPT_ALIAS_CACHE = null;
  let result;
  try {
    const req = JSON.parse((e.postData && e.postData.contents) || '{}');
    const s = verifyToken_(req.t);
    switch (req.op) {
      case 'depts':     result = { success: true, data: listActiveDepts_() }; break;
      case 'login':     result = login_(req); break;
      case 'whoami':    result = s ? { success: true, role: s.role, dept: s.dept || '', exp: s.exp, serverVersion: SERVER_VERSION }
                                   : { success: false, status: 401, error: '로그인 필요' }; break;
      case 'edu.verify': result = requireLogin_(s) || eduVerify_(req, s); break;   // v21.87 일지 제출 뒤 서버에 정말 들어갔는지 확인
      case 'fs.get':    result = requireLogin_(s) || fsGet_(req, s); break;
      case 'fs.put':    result = requireLogin_(s) || fsPut_(req, s); break;
      case 'fs.trash':  result = requireAdmin_(s) || fsTrash_(req); break;
      case 'fs.folder': result = requireAdmin_(s) || fsFolder_(req); break;   // v21.22 일지를 못 찾을 때 드라이브 폴더 바로 열기
      case 'dash.today':    result = requireAdmin_(s) || dashToday_(); break;          // v21.25 대시보드 '오늘 할 일'
      case 'search.person': result = requireAdmin_(s) || searchPerson_(req); break;    // v21.25 직원 · 일지 통합 검색 (퇴사자 포함)
      case 'report.annual': result = requireAdmin_(s) || annualReport_(req); break;    // v21.25 연간 보건관리 보고서 (엑셀 + PDF)
      case 'ppe.repair': result = requireAdmin_(s) || ppeRepair_(); break;   // v21.31 시트에만 있는 보호구 기록 → 기록 파일로 복구
      case 'report.monthly': case 'report.period': result = requireAdmin_(s) || monthlyReport_(req); break;  // v21.27 월 보고서 · v21.28 기간(from ~ to)
      case 'rec.has':   result = requireLogin_(s) || recHas_(req, s); break;
      case 'rec.withdraw': result = requireLogin_(s) || recWithdraw_(req, s); break;   // v21.66 부서: 결재 전 기록을 고쳐 다시 낼 때 예전 제출 거두기
      case 'backup.status': case 'backup.run': case 'backup.schedule':
                        result = requireAdmin_(s) || backupOp_(req); break;
      case 'storage.status': result = requireAdmin_(s) || storageStatus_(); break;   // v21.105 드라이브 용량 · 정리 기록
      case 'mig.status': case 'mig.start': case 'mig.resume':
                        result = requireAdmin_(s) || migOp_(req); break;   // v21.104 계정 이전 (옛 주인 드라이브 → 새 주인 드라이브)
      case 'emp.status': case 'emp.sync': case 'emp.merge': case 'hr.fetch': case 'emp.review': case 'emp.purgePreview': case 'emp.purge':
      case 'nh.list': case 'nh.answer': case 'nh.resend': case 'nh.run': case 'nh.detect': case 'nh.add': case 'nh.delete': case 'nh.restore':
                        result = staffOp_(req, s); break;
      case 'chem.readMsds': result = chemReadMsds_(req, s); break;   // v21.19 부서: 보고서에 올린 MSDS로 칸 채우기
      case 'chem.audit': case 'chem.seedLaw': case 'chem.apply': case 'chem.lawImport': case 'chem.lawFetch': case 'chem.lawCycle': case 'law.status': case 'law.setOc': case 'chem.specialFix': case 'chem.specialCheck':
                        result = chemOp_(req, s); break;
      case 'ai.status': case 'ai.setKey': case 'ai.list': case 'ai.analyze': case 'ai.judge': case 'ai.apply': case 'ai.products': case 'ai.compare':
                        result = aiOp_(req, s); break;
      case 'chemra.list': case 'chemra.save': case 'chemra.delete': case 'chemra.read': case 'chemra.compFill': case 'chemra.annualSave': case 'chemra.annualList': case 'chemra.annualGet': case 'chemra.cfg': case 'chemra.setCfg': case 'chemra.measSave': case 'chemra.measDelete':
                        result = chemraOp_(req, s); break;   // v21.40 화학물질 위험성평가 (KRAS)
      case 'pdf.big':  result = requireAdmin_(s) || pdfBig_(req); break;
      case 'ra.meta': case 'ra.analyze': case 'ra.submit': case 'ra.mine': case 'ra.photo': case 'ra.list': case 'ra.update': case 'ra.delete':
                        result = raOp_(req, s); break;
      case 'guide.get': case 'guide.lite': case 'guide.auto': case 'guide.extract': case 'guide.batch': case 'guide.save': case 'guide.delete':
                        result = guideOp_(req, s); break;
      case 'ledger.list': case 'ledger.start': case 'ledger.import': case 'ledger.approve': case 'ledger.reject': case 'ledger.skip':
      case 'ledger.add': case 'ledger.edit': case 'ledger.delete': case 'ledger.mine': case 'ledger.readFile': case 'ledger.info': case 'ledger.editReport': case 'ledger.report':
                        result = clLedgerOp_(req, s); break;
      case 'help.ask': case 'help.meta': case 'help.lawRefresh': case 'help.faqList': case 'help.faqSave': case 'kosha.status': case 'kosha.setKey': case 'kosha.saveApis': case 'kosha.test':
                        result = helpOp_(req, s); break;
      case 'edu.dupes': case 'edu.dedupe': case 'edu.status': case 'edu.exclude': case 'edu.history': case 'edu.askMail': case 'edu.newChem':
      case 'edu.rules': case 'edu.saveRules': case 'dept.saveMap': case 'edu.manual': case 'edu.unit': case 'edu.manualDelete': case 'edu.moveOk': case 'edu.fixNo': case 'edu.newChemTarget':
                        result = eduOp_(req, s); break;
      default:          result = { success: false, error: 'unknown op: ' + req.op };
    }
  } catch (err) {
    const msg = String(err && err.message || err);
    result = { success: false, status: 500, error: msg };
    if (STORAGE_FULL_RE.test(msg)) { result.error = '구글 드라이브 저장 공간이 가득 차서 저장하지 못했습니다 — 관리자 화면 설정 → 드라이브 용량을 확인하세요 (' + msg + ')'; result.storageFull = true; }
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ════════════════════════════════════════════════════════════════
// 인증
// ════════════════════════════════════════════════════════════════
function requireLogin_(s) {
  return s ? null : { success: false, status: 401, error: '로그인 필요' };
}
function requireAdmin_(s) {
  if (!s) return { success: false, status: 401, error: '로그인 필요' };
  return s.role === 'admin' ? null : { success: false, status: 403, error: '관리자 권한 필요' };
}

function login_(req) {
  const kind = req.kind === 'admin' ? 'admin' : 'dept';
  const dept = String(req.dept || '').trim();
  const lockKey = 'fail_' + (kind === 'admin' ? 'admin' : sha256Hex_(dept).slice(0, 16));
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get(lockKey) || '0', 10);
  if (fails >= LOCK_MAX_FAILS) {
    return { success: false, status: 423, error: '오류 ' + LOCK_MAX_FAILS + '회로 15분간 잠겼습니다. 잠시 후 다시 시도하세요.' };
  }

  let ok = false, payload = null;
  if (kind === 'admin') {
    const salt = PROPS.getProperty('ADMIN_PW_SALT') || '';
    const hash = PROPS.getProperty('ADMIN_PW_HASH') || '';
    ok = !!hash && sha256Hex_(salt + String(req.password || '')) === hash;
    if (ok) payload = { role: 'admin', v: hash.slice(0, 12) };
  } else {
    const row = findDeptAuth_(dept);
    ok = !!row && row.pin !== '' && row.pin === String(req.pin || '').trim();
    if (ok) payload = { role: 'dept', dept: row.dept, v: sha256Hex_(row.pin).slice(0, 12) };
  }

  if (!ok) {
    cache.put(lockKey, String(fails + 1), LOCK_SECONDS);
    const remain = LOCK_MAX_FAILS - fails - 1;
    return { success: false, status: 401,
      error: remain > 0 ? '부서 또는 PIN/비밀번호가 올바르지 않습니다 (남은 시도 ' + remain + '회)'
                        : '오류 ' + LOCK_MAX_FAILS + '회로 15분간 잠겼습니다.' };
  }
  cache.remove(lockKey);
  payload.exp = Date.now() + TOKEN_TTL_MS;
  return { success: true, token: signToken_(payload), role: payload.role, dept: payload.dept || '', exp: payload.exp,
           head: payload.role === 'dept' ? deptHead_(payload.dept) : '' };
}

function signToken_(payload) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(payload), Utilities.Charset.UTF_8);
  const sig = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(body, PROPS.getProperty('TOKEN_SECRET')));
  return body + '.' + sig;
}

// 토큰 검증: 서명·만료 + PIN/비밀번호가 바뀌었으면 무효
function verifyToken_(t) {
  if (!t || typeof t !== 'string' || t.indexOf('.') < 0) return null;
  const secret = PROPS.getProperty('TOKEN_SECRET');
  if (!secret) return null;
  const parts = t.split('.');
  const expected = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (expected !== parts[1]) return null;
  let s;
  try { s = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8')); }
  catch (_) { return null; }
  if (!s.exp || s.exp < Date.now()) return null;
  if (s.role === 'admin') {
    return (PROPS.getProperty('ADMIN_PW_HASH') || '').slice(0, 12) === s.v ? s : null;
  }
  if (s.role === 'dept') {
    const row = findDeptAuth_(s.dept);
    return row && row.pin !== '' && sha256Hex_(row.pin).slice(0, 12) === s.v ? s : null;
  }
  return null;
}

// ════════════════════════════════════════════════════════════════
// 부서 이름 맞추기
//  · 띄어쓰기·전각 괄호 차이는 같은 부서로 봄 (예: "61 병동" = "61병동")
//  · 인사 사이트 이름이 앱 이름과 다르면 '부서매핑' 시트에 한 번 적어 두면 동기화 때 앱 이름으로 저장
//  · chemicals 시트의 '병동'은 앱 화면과 같은 세부 병동 목록에 적용
// ════════════════════════════════════════════════════════════════
const DEPT_MAP_SHEET = '부서매핑';
const WARDS = ['51병동','61병동','71병동','6병동','7병동','8병동','9병동','응급실','중환자실'];   // HTML의 WARD_EXPAND와 같게 유지 · v21.34 인공신장실 뺌 (뉴젠자임폼 안 씀 · chemicals 시트에도 없음)

function normDept_(v) {
  return String(v == null ? '' : v).replace(/\s+/g, '').replace(/（/g, '(').replace(/）/g, ')');
}
function sameDept_(a, b) { return normDept_(a) !== '' && normDept_(a) === normDept_(b); }

function deptMapSheet_() {
  let sh = SS.getSheetByName(DEPT_MAP_SHEET);
  if (!sh) {
    sh = SS.insertSheet(DEPT_MAP_SHEET);
    sh.appendRow(['인사 사이트 부서명', '앱 부서명', '비고']);
    sh.setFrozenRows(1);
  }
  return sh;
}
// { 정규화된 인사 부서명: 앱 부서명('' = 그대로 사용) }
function readDeptMap_() {
  const sh = SS.getSheetByName(DEPT_MAP_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(r => {
    const raw = normDept_(r[0]);
    if (raw) map[raw] = String(r[1] || '').trim();
  });
  return map;
}
// v20.1: 직원목록에 남아 있는 인사 사이트 부서명도 부서매핑대로 앱 부서명으로 봄
//  (동기화 때만 바꾸면 매핑을 나중에 적은 경우 기존 직원은 그대로라 교육 대상 · 부서 로그인 명단에서 빠짐)
let DEPT_ALIAS_CACHE = null;   // 요청마다 doGet/doPost 시작 때 비움
function deptAlias_(d) {
  if (!DEPT_ALIAS_CACHE) DEPT_ALIAS_CACHE = readDeptMap_();
  const v = DEPT_ALIAS_CACHE[normDept_(d)];
  return v ? v : d;
}
// 앱에서 쓰는 부서 이름들 (부서인증 + chemicals + 세부 병동)
function knownAppDepts_() {
  const set = {};
  readAuthRows_().forEach(r => { set[normDept_(r.dept)] = r.dept; });
  (getChemicals().data || []).forEach(c => (c.departments || []).forEach(d => { if (d !== '병동') set[normDept_(d)] = d; }));
  WARDS.forEach(d => { set[normDept_(d)] = d; });
  return set;
}

function readAuthRows_() {
  const sheet = SS.getSheetByName(AUTH_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getDisplayValues()
    .map(r => ({ dept: String(r[0]).trim(), pin: String(r[1]).trim(), active: /^(Y|예|사용|O)$/i.test(String(r[3]).trim()) }))
    .filter(r => r.dept);
}
function findDeptAuth_(dept) {
  return readAuthRows_().find(r => r.active && sameDept_(r.dept, dept)) || null;
}
function listActiveDepts_() {
  return readAuthRows_().filter(r => r.active && r.pin).map(r => r.dept);
}

function sha256Hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)
    .map(b => ((b & 0xff) + 0x100).toString(16).slice(1)).join('');
}
function sha1HexBytes_(bytes) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_1, bytes)
    .map(b => ((b & 0xff) + 0x100).toString(16).slice(1)).join('');
}

// ════════════════════════════════════════════════════════════════
// 파일 저장소 (GitHub contents API 형식 호환, 구글 드라이브 비공개 폴더)
// ════════════════════════════════════════════════════════════════
function normPath_(p) {
  const path = String(p || '').replace(/^\/+|\/+$/g, '');
  if (!path || path.split('/').some(seg => seg === '' || seg === '.' || seg === '..')) throw new Error('잘못된 경로: ' + p);
  return path;
}
/* v21.22 관리자 '드라이브 폴더 열기' — 경로 폴더가 없으면 있는 데까지 거슬러 올라가 그 폴더 주소 (데이터 폴더 안만) */
function fsFolder_(req) {
  let segs = [];
  try { segs = req.path ? normPath_(req.path).split('/') : []; } catch (e) { return { success: false, error: e.message }; }
  for (let n = segs.length; n >= 0; n--) {
    const f = getFolder_(segs.slice(0, n), false);
    if (f) return { success: true, url: f.getUrl(), path: segs.slice(0, n).join('/'), exact: n === segs.length };
  }
  return { success: false, error: '데이터 폴더를 찾지 못했습니다' };
}
function rootFolder_() {
  const id = PROPS.getProperty('DATA_ROOT_ID');
  if (!id) throw new Error('초기 설정이 필요합니다 (시트 메뉴 → 보건관리 시스템 → 초기 설정)');
  return DriveApp.getFolderById(id);
}
function getFolder_(segments, create) {
  const cache = CacheService.getScriptCache();
  let folder = rootFolder_();
  let key = String(folder.getId()).slice(-10);   // v21.104 데이터 폴더가 바뀌면(계정 이전) 예전 폴더 기억을 쓰지 않음
  for (const seg of segments) {
    key += '/' + seg;
    const cached = cache.get('fid' + key);
    if (cached) {
      try { folder = DriveApp.getFolderById(cached); continue; } catch (_) { cache.remove('fid' + key); }
    }
    const it = folder.getFoldersByName(seg);
    if (it.hasNext()) folder = it.next();
    else if (create) folder = folder.createFolder(seg);
    else return null;
    cache.put('fid' + key, folder.getId(), 21600);
  }
  return folder;
}
// 같은 이름 폴더가 여러 개여도(드라이브에 폴더를 두 번 올린 경우) 모두 찾음
function getFolders_(segments) {
  let level = [rootFolder_()];
  for (const seg of segments) {
    const next = [];
    level.forEach(f => { const it = f.getFoldersByName(seg); while (it.hasNext()) next.push(it.next()); });
    if (!next.length) return [];
    level = next;
  }
  return level;
}
function getFile_(path) {
  const segs = path.split('/');
  let newest = null;
  getFolders_(segs.slice(0, -1)).forEach(folder => {
    const it = folder.getFilesByName(segs[segs.length - 1]);
    while (it.hasNext()) {
      const f = it.next();
      if (!newest || f.getLastUpdated() > newest.getLastUpdated()) newest = f;
    }
  });
  return newest;
}
function fileMeta_(file) {
  let m = {};
  try { m = JSON.parse(file.getDescription() || '{}'); } catch (_) {}
  if (!m.sha) {   // 드라이브에 직접 올린 기존 파일: 최초 1회 계산 후 저장
    m.sha = sha1HexBytes_(file.getBlob().getBytes());
    try { file.setDescription(JSON.stringify(m)); } catch (_) {}
  }
  return m;
}
function writeFile_(path, bytes, mime, dept) {
  const segs = path.split('/');
  const folder = getFolder_(segs.slice(0, -1), true);
  const name = segs[segs.length - 1];
  const blob = Utilities.newBlob(bytes, mime, name);
  const sha = sha1HexBytes_(bytes);
  migGuard_();
  const old = getFile_(path);
  let file;
  if (old) {
    const prevMeta = fileMeta_(old);
    dept = prevMeta.dept || dept;
    // v21.104 기록(JSON) 파일은 같은 파일 내용만 바꿈 → 저장할 때마다 휴지통에 통째 사본이 쌓이지 않음 (setContent 10MB 제한 · 내 소유 파일만)
    if (/json|text/.test(mime) && bytes.length < 9000000 && ownerOf_(old) === meEmail_()) {
      try { old.setContent(Utilities.newBlob(bytes).getDataAsString('UTF-8')); file = old; } catch (_) { file = null; }
    }
    if (!file) {
      file = folder.createFile(blob);
      try { old.setTrashed(true); } catch (_) { try { old.setName(name + '.옛본'); } catch (__) {} }   // 남의 파일은 휴지통으로 못 보냄
    }
  } else {
    file = folder.createFile(blob);
  }
  file.setDescription(JSON.stringify({ sha: sha, dept: dept || '' }));
  return { sha: sha, size: bytes.length };
}
function mimeOf_(path) {
  const ext = (path.split('.').pop() || '').toLowerCase();
  return { pdf: 'application/pdf', json: 'application/json', png: 'image/png', jpg: 'image/jpeg',
           jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp' }[ext] || 'application/octet-stream';
}

// 부서 토큰이 이 파일에 접근할 수 있는지 (파일 소유 부서 또는 파일명에 부서명)
function deptCanAccessFile_(s, path, meta) {
  if (!DEPT_FILE_PREFIXES.some(pre => path.indexOf(pre) === 0)) return false;
  if (meta && meta.dept) return meta.dept === s.dept;
  const name = path.split('/').pop();
  return name.indexOf('-' + s.dept + '-') >= 0 || name.indexOf('_' + s.dept + '_') >= 0;
}

function fsGet_(req, s) {
  const path = normPath_(req.path);
  const isAdmin = s.role === 'admin';

  // 폴더 목록
  const folders = getFolders_(path.split('/'));
  if (folders.length) {
    if (!isAdmin && !DEPT_FILE_PREFIXES.some(pre => (path + '/').indexOf(pre) === 0)) {
      return { success: false, status: 403, error: '권한 없음' };
    }
    const entries = [];
    const seenNames = {};
    folders.forEach(folder => {
      const fit = folder.getFiles();
      while (fit.hasNext()) {
        const f = fit.next();
        if (seenNames['f:' + f.getName()]) continue;
        let meta = {};
        try { meta = JSON.parse(f.getDescription() || '{}'); } catch (_) {}
        const p = path + '/' + f.getName();
        if (!isAdmin && !deptCanAccessFile_(s, p, meta)) continue;
        seenNames['f:' + f.getName()] = true;
        entries.push({ type: 'file', name: f.getName(), path: p, sha: meta.sha || '', size: f.getSize() });
      }
      const dit = folder.getFolders();
      while (dit.hasNext()) {
        const d = dit.next();
        if (seenNames['d:' + d.getName()]) continue;
        seenNames['d:' + d.getName()] = true;
        entries.push({ type: 'dir', name: d.getName(), path: path + '/' + d.getName(), sha: '', size: 0 });
      }
    });
    return { success: true, status: 200, type: 'dir', entries: entries };
  }

  // 기록 파일 (부서는 자기 부서 기록만)
  if (RECORD_FILES[path] || path === 'records/admin_cfg.json' || path === 'records/audit_log.json' || path === 'records/settings.json') {
    const file = getFile_(path);
    if (!file) return { success: false, status: 404, error: 'Not Found' };
    const text = file.getBlob().getDataAsString('UTF-8');
    if (isAdmin) {
      return jsonFileResult_(path, text, fileMeta_(file).sha);
    }
    const view = deptView_(path, JSON.parse(text), s);
    if (view === undefined) return { success: false, status: 403, error: '권한 없음' };
    const viewText = JSON.stringify(view);
    return jsonFileResult_(path, viewText, sha256Hex_(viewText).slice(0, 40));
  }

  // 일반 파일 (PDF·이미지)
  const file = getFile_(path);
  if (!file) return { success: false, status: 404, error: 'Not Found' };
  const meta = fileMeta_(file);
  if (!isAdmin && !deptCanAccessFile_(s, path, meta)) return { success: false, status: 403, error: '권한 없음' };
  const size = file.getSize();
  const out = { success: true, status: 200, type: 'file', path: path, name: file.getName(), sha: meta.sha,
                size: size, mime: file.getMimeType() || mimeOf_(path), encoding: 'base64' };
  const wantChunk = req.offset !== undefined && req.offset !== null;
  if (!wantChunk && size > INLINE_LIMIT) { out.content = ''; out.chunked = true; return out; }
  const b64 = Utilities.base64Encode(file.getBlob().getBytes());
  const offset = wantChunk ? Math.max(0, parseInt(req.offset, 10) || 0) : 0;
  out.content = wantChunk ? b64.substr(offset, CHUNK_CHARS) : b64;
  out.offset = offset;
  out.totalChars = b64.length;
  return out;
}

function jsonFileResult_(path, text, sha) {
  return { success: true, status: 200, type: 'file', path: path, name: path.split('/').pop(), sha: sha,
           size: text.length, mime: 'application/json', encoding: 'base64',
           content: Utilities.base64Encode(text, Utilities.Charset.UTF_8), offset: 0 };
}

// 부서 토큰에게 보여줄 기록 파일 내용 (undefined = 접근 불가)
function deptView_(path, data, s) {
  const mine = id => typeof id === 'string' && id.indexOf('|' + s.dept + '|') >= 0;
  if (RECORD_FILES[path]) {
    const list = recordList_(data, RECORD_FILES[path]).filter(r => r && sameDept_(r.dept, s.dept));
    return recordShape_(data, list, RECORD_FILES[path]);
  }
  if (path === 'records/admin_cfg.json') {
    const out = {};
    Object.keys(data || {}).forEach(k => {
      out[k] = Array.isArray(data[k]) ? data[k].filter(mine) : data[k];
    });
    return out;
  }
  if (path === 'records/audit_log.json') return { entries: [] };
  if (path === 'records/settings.json') {
    const pub = {};
    ['apv1Name', 'stampName', 'updated'].forEach(k => { if (data && data[k]) pub[k] = data[k]; });
    return pub;
  }
  return undefined;
}

// v21.4: 기록 파일은 [ … ] 와 { records: [ … ] } 두 모양이 섞여 들어옴 (브라우저 코드가 둘 다 씀)
// → 어느 모양이든 목록을 꺼내고, 저장할 때는 파일마다 정해진 모양 하나로 맞춤
//   (전에는 모양이 다르면 빈 목록으로 보아 부서가 올린 교육일지가 서버 파일에 안 들어갔음)
function recordList_(data, shape) {
  if (Array.isArray(data)) return data;
  return (data && Array.isArray(data.records)) ? data.records : [];
}
function recordShape_(data, list, shape) {
  if (shape !== 'records') return list;
  const base = (data && !Array.isArray(data) && typeof data === 'object') ? data : {};
  return Object.assign({}, base, { records: list });
}
// 서명·사진 필드: 브라우저는 용량 때문에 이 값을 빼고 저장할 수 있음 → 서버는 원본을 절대 잃지 않게 보존
const IMG_FIELDS = ['sigImg', 'sigsByDay', 'photos', 'newSig', 'stopSig'];
function hasImg_(r) {
  return !!r && IMG_FIELDS.some(f => { const v = r[f]; return Array.isArray(v) ? v.some(Boolean) : (v && typeof v === 'object' ? Object.keys(v).length > 0 : !!v); });
}
function isEmptyImg_(v) {
  return v === undefined || v === null || v === '' || (Array.isArray(v) && !v.some(Boolean)) || (typeof v === 'object' && !Array.isArray(v) && !Object.keys(v).length);
}
// 들어온 기록에 서명·사진이 비어 있으면 서버에 있던 값을 그대로 유지
function preserveImages_(curList, incomingList) {
  const byKey = {};
  (curList || []).forEach(r => { if (r && hasImg_(r)) byKey[recordKey_(r)] = r; });
  (incomingList || []).forEach(r => {
    if (!r) return;
    const old = byKey[recordKey_(r)];
    if (old) IMG_FIELDS.forEach(f => { if (isEmptyImg_(r[f]) && !isEmptyImg_(old[f])) r[f] = old[f]; });
    delete r._img;
  });
}
// 브라우저가 보낸 기록 키 중 서버에 서명·사진이 있는 것만 돌려줌 (그 기록만 브라우저에서 이미지를 비워도 안전)
function recHas_(req, s) {
  const path = normPath_(req.path);
  if (!RECORD_FILES[path]) return { success: false, error: '기록 파일이 아닙니다' };
  const file = getFile_(path);
  if (!file) return { success: true, keys: [] };
  const list = recordList_(JSON.parse(file.getBlob().getDataAsString('UTF-8')), RECORD_FILES[path]);
  const have = new Set(list.filter(r => r && hasImg_(r) && (s.role === 'admin' || sameDept_(r.dept, s.dept))).map(recordKey_));
  return { success: true, keys: (req.keys || []).filter(k => have.has(k)) };
}

/* v21.66 부서가 낸 기록을 결재(승인) 전에 고쳐 다시 낼 때: 새 기록을 낸 뒤 예전 기록을 거둠
   · 교육일지 · 보호구: 기록 파일(결재 목록)에서 빼고 삭제표시(묘비) · 이력대장 시트는 같은 줄 중 가장 먼저 낸 한 줄을 '_삭제' 시트로 옮김
   · 화학물질 보고서: 기록 파일에서 빼고 삭제표시 (대장 반영 전이므로 대장 시트는 그대로)
   · 우리 부서 기록 · 아직 결재 안 된 것(반려 포함)만. 하나라도 안 되면 아무것도 안 바꿈 */
function recWithdraw_(req, s) {
  const cat = String(req.cat || '');
  const path = { edu: 'records/edu_records.json', ppe: 'records/ppe_records.json', chem: 'records/chem_records.json' }[cat];
  if (!path) return { success: false, error: '기록 종류를 확인하세요' };
  const ids = Array.from(new Set((req.ids || []).map(x => String(x || '').trim()).filter(Boolean))).slice(0, 200);
  if (!ids.length) return { success: false, error: '거둘 기록이 없습니다' };
  const dec = cat === 'chem' ? clLedgerDecisions_() : {};
  const by = s.role === 'admin' ? '보건관리자' : String(s.dept || '');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다. 잠시 후 다시 시도하세요.' };
  const removed = [], refused = [];
  try {
    const file = getFile_(path);
    if (!file) return { success: false, error: '기록 파일이 없습니다' };
    const data = JSON.parse(file.getBlob().getDataAsString('UTF-8') || '[]');
    const shape = RECORD_FILES[path], list = recordList_(data, shape), want = new Set(ids), keep = [];
    list.forEach(r => {
      if (!r || !want.has(String(r.recordId || ''))) { keep.push(r); return; }
      const own = s.role === 'admin' || sameDept_(r.dept || r.newDept || r.stopDept, s.dept);
      const d = dec[r.recordId];
      const done = cat === 'chem' ? !!(d && d['처리'] === '승인') : !!r.approved;
      if (!own || done) { refused.push({ id: r.recordId, name: r.name || r.product || '', why: !own ? '다른 부서 기록' : '이미 결재(승인)된 기록' }); keep.push(r); return; }
      removed.push(r); keep.push(null);
    });
    if (refused.length) return { success: false, error: refused[0].why + '이라 고칠 수 없습니다 (보건관리실 3293)', refused: refused };
    if (!removed.length) return { success: true, removed: 0, sheet: 0 };
    const text = JSON.stringify(recordShape_(data, keep.filter(Boolean), shape));
    writeFile_(path, Utilities.newBlob(text).getBytes(), 'application/json', '');
    try {   // 삭제표시: 예전 PC에 남은 사본이 다시 올라오지 않게
      const cf = getFile_('records/admin_cfg.json');
      const c = cf ? JSON.parse(cf.getBlob().getDataAsString('UTF-8') || '{}') : {};
      const k = cat + '_deleted_ids', arr = Array.isArray(c[k]) ? c[k] : [];
      removed.forEach(r => { if (arr.indexOf(r.recordId) < 0) arr.push(r.recordId); });
      c[k] = arr;
      writeFile_('records/admin_cfg.json', Utilities.newBlob(JSON.stringify(c)).getBytes(), 'application/json', '');
    } catch (_) {}
  } finally {
    lock.releaseLock();
  }
  let sheet = 0;
  if (cat !== 'chem') {
    const sids = removed.map(r => ['w', r.name || '', r.empNo || '', r.dept || '', cat === 'ppe' ? '보호구지급' : (r.type || ''), String(r.dateStart || r.date || '').slice(0, 10)].join('|'));
    try { sheet = (deleteSheetRecords({ ids: JSON.stringify(sids), category: cat, scope: 'first', before: Number(req.before) || 0, reason: '부서 수정 · 다시 제출 (' + by + ')', by: by }) || {}).deleted || 0; } catch (_) {}
  }
  try { eduCacheClear_(); } catch (_) {}
  return { success: true, removed: removed.length, sheet: sheet, ids: removed.map(r => r.recordId) };
}

function recordKey_(r) {
  if (r.recordId) return 'id:' + r.recordId;
  return 'nk:' + [r.name, r.empNo, r.dept, r.type, String(r.dateStart || r.date || '').slice(0, 10)]
    .map(v => String(v || '').trim()).join('|');
}

// v21.8 관리자: 예전 PDF를 드라이브 휴지통으로 (30일 안에는 드라이브에서 되살릴 수 있음) — 일지 · 보호구 · 화학물질 PDF만
function fsTrash_(req) {
  const path = normPath_(req.path);
  if (!/^(교육일지|보호구|화학물질)\/[^\/]+\/[^\/]+\.pdf$/i.test(path)) return { success: false, status: 400, error: '지울 수 없는 경로' };
  if (req.keep && normPath_(req.keep) === path) return { success: false, error: '새 파일과 같은 경로' };
  const f = getFile_(path);
  if (!f) return { success: true, trashed: false };
  migGuard_();
  // v21.105 휴지통(30일 뒤 영구 삭제) 대신 백업 폴더 「바뀐 PDF 예전판」으로 옮겨 계속 보관 — 못 옮기면 예전처럼 휴지통
  const kept = keepOldPdf_(f, path);
  if (!kept) {
    try { f.setTrashed(true); }
    catch (e) { return { success: false, error: '예전 PDF를 정리하지 못했습니다 (드라이브 권한): ' + (e.message || e) }; }
  }
  return { success: true, trashed: true, kept: !!kept, path: path };
}
function fsPut_(req, s) {
  migGuard_();
  const path = normPath_(req.path);
  const isAdmin = s.role === 'admin';

  // 분할 업로드: 조각을 임시 파일로 모은 뒤 마지막 조각에서 합침
  let b64 = String(req.content || '');
  if (req.uploadId) {
    const tmp = getFolder_(['_tmp'], true);
    const base = String(req.uploadId).replace(/[^A-Za-z0-9_-]/g, '');
    tmp.createFile(base + '_' + req.index, b64, MimeType.PLAIN_TEXT);
    if (Number(req.index) < Number(req.count) - 1) return { success: true, status: 202, received: req.index };
    const pieces = [];
    for (let i = 0; i < Number(req.count); i++) {
      const it = tmp.getFilesByName(base + '_' + i);
      if (!it.hasNext()) return { success: false, status: 400, error: '업로드 조각 누락: ' + i };
      const f = it.next();
      pieces.push(f.getBlob().getDataAsString());
      f.setTrashed(true);
    }
    b64 = pieces.join('');
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, status: 503, error: '서버가 바쁩니다. 잠시 후 다시 시도하세요.' };
  try {
    const file = getFile_(path);

    // 기록 파일
    if (RECORD_FILES[path] || path === 'records/admin_cfg.json' || path === 'records/audit_log.json' || path === 'records/settings.json') {
      const incoming = JSON.parse(Utilities.newBlob(Utilities.base64Decode(b64)).getDataAsString('UTF-8'));
      const curText = file ? file.getBlob().getDataAsString('UTF-8') : '';
      const cur = curText ? JSON.parse(curText) : null;

      if (isAdmin) {
        const curSha = file ? fileMeta_(file).sha : null;
        if (file && !req.sha) return { success: false, status: 422, error: 'sha 필요 (파일이 이미 있음)' };
        if (file && req.sha !== curSha) return { success: false, status: 409, error: 'is at ' + curSha + ' but expected ' + req.sha };
        let body = incoming;
        if (RECORD_FILES[path]) {
          const shape = RECORD_FILES[path], list = recordList_(incoming, shape);
          if (cur) preserveImages_(recordList_(cur, shape), list);
          body = recordShape_(incoming, list, shape);
        }
        const text = JSON.stringify(body);
        const w = writeFile_(path, Utilities.newBlob(text).getBytes(), 'application/json', '');
        return { success: true, status: file ? 200 : 201, sha: w.sha, path: path };
      }

      // 부서: 자기 부서 기록만 추가·수정 (삭제·다른 부서 변경 불가)
      const view = deptView_(path, cur || (RECORD_FILES[path] === 'records' ? { records: [] } : (RECORD_FILES[path] ? [] : {})), s);
      if (view === undefined || path === 'records/settings.json') return { success: false, status: 403, error: '권한 없음' };
      const viewSha = sha256Hex_(JSON.stringify(view)).slice(0, 40);
      if (cur && req.sha && req.sha !== viewSha) return { success: false, status: 409, error: 'is at ' + viewSha + ' but expected ' + req.sha };
      const merged = mergeDeptWrite_(path, cur, incoming, s);
      const text = JSON.stringify(merged);
      writeFile_(path, Utilities.newBlob(text).getBytes(), 'application/json', '');
      const newView = JSON.stringify(deptView_(path, merged, s));
      return { success: true, status: 200, sha: sha256Hex_(newView).slice(0, 40), path: path };
    }

    // 일반 파일
    if (!isAdmin) {
      const meta = file ? fileMeta_(file) : null;
      if (!DEPT_FILE_PREFIXES.some(pre => path.indexOf(pre) === 0)) return { success: false, status: 403, error: '권한 없음' };
      if (file && !deptCanAccessFile_(s, path, meta)) return { success: false, status: 403, error: '다른 부서 파일은 덮어쓸 수 없습니다' };
    }
    if (file) {
      const curSha = fileMeta_(file).sha;
      if (!req.sha) return { success: false, status: 422, error: 'sha 필요 (파일이 이미 있음)' };
      if (req.sha !== curSha) return { success: false, status: 409, error: 'is at ' + curSha + ' but expected ' + req.sha };
    }
    const bytes = Utilities.base64Decode(b64);
    const w = writeFile_(path, bytes, mimeOf_(path), isAdmin ? '' : s.dept);
    return { success: true, status: file ? 200 : 201, sha: w.sha, path: path, size: w.size };
  } finally {
    lock.releaseLock();
  }
}

// 결재 · 반려 칸은 보건관리자만 바꿈 — 부서가 올린 기록에서는 서버 값 유지 (새 기록은 비움)
const ADMIN_ONLY_FIELDS = ['approved', 'approvedAt', 'approverName', 'rejected', 'rejectReason', 'rejectedAt', 'rejectedBy'];
function keepAdminFields_(next, prev) {
  ADMIN_ONLY_FIELDS.forEach(f => {
    if (prev && prev[f] !== undefined) next[f] = prev[f];
    else delete next[f];
  });
  return next;
}

// 부서 쓰기 병합: 서버의 다른 부서 기록은 그대로 두고, 자기 부서 기록만 추가·갱신
// v21.8 관리자가 지운 기록 번호 (admin_cfg.json 의 {edu|ppe|chem}_deleted_ids)
function deletedIds_(cat) {
  try {
    const f = getFile_('records/admin_cfg.json');
    const c = f ? JSON.parse(f.getBlob().getDataAsString('UTF-8') || '{}') : {};
    return new Set(Array.isArray(c[cat + '_deleted_ids']) ? c[cat + '_deleted_ids'] : []);
  } catch (_) { return new Set(); }
}
function natKey_(r) {
  return [r.name, r.empNo, r.dept, r.type, String(r.dateStart || r.date || '').slice(0, 10)].map(v => String(v == null ? '' : v).trim()).join('|');
}
function mergeDeptWrite_(path, cur, incoming, s) {
  if (RECORD_FILES[path]) {
    const shape = RECORD_FILES[path];
    const curList = recordList_(cur, shape).slice();
    preserveImages_(curList, recordList_(incoming, shape));
    const index = {};
    curList.forEach((r, i) => { if (r) index[recordKey_(r)] = i; });
    // v21.8: 예전 PC에 남은 사본이 다시 올라와 결재 대기에 쌓이던 문제 — 관리자가 지운 기록 · 이미 있는 기록의 예전 사본은 받지 않음
    const cat = (path.match(/records\/(edu|ppe|chem)_records\.json/) || [])[1] || '';
    const gone = cat ? deletedIds_(cat) : new Set();
    const byNk = {};
    curList.forEach(r => { if (r) { const k = natKey_(r); if (!byNk[k] || String(r.submitted || '') > String(byNk[k].submitted || '')) byNk[k] = r; } });
    recordList_(incoming, shape).forEach(r => {
      if (!r || !sameDept_(r.dept, s.dept)) return;
      const k = recordKey_(r);
      if (index[k] !== undefined) {
        if (curList[index[k]] && curList[index[k]].adminEdited) return;   // v21.70 관리자가 고친 보고서는 부서의 예전 사본으로 덮어쓰지 않음
        if (sameDept_(curList[index[k]].dept, s.dept)) curList[index[k]] = keepAdminFields_(r, curList[index[k]]);
      } else {
        if (r.recordId && gone.has(r.recordId)) return;                                  // 관리자가 지운 기록
        const twin = byNk[natKey_(r)];
        if (twin && String(r.submitted || '') <= String(twin.submitted || '')) return;    // 이미 있는 기록의 예전 사본
        index[k] = curList.length;
        curList.push(keepAdminFields_(r, null));
      }
    });
    return recordShape_(cur, curList, shape);
  }
  if (path === 'records/admin_cfg.json') {
    // 부서는 자기 부서 삭제표시(묘비)를 "지우는 것"만 가능 (같은 기록 재제출 시)
    const out = Object.assign({}, cur || {});
    Object.keys(out).forEach(k => {
      if (!Array.isArray(out[k])) return;
      const keep = new Set(Array.isArray(incoming[k]) ? incoming[k] : []);
      out[k] = out[k].filter(id => !(typeof id === 'string' && id.indexOf('|' + s.dept + '|') >= 0) || keep.has(id));
    });
    return out;
  }
  if (path === 'records/audit_log.json') {
    const curEntries = (cur && Array.isArray(cur.entries)) ? cur.entries.slice() : [];
    const seen = new Set(curEntries.map(x => JSON.stringify(x)));
    ((incoming && incoming.entries) || []).forEach(x => {
      const k = JSON.stringify(x);
      if (!seen.has(k)) { seen.add(k); curEntries.push(Object.assign({}, x, { dept: s.dept })); }
    });
    return Object.assign({}, cur || {}, { entries: curEntries });
  }
  return cur;
}

// ════════════════════════════════════════════════════════════════
// 공통 유틸
// ════════════════════════════════════════════════════════════════
function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v === undefined || v === null ? '' : v).trim();
}
// 시트 셀 값 표현: 날짜는 KST 기준 (기존 toISOString은 UTC라 하루 당겨짐)
function cellStr_(v) {
  if (v instanceof Date) {
    const hasTime = v.getHours() || v.getMinutes() || v.getSeconds();
    return Utilities.formatDate(v, TZ, hasTime ? "yyyy-MM-dd'T'HH:mm:ss" : 'yyyy-MM-dd');
  }
  return String(v === undefined || v === null ? '' : v).trim();
}
// 수식 주입 방지: =,+,-,@ 로 시작하는 입력은 문자로 저장
function safeCell_(v) {
  const s = String(v === undefined || v === null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// ════════════════════════════════════════════════════════════════
// 직원목록 조회 (부서 토큰은 자기 부서 직원만)
// 시트명: 직원목록 / 컬럼: 이름(또는 성명), 부서, 사번, 입사일, 성별
// ════════════════════════════════════════════════════════════════
function findEmpSheet_() {
  return SS.getSheetByName('직원목록') || SS.getSheetByName('직원') || SS.getSheetByName('직원정보')
      || SS.getSheetByName('employees') || SS.getSheetByName('Employees');
}

// 직원목록 열 이름 (첫 번째가 새로 만들 때 쓰는 이름, 나머지는 기존 시트·엑셀 붙여넣기 호환 이름)
const EMP_COLS = {
  empNo:     ['사번','직원번호','사원번호','사원코드','직원코드','empNo','employeeNo','사번(직원번호)','empId','employeeId','staffNo','sabun','empCode','emp_code','employeeCode','_key'],   // _key: Firestore 문서 ID (휴직자관리 employees_public은 문서 ID가 사번)
  name:      ['이름','성명','직원이름','직원명','성함','name','성명(이름)','이름(성명)','empName','userName','fullName'],
  dept:      ['부서','부서명','소속','소속부서','팀','dept','department','부서(팀)','팀(부서)','deptName','team'],
  joinDate:  ['입사일','입사일자','입사년월일','joinDate','join','입사일(joinDate)','입사년월','hireDate','startDate','entryDate'],
  status:    ['재직상태','상태','재직구분','재직여부','status','state','workStatus'],
  leaveDate: ['퇴사일','퇴직일','퇴사일자','leaveDate','resignDate','retireDate','quitDate'],
  email:     ['이메일','메일','email','E-mail','e-mail','이메일주소','mail'],
  position:  ['직위','직급','직책','position','rank','title','jobRank','직무직급'],
  firstSeen: ['최초확인일'],
  lastSeen:  ['최종확인일'],
};
const EMP_FALLBACK = { empNo: 0, name: 1, dept: 2, joinDate: 3 };   // v1 위치 기반 폴백

function empColIndex_(headers) {
  const col = {};
  headers.forEach((h, i) => { const k = String(h).trim(); if (k && col[k] === undefined) col[k] = i; });
  const idx = {};
  Object.keys(EMP_COLS).forEach(f => {
    idx[f] = -1;
    for (const k of EMP_COLS[f]) if (col[k] !== undefined) { idx[f] = col[k]; break; }
  });
  return idx;
}

function readEmployees_() {
  const sheet = findEmpSheet_();
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const idx = empColIndex_(data[0]);
  const getCell = (row, f) => {
    const i = idx[f] >= 0 ? idx[f] : (EMP_FALLBACK[f] !== undefined ? EMP_FALLBACK[f] : -1);
    return (i < 0 || i >= row.length) ? '' : fmtDate_(row[i]);
  };
  return data.slice(1).map(row => {
    const e = {};
    Object.keys(EMP_COLS).forEach(f => { e[f] = getCell(row, f); });
    return e;
  }).filter(e => e.name);
}

/* v21.95 퇴사 판정 한 곳: 재직상태가 '퇴사 · 퇴직'이거나, 퇴사일이 오늘 이전인데 그 뒤 재입사(입사일 > 퇴사일)가 아니면 퇴사
   → 부서 로그인 명단 · 교육 현황 숫자 · 부서현황 · 이름 찾기가 모두 같은 기준 (퇴사일이 지났는데 동기화 전이라 '재직'으로 남은 경우도 제외)
   · 재입사자(옛 퇴사일이 남아 있어도 새 입사일이 더 뒤)는 재직으로 봄 */
let RESIGN_TODAY_ = '';
function isResigned_(e) {
  if (/퇴사|퇴직/.test((e && e.status) || '')) return true;
  const ld = e && e.leaveDate ? String(e.leaveDate).slice(0, 10) : '';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(ld)) return false;
  if (!RESIGN_TODAY_) RESIGN_TODAY_ = todayKst_();
  if (ld >= RESIGN_TODAY_) return false;
  const jd = e.joinDate ? String(e.joinDate).slice(0, 10) : '';
  return !(/^\d{4}-\d{2}-\d{2}$/.test(jd) && jd > ld);
}

// 부서 토큰: 자기 부서 재직·휴직자만 (퇴사자 제외) / 관리자: 전체 + 재직상태
function getEmployees(s) {
  const list = readEmployees_();
  if (list === null) return { success: false, error: '직원목록 시트가 없습니다. 시트명을 "직원목록"으로 해주세요.' };
  // v21.100 화면에는 동명이인 구분 글자(박서영A)를 뗀 이름 · 인사 이름은 hrName
  const pick = e => ({ name: baseName_(e.name), hrName: e.name, dept: e.dept, empNo: e.empNo, joinDate: e.joinDate, status: e.status });
  let data = s && s.role === 'dept' ? deptEmployees_(list, s.dept).map(pick) : list.map(pick);
  // v21.7: 부서 로그인인데 0명이면 이름이 비슷한 인사 사이트 부서를 알려 줌 (예: 진단검사의학과 ↔ 진단검사의학실)
  if (s && s.role === 'dept' && !data.length) return { success: true, data: data, deptGuess: deptGuess_(s.dept, list) };
  return { success: true, data: data };
}

// 부서 로그인의 직원 명단: ① 같은 부서(부서매핑 반영) ② 근무지지정으로 이 부서에서 일하는 사람(예: 외래 → 인터벤션센터)
//  ③ 그래도 없고 '외래(외과)'처럼 괄호 붙은 세부 부서면 앞 이름(외래) 직원 — 인사 사이트에는 세부 부서가 없음
function deptEmployees_(list, dept) {
  const act = (list || []).filter(e => !isResigned_(e));
  const same = e => sameDept_(e.dept, dept) || sameDept_(deptAlias_(e.dept), dept);
  let units = {};
  try { units = unitMap_(); } catch (_) {}
  const inUnit = e => { const u = unitOf_(units, Object.assign({}, e, { dept: deptAlias_(e.dept) })); return !!u && sameDept_(u.unit, dept); };
  let out = act.filter(e => same(e) || inUnit(e));
  if (!out.length) {
    const base = String(dept || '').replace(/\s*\(.*$/, '').trim();
    if (base && base !== String(dept).trim()) out = act.filter(e => sameDept_(e.dept, base) || sameDept_(deptAlias_(e.dept), base));
  }
  return out;
}
// 앱 부서 이름과 비슷한 인사 사이트 부서 이름 (끝의 과 · 실 · 팀 · 센터 · 부 차이, 한쪽이 다른 쪽을 포함) — 부서매핑이 비어 있는 것만
function deptGuess_(appDept, list) {
  const core = d => normDept_(d).replace(/(과|실|팀|센터|부)$/, '');
  const a = core(appDept);
  if (!a) return [];
  const map = DEPT_ALIAS_CACHE || readDeptMap_();
  const cnt = {};
  (list || []).forEach(e => {
    if (isResigned_(e) || !e.dept) return;
    const raw = String(e.dept).trim(), n = normDept_(raw);
    if (map[n] || sameDept_(raw, appDept)) return;
    const b = core(raw);
    const pa = a.replace(/\(.*$/, ''), pb = b.replace(/\(.*$/, '');
    if (b && (b === a || (a.length >= 3 && b.length >= 3 && (b.indexOf(a) >= 0 || a.indexOf(b) >= 0)) || (pa.length >= 3 && pa === pb))) cnt[raw] = (cnt[raw] || 0) + 1;
  });
  return Object.keys(cnt).sort((x, y) => cnt[y] - cnt[x]).slice(0, 3).map(d => ({ hr: d, count: cnt[d] }));
}
// 로그인할 수 있는 부서 중 직원이 0명인 부서 (부서매핑 누락) + 비슷한 인사 사이트 부서
function zeroLoginDepts_(list) {
  const active = (list || []).filter(e => !isResigned_(e));
  return readAuthRows_().filter(r => r.active && r.pin).map(r => r.dept)
    .filter((d, i, a) => a.findIndex(x => sameDept_(x, d)) === i)
    .filter(d => !deptEmployees_(active, d).length)
    .map(d => ({ dept: d, guess: deptGuess_(d, list) }));
}

function getEmployeeDepts_() {
  const list = readEmployees_() || [];
  return [...new Set(list.filter(e => !isResigned_(e)).map(e => e.dept).filter(Boolean))].sort();
}

// ════════════════════════════════════════════════════════════════
// MSDS 화학물질 목록 조회 (공개 — 개인정보 없음)
// ════════════════════════════════════════════════════════════════
function getChemicals() {
  try { guideSync_(); } catch (e) { console.warn('guideSync', e); }   // v21.81 관리요령 시트에서 고친 그림문자 · 신호어 · 응급처치를 MSDS 목록에 먼저 반영
  const sheet = SS.getSheetByName('chemicals') || SS.getSheetByName('Chemicals') || SS.getSheetByName('화학물질')
             || SS.getSheetByName('MSDS목록') || SS.getSheetByName('MSDS');
  if (!sheet) return { success: false, error: 'chemicals 시트가 없습니다' };
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return { success: true, data: [] };
  const headers = data[0].map(h => String(h).trim());
  const col = {};
  headers.forEach((h, i) => { if (h) col[h] = i; });
  const get = (row, ...keys) => {
    for (const k of keys) {
      if (col[k] !== undefined) {
        const v = row[col[k]];
        if (v === undefined || v === null) continue;
        const sv = fmtDate_(v);
        if (sv !== '') return sv;
      }
    }
    return '';
  };
  const getBool = (row, ...keys) => {
    const v = get(row, ...keys).toUpperCase();
    return ['TRUE','YES','예','Y','1','O','○','V','해당'].indexOf(v) >= 0;
  };
  const fixUrl = u => (u || '').replace(/https\/\//g, 'https://').replace(/http\/\//g, 'http://');

  const chems = [];
  let lastChem = null;
  data.slice(1).forEach(row => {
    const rowName   = get(row, 'name', '물질명', '제품명');
    const compName  = get(row, 'compName', '구성성분명', '성분명', '성분');
    const casNumber = get(row, 'casNumber', 'CAS', 'CAS번호', 'cas');
    const amount    = get(row, 'amount', '함유량', '함유량(%)', '농도');
    if (!rowName) {
      if (lastChem && compName) {
        lastChem.components.push({ compName, casNumber, amount,
          workEnv: get(row, 'workEnv', '작업환경측정', '작업환경'),
          healthCheck: get(row, 'healthCheck', '건강검진', '특수건강검진'),
          targetManage: getBool(row, 'targetManage', '관리대상', '관리대상물질'), specialManage: getBool(row, 'specialManage', '특별관리', '특별관리물질'),   // v21.75 성분 줄마다
          memo: get(row, '메모1', '비고', 'memo'), memo2: get(row, '메모2', 'memo2') });
      }
      return;
    }
    const deptStr = get(row, 'department', 'departments', '부서', '사용부서');
    const firstWorkEnv     = get(row, 'workEnv', '작업환경측정', '작업환경');
    const firstHealthCheck = get(row, 'healthCheck', '건강검진', '특수건강검진');
    const skinEyeVal = get(row, '[피부,눈]', '[피부]', '[눈]', 'skin_eye', 'skin', '피부/눈', '피부,눈', 'emergency');
    const inhalVal   = get(row, '[흡입]', '흡입', 'inhalation');
    const ingVal     = get(row, '[먹었을때]', '[섭취]', '섭취', 'ingestion', '[삼켰을때]');
    const emergencyRaw = get(row, 'emergency', '응급처치', '비상조치');
    const iconUrlStr = fixUrl(get(row, 'iconUrl', 'icon', '아이콘', 'icons', '위험그림문자'));
    const chemObj = {
      name:          get(row, 'name', '물질명', '제품명', '화학물질명'),
      manufacturer:  get(row, 'manufacturer', '제조사', '제조자', '공급자'),
      department:    deptStr,
      departments:   deptStr.split(/[,\/]/).map(d => d.trim()).filter(Boolean),
      usage:         get(row, 'usage', '용도', '사용용도'),
      targetManage:  getBool(row, 'targetManage', '관리대상', '관리대상물질'),
      specialManage: getBool(row, 'specialManage', '특별관리', '특별관리물질'),
      workEnv:       firstWorkEnv,
      healthCheck:   firstHealthCheck,
      emergency:     emergencyRaw || [skinEyeVal && ('[피부,눈] ' + skinEyeVal), inhalVal && ('[흡입] ' + inhalVal),
                                      ingVal && ('[먹었을때] ' + ingVal)].filter(Boolean).join('\n'),
      emergencyParsed: { skin_eye: skinEyeVal || '', inhalation: inhalVal || '', ingestion: ingVal || '' },
      pdfUrl:        fixUrl(get(row, 'pdfUrl', 'PDF', 'PDF링크', 'MSDS링크', 'pdf')),
      iconUrl:       iconUrlStr,
      signalWord:    get(row, 'signalWord', '신호어'),
      icons:         iconUrlStr ? iconUrlStr.split(',').map(part => {
                       const pts = part.trim().split('|');
                       return { url: fixUrl(pts[0] ? pts[0].trim() : ''), label: pts[1] ? pts[1].trim() : '' };
                     }).filter(ic => ic.url) : [],
      components:    compName ? [{ compName, casNumber, amount, workEnv: firstWorkEnv, healthCheck: firstHealthCheck,
                                       targetManage: getBool(row, 'targetManage', '관리대상', '관리대상물질'), specialManage: getBool(row, 'specialManage', '특별관리', '특별관리물질'),
                                       memo: get(row, '메모1', '비고', 'memo'), memo2: get(row, '메모2', 'memo2') }] : [],
    };
    if (chemObj.name) { chems.push(chemObj); lastChem = chemObj; }
  });
  return { success: true, data: chems };
}

// ════════════════════════════════════════════════════════════════
// 교육 템플릿 조회 (공개)
// ════════════════════════════════════════════════════════════════
function getEduTemplate() {
  const result = { success: true, specialEdu: {}, msdsEdu: {} };
  const read = (sheet, target) => {
    if (!sheet || sheet.getLastRow() < 2) return;
    sheet.getDataRange().getValues().slice(1).forEach(row => {
      const dept = String(row[0] || '').trim();
      if (!dept) return;
      target[dept] = { time: String(row[1] || ''), place: String(row[2] || ''), method: String(row[3] || ''),
        instructor: String(row[4] || ''), instrPos: String(row[5] || ''), individual: String(row[6] || ''),
        common: String(row[7] || '') };
    });
  };
  read(SS.getSheetByName('특별교육대장') || SS.getSheetByName('특별안전보건교육') || SS.getSheetByName('특별교육'), result.specialEdu);
  read(SS.getSheetByName('MSDS교육대장') || SS.getSheetByName('msds교육대장') || SS.getSheetByName('MSDS교육'), result.msdsEdu);
  return result;
}

// ════════════════════════════════════════════════════════════════
// 기록 저장 (교육 + 보호구) — 부서 토큰은 자기 부서로만 저장
// ════════════════════════════════════════════════════════════════
// v21.87 교육일지 제출 확인: 교육이력대장에 이름별 줄이 있는지 + PDF 파일이 드라이브에 있는지 (이름 목록은 요청한 것만 되돌림)
function eduVerify_(req, s) {
  const dept = String(req.dept || ''), type = String(req.type || ''), d0 = String(req.dateStart || '').slice(0, 10);
  const names = String(req.names || '').split('|').map(x => x.trim()).filter(Boolean);
  const pdfOk = () => { if (!req.pdfPath) return null; try { return !!getFile_(normPath_(String(req.pdfPath))); } catch (_) { return false; } };
  const fn = String(req.fileName || '');
  if (req.kind === 'ppe') {   // v21.88 보호구 지급수령증: 기록 파일(화면들이 읽음)에 사람별 줄
    const rs = recJson_('records/ppe_records.json');
    const missing = names.filter(n => !rs.some(r => String(r.name || '').trim() === n && ((fn && r.pdfFileName === fn) || String(r.dateStart || r.date || '').slice(0, 10) === d0)));
    return { success: true, missing: missing, recorded: names.length - missing.length, pdf: pdfOk() };
  }
  if (req.kind === 'chem') {  // v21.88 화학물질 보고서: 기록 파일에 같은 PDF 이름 보고서
    const has = !!fn && recJson_('records/chem_records.json').some(r => r && r.filename === fn && !r._deleted && !r.deleted);
    return { success: true, missing: has ? [] : ['보고서'], recorded: has ? 1 : 0, pdf: pdfOk() };
  }
  if (s.role === 'dept' && !sameDept_(dept, s.dept)) return { success: false, status: 403, error: '다른 부서 기록' };
  const sheet = SS.getSheetByName('교육이력대장');
  const have = new Set();
  if (sheet && sheet.getLastRow() >= 2) {
    const v = sheet.getDataRange().getDisplayValues(), h = v[0].map(x => String(x).trim()), ci = k => h.indexOf(k);
    v.slice(1).forEach(r => { if (String(r[ci('교육구분')]).trim() === type && String(r[ci('교육시작일')]).slice(0, 10) === d0 && sameDept_(r[ci('교육부서')], dept)) have.add(String(r[ci('성명')]).trim()); });
  }
  // v21.88 기록 파일(결재 · 부서현황 화면이 읽음)에도 있어야 함
  const js = recJson_('records/edu_records.json').filter(r => r && String(r.type || '') === type && String(r.dateStart || '').slice(0, 10) === d0 && sameDept_(r.dept, dept)).map(r => String(r.name || '').trim());
  const missing = names.filter(n => !have.has(n) || js.indexOf(n) < 0);
  return { success: true, missing: missing, recorded: names.length - missing.length, pdf: pdfOk(), sheetOnly: names.filter(n => have.has(n) && js.indexOf(n) < 0).length };
}
function saveRecord(p, s) {
  if (s.role === 'dept' && !sameDept_(p.dept, s.dept)) {
    return { success: false, status: 403, error: '다른 부서 기록은 저장할 수 없습니다' };
  }
  const type = p.type || '교육';
  const isPpe = type.indexOf('보호구') >= 0;
  const sheetName = isPpe ? '보호구이력대장' : '교육이력대장';
  const EDU_HEADER = ['순번','제출일시','교육구분','교육부서','취급물질','교육시작일','교육종료일','교육일수','총교육시간','사번','성명','입사일','서명여부','제출계정'];
  const PPE_HEADER = ['순번','제출일시','부서','이름','지급물품','지급일','지급자','서명여부','제출계정'];
  const expectedHeader = isPpe ? PPE_HEADER : EDU_HEADER;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다. 잠시 후 다시 시도하세요.' };
  try {
    let sheet = SS.getSheetByName(sheetName);
    if (!sheet) sheet = SS.insertSheet(sheetName);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(expectedHeader);
    } else {
      const cur = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), expectedHeader.length)).getValues()[0].map(h => String(h).trim());
      // v1 헤더(제출계정 열 없음)는 마지막 열만 추가, 그 외 불일치만 새 헤더 삽입
      const v1Match = expectedHeader.slice(0, -1).every((h, i) => h === cur[i]);
      if (v1Match && cur[expectedHeader.length - 1] !== '제출계정') {
        sheet.getRange(1, expectedHeader.length).setValue('제출계정');
      } else if (!expectedHeader.every((h, i) => h === cur[i])) {
        sheet.insertRowBefore(1);
        sheet.getRange(1, 1, 1, expectedHeader.length).setValues([expectedHeader]);
      }
    }

    const now = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss");
    const account = s.role === 'admin' ? '관리자' : s.dept;
    const names     = p.names     ? p.names.split('|')     : [];
    const empNos    = p.empNos    ? p.empNos.split('|')    : [];
    const joinDates = p.joinDates ? p.joinDates.split('|') : [];
    const sigCount  = parseInt(p.sigCount || '0', 10);

    let totalHours = p.totalHours || '';
    if (!totalHours && p.time) {
      const m1 = p.time.match(/(\d+)\s*시간\s*\*\s*(\d+)/);
      const m2 = p.time.match(/(\d+)\s*시간/);
      totalHours = m1 ? (parseInt(m1[1], 10) * parseInt(m1[2], 10)) + '시간' : (m2 ? parseInt(m2[1], 10) + '시간' : p.time);
    }

    let nextNo = sheet.getLastRow();   // 헤더 1행 → 다음 순번
    const rows = [];
    if (isPpe) {
      rows.push([nextNo, now, p.dept || '', p.names || '', p.chem || '', p.dateStart || '', '안전관리자',
                 sigCount > 0 ? '✓ 서명완료' : '- 미서명', account]);
    } else {
      names.forEach((name, i) => {
        rows.push([nextNo++, now, p.type || '', p.dept || '', (p.chem || '').slice(0, 100), p.dateStart || '',
          p.dateEnd || p.dateStart || '', p.days || '1', totalHours, empNos[i] || '', name.trim(),
          joinDates[i] || '', i < sigCount ? '✓ 서명완료' : '- 미서명', account]);
      });
    }
    // v21.65 같은 일지 두 번 제출(버튼 두 번 · 응답 늦어 다시 누름) 막기: 같은 성명 · 교육구분 · 부서 · 시작일 · 종료일 줄이 이미 있으면 넣지 않음
    let skipped = 0;
    if (!isPpe && rows.length && sheet.getLastRow() >= 2 && String(p.replacing || '') !== '1') {   // v21.66 고쳐 다시 내는 일지는 넣고, 예전 줄은 rec.withdraw가 지움
      const v = sheet.getDataRange().getDisplayValues(), h = v[0].map(x => String(x).trim()), ci = k => h.indexOf(k);
      const kf = (ty, dp, nm, a, b) => [String(ty).trim(), baseDept_(dp), String(nm).trim(), String(a).trim().slice(0, 10), String(b || a).trim().slice(0, 10)].join('|');
      if (ci('성명') >= 0 && ci('교육구분') >= 0) {
        const have = new Set(v.slice(1).map(r => kf(r[ci('교육구분')], r[ci('교육부서')], r[ci('성명')], r[ci('교육시작일')], r[ci('교육종료일')])));
        const keep = [];
        rows.forEach(r => { const k = kf(r[2], r[3], r[10], r[5], r[6]); if (have.has(k)) { skipped++; return; } have.add(k); keep.push(r); });
        rows.length = 0; keep.forEach(r => rows.push(r));
      }
    }
    if (rows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length)
        .setValues(rows.map(r => r.map((v, i) => i === 0 ? v : safeCell_(v))));
    }
    if (skipped && !rows.length) return { success: true, message: '이미 저장된 일지입니다 (중복 제출 건너뜀)', skipped: skipped };
  } finally {
    lock.releaseLock();
  }
  if (!isPpe) { try { nhMarkEducated_(String(p.dept || '').trim(), p.names ? p.names.split('|') : []); } catch (_) {} }
  eduCacheClear_();   // v20.1 교육 현황 캐시 비움
  return { success: true, message: '저장완료' };
}

// ════════════════════════════════════════════════════════════════
// 기록 조회 (교육 + 보호구) — 부서 토큰은 자기 부서만
// ════════════════════════════════════════════════════════════════
function getRecords(p, s) {
  const results = [];
  const readSheet = (sheet, rowFn) => {
    if (!sheet || sheet.getLastRow() < 2) return;
    const data = sheet.getDataRange().getValues();
    const col = {};
    data[0].forEach((h, i) => col[String(h).trim()] = i);
    const get = (row, ...keys) => {
      for (const k of keys) {
        if (col[k] !== undefined) {
          const v = cellStr_(row[col[k]]);
          if (v !== '') return v;
        }
      }
      return '';
    };
    data.slice(1).forEach(row => { if (row[0] !== '' && row[0] !== null) rowFn(row, get); });
  };

  ['교육이력대장','특별교육대장','MSDS교육대장','특별안전보건교육','MSDS교육'].forEach(name => {
    readSheet(SS.getSheetByName(name), (row, get) => {
      const type = get(row, '교육구분') || (name.indexOf('MSDS') >= 0 ? 'MSDS교육' : '특별안전보건교육');
      if (type.indexOf('보호구') >= 0) return;
      results.push({
        submitted: get(row, '제출일시'), type: type, dept: get(row, '교육부서', '부서'), chem: get(row, '취급물질', 'chem'),
        name: get(row, '성명', '이름'), empNo: get(row, '사번'), joinDate: get(row, '입사일'),
        dateStart: get(row, '교육시작일', '교육일'), dateEnd: get(row, '교육종료일', '교육일'),
        days: get(row, '교육일수'), totalHours: get(row, '총교육시간', '교육시간'), signed: get(row, '서명여부', '서명'),
      });
    });
  });

  readSheet(SS.getSheetByName('보호구이력대장') || SS.getSheetByName('보호구지급대장') || SS.getSheetByName('보호구지급'),
    (row, get) => {
      results.push({
        submitted: get(row, '제출일시'), type: '보호구지급', dept: get(row, '부서'), name: get(row, '이름', '성명'),
        items: get(row, '지급물품'), date: get(row, '지급일'), giver: get(row, '지급자'),
        signed: get(row, '서명') || '✓ 서명완료',
      });
    });

  const data = s && s.role === 'dept' ? results.filter(r => r.dept === s.dept) : results;
  return { success: true, data: data };
}

// ════════════════════════════════════════════════════════════════
// 시트 기록 삭제 (관리자) — 앱 영구삭제와 시트를 일치시킴
// ids: recordId 목록 "제출시각|이름|사번|부서|구분|교육일"
// ════════════════════════════════════════════════════════════════
function deleteSheetRecords(p) {
  let ids = [];
  try { ids = JSON.parse(p.ids || '[]'); } catch (_) {}
  const category = p.category || 'edu';
  // v21.9: scope=dup(결재 관리 삭제 · 중복 정리)이면 그 교육의 대장 줄을 하나는 꼭 남김 — 결재 목록의 사본을 지웠는데
  //        교육이력대장의 실제 이수 기록까지 지워져 '미이수'로 바뀌던 문제. scope=all(현황에서 직접 삭제)만 모두 지움.
  //        지우는 줄은 모두 '{교육|보호구}이력_삭제' 시트에 먼저 옮겨 둠 (되살리기 가능)
  const scope = p.scope === 'all' ? 'all' : p.scope === 'one' ? 'one' : p.scope === 'first' ? 'first' : 'dup';   // v21.66 first: 가장 먼저 낸 줄 하나 (고쳐 다시 낸 줄은 남김)
  const targets = ids.map(id => String(id).split('|')).filter(a => a.length >= 6)
    .map(a => ({ name: a[1].replace(/\s+/g, ''), dept: a[3].replace(/\s+/g, ''), type: a[4], date: a[5].slice(0, 10) }));
  if (!targets.length) return { success: true, deleted: 0, kept: 0 };

  const sheetName = category === 'ppe' ? '보호구이력대장' : '교육이력대장';
  const sheet = SS.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return { success: true, deleted: 0, kept: 0 };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  let deleted = 0, kept = 0;
  try {
    const data = sheet.getDataRange().getValues();
    const head = data[0].map(h => String(h).trim());
    const col = {};
    head.forEach((h, i) => col[h] = i);
    const val = (row, k) => col[k] === undefined ? '' : cellStr_(row[col[k]]);
    const hitsOf = t => {
      const out = [];
      for (let r = 1; r < data.length; r++) {
        const row = data[r];
        const name = (category === 'ppe' ? val(row, '이름') : val(row, '성명')).replace(/\s+/g, '');
        const dept = (category === 'ppe' ? val(row, '부서') : val(row, '교육부서')).replace(/\s+/g, '');
        const date = (category === 'ppe' ? val(row, '지급일') : val(row, '교육시작일')).slice(0, 10);
        const type = category === 'ppe' ? '보호구지급' : val(row, '교육구분').replace(/\s+/g, '');
        if (t.dept === dept && t.date === date &&
            (category === 'ppe' ? name.split('|').indexOf(t.name) >= 0 || name === t.name : name === t.name) &&
            (category === 'ppe' || type.indexOf(t.type) === 0 || t.type.indexOf(type) === 0)) out.push(r);
      }
      return out;
    };
    const del = new Set();
    // v21.66 first: 고쳐 다시 내기 시작한 때(before) 전에 낸 줄 중 가장 먼저 낸 줄 (새로 낸 줄은 절대 안 지움)
    const cut = Number(p.before) || 0;
    const subAt = r => { if (col['제출일시'] === undefined) return 0; const v = data[r][col['제출일시']];
      if (v instanceof Date) return v.getTime(); const t = Date.parse(String(v || '').trim().replace(' ', 'T').replace(/\s.*$/, '')); return isNaN(t) ? 0 : t; };
    targets.forEach(t => {
      if (scope === 'first') { const r0 = hitsOf(t).filter(r => !cut || !subAt(r) || subAt(r) < cut)[0]; if (r0 !== undefined) del.add(r0); return; }
      const rows = hitsOf(t).filter(r => !del.has(r));
      if (!rows.length) return;
      if (scope === 'dup') {
        // 서명 있는 줄을 남기고 나머지(중복)만 지움
        const sig = r => /서명완료|✓/.test(val(data[r], '서명여부')) ? 1 : 0;
        const keep = rows.slice().sort((a, b) => sig(b) - sig(a) || a - b)[0];
        rows.forEach(r => { if (r !== keep) del.add(r); });
        kept++;
      } else if (scope === 'one') del.add(rows[rows.length - 1]);
      else rows.forEach(r => del.add(r));
    });
    if (del.size) {
      const bak = eduSheet_(sheetName.replace('대장', '_삭제'), head.concat(['삭제일시', '삭제자', '삭제사유']));
      const when = nowKst_().replace('T', ' '), why = String(p.reason || (scope === 'dup' ? '결재 · 중복 정리' : '관리자 삭제')).slice(0, 100);
      [...del].sort((a, b) => a - b).forEach(r => bak.appendRow(data[r].map(safeCell_).concat([when, String(p.by || '보건관리자').slice(0, 40), why])));
      [...del].sort((a, b) => b - a).forEach(r => { sheet.deleteRow(r + 1); deleted++; });
    }
  } finally {
    lock.releaseLock();
  }
  try { eduCacheClear_(); } catch (_) {}   // v21.62 교육 현황 · 보고서가 지운 기록을 바로 빼도록
  return { success: true, deleted: deleted, kept: kept, scope: scope };
}

// ════════════════════════════════════════════════════════════════
// 보호구 품목 조회 (공개)
// ════════════════════════════════════════════════════════════════
function getPpeItems() {
  const sheet = SS.getSheetByName('보호구품목') || SS.getSheetByName('보호구') || SS.getSheetByName('PPE');
  if (!sheet) return { success: true, data: [] };
  const items = sheet.getDataRange().getValues().slice(1).filter(r => r[0])
    .map(r => ({ name: String(r[0]).trim(), unit: String(r[1] || '개').trim() }));
  return { success: true, data: items };
}

// ════════════════════════════════════════════════════════════════
// 통합 조회: adminCfg + records
// ════════════════════════════════════════════════════════════════
function getAllRecords(p, s) {
  const cfg = getAdminCfg();
  const recs = getRecords(p, s);
  return { success: true, cfgData: (cfg.success && cfg.data) ? cfg.data : {}, data: (recs.success && recs.data) ? recs.data : [] };
}

// ════════════════════════════════════════════════════════════════
// 관리자 설정 (초기화 시각 등) — 읽기: 로그인 / 쓰기: 관리자
// ════════════════════════════════════════════════════════════════
function getAdminCfg() {
  const sheet = SS.getSheetByName('관리자설정');
  if (!sheet) return { success: true, data: {} };
  const cfg = {};
  sheet.getDataRange().getValues().forEach(row => {
    const key = String(row[0] || '').trim();
    if (key && key !== '키') cfg[key] = String(row[1] || '').trim();
  });
  return { success: true, data: cfg };
}

function setAdminCfg(p) {
  const key = String(p.key || '').trim();
  const value = String(p.value || '').trim();
  if (!key) return { success: false, error: 'key 없음' };
  let sheet = SS.getSheetByName('관리자설정');
  if (!sheet) { sheet = SS.insertSheet('관리자설정'); sheet.appendRow(['키', '값', '수정일시']); }
  const now = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss");
  const data = sheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) {
      sheet.getRange(i + 1, 2, 1, 2).setValues([[safeCell_(value), now]]);
      return { success: true };
    }
  }
  sheet.appendRow([safeCell_(key), safeCell_(value), now]);
  return { success: true };
}

// ════════════════════════════════════════════════════════════════
// 직원정보 동기화 (관리자)
//  · 사번 기준으로 추가·갱신. 행을 지우지 않음 (퇴사자도 남김 → 교육기록 조회 가능)
//  · "전체 명단"으로 올린 경우에만, 명단에 없는 재직자를 '퇴사(명단없음)'으로 표시
//  · 교육·보호구 기록은 별도 파일/시트라 동기화가 건드리지 않음
// ════════════════════════════════════════════════════════════════
const EMP_NEW_HEADER = ['사번','이름','부서','입사일','재직상태','퇴사일','이메일','직위','최초확인일','최종확인일'];

function todayKst_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function nowKst_() { return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss"); }

// 엑셀 붙여넣기·인사 사이트 결과(헤더 + 행 배열)를 직원 객체로 변환
function rowsToEmployees_(headers, rows) {
  // 항목마다 해당하는 열을 모두 찾고, 값이 있는 첫 열을 사용 (예: 사번이 empNo·empCode로 섞여 있어도 인식)
  const cols = {};
  Object.keys(EMP_COLS).forEach(f => {
    cols[f] = EMP_COLS[f].map(k => headers.map(h => String(h).trim()).indexOf(k)).filter(i => i >= 0);
  });
  if (!cols.name.length) throw new Error('이름(성명) 열을 찾지 못했습니다. 첫 줄에 열 제목을 포함해 주세요.');
  return rows.map(r => {
    const e = {};
    Object.keys(EMP_COLS).forEach(f => {
      const i = cols[f].find(c => String(r[c] == null ? '' : r[c]).trim() !== '');
      e[f] = i === undefined ? '' : String(r[i]).trim();
    });
    e.joinDate = normDate_(e.joinDate);
    e.leaveDate = normDate_(e.leaveDate);
    return e;
  }).filter(e => e.name);
}
function normDate_(v) {
  const s = String(v || '').trim();
  const m = s.match(/^(\d{4})[.\-\/년\s]*(\d{1,2})[.\-\/월\s]*(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : s;
}

/* v20.3 직원목록 ↔ 인사 사이트 합치기 (인사 사이트 우선)
   · 사번은 숫자 6자리 이상만 사번으로 봄 — '#N/A' · 빈칸 · '-'는 사번 없음 → 인사 사이트 사번으로 자동 채움
   · 찾는 순서: 사번 → 이름+입사일 → (시트 쪽 사번이 없을 때) 이름+부서가 한 명
   · 시트에 같은 사번 줄이 여러 개면 한 줄로 합침 (빈 칸은 다른 줄 값으로 채우고 나머지 줄 삭제)
   · dry: 시트를 바꾸지 않고 바뀔 내용만 돌려줌 (화면 미리보기) */
function syncEmployees_(incoming, fullList, dry) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('서버가 바쁩니다. 잠시 후 다시 시도하세요.');
  try {
    let sheet = findEmpSheet_();
    if (!sheet) { sheet = SS.insertSheet('직원목록'); sheet.appendRow(EMP_NEW_HEADER); }
    if (sheet.getLastRow() === 0) sheet.appendRow(EMP_NEW_HEADER);
    // 없는 열은 끝에 추가 (기존 열 순서는 유지)
    let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
    let idx = empColIndex_(headers);
    Object.keys(EMP_COLS).forEach(f => {
      if (idx[f] < 0) { headers.push(EMP_COLS[f][0]); sheet.getRange(1, headers.length).setValue(EMP_COLS[f][0]); }
    });
    idx = empColIndex_(headers);
    const width = headers.length;
    const last = sheet.getLastRow();
    const data = last > 1 ? sheet.getRange(2, 1, last - 1, width).getValues() : [];

    const today = todayKst_();
    const validNo = v => /^\d{6,}$/.test(String(v == null ? '' : v).trim());
    const noKey = v => validNo(v) ? 'no:' + String(v).trim() : '';
    const nmKey = (name, joinDate) => 'nm:' + String(name).trim() + '|' + normDate_(fmtDate_(joinDate));
    const ndKey = (name, dept) => 'nd:' + String(name).trim() + '|' + baseDept_(fmtDate_(dept));
    const details = { filledNo: [], merged: [], deleted: 0 };
    // ① 같은 사번 여러 줄 → 한 줄 (가장 많이 채워진 줄을 남기고 빈 칸은 다른 줄 값으로)
    const groups = {};
    data.forEach((r, i) => { const k = noKey(r[idx.empNo]); if (k) (groups[k] = groups[k] || []).push(i); });
    const drop = new Set();
    Object.keys(groups).forEach(k => {
      const g = groups[k];
      if (g.length < 2) return;
      const filled = i => data[i].filter(v => String(v == null ? '' : v).trim()).length;
      const keep = g.slice().sort((a, b) => filled(b) - filled(a) || b - a)[0];
      g.forEach(i => {
        if (i === keep) return;
        data[i].forEach((v, c) => { if (!String(data[keep][c] == null ? '' : data[keep][c]).trim() && String(v == null ? '' : v).trim()) data[keep][c] = v; });
        drop.add(i);
      });
      details.merged.push({ no: String(data[keep][idx.empNo]), name: String(data[keep][idx.name]), rows: g.length });
    });
    const origLen = data.length;
    if (drop.size) { const kept = data.filter((_, i) => !drop.has(i)); data.length = 0; kept.forEach(r => data.push(r)); details.deleted = drop.size; }
    const pos = {}, ndCount = {};
    data.forEach((r, i) => {
      const kn = noKey(r[idx.empNo]);
      if (kn) pos[kn] = i;
      const km = nmKey(r[idx.name], r[idx.joinDate]);
      if (pos[km] === undefined) pos[km] = i;
      if (!kn && String(r[idx.name]).trim()) { const kd = ndKey(r[idx.name], r[idx.dept]); ndCount[kd] = (ndCount[kd] || 0) + 1; pos[kd] = i; }
    });
    const rowKey = r => noKey(r[idx.empNo]) || nmKey(r[idx.name], r[idx.joinDate]);

    // 부서 이름: 매핑 시트 적용 → 앱에 없는 이름은 매핑 시트에 '확인 필요'로 추가
    const dmap = readDeptMap_();
    const known = knownAppDepts_();
    const unknown = {};
    incoming.forEach(e => {
      const raw = String(e.dept || '').trim();
      const n = normDept_(raw);
      if (!n) return;
      if (dmap[n]) { e.dept = dmap[n]; return; }
      if (known[n]) { e.dept = known[n]; return; }   // 띄어쓰기만 다른 경우 앱 이름으로 통일
      if (!(n in dmap)) unknown[n] = raw;
    });
    const unknownNames = Object.keys(unknown).map(k => unknown[k]).sort();
    if (unknownNames.length && !dry) {
      const msh = deptMapSheet_();
      unknownNames.forEach(raw => msh.appendRow([safeCell_(raw), '', '확인 필요: 부서인증·chemicals에 없는 이름 (같은 부서면 앱 부서명 입력, 새 부서면 비워 두기)']));
    }

    const seen = new Set();
    const summary = { added: 0, updated: 0, resigned: 0, unchanged: 0, newEmployees: [], unknownDepts: unknownNames, deptMoves: [] };
    const chg = [];   // v21.61 변경 기록 (이메일 · 직위는 값 없이 '바뀜'만)
    const LBL = { name: '이름', dept: '부서', joinDate: '입사일', status: '재직상태', leaveDate: '퇴사일', email: '이메일', position: '직위' };
    incoming.forEach(e => {
      const kn = noKey(e.empNo), km = nmKey(e.name, e.joinDate), kd = ndKey(e.name, e.dept);
      let at = kn ? pos[kn] : undefined;
      if (at === undefined && pos[km] !== undefined) {
        // 이름+입사일이 같아도 양쪽 사번이 다르면 다른 사람
        const other = noKey(data[pos[km]][idx.empNo]);
        if (!kn || !other) at = pos[km];
      }
      // 시트 쪽 사번이 #N/A · 빈칸이고 입사일 표기가 달라도(예: 9/1) 같은 부서에 같은 이름이 한 명이면 같은 사람
      if (at === undefined && kn && ndCount[kd] === 1 && !noKey(data[pos[kd]][idx.empNo])) at = pos[kd];
      if (at !== undefined && kn && !noKey(data[at][idx.empNo])) {
        details.filledNo.push({ name: e.name, dept: e.dept, no: e.empNo, was: String(data[at][idx.empNo] || '') });
        data[at][idx.empNo] = e.empNo;
        pos[kn] = at;
        e._filled = true;
      }
      if (at !== undefined) seen.add(rowKey(data[at]));
      if (at === undefined) {
        const row = new Array(width).fill('');
        ['empNo','name','dept','joinDate','leaveDate','email','position'].forEach(f => { row[idx[f]] = e[f] || ''; });
        row[idx.status] = e.status || '재직';
        row[idx.firstSeen] = today;
        row[idx.lastSeen] = today;
        if (kn) pos[kn] = data.length;
        pos[km] = data.length;
        seen.add(rowKey(row));
        data.push(row);
        summary.added++;
        summary.newEmployees.push({ name: e.name, dept: e.dept, joinDate: e.joinDate });
        chg.push(['추가', e.empNo || '', e.name, e.dept, '입사일 ' + (e.joinDate || '-') + (e.status && e.status !== '재직' ? ' · ' + e.status : '')]);
        return;
      }
      const row = data[at];
      const wasStatus = idx.status >= 0 ? fmtDate_(row[idx.status]) : '';   // v21.95 재입사 판단용
      let changed = false;
      const fromDept = fmtDate_(row[idx.dept]);
      if (e.dept && fromDept && baseDept_(fromDept) !== baseDept_(e.dept)) summary.deptMoves.push({ no: e.empNo || String(row[idx.empNo] || ''), name: e.name || String(row[idx.name] || ''), from: fromDept, to: e.dept });
      const parts = [];
      ['name','dept','joinDate','status','leaveDate','email','position'].forEach(f => {
        if (!e[f]) return;
        const was = fmtDate_(row[idx[f]]);
        if (was !== e[f]) { row[idx[f]] = e[f]; changed = true; parts.push(f === 'email' || f === 'position' ? LBL[f] + ' 바뀜' : LBL[f] + ' ' + (was || '빈칸') + ' → ' + e[f]); }
      });
      if (!e.status && isResigned_({ status: fmtDate_(row[idx.status]) })) { row[idx.status] = '재직'; changed = true; parts.push('재입사 (퇴사 → 재직)'); }   // 재입사
      // v21.95 재입사(퇴사 → 재직 · 휴직): 옛 퇴사일이 남아 있으면 다시 퇴사자로 보이므로 지움 (인사 사이트가 새 퇴사일을 준 경우는 그대로)
      if (idx.leaveDate >= 0 && !e.leaveDate && fmtDate_(row[idx.leaveDate]) && !/퇴사|퇴직/.test(String(row[idx.status] || '')) && /퇴사|퇴직/.test(wasStatus)) {
        row[idx.leaveDate] = ''; changed = true; parts.push('옛 퇴사일 지움 (재입사)');
      }
      if (e._filled) parts.push('사번 채움');
      if (parts.length) chg.push([parts.some(t => /^부서 /.test(t)) ? '부서이동' : '변경', e.empNo || String(row[idx.empNo] || ''), e.name || String(row[idx.name] || ''), e.dept || fromDept, parts.join(' · ')]);
      row[idx.lastSeen] = today;
      if (changed || e._filled) summary.updated++; else summary.unchanged++;
    });

    if (fullList) {
      data.forEach(row => {
        if (seen.has(rowKey(row)) || isResigned_({ status: fmtDate_(row[idx.status]) })) return;
        row[idx.status] = '퇴사(명단없음)';
        if (!fmtDate_(row[idx.leaveDate])) row[idx.leaveDate] = today;
        summary.resigned++;
        chg.push(['퇴사표시', String(row[idx.empNo] || ''), String(row[idx.name] || ''), fmtDate_(row[idx.dept]), '인사 사이트 전체 명단에 없음 → 퇴사(명단없음)']);
      });
    }
    // v21.44 근무지 지정은 인사 부서 안의 작업장 → 인사 부서가 바뀌면 자동 해제 (바뀌지 않은 사람 · 새 직원의 근무지는 건드리지 않음)
    summary.unitRelease = [];
    try {
      const um = SS.getSheetByName(UNIT_SHEET);
      if (um && um.getLastRow() > 1 && summary.deptMoves.length) {
        const uv = um.getRange(2, 1, um.getLastRow() - 1, UNIT_HEADER.length).getDisplayValues();
        summary.deptMoves.forEach(m => uv.forEach((r, i) => {
          if (String(r[7]).trim() || !String(r[3]).trim()) return;
          const no = String(r[0]).replace(/^'/, '').trim();
          const same = (/^\d{6,}$/.test(String(m.no)) && no === String(m.no)) || (String(r[1]).trim() === m.name && sameDept_(deptAlias_(r[2]), deptAlias_(m.from)));
          if (same && !sameDept_(deptAlias_(r[2]), deptAlias_(m.to)) && !summary.unitRelease.some(x => x.row === i + 2))
            summary.unitRelease.push({ row: i + 2, no: m.no, name: m.name, unit: String(r[3]).trim(), from: m.from, to: m.to });
        }));
      }
    } catch (_) {}
    summary.filledNo = details.filledNo;
    summary.merged = details.merged;
    summary.deleted = details.deleted;
    summary.missingNo = data.filter(r => String(r[idx.name]).trim() && !noKey(r[idx.empNo]) && !isResigned_({ status: fmtDate_(r[idx.status]) }))
      .map(r => ({ name: String(r[idx.name]), dept: fmtDate_(r[idx.dept]), no: String(r[idx.empNo] || '') }));
    if (dry) return Object.assign(summary, { dry: true });
    if (idx.empNo >= 0 && data.length) sheet.getRange(2, idx.empNo + 1, data.length, 1).setNumberFormat('@');   // 사번 앞자리 0 · 숫자 변환 방지
    if (data.length) {
      sheet.getRange(2, 1, data.length, width).setValues(data.map(r => r.map(v => v instanceof Date ? v : safeCell_(v))));
    }
    if (origLen > data.length) sheet.deleteRows(data.length + 2, origLen - data.length);   // 합친 중복 줄 (아래쪽 남은 줄) 삭제
    // v21.10 부서 이동 기록 (이동일 = 반영한 날 · 교육 기준 판단용)
    if (summary.deptMoves.length) {
      let mv = SS.getSheetByName('부서이동기록');
      if (!mv) { mv = SS.insertSheet('부서이동기록'); mv.appendRow(['반영일', '사번', '이름', '이전 부서', '새 부서', '비고']); }
      summary.deptMoves.forEach(m => mv.appendRow([today, "'" + m.no, safeCell_(m.name), safeCell_(m.from), safeCell_(m.to), '인사 사이트 동기화']));
    }
    if (summary.unitRelease.length) {
      const um = SS.getSheetByName(UNIT_SHEET);
      summary.unitRelease.forEach(u => um.getRange(u.row, 8).setValue(safeCell_(today + ' 인사 부서이동 자동 해제 (' + u.from + ' → ' + u.to + ')')));
    }
    try {
      if (details.deleted) chg.push(['중복합침', '', '', '', '같은 사번 ' + details.deleted + '줄을 합침']);
      (unknownNames || []).forEach(n => chg.push(['모르는 부서', '', '', n, '부서매핑 시트에 확인 필요로 추가']));
      empLogWrite_(chg, summary, fullList);
    } catch (_) {}
    setAdminCfg({ key: 'emp_last_sync', value: nowKst_() + ' (추가 ' + summary.added + ' · 변경 ' + summary.updated + (summary.deptMoves.length ? ' · 부서이동 ' + summary.deptMoves.length : '') + (summary.unitRelease.length ? ' · 근무지해제 ' + summary.unitRelease.length : '') + ' · 퇴사표시 ' + summary.resigned +
      (details.filledNo.length ? ' · 사번채움 ' + details.filledNo.length : '') + (details.deleted ? ' · 중복합침 ' + details.deleted : '') + ')' });
    return summary;
  } finally {
    lock.releaseLock();
  }
}

// v21.61 직원 동기화 기록 (시트 '직원동기화기록' · 1년 지나면 자동 삭제) — 동기화마다 요약 한 줄 + 바뀐 사람마다 한 줄
const EMP_LOG = '직원동기화기록', EMP_LOG_HEADER = ['일시', '방식', '구분', '사번', '이름', '부서', '내용'];
let EMP_SYNC_MODE = '화면 합치기';
function empLogWrite_(chg, summary, fullList) {
  let sh = SS.getSheetByName(EMP_LOG);
  if (!sh) { sh = SS.insertSheet(EMP_LOG); sh.appendRow(EMP_LOG_HEADER); sh.setFrozenRows(1); }
  const now = nowKst_().replace('T', ' '), mode = EMP_SYNC_MODE + (fullList ? ' (전체)' : '');
  const rows = [[now, mode, '요약', '', '', '', '추가 ' + summary.added + ' · 변경 ' + summary.updated + ' · 부서이동 ' + summary.deptMoves.length + ' · 퇴사표시 ' + summary.resigned + (chg.length ? '' : ' · 바뀐 것 없음')]]
    .concat(chg.slice(0, 500).map(c => [now, mode].concat(c.map(v => safeCell_(String(v == null ? '' : v))))));
  rows.forEach(r => { r[3] = r[3] ? "'" + String(r[3]).replace(/^'/, '') : ''; });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, EMP_LOG_HEADER.length).setValues(rows);
  empLogPrune_(sh);
}
function empLogPrune_(sh) {
  const n = sh.getLastRow() - 1; if (n < 1) return 0;
  const cut = addDays_(todayKst_(), -365), v = sh.getRange(2, 1, n, 1).getDisplayValues();
  let k = 0; while (k < v.length && String(v[k][0]).slice(0, 10) < cut) k++;
  if (k) sh.deleteRows(2, k);
  return k;
}
// 확인 필요: 퇴사(명단없음) · 사번 없는 재직자 · 모르는 부서 · 같은 부서 같은 이름
function empReview_(days) {
  const list = readEmployees_() || [];
  const act = list.filter(e => !isResigned_(e));
  const out = { noList: [], noNo: [], unknownDepts: [], dupNames: [], log: [] };
  list.forEach(e => { if (/명단없음/.test(e.status || '')) out.noList.push({ no: e.empNo, name: e.name, dept: e.dept, date: e.leaveDate }); });
  act.forEach(e => { const no = String(e.empNo || '').replace(/^'/, '').trim(); if (!no || /#N\/A|^-+$/i.test(no)) out.noNo.push({ no: e.empNo, name: e.name, dept: e.dept, join: e.joinDate }); });
  const m = {}; act.forEach(e => { const k = String(e.dept).trim() + '|' + String(e.name).trim(); (m[k] = m[k] || []).push(e.empNo || ''); });
  Object.keys(m).forEach(k => { if (m[k].length > 1) out.dupNames.push({ dept: k.split('|')[0], name: k.split('|')[1], n: m[k].length, nos: m[k].join(', ') }); });
  try {
    const msh = SS.getSheetByName('부서매핑');
    if (msh && msh.getLastRow() > 1) msh.getRange(2, 1, msh.getLastRow() - 1, 3).getDisplayValues().forEach(r => { if (/확인 필요/.test(r[2]) && !String(r[1]).trim()) out.unknownDepts.push(String(r[0]).trim()); });
  } catch (_) {}
  const sh = SS.getSheetByName(EMP_LOG);
  if (sh && sh.getLastRow() > 1) {
    const cut = addDays_(todayKst_(), -(days || 30)), n = sh.getLastRow() - 1, from = Math.max(2, sh.getLastRow() - 1999);
    out.log = sh.getRange(from, 1, sh.getLastRow() - from + 1, EMP_LOG_HEADER.length).getDisplayValues().filter(r => String(r[0]).slice(0, 10) >= cut).reverse().slice(0, 600)
      .map(r => ({ at: r[0], mode: r[1], kind: r[2], no: String(r[3]).replace(/^'/, ''), name: r[4], dept: r[5], text: r[6] }));
  }
  out.total = out.noList.length + out.noNo.length + out.unknownDepts.length + out.dupNames.length;
  return out;
}
// 아침 자동 확인 뒤: 확인 필요가 새로 생겼으면 보건관리자에게 숫자만 메일 (같은 내용이면 다시 안 보냄)
function empReviewMail_() {
  const cfg = sysCfg_(); if (!cfg.adminEmail) return false;
  const r = empReview_(1);
  const key = sha256Hex_(JSON.stringify([r.noList.map(x => x.no + x.name), r.noNo.map(x => x.name + x.dept), r.unknownDepts, r.dupNames.map(x => x.dept + x.name)])).slice(0, 16);
  if (!r.total || (getAdminCfg().data || {}).emp_review_key === key) return false;
  setAdminCfg({ key: 'emp_review_key', value: key });
  MailApp.sendEmail({ to: cfg.adminEmail, name: '부민병원 보건관리', subject: '[보건관리] 직원 동기화 확인 필요 ' + r.total + '건',
    htmlBody: '<div style="font-family:sans-serif;font-size:14px;line-height:1.7"><p>인사 사이트와 직원목록을 맞추다가 사람이 확인해야 할 것이 있습니다.</p><ul>' +
      (r.noList.length ? '<li>인사 사이트 명단에 없어 퇴사로 표시한 직원 <b>' + r.noList.length + '명</b></li>' : '') + (r.noNo.length ? '<li>사번이 없는 재직자 <b>' + r.noNo.length + '명</b></li>' : '') +
      (r.unknownDepts.length ? '<li>앱에 없는 부서 이름 <b>' + r.unknownDepts.length + '개</b></li>' : '') + (r.dupNames.length ? '<li>같은 부서에 같은 이름 <b>' + r.dupNames.length + '건</b></li>' : '') +
      '</ul><p>관리자 모드 → 직원정보관리 → <b>동기화 확인 필요</b>에서 이름을 확인하세요. (이 메일에는 이름을 적지 않습니다)</p></div>' });
  return true;
}
// v21.61 퇴사자 개인정보 보관 기간 정리: 퇴사 후 N년 지난 직원의 이메일 · 입사일 · 직위를 지움 (사번 · 이름 · 부서 · 퇴사일은 남김)
//  · 신규입사알림: 만든 지 N년 지난 줄의 부서장 이메일 · 회신메모를 지움
function empPurge_(years, apply) {
  years = Math.max(1, Math.min(20, parseInt(years, 10) || 3));
  const cut = addDays_(todayKst_(), -Math.round(years * 365.25)), out = { years: years, cut: cut, emp: [], nh: 0 };
  const sh = findEmpSheet_();
  if (sh && sh.getLastRow() > 1) {
    const v = sh.getDataRange().getValues(), idx = empColIndex_(v[0].map(h => String(h).trim()));
    const clr = ['email', 'joinDate', 'position'].map(f => idx[f]).filter(i => i >= 0), hit = [];
    v.slice(1).forEach((row, i) => {
      if (!isResigned_({ status: fmtDate_(row[idx.status]) })) return;
      const d = fmtDate_(row[idx.leaveDate] || '') || fmtDate_(idx.lastSeen >= 0 ? row[idx.lastSeen] : '');
      if (!/^\d{4}-\d{2}-\d{2}/.test(d) || d.slice(0, 10) >= cut) return;
      if (!clr.some(c => String(row[c] || '').trim())) return;
      out.emp.push({ row: i + 2, name: String(row[idx.name] || ''), dept: fmtDate_(row[idx.dept]), leave: d.slice(0, 10) });
      hit.push(i + 1);
    });
    if (apply && hit.length) clr.forEach(c => {   // 열마다 한 번에 쓰기
      const col = v.slice(1).map(r => [r[c] instanceof Date ? r[c] : r[c]]);
      hit.forEach(k => { col[k - 1] = ['']; });
      sh.getRange(2, c + 1, col.length, 1).setValues(col);
    });
  }
  const nh = SS.getSheetByName(NH_SHEET);
  if (nh && nh.getLastRow() > 1) {
    const h = nh.getRange(1, 1, 1, nh.getLastColumn()).getValues()[0].map(String), iC = h.indexOf('생성일시'), iE = h.indexOf('부서장이메일'), iM = h.indexOf('회신메모');
    if (iC >= 0) nh.getRange(2, 1, nh.getLastRow() - 1, h.length).getDisplayValues().forEach((r, i) => {
      if (String(r[iC]).slice(0, 10) >= cut || !((iE >= 0 && r[iE]) || (iM >= 0 && r[iM]))) return;
      out.nh++;
      if (apply) { if (iE >= 0) nh.getRange(i + 2, iE + 1).setValue(''); if (iM >= 0) nh.getRange(i + 2, iM + 1).setValue(''); }
    });
  }
  if (apply) {
    setAdminCfg({ key: '개인정보보관년수', value: String(years) });
    try { EMP_SYNC_MODE = '보관 기간 정리'; empLogWrite_([['정리', '', '', '', '퇴사 ' + years + '년 지난 직원 ' + out.emp.length + '명 이메일 · 입사일 · 직위 지움 · 신규입사알림 ' + out.nh + '줄 부서장 이메일 · 메모 지움']], { added: 0, updated: 0, deptMoves: [], resigned: 0 }, false); } catch (_) {}
  }
  out.emp = out.emp.map(x => ({ name: x.name, dept: x.dept, leave: x.leave }));
  return Object.assign({ success: true, applied: !!apply }, out);
}
function empStatus_() {
  const list = readEmployees_() || [];
  const cfg = getAdminCfg().data || {};
  return {
    success: true,
    total: list.length,
    active: list.filter(e => !isResigned_(e) && !/휴직/.test(e.status || '')).length,
    leave: list.filter(e => /휴직/.test(e.status || '')).length,
    resigned: list.filter(isResigned_).length,
    lastSync: cfg.emp_last_sync || '',
    hrAuto: hrAutoReady_(),
    hrConnector: hrConnectorReady_(),
    hrSite: PROPS.getProperty('FB_SITE_URL') || '',
    dailyOn: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'dailyCheck'),
    hrLastError: cfg.hr_last_error || '',
    hrReads: String(cfg.hr_reads || '').indexOf(todayKst_() + '|') === 0 ? parseInt(String(cfg.hr_reads).split('|')[1], 10) || 0 : 0,
    hrLastFull: cfg.hr_last_full || '', hrLastCheck: cfg.hr_last_check || '',
    deptCheck: deptCheck_(list),
    zeroLogin: zeroLoginDepts_(list),
    serverVersion: SERVER_VERSION,
    keepYears: parseInt(cfg['개인정보보관년수'] || '3', 10) || 3,
  };
}

// 재직 중인 직원이 있는 부서별: 로그인 가능 · 부서장 메일 · 사용 물질 수
function deptCheck_(list) {
  const auth = readAuthRows_();
  const emails = deptEmails_();
  const chemMap = handlingDepts_();
  const counts = {};
  list.filter(e => !isResigned_(e) && e.dept).forEach(e => {
    const k = normDept_(e.dept);
    (counts[k] = counts[k] || { dept: e.dept, staff: 0 }).staff++;
  });
  return Object.keys(counts).sort().map(k => {
    const c = counts[k];
    const a = auth.find(r => sameDept_(r.dept, c.dept));
    const chems = chemsForDept_(chemMap, c.dept);
    const em = Object.keys(emails).find(k => sameDept_(k, c.dept));
    return { dept: c.dept, staff: c.staff, login: !!(a && a.active && a.pin), email: !!(em && emails[em]),
             chems: chems ? chems.length : 0 };
  });
}

// ════════════════════════════════════════════════════════════════
// 인사 사이트 연결 (Firebase: 이메일·비밀번호 로그인 → Firestore 또는 Realtime Database 조회)
//  · 연결 정보(apiKey·projectId·데이터 위치)는 시트 메뉴 ④에서 입력 → 스크립트 속성(비공개)에 저장
//  · 수동: 관리자가 화면에서 비밀번호 입력 → 이 요청에만 사용, 저장하지 않음. 메일 발송 없음
//  · 자동(매일): 메뉴 ④에서 저장한 아이디·비밀번호 사용 → 이때만 신규입사 알림 메일 발송
// ════════════════════════════════════════════════════════════════
function fbCfg_() {
  return {
    apiKey: PROPS.getProperty('FB_API_KEY') || '',
    projectId: PROPS.getProperty('FB_PROJECT_ID') || '',
    dbUrl: PROPS.getProperty('FB_DB_URL') || '',
    mode: PROPS.getProperty('FB_MODE') || 'firestore',      // firestore | rtdb
    path: PROPS.getProperty('FB_PATH') || '',               // 예: employees
    fullList: PROPS.getProperty('FB_FULL_LIST') === 'Y',    // Y면 사이트에 없는 재직자를 퇴사로 표시
    // 휴직 기록 위치 (휴직자관리: leaves). 직원 위치가 employees_public이면 기본으로 leaves 사용
    leavePath: PROPS.getProperty('FB_LEAVE_PATH') || (PROPS.getProperty('FB_PATH') === 'employees_public' ? 'leaves' : ''),
    fieldMap: (function () { try { return JSON.parse(PROPS.getProperty('FB_FIELD_MAP') || '{}'); } catch (_) { return {}; } })(),
  };
}
function hrConnectorReady_() {
  const c = fbCfg_();
  return !!(c.apiKey && c.path && (c.mode === 'rtdb' ? c.dbUrl : c.projectId));
}
function hrAutoReady_() {
  return hrConnectorReady_() && !!PROPS.getProperty('HR_ID') && !!PROPS.getProperty('HR_PW');
}

function fbSignIn_(c, email, password) {
  const res = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=' + encodeURIComponent(c.apiKey), {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ email: email, password: password, returnSecureToken: true }),
  });
  const j = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() !== 200 || !j.idToken) {
    const code = (j.error && j.error.message) || ('HTTP ' + res.getResponseCode());
    const msg = /INVALID_PASSWORD|INVALID_LOGIN_CREDENTIALS|EMAIL_NOT_FOUND/.test(code) ? '인사 사이트 아이디 또는 비밀번호가 올바르지 않습니다'
              : /TOO_MANY_ATTEMPTS/.test(code) ? '인사 사이트 로그인 시도가 너무 많아 잠시 막혔습니다'
              : /USER_DISABLED/.test(code) ? '인사 사이트 계정이 비활성화되어 있습니다'
              : '인사 사이트 로그인 실패: ' + code;
    throw new Error(msg);
  }
  return j.idToken;
}

// Firestore 값 → 일반 값 (날짜는 KST yyyy-MM-dd)
function fsValue_(v) {
  if (!v || typeof v !== 'object') return '';
  if ('stringValue' in v) return v.stringValue;
  if ('integerValue' in v) return String(v.integerValue);
  if ('doubleValue' in v) return String(v.doubleValue);
  if ('booleanValue' in v) return v.booleanValue ? 'Y' : 'N';
  if ('timestampValue' in v) return Utilities.formatDate(new Date(v.timestampValue), TZ, 'yyyy-MM-dd');
  if ('nullValue' in v) return '';
  if ('mapValue' in v) { const o = {}; Object.keys((v.mapValue && v.mapValue.fields) || {}).forEach(k => { o[k] = fsValue_(v.mapValue.fields[k]); }); return o; }
  if ('arrayValue' in v) return ((v.arrayValue && v.arrayValue.values) || []).map(fsValue_).join(', ');
  if ('referenceValue' in v) return v.referenceValue.split('/').pop();
  return '';
}

// 조회 실패 사유를 알기 쉽게 (Firebase가 보낸 메시지 포함)
let FB_READS = 0;   // 이번 실행에서 읽은 문서 수 (관리자설정 hr_reads에 날짜별로 더함)
function fbCountReads_(n) {
  FB_READS += n;
  try {
    const t = todayKst_(), cur = String((getAdminCfg().data || {}).hr_reads || '');
    const prev = cur.indexOf(t + '|') === 0 ? parseInt(cur.split('|')[1], 10) || 0 : 0;
    setAdminCfg({ key: 'hr_reads', value: t + '|' + (prev + n) });
  } catch (_) {}
}
const FB_QUOTA_MSG = '인사 사이트(Firebase) 하루 읽기 한도를 넘었습니다. 한도는 매일 오후 4시(한국시간)에 초기화되니 그 뒤에 다시 시도하세요. (휴직자관리 사이트와 한도를 같이 씁니다)';
function fbErr_(res, path) {
  const code = res.getResponseCode();
  if (code === 429 || /RESOURCE_EXHAUSTED|Quota exceeded/i.test(res.getContentText() || '')) return FB_QUOTA_MSG;
  let msg = '';
  try { const j = JSON.parse(res.getContentText() || '{}'); msg = (j.error && (j.error.message || j.error)) || ''; } catch (_) {}
  const hint = code === 403 ? ' → 이 계정에 "' + path + '" 읽기 권한이 없습니다 (데이터 위치 이름 또는 Firebase 보안 규칙 확인)'
             : code === 404 ? ' → 프로젝트 또는 데이터 위치 "' + path + '"를 찾을 수 없습니다'
             : '';
  return '인사 데이터 조회 실패 (HTTP ' + code + (msg ? ', ' + String(msg).slice(0, 150) : '') + ')' + hint;
}

function fbFetchObjects_(c, idToken, path, limit) {
  path = path || c.path;
  const out = [];
  if (c.mode === 'rtdb') {
    const url = c.dbUrl.replace(/\/+$/, '') + '/' + path.split('/').map(encodeURIComponent).join('/') + '.json?auth=' + encodeURIComponent(idToken);
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error(fbErr_(res, path));
    const data = JSON.parse(res.getContentText() || 'null') || {};
    (Array.isArray(data) ? data : Object.keys(data).map(k => Object.assign({ _key: k }, data[k])))
      .forEach(o => { if (o && typeof o === 'object') out.push(o); });
    return limit ? out.slice(0, limit) : out;
  }
  let pageToken = '';
  for (let page = 0; page < 50; page++) {
    const url = 'https://firestore.googleapis.com/v1/projects/' + encodeURIComponent(c.projectId) + '/databases/(default)/documents/' +
      path.split('/').map(encodeURIComponent).join('/') + '?pageSize=' + (limit || 300) + (pageToken ? '&pageToken=' + encodeURIComponent(pageToken) : '');
    const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + idToken }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error(fbErr_(res, path));
    const j = JSON.parse(res.getContentText() || '{}');
    const docs = (j.documents || []).slice(0, limit || undefined);
    fbCountReads_(docs.length || 1);   // 빈 결과도 1건으로 계산됨
    docs.forEach(d => out.push(fbDocObj_(d)));
    if (limit || !j.nextPageToken) break;
    pageToken = j.nextPageToken;
  }
  return out;
}
function fbDocObj_(d) {
  const o = { _key: String(d.name || '').split('/').pop() };
  Object.defineProperty(o, '_raw', { value: d.fields || {}, enumerable: false });
  Object.keys(d.fields || {}).forEach(k => { o[k] = fsValue_(d.fields[k]); });
  return o;
}

/* v20.4 Firestore 조건 조회 (필요한 문서만 읽기 — 하루 읽기 한도 절약)
   filters: [{ field, op: '>=' | '==', value, type: 'stringValue' | 'timestampValue' }] (여러 개면 AND) */
function fbRunQuery_(c, idToken, path, filters) {
  const segs = path.split('/');
  const coll = segs.pop();
  const parent = 'https://firestore.googleapis.com/v1/projects/' + encodeURIComponent(c.projectId) + '/databases/(default)/documents' +
    (segs.length ? '/' + segs.map(encodeURIComponent).join('/') : '');
  const OP = { '>=': 'GREATER_THAN_OR_EQUAL', '==': 'EQUAL', '<=': 'LESS_THAN_OR_EQUAL' };
  const ff = f => ({ fieldFilter: { field: { fieldPath: f.field }, op: OP[f.op],
    value: f.type === 'timestampValue' ? { timestampValue: f.value + 'T00:00:00+09:00' } : { stringValue: f.value } } });
  const where = filters.length === 1 ? ff(filters[0]) : { compositeFilter: { op: 'AND', filters: filters.map(ff) } };
  const res = UrlFetchApp.fetch(parent + ':runQuery', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + idToken },
    payload: JSON.stringify({ structuredQuery: { from: [{ collectionId: coll }], where: where } }),
  });
  if (res.getResponseCode() !== 200) throw new Error(fbErr_(res, path));
  const arr = JSON.parse(res.getContentText() || '[]');
  const docs = (Array.isArray(arr) ? arr : []).filter(x => x && x.document).map(x => x.document);
  fbCountReads_(docs.length || 1);
  return docs.map(fbDocObj_);
}

// 반환: { headers, rows } (rowsToEmployees_가 열 이름으로 사번·이름·부서·입사일 등을 찾음)
function hrFetchEmployees_(id, password) {
  const c = fbCfg_();
  if (!hrConnectorReady_()) throw new Error('인사 사이트 연결 정보가 없습니다 (시트 메뉴 ④에서 설정)');
  if (!id || !password) throw new Error('인사 사이트 아이디와 비밀번호를 입력하세요');
  const idToken = fbSignIn_(c, id, password);
  const objs = fbFetchObjects_(c, idToken);
  let onLeave = {};
  if (c.leavePath) {
    try { onLeave = leaveMap_(fbFetchObjects_(c, idToken, c.leavePath)); }
    catch (e) { onLeave = {}; }   // 휴직 기록을 못 읽어도 직원 명단은 계속 사용
  }
  return hrObjsToRows_(c, objs, onLeave);
}
// 휴직 기록 → { 사번: 휴직종류 } (오늘이 휴직 기간인 것만)
function leaveMap_(list) {
  const today = todayKst_(), m = {};
  list.forEach(l => {
    const code = String(l.empCode || '').trim();
    const st = normDate_(l.start || ''), en = normDate_(l.end || '');
    if (code && (!st || st <= today) && (!en || en >= today)) m[code] = l.type || '휴직';
  });
  return m;
}
function hrObjsToRows_(c, objs, onLeave) {
  // 재직상태가 없으면 퇴사일·휴직 기록으로 계산 (퇴사일이 오늘 이전 → 퇴사, 오늘이 휴직 기간 → 휴직)
  const today = todayKst_();
  try { setAdminCfg({ key: 'hr_status_computed', value: objs.some(o => o.status || o['재직상태']) ? 'N' : 'Y' }); } catch (_) {}
  objs.forEach(o => {
    if (o.status || o['재직상태']) return;
    const code = String(o.empCode || o.empNo || o['사번'] || o._key || '').trim();
    const quit = normDate_(o.quitDate || o.leaveDate || o['퇴사일'] || '');
    o.status = quit && quit <= today ? '퇴사' : (onLeave[code] ? '휴직(' + onLeave[code] + ')' : '재직');
  });
  const flat = objs.map(o => {
    const f = {};
    Object.keys(o).forEach(k => {
      const v = o[k];
      if (v && typeof v === 'object') Object.keys(v).forEach(k2 => { f[k + '.' + k2] = typeof v[k2] === 'object' ? JSON.stringify(v[k2]) : v[k2]; });
      else f[k] = v;
    });
    return f;
  });
  // 주민등록번호 등 민감정보 열은 가져오지 않음 (화면·시트·서버 응답 어디에도 남기지 않음)
  const SENSITIVE = /rrn|jumin|ssn|resident|주민|생년월일|birth|phone|mobile|tel|연락처|전화|주소|address|account|계좌/i;
  const headers = [];
  flat.forEach(f => Object.keys(f).forEach(k => { if (headers.indexOf(k) < 0 && !SENSITIVE.test(k)) headers.push(k); }));
  // 사이트 필드명 → 표준 이름 (메뉴 ④의 필드 매핑, 예: {"성명":"nm"} → nm 열을 이름으로)
  const outHeaders = headers.map(h => {
    const std = Object.keys(c.fieldMap).find(k => c.fieldMap[k] === h);
    return std || h;
  });
  return { headers: outHeaders, rows: flat.map(f => headers.map(h => f[h] === undefined ? '' : String(f[h]))) };
}

/* v20.4 [저장된 계정으로 가져오기] · [인사 사이트와 합치기]: 6시간 안에 읽은 결과를 다시 사용 (스크립트 캐시, 큰 값은 나눠 저장) */
const HR_CACHE_SEC = 6 * 3600;
function bigCachePut_(key, text) {
  const c = CacheService.getScriptCache(), size = 90000, n = Math.ceil(text.length / size);
  if (n > 90) return false;
  for (let i = 0; i < n; i++) c.put(key + ':' + i, text.substr(i * size, size), HR_CACHE_SEC);
  c.put(key + ':n', String(n), HR_CACHE_SEC);
  return true;
}
function bigCacheGet_(key) {
  const c = CacheService.getScriptCache(), n = parseInt(c.get(key + ':n') || '0', 10);
  if (!n) return null;
  let t = '';
  for (let i = 0; i < n; i++) { const p = c.get(key + ':' + i); if (p === null) return null; t += p; }
  return t;
}
/* v21.10: 오래된 결과 재사용 금지 — 아침 자동 전체 동기화(07시대)가 캐시에 넣은 결과를 화면 [합치기]가 6시간 동안 다시 써서
   그 사이 인사 사이트에서 바꾼 부서(예: 혈관센터 → 중환자실)가 반영되지 않던 문제. maxAgeMin 안의 결과만 재사용 */
function hrCacheAgeMin_(at) {
  const t = Date.parse(String(at || '') + '+09:00');
  return isNaN(t) ? 1e9 : (Date.now() - t) / 60000;
}
function hrFetchSavedCached_(fresh, maxAgeMin) {
  if (!fresh) {
    const hit = bigCacheGet_('hrfetch');
    if (hit) { try { const j = JSON.parse(hit); if (hrCacheAgeMin_(j.at) <= (maxAgeMin == null ? 360 : maxAgeMin)) { j.cached = true; return j; } } catch (_) {} }
  }
  const r = hrFetchEmployees_(PROPS.getProperty('HR_ID') || '', PROPS.getProperty('HR_PW') || '');
  r.at = nowKst_();
  bigCachePut_('hrfetch', JSON.stringify(r));
  return r;
}
function hrCacheClear_() { try { CacheService.getScriptCache().remove('hrfetch:n'); } catch (_) {} }

/* v20.4 매일 자동 확인 = 부분 조회 (필요한 문서만, 하루 약 50~100건)
   · 신규 입사: 입사일 >= 오늘 - 기준일수(최소 14일) · 최근 퇴사: 퇴사일 >= 지난 확인일 - 3일 · 현재 휴직: 휴직 종료일 >= 오늘 (+ 빈 종료일)
   · 결과는 직원목록에 부분 반영 (명단에 없는 직원을 퇴사로 바꾸지 않음) · 이상 감지는 주 1회 전체 동기화에서만
   · Firestore가 아니거나 필드를 못 찾으면 null → 호출한 쪽에서 전체 조회 */
const HR_JOIN_FIELDS = ['joinDate', 'hireDate', 'joinDt', 'hireDt', '입사일', 'startDate'];
const HR_QUIT_FIELDS = ['quitDate', 'leaveDate', 'resignDate', 'retireDate', '퇴사일'];
function hrPartialFetch_() {
  const c = fbCfg_();
  if (c.mode !== 'firestore') return null;
  const idToken = fbSignIn_(c, PROPS.getProperty('HR_ID'), PROPS.getProperty('HR_PW'));
  const probe = fbFetchObjects_(c, idToken, c.path, 1);   // 1건만 읽어 필드 이름 · 값 종류 확인
  if (!probe.length) return null;
  const raw = probe[0]._raw || {};
  const jf = HR_JOIN_FIELDS.concat(c.fieldMap.joinDate ? [c.fieldMap.joinDate] : []).find(f => raw[f]);
  const qf = HR_QUIT_FIELDS.concat(c.fieldMap.leaveDate ? [c.fieldMap.leaveDate] : []).find(f => raw[f]);
  if (!jf) return null;
  const typ = f => ('timestampValue' in raw[f]) ? 'timestampValue' : 'stringValue';
  const today = todayKst_(), cfg = getAdminCfg().data || {};
  const since = addDays_(today, -Math.max(sysCfg_().newHireDays || 7, 14));
  const lastCheck = /^\d{4}-\d{2}-\d{2}/.test(cfg.hr_last_check || '') ? String(cfg.hr_last_check).slice(0, 10) : addDays_(today, -7);
  const byKey = {};
  fbRunQuery_(c, idToken, c.path, [{ field: jf, op: '>=', value: since, type: typ(jf) }]).forEach(o => { byKey[o._key] = o; });
  if (qf) fbRunQuery_(c, idToken, c.path, [{ field: qf, op: '>=', value: addDays_(lastCheck, -3), type: typ(qf) }]).forEach(o => { byKey[o._key] = o; });
  let onLeave = null;
  if (c.leavePath) {
    try {
      const lv = fbRunQuery_(c, idToken, c.leavePath, [{ field: 'end', op: '>=', value: today, type: 'stringValue' }])
        .concat(fbRunQuery_(c, idToken, c.leavePath, [{ field: 'end', op: '==', value: '', type: 'stringValue' }]));
      onLeave = leaveMap_(lv);
    } catch (e) { onLeave = null; }
  }
  const objs = Object.keys(byKey).map(k => byKey[k]);
  const r = objs.length ? hrObjsToRows_(c, objs, onLeave || {}) : { headers: [], rows: [] };
  return { headers: r.headers, rows: r.rows, onLeave: onLeave, count: objs.length };
}
// 부분 조회의 휴직 목록으로 직원목록 재직상태 맞추기 (인사 사이트에 재직상태 필드가 없을 때만 — 전체 동기화 때 기록)
function applyLeaveStatus_(onLeave) {
  if (!onLeave || (getAdminCfg().data || {}).hr_status_computed !== 'Y') return 0;
  const sh = findEmpSheet_();
  if (!sh || sh.getLastRow() < 2) return 0;
  const data = sh.getDataRange().getValues();
  const idx = empColIndex_(data[0]);
  if (idx.empNo < 0 || idx.status < 0) return 0;
  let n = 0;
  const logs = [];
  for (let i = 1; i < data.length; i++) {
    const st = String(data[i][idx.status] || ''), code = String(data[i][idx.empNo] || '').trim();
    if (!code || /퇴사|퇴직/.test(st)) continue;
    const want = onLeave[code] ? '휴직(' + onLeave[code] + ')' : (/^휴직/.test(st) ? '재직' : st);
    if (want !== st) {
      sh.getRange(i + 1, idx.status + 1).setValue(want); n++;
      // v21.101 휴직 시작 · 복직도 직원동기화기록에 남김 (예전엔 기록 없이 상태만 바뀌어 원인 추적이 안 됨 · 복직일로 교육 기한 계산)
      logs.push([/휴직/.test(want) ? '휴직' : '복직', code, String(data[i][idx.name] || ''), String(data[i][idx.dept] || ''), '재직상태 ' + (st || '빈칸') + ' → ' + want]);
    }
  }
  if (logs.length) try { empLogAppend_(logs); } catch (_) {}
  return n;
}
// v21.101 요약 없이 바뀐 사람 줄만 직원동기화기록에 추가
function empLogAppend_(chg) {
  let sh = SS.getSheetByName(EMP_LOG);
  if (!sh) { sh = SS.insertSheet(EMP_LOG); sh.appendRow(EMP_LOG_HEADER); sh.setFrozenRows(1); }
  const now = nowKst_().replace('T', ' ');
  const rows = chg.slice(0, 500).map(c => [now, EMP_SYNC_MODE].concat(c.map(v => safeCell_(String(v == null ? '' : v)))));
  rows.forEach(r => { r[3] = r[3] ? "'" + String(r[3]).replace(/^'/, '') : ''; });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, EMP_LOG_HEADER.length).setValues(rows);
}
// v21.101 복직일: 직원동기화기록에서 휴직 → 재직 으로 바뀐 날 (사번 → 가장 최근 날짜)
function returnDates_() {
  const out = {};
  const sh = SS.getSheetByName(EMP_LOG);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, EMP_LOG_HEADER.length).getDisplayValues().forEach(r => {
    const no = String(r[3] || '').replace(/^'/, '').trim(), txt = String(r[6] || '');
    if (!no || !(String(r[2]).trim() === '복직' || /휴직[^·→]*→\s*재직/.test(txt))) return;
    const d = normDate_(String(r[0]).slice(0, 10)) || String(r[0]).slice(0, 10);
    if (!out[no] || out[no] < d) out[no] = d;
  });
  return out;
}

// 메뉴 ④ 1/5 입력 → 연결 정보. 사이트 주소(https://○○.web.app)면 Firebase 호스팅의
// /__/firebase/init.json 에서 자동으로 읽고, 아니면 붙여넣은 firebaseConfig에서 찾음
function fbConfigFromInput_(text) {
  const t = String(text || '').trim();
  if (/^https?:\/\//i.test(t)) {
    const base = t.replace(/[?#].*$/, '').replace(/\/+$/, '');
    const res = UrlFetchApp.fetch(base + '/__/firebase/init.json', { muteHttpExceptions: true });
    let j = null;
    try { j = JSON.parse(res.getContentText() || 'null'); } catch (_) {}
    if (res.getResponseCode() !== 200 || !j || !j.apiKey) {
      throw new Error('사이트 주소에서 연결 정보를 읽지 못했습니다 (HTTP ' + res.getResponseCode() + '). 페이지 소스의 firebaseConfig를 붙여넣어 주세요.');
    }
    return { apiKey: j.apiKey, projectId: j.projectId || '', databaseURL: j.databaseURL || '', site: base };
  }
  const pick = k => { const m = t.match(new RegExp(k + '\\s*["\']?\\s*:\\s*["\']([^"\']+)["\']')); return m ? m[1] : ''; };
  return { apiKey: pick('apiKey'), projectId: pick('projectId'), databaseURL: pick('databaseURL'), site: '' };
}

function saveHrCredentials() {
  const ui = SpreadsheetApp.getUi();
  const ask = (title, msg, def) => {
    const r = ui.prompt(title, msg + (def ? '\n(현재: ' + def + ' — 비우면 유지)' : ''), ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) throw new Error('취소');
    return r.getResponseText().trim() || def || '';
  };
  try {
    const c = fbCfg_();
    const cfgText = ask('인사 사이트(Firebase) 연결 1/5', '휴직자관리 사이트 주소를 넣으세요 (예: https://bumin-leave.web.app)\n또는 페이지 소스의 firebaseConfig 내용을 붙여넣어도 됩니다', c.apiKey ? '저장됨' : '');
    if (cfgText && cfgText !== '저장됨') {
      const fc = fbConfigFromInput_(cfgText);
      if (!fc.apiKey) throw new Error('apiKey를 찾지 못했습니다');
      PROPS.setProperty('FB_API_KEY', fc.apiKey);
      if (fc.projectId) PROPS.setProperty('FB_PROJECT_ID', fc.projectId);
      if (fc.databaseURL) PROPS.setProperty('FB_DB_URL', fc.databaseURL);
      if (fc.site) PROPS.setProperty('FB_SITE_URL', fc.site);
    }
    PROPS.setProperty('FB_MODE', /^r/i.test(ask('인사 사이트(Firebase) 연결 2/5', '데이터 종류: firestore 또는 rtdb', c.mode)) ? 'rtdb' : 'firestore');
    PROPS.setProperty('FB_PATH', ask('인사 사이트(Firebase) 연결 3/5', '직원 데이터 위치 (휴직자관리 사이트는 employees_public)', c.path || 'employees_public'));
    PROPS.setProperty('HR_ID', ask('인사 사이트(Firebase) 연결 4/5', '자동 로그인 아이디(이메일)', PROPS.getProperty('HR_ID') || ''));
    const pw = ui.prompt('인사 사이트(Firebase) 연결 5/5', '자동 로그인 비밀번호 (스크립트 속성에만 저장, 코드·시트에 남지 않음)\n비우면 기존 값 유지', ui.ButtonSet.OK_CANCEL);
    if (pw.getSelectedButton() !== ui.Button.OK) throw new Error('취소');
    if (pw.getResponseText()) PROPS.setProperty('HR_PW', pw.getResponseText());
  } catch (e) {
    if (String(e.message) !== '취소') ui.alert('저장 실패: ' + e.message);
    return;
  }
  try {   // v20.4: 시험 조회는 1건만 읽음 (하루 읽기 한도 절약)
    const c2 = fbCfg_();
    const one = fbFetchObjects_(c2, fbSignIn_(c2, PROPS.getProperty('HR_ID'), PROPS.getProperty('HR_PW')), c2.path, 1);
    const r = hrObjsToRows_(c2, one, {});
    const list = r.rows.length ? rowsToEmployees_(r.headers, r.rows) : [];
    hrCacheClear_();
    ui.alert('연결 성공: 인사 사이트에서 시험으로 1건을 읽었습니다' + (list.length ? ' (직원으로 인식됨)' : '') + '.\n' +
             '읽은 열: ' + r.headers.slice(0, 15).join(', ') + (r.headers.length > 15 ? ' …' : '') +
             (list.length ? '' : '\n\n이름 열을 찾지 못했습니다. Claude에게 위 열 목록을 알려주면 필드 매핑을 맞춰 드립니다.'));
  } catch (e) {
    ui.alert('연결 정보는 저장했지만 시험 조회에 실패했습니다: ' + e.message);
  }
}
function clearHrCredentials() {
  ['HR_ID', 'HR_PW'].forEach(k => PROPS.deleteProperty(k));
  SpreadsheetApp.getUi().alert('인사 사이트 자동 로그인 아이디·비밀번호를 삭제했습니다. (연결 정보는 유지)');
}

// ════════════════════════════════════════════════════════════════
// 신규입사 알림
//  흐름: 새 입사자 중 화학물질 사용부서 소속 → 부서장 메일([확인하기] 링크)
//        → 부서장 PIN 로그인 후 취급 여부 회신 → '예'면 교육일지 작성
//        → 보건관리자: 관리자 모드에서 회신·미회신·미교육 확인 + 회신 알림 메일
//        → 회신이 없으면 3일마다 재알림 (최대 3회)
// ════════════════════════════════════════════════════════════════
const NH_SHEET = '신규입사알림';
const NH_HEADER = ['알림ID','생성일시','사번','이름','부서','입사일','취급물질','부서장이메일','최초발송','최근재알림',
                   '재알림횟수','회신일시','취급여부','회신메모','교육일지제출일','상태','교육기한','삭제전상태','삭제일시','구분','이전부서','관리자알림'];   // v21.91 관리자알림: 보건관리자에게 메일 보낸 시각   // v21.30 구분: 비우면 신규입사 · '부서이동' (입사일 칸 = 이동일)
// v21.8 관리자 삭제: 시트에서 지우지 않고 상태 '삭제됨' (재알림 · 부서 화면 · 대시보드에서 빠짐, 다시 감지돼도 새로 만들지 않음, 되살리기 가능)
const NH_DELETED = '삭제됨';
const EDU_PERIOD_DAYS = 3;   // 입사일로부터 3일 안에 교육
const NH_MAX_REMIND = 3;

function sysCfg_() {
  const c = getAdminCfg().data || {};
  return {
    appUrl: c['앱주소'] || '',
    adminEmail: c['보건관리자이메일'] || '',
    newHireDays: parseInt(c['신규입사기준일수'] || '7', 10),
    remindDays: parseInt(c['재알림간격일'] || '3', 10),
  };
}

function nhSheet_() {
  let sh = SS.getSheetByName(NH_SHEET);
  if (!sh) { sh = SS.insertSheet(NH_SHEET); sh.appendRow(NH_HEADER); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < NH_HEADER.length) sh.getRange(1, 1, 1, NH_HEADER.length).setValues([NH_HEADER]);   // v21.8 열 추가
  return sh;
}
function nhRows_() {
  const sh = nhSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, NH_HEADER.length).getValues().map((r, i) => {
    const o = { _row: i + 2 };
    NH_HEADER.forEach((h, j) => { o[h] = cellStr_(r[j]); });
    return o;
  });
}
function nhWrite_(o) {
  nhSheet_().getRange(o._row, 1, 1, NH_HEADER.length).setValues([NH_HEADER.map(h => safeCell_(o[h] === undefined ? '' : o[h]))]);
}

// 부서 → 그 부서가 사용하는 화학물질 이름 목록 (chemicals 시트의 부서 열 기준)
function handlingDepts_() {
  const map = {};
  (getChemicals().data || []).forEach(c => {
    (c.departments || []).forEach(d => { (map[d] = map[d] || []).push(c.name); });
  });
  return map;
}
// 그 부서 전용 물질 + (병동이면) chemicals 시트 '병동' 공통 물질. 없으면 null
function chemsForDept_(map, dept) {
  dept = deptAlias_(dept);
  const key = Object.keys(map).find(k => k !== '병동' && sameDept_(k, dept));
  // 시트의 '병동'은 앱 화면과 같은 세부 병동 목록(+ 이름이 '병동'으로 끝나는 부서)에 적용
  const isWard = WARDS.some(w => sameDept_(w, dept)) || /병동(\(.*\))?$/.test(normDept_(dept));
  const list = (key ? map[key] : []).concat(isWard && map['병동'] ? map['병동'] : []);
  return list.length ? list.filter((n, i) => list.indexOf(n) === i) : null;
}

// { 부서: 부서장 이메일 } — 부서인증 시트 1회 읽기
function deptEmails_() {
  const sheet = SS.getSheetByName(AUTH_SHEET);
  const out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const ci = headers.indexOf('부서장 이메일');
  if (ci < 0) return out;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues()
    .forEach(r => { if (String(r[0]).trim()) out[String(r[0]).trim()] = String(r[ci]).trim(); });
  return out;
}

// 부서장 이름 — 부서인증 시트의 '부서장'(또는 '부서장 이름' · '부서장명') 열. 교육일지 교육 실시자 자동 입력용
function deptHead_(dept) {
  const hs = SS.getSheetByName('부서장');   // 별도 '부서장' 시트(부서 · 부서장명)가 있으면 우선
  if (hs && hs.getLastRow() >= 2) {
    const h = hs.getRange(1, 1, 1, hs.getLastColumn()).getValues()[0].map(x => String(x).trim());
    const ni = ['부서장명', '부서장', '이름'].map(x => h.indexOf(x)).find(i => i >= 0);
    if (ni !== undefined) {
      const r = hs.getRange(2, 1, hs.getLastRow() - 1, hs.getLastColumn()).getDisplayValues().find(x => sameDept_(x[0], dept));
      if (r && String(r[ni]).trim()) return String(r[ni]).trim();
    }
  }
  const sheet = SS.getSheetByName(AUTH_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return '';
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const ci = ['부서장', '부서장 이름', '부서장명'].map(h => headers.indexOf(h)).find(i => i >= 0);
  if (ci === undefined) return '';
  const row = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues()
    .find(r => sameDept_(r[0], dept));
  return row ? String(row[ci]).trim() : '';
}

function deptEmail_(dept) {
  const sheet = SS.getSheetByName(AUTH_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return '';
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const ci = headers.indexOf('부서장 이메일');
  if (ci < 0) return '';
  const row = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues()
    .find(r => sameDept_(r[0], dept));
  return row ? String(row[ci]).trim() : '';
}

const NH_LATE_DAYS = 30;   // 신규입사로 보는 최소 기간 (인사 사이트 등록이 늦어도 이 안이면 알림)
/* v21.23 같은 사람 알림이 두 줄 생기던 문제 (11-17 16:31 정미옥 · 김건우 각 2줄 · 메일 2통)
   · 확인이 동시에 두 번 돌면(버튼 두 번 · 두 화면 · 자동 확인과 겹침) 둘 다 '아직 없음'으로 보고 각자 줄을 만들었음
   · 잠금으로 한 번에 하나만 · 사번이 있으면 사번으로 같은 사람 판단 · 이미 생긴 중복 줄은 nhDedupe_가 정리 */
const nhKey_ = o => (o['구분'] === '부서이동' ? 'mv:' + String(o['입사일'] || '') + ':' : '') +   // v21.30 부서이동 알림은 이동마다 따로 (신규입사 알림과 겹치지 않음)
  (/^\d{6,}$/.test(String(o['사번'] || '').trim()) ? 'no:' + String(o['사번']).trim() : 'nm:' + o['이름'] + '|' + normDept_(deptAlias_(o['부서'])));
const nhKind_ = o => o['구분'] === '부서이동' ? '부서이동' : '신규입사';
function detectNewHires_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return [];
  try { return detectNewHiresLocked_(); } finally { lock.releaseLock(); }
}
function detectNewHiresLocked_() {
  const cfg = sysCfg_();
  const map = handlingDepts_();
  const existing = new Set(nhRows_().map(nhKey_));   // 삭제한 알림도 포함 (삭제한 사람을 다시 만들지 않음)
  const today = new Date(todayKst_() + 'T00:00:00');
  // v21.6: 인사 사이트에 늦게 올라온 입사자(예: 10-19 입사 → 10-27 등록)도 잡도록 최소 NH_LATE_DAYS일 전까지 봄
  const from = new Date(today.getTime() - Math.max(cfg.newHireDays, NH_LATE_DAYS) * 86400000);
  // 교육 현황과 같은 기준(교육대상규칙 · 근무지 · 개별 제외 · 이수 기록)으로 '교육 대상이면서 아직 안 받은 사람'만 알림
  let todo = null, st = null;
  try {
    st = eduStatus_({ role: 'admin' });
    todo = {};
    /* v21.91 '이수'도 넣음: 인사 등록(다음날 동기화) 전에 부서가 교육일지를 먼저 내면 이수로 빠져 알림 줄이 아예 안 생겼음
       (12-01 · 12-07 입사자 — 화면에 11-16 뒤 입사자가 없던 원인) → 줄은 만들고 메일만 보내지 않음 */
    (st.people || []).forEach(p => { if (p.status === '미이수' || p.status === '진행중' || p.status === '이수') { todo[(p.no || '') + '|' + p.name] = p; todo['|' + p.name + '|' + p.dept] = p; } });
  } catch (_) { todo = null; }
  const created = [], mailRows = [];
  // v21.65 인사 등록 전에 부서가 교육일지를 낸 신규입사자: 부서장 메일(신규입사 · 화학물질 취급 확인)을 보내지 않음
  //   (같은 이름 · 같은 부서 · 입사 30일 전 이후 일지. 교육 현황이 미이수/진행중이면 알림 줄만 '교육완료'로 남기고, 일지 종류가 다르면 맞추기에서 '교육대기'로 바뀜)
  let ledg = [];
  try { ledg = ledgerRows_().filter(r => !r.bulk); } catch (_) {}
  // v21.99 동명이인 구분 글자(박서영A)를 떼고 맞춤 · 같은 부서 동명이인은 입사일로 (교육 현황과 같은 ledgerOwners_)
  const empAll = readEmployees_() || [];
  let ownJ = new Map();
  try { ownJ = ledgerOwners_(ledg, empAll.filter(e => !isResigned_(e) && e.dept)); } catch (_) {}
  const journalOf = e => (ownJ.get(e) || []).filter(r => String(r.ds).slice(0, 10) >= addDays_(normDate_(e.joinDate), -NH_LATE_DAYS))
    .map(r => String(r.ds).slice(0, 10)).sort()[0] || '';
  let backOf = {};
  try { backOf = returnDates_(); } catch (_) {}
  const fromYmd0 = Utilities.formatDate(from, TZ, 'yyyy-MM-dd');
  empAll.forEach(e => {
    if (isResigned_(e) || !e.joinDate) return;
    if (/휴직/.test(e.status || '')) return;   // v21.101 휴직 중: 교육할 수 없으므로 알림 보류 (복직하면 아래 복직자로 알림)
    const jd = new Date(normDate_(e.joinDate) + 'T00:00:00');
    const back = /^\d{6,}$/.test(String(e.empNo || '')) && backOf[e.empNo] >= fromYmd0 && backOf[e.empNo] > normDate_(e.joinDate) ? backOf[e.empNo] : '';
    if (isNaN(jd.getTime()) || (jd < from && !back)) return;
    const chems = chemsForDept_(map, e.dept);
    if (!chems) return;
    const tp = todo ? (todo[(e.empNo || '') + '|' + e.name] || todo['|' + e.name + '|' + e.dept]) : null;
    if (todo && !tp) return;   // 교육 대상 아님 (규칙 · 개별 제외)
    const isBack = back && jd < from;   // 입사는 오래전 · 최근 복직
    if (isBack && tp && tp.status === '이수') return;   // 복직자는 교육 기록이 없을 때만
    const key = nhKey_({ '사번': e.empNo, '이름': e.name, '부서': e.dept });
    if (existing.has(key)) return;
    existing.add(key);
    const o = { '알림ID': 'NH' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
                '생성일시': nowKst_(), '사번': e.empNo, '이름': e.name, '부서': e.dept, '입사일': isBack ? back : normDate_(e.joinDate),
                '취급물질': chems.slice(0, 30).join(', '), '부서장이메일': deptEmail_(e.dept), '재알림횟수': '0',
                '교육기한': addDays_(isBack ? back : normDate_(e.joinDate), EDU_PERIOD_DAYS) };
    if (isBack) { o['구분'] = '복직'; o['회신메모'] = '복직 (입사 ' + normDate_(e.joinDate) + ') · 교육 기록 없음'; }
    let jd0 = journalOf(e);
    if (!jd0 && tp && tp.status === '이수') jd0 = tp.lastEdu || todayKst_();   // v21.91 교육 현황 이수 (이전 부서 · 수기 기록 포함)
    if (jd0) {   // v21.65 이미 교육일지 제출 → 메일 없이 기록만
      Object.assign(o, { '상태': '취급-교육완료', '취급여부': '예', '교육일지제출일': jd0, '회신메모': '알림 전 교육일지 제출로 확인 — 메일 보내지 않음' });
    }
    nhSheet_().appendRow(NH_HEADER.map(h => safeCell_(o[h] || '')));
    o._row = nhSheet_().getLastRow();
    if (!jd0) {
      o['상태'] = nhSend_(o, false) ? '회신대기' : '이메일없음';
      if (o['상태'] === '회신대기') o['최초발송'] = nowKst_();
      mailRows.push(o);
    }
    nhWrite_(o);
    created.push({ name: o['이름'], dept: o['부서'], status: o['상태'], noMail: !!jd0 });
  });
  /* v21.30 부서이동자도 같은 확인 요청 (예전엔 신규입사자만 → 부서이동으로 새 교육이 필요한 사람에게 알림이 없었음)
     · 교육 현황 '이동 확인 필요'인 사람 = 화학물질 부서로 옮겼는데 기존 기록이 새 부서 물질을 포함하지 않고 확인도 안 된 사람
     · 이동일이 최근 NH_LATE_DAYS일 안 · 새 부서 부서장에게 메일 + 부서 화면 확인 요청 · 교육 기한 = 이동일 + EDU_PERIOD_DAYS */
  try {
    const fromYmd = Utilities.formatDate(from, TZ, 'yyyy-MM-dd');
    const need = {};
    ((st && st.people) || []).forEach(p => { if (p.moveCheck) need[pkey_(p.no, p.name)] = p; });
    deptMoves_().forEach(m => {
      if (m.date < fromYmd) return;
      const p = need[pkey_(m.no, m.name)];
      if (!p || p.moveCheck.date !== m.date || !sameDept_(p.dept, deptAlias_(m.to))) return;
      const o = { '알림ID': 'NH' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
                  '생성일시': nowKst_(), '사번': p.no, '이름': p.name, '부서': p.dept, '입사일': m.date, '구분': '부서이동', '이전부서': m.from,
                  '취급물질': (chemsForDept_(map, p.dept) || []).slice(0, 30).join(', '), '부서장이메일': deptEmail_(p.dept), '재알림횟수': '0',
                  '교육기한': addDays_(m.date, EDU_PERIOD_DAYS) };
      const key = nhKey_(o);
      if (existing.has(key)) return;
      existing.add(key);
      nhSheet_().appendRow(NH_HEADER.map(h => safeCell_(o[h] || '')));
      o._row = nhSheet_().getLastRow();
      o['상태'] = nhSend_(o, false) ? '회신대기' : '이메일없음';
      if (o['상태'] === '회신대기') o['최초발송'] = nowKst_();
      nhWrite_(o);
      mailRows.push(o);
      created.push({ name: o['이름'], dept: o['부서'], status: o['상태'], kind: '부서이동', from: m.from });
    });
  } catch (_) {}
  try { nhAdminMail_(mailRows); } catch (_) {}   // v21.91 보건관리자에게도 메일 (교육일지가 이미 있는 사람은 빼고)
  return created;
}

/* v21.91 신규입사 · 부서이동 알림이 새로 생기면 보건관리자에게 한 통 (이번 확인에서 생긴 것만 · 일지 있는 사람 제외)
   · 메일에는 이름을 적지 않음 (부서 · 입사일 · 교육 기한 · 부서장 메일 여부) → 이름은 앱 [신규입사 알림]에서
   · 보낸 시각은 줄마다 '관리자알림'에 남김 (화면 '메일' 칸) */
function nhAdminMail_(rows) {
  rows = (rows || []).filter(o => o && !o['교육일지제출일']);
  if (!rows.length) return 0;
  const cfg = sysCfg_();
  if (!cfg.adminEmail) return 0;
  const esc = v => String(v || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const tr = rows.map(o => '<tr><td>' + (o['구분'] === '부서이동' || o['구분'] === '복직' ? o['구분'] : '신규입사') + '</td><td>' + esc(o['부서']) + '</td><td>' + esc(o['입사일']) + '</td><td><b>' + esc(o['교육기한']) + '</b></td><td>' +
    (o['최초발송'] ? '보냄' : '부서장 이메일 없음') + '</td></tr>').join('');
  const link = cfg.appUrl ? '<p><a href="' + esc(cfg.appUrl) + '">앱 열기</a> → 관리자 모드 → 신규입사 알림</p>' : '<p>관리자 모드 → 신규입사 알림에서 이름을 확인하세요.</p>';
  MailApp.sendEmail({ to: cfg.adminEmail, name: '부민병원 보건관리', subject: '[보건관리] 교육 대상 신규입사 · 부서이동 ' + rows.length + '명 발견',
    htmlBody: '<div style="font-family:sans-serif;font-size:14px;line-height:1.6"><p>유해화학물질 교육 대상 부서에 새로 온 직원이 있습니다. 아직 교육일지가 없습니다.</p>' +
      '<table style="border-collapse:collapse" cellpadding="6" border="1"><tr><th>구분</th><th>부서</th><th>입사일(이동일)</th><th>교육 기한</th><th>부서장 메일</th></tr>' + tr + '</table>' +
      link + '<p style="color:#64748b;font-size:12px">이 메일에는 이름을 적지 않습니다. 확인 전에 교육일지가 이미 있는 직원은 메일 없이 목록에만 남깁니다.</p></div>' });
  const at = nowKst_();
  rows.forEach(o => { if (o._row) { o['관리자알림'] = at; nhWrite_(o); } });
  return rows.length;
}

function addDays_(ymd, n) {
  const d = new Date(ymd + 'T12:00:00Z');
  if (isNaN(d.getTime())) return '';
  return new Date(d.getTime() + n * 86400000).toISOString().slice(0, 10);
}

function nhSend_(o, isReminder) {
  if (!o['부서장이메일']) return false;
  const cfg = sysCfg_();
  const link = cfg.appUrl ? cfg.appUrl + (cfg.appUrl.indexOf('?') >= 0 ? '&' : '?') + 'nh=' + encodeURIComponent(o['알림ID']) : '';
  const esc = v => String(v || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const mv = o['구분'] === '부서이동';
  const html =
    '<div style="font-family:sans-serif;font-size:14px;line-height:1.6">' +
    (isReminder ? '<p style="color:#b91c1c"><b>[재알림] 아직 회신이 없어 다시 보내드립니다.</b></p>' : '') +
    (mv ? '<p>' + esc(o['부서']) + ' 부서장님, 유해화학물질 사용 부서로 <b>부서이동</b>한 직원이 있습니다. 이전 부서 교육에 이 부서 물질이 없어 <b>작업내용 변경 시 교육</b>이 필요합니다.</p>'
        : o['구분'] === '복직' ? '<p>' + esc(o['부서']) + ' 부서장님, 유해화학물질 사용 부서에 <b>복직</b>한 직원이 있습니다. 이 부서 물질 교육 기록이 없어 교육이 필요합니다.</p>'
        : '<p>' + esc(o['부서']) + ' 부서장님, 유해화학물질 사용 부서에 신규 입사자가 있습니다.</p>') +
    '<table style="border-collapse:collapse" cellpadding="6" border="1">' +
    '<tr><th align="left">이름</th><td>' + esc(o['이름']) + '</td></tr>' +
    (mv ? '<tr><th align="left">이전 부서</th><td>' + esc(o['이전부서']) + '</td></tr>' : '') +
    '<tr><th align="left">' + (mv ? '이동일' : o['구분'] === '복직' ? '복직일' : '입사일') + '</th><td>' + esc(o['입사일']) + '</td></tr>' +
    '<tr><th align="left">교육 기한</th><td><b>' + esc(o['교육기한'] || addDays_(o['입사일'], EDU_PERIOD_DAYS)) + '</b> (' + (mv ? '이동일' : o['구분'] === '복직' ? '복직일' : '입사일') + '로부터 ' + EDU_PERIOD_DAYS + '일)</td></tr>' +
    '<tr><th align="left">부서 사용 물질</th><td>' + esc(o['취급물질']) + '</td></tr></table>' +
    '<p>이 직원이 위 물질을 <b>취급하는지</b> 확인해 주세요. 취급하면 기한 안에 MSDS 교육을 하고 교육일지를 작성해 주세요.</p>' +
    (link ? '<p><a href="' + esc(link) + '" style="display:inline-block;background:#1c3557;color:#fff;padding:10px 18px;border-radius:6px;text-decoration:none">확인하기</a></p>'
          : '<p>앱에 부서 PIN으로 로그인하면 확인 요청이 표시됩니다.</p>') +
    '<p style="color:#64748b;font-size:12px">부민병원 보건관리실 · 이 메일에 답장하지 말고 위 버튼으로 회신해 주세요.</p></div>';
  const opts = { to: o['부서장이메일'], subject: (isReminder ? '[재알림] ' : '') + '[보건관리] ' + (mv ? '부서이동자' : o['구분'] === '복직' ? '복직자' : '신규 입사자') + ' 유해화학물질 취급 확인 요청 - ' + o['이름'],
                 htmlBody: html, name: '부민병원 보건관리' };
  if (cfg.adminEmail) opts.replyTo = cfg.adminEmail;
  MailApp.sendEmail(opts);
  return true;
}

function sendReminders_() {
  const cfg = sysCfg_();
  const now = Date.now();
  let sent = 0;
  const onLeave = new Set((readEmployees_() || []).filter(e => /휴직/.test(e.status || '') && !isResigned_(e)).map(e => String(e.empNo || '')).filter(Boolean));
  nhRows_().forEach(o => {
    if (o['상태'] !== '회신대기') return;
    if (o['사번'] && onLeave.has(String(o['사번']))) return;   // v21.101 휴직 중엔 재알림 보류
    const n = parseInt(o['재알림횟수'] || '0', 10);
    if (n >= NH_MAX_REMIND) return;
    const lastSent = new Date((o['최근재알림'] || o['최초발송']).replace(' ', 'T') + '+09:00').getTime();
    if (isNaN(lastSent) || now - lastSent < cfg.remindDays * 86400000) return;
    if (nhSend_(o, true)) { o['최근재알림'] = nowKst_(); o['재알림횟수'] = String(n + 1); nhWrite_(o); sent++; }
  });
  return sent;
}

function nhList_(s, req) {
  if (s.role === 'admin') { try { nhReconcile_(); } catch (_) {} }   // v21.23 교육 현황과 맞춘 뒤 보여 줌
  const rows = nhRows_().map(o => { const c = Object.assign({}, o); delete c._row; return c; });
  if (s.role === 'admin') return { success: true, data: (req && req.deleted) ? rows : rows.filter(o => o['상태'] !== NH_DELETED) };
  return { success: true, data: rows.filter(o => sameDept_(o['부서'], s.dept) && (o['상태'] === '회신대기' || o['상태'] === '이메일없음' || o['상태'] === '취급-교육대기')) };
}

/* v21.21 같은 회신이 두 번 들어와도(버튼 두 번 누름 · 메일 링크로 다시 회신) 보건관리자 메일은 한 번만
   · 이미 같은 답으로 회신한 알림이면 기록 · 메일 없이 그대로 성공 (already)
   · 답을 바꾼 경우만 다시 기록하고 '회신 변경' 메일 · 동시에 두 번 와도 잠금으로 하나씩 */
function nhAnswer_(req, s) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { success: false, error: '서버가 바쁩니다. 잠시 후 다시 시도하세요.' };
  try { return nhAnswerLocked_(req, s); } finally { lock.releaseLock(); }
}
function nhAnswerLocked_(req, s) {
  const o = nhRows_().find(x => x['알림ID'] === req.id);
  if (!o) return { success: false, status: 404, error: '알림을 찾을 수 없습니다' };
  if (s.role !== 'admin' && !sameDept_(o['부서'], s.dept)) return { success: false, status: 403, error: '다른 부서 알림입니다' };
  if (o['상태'] === NH_DELETED) return { success: false, status: 410, error: '보건관리실에서 삭제한 알림입니다' };
  const handles = req.handles === true;
  const prevAns = String(o['취급여부'] || '');
  const answered = !!o['회신일시'] && o['상태'] !== '회신대기' && o['상태'] !== '이메일없음';   // 다시 보내 회신대기로 돌아간 알림은 새 회신으로 받음
  if (answered && prevAns === (handles ? '예' : '아니오')) return { success: true, status: o['상태'], already: true };
  const changed = answered && !!prevAns;
  o['회신일시'] = nowKst_();
  o['취급여부'] = handles ? '예' : '아니오';
  o['회신메모'] = String(req.memo || '').slice(0, 300);
  o['상태'] = handles ? (o['교육일지제출일'] ? '취급-교육완료' : '취급-교육대기') : '미취급';
  nhWrite_(o);
  const cfg = sysCfg_();
  if (cfg.adminEmail) {
    try {
      MailApp.sendEmail({ to: cfg.adminEmail, name: '부민병원 보건관리',
        subject: '[보건관리] ' + nhKind_(o) + ' ' + (changed ? '회신 변경' : '회신') + ' - ' + o['부서'] + ' ' + o['이름'] + ' (취급: ' + o['취급여부'] + ')',
        htmlBody: '<p>' + o['부서'] + ' ' + o['이름'] + (nhKind_(o) === '부서이동' ? ' (부서이동 ' + o['입사일'] + ' · ' + o['이전부서'] + '에서)' : ' (입사 ' + o['입사일'] + ')') + '</p><p>유해화학물질 취급: <b>' + o['취급여부'] + '</b>' +
                  (o['회신메모'] ? '<br>메모: ' + o['회신메모'].replace(/[<>&]/g, '') : '') + '</p><p>관리자 모드 → 직원정보관리에서 확인하세요.</p>' });
    } catch (e) { /* 메일 실패는 회신 기록에 영향 없음 */ }
  }
  return { success: true, status: o['상태'] };
}

// 교육일지 저장 시: 같은 부서·이름의 '취급-교육대기' 알림을 교육완료로 표시
//   v21.23 회신 전에 일지를 내도 교육완료 (일지를 냈다 = 취급함) · 재알림 멈춤 · 부서 확인 창에서도 빠짐
//          일지 종류가 모자라면(특별교육 대상인데 MSDS 일지) 아래 nhReconcile_가 교육대기로 되돌리고 이유를 적음
function nhMarkEducated_(dept, names) {
  if (!SS.getSheetByName(NH_SHEET)) return;
  eduCacheClear_();
  const set = new Set(names.map(n => String(n).trim()));
  nhRows_().forEach(o => {
    if (!sameDept_(o['부서'], dept) || !set.has(o['이름'])) return;
    if (o['상태'] === NH_DELETED || o['상태'] === '미취급' || o['상태'] === '취급-교육완료') return;
    o['교육일지제출일'] = todayKst_();
    if (o['상태'] === '회신대기' || o['상태'] === '이메일없음') {
      o['취급여부'] = o['취급여부'] || '예';
      o['회신메모'] = '회신 전 교육일지 제출로 확인';
    } else if (/^일지 종류 확인/.test(o['회신메모'] || '')) o['회신메모'] = '';
    o['상태'] = '취급-교육완료';
    nhWrite_(o);
  });
}

/* v21.23 신규입사 알림 ↔ 교육 현황 맞추기 (두 화면이 다른 말을 하던 문제)
   · 교육 현황 '이수'인데 알림이 회신대기 · 교육대기 → 교육완료 (일지 제출일도 채움)
   · 알림은 교육완료인데 교육 현황은 미이수 · 진행중 (예: 특별교육 대상인데 MSDS 일지) → 교육대기로 되돌리고 이유를 메모
   · 같은 사람 알림 여러 줄 → 진행이 가장 많이 된 줄만 두고 나머지는 '삭제됨'(되살리기 가능) */
function nhDedupe_(rows) {
  const best = {}, score = o => (o['회신일시'] ? 4 : 0) + (o['교육일지제출일'] ? 2 : 0) + (o['최초발송'] ? 1 : 0);
  rows.forEach(o => {
    if (o['상태'] === NH_DELETED) return;
    const k = nhKey_(o), b = best[k];
    if (!b) { best[k] = o; return; }
    const keep = score(o) > score(b) ? o : b, drop = keep === o ? b : o;
    best[k] = keep;
    drop['삭제전상태'] = drop['상태'] || ''; drop['상태'] = NH_DELETED; drop['삭제일시'] = nowKst_();
    drop['회신메모'] = '중복 알림 자동 정리 (남긴 줄: ' + keep['알림ID'] + ')';
    drop._dirty = true;
  });
}
/* v21.26 원인 ②: v21.23부터 신규입사 알림 목록을 열 때마다 교육 현황 전체를 새로 계산하고(시트 1번 → 12번 읽기)
   대시보드의 다른 요청과 잠금을 최대 10초씩 기다렸음 → 교육 자료가 바뀐 뒤 한 번만 · 잠겨 있으면 건너뜀 (force: 매일 확인) */
function nhReconcile_(st, force) {
  if (!SS.getSheetByName(NH_SHEET)) return 0;
  const c = CacheService.getScriptCache();
  // 표시: 교육 자료 버전 + 알림 줄 상태 요약 — 둘 다 그대로면 이미 맞춘 것 (알림 시트 한 번 읽기만)
  const rows0 = nhRows_();
  const sig = sha256Hex_(rows0.map(o => o['알림ID'] + o['상태'] + o['교육일지제출일'] + o['사번']).join('|')).slice(0, 16);
  const mark = 'nh:rec:' + (c.get('edu:ver') || '0') + ':' + sig;
  if (!force && c.get(mark)) return 0;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(force ? 10000 : 1)) return 0;
  try {
    st = st || eduStatusCached_({ role: 'admin' });   // 캐시(5분)에 있으면 그대로 · 없을 때만 한 번 계산해 캐시에 넣음
    if (!st) return 0;
    const rows = nhRows_();
    nhDedupe_(rows);
    const byNo = {}, byNm = {};
    (st.people || []).forEach(p => { if (/^\d{6,}$/.test(String(p.no || ''))) byNo[String(p.no)] = p; byNm[p.name + '|' + normDept_(p.dept)] = p; });
    rows.forEach(o => {
      if (o['상태'] === NH_DELETED || o['상태'] === '미취급') return;
      const p = byNo[String(o['사번'] || '').trim()] || byNm[o['이름'] + '|' + normDept_(deptAlias_(o['부서']))];
      if (!p || p.status === '제외') return;
      if (!sameDept_(deptAlias_(o['부서']), p.dept) && !(p.unit && sameDept_(deptAlias_(o['부서']), p.unit))) return;   // v21.30 이동 전 부서 알림은 그대로 둠
      const st0 = o['상태'], memo0 = o['회신메모'];
      if (p.status === '이수') {
        if (st0 === '회신대기' || st0 === '이메일없음' || st0 === '취급-교육대기') {
          if (!o['교육일지제출일']) o['교육일지제출일'] = p.lastEdu || todayKst_();
          if (st0 !== '취급-교육대기') { o['취급여부'] = o['취급여부'] || '예'; o['회신메모'] = '교육 현황 이수로 확인'; }
          else if (/^일지 종류 확인/.test(memo0 || '')) o['회신메모'] = '';
          o['상태'] = '취급-교육완료';
        }
      } else if (st0 === '취급-교육완료' && o['교육일지제출일']) {
        o['상태'] = '취급-교육대기';
        o['회신메모'] = '일지 종류 확인 필요: ' + (p.need === '특별' ? '특별안전보건교육 대상 — 낸 일지로는 ' : 'MSDS 교육 — ') + p.status +
          (p.hours ? ' (' + p.hours + '/' + SPECIAL_HOURS + '시간)' : '');
      }
      if (o['상태'] !== st0 || o['회신메모'] !== memo0) o._dirty = true;
    });
    let n = 0;
    rows.forEach(o => { if (o._dirty) { delete o._dirty; nhWrite_(o); n++; } });
    const after = n ? sha256Hex_(rows.map(o => o['알림ID'] + o['상태'] + o['교육일지제출일'] + o['사번']).join('|')).slice(0, 16) : sig;
    c.put('nh:rec:' + (c.get('edu:ver') || '0') + ':' + after, '1', 600);
    return n;
  } finally { lock.releaseLock(); }
}

function nhAdd_(req) {
  const name = String(req.name || '').trim(), dept = String(req.dept || '').trim(), no = String(req.no || '').trim();
  if (!name) return { success: false, error: '직원 이름을 고르세요' };
  const e = findEmpByName_(readEmployees_() || [], name, x => (!dept || x.dept === dept) && (!no || x.empNo === no));
  if (!e) return { success: false, error: '직원목록에서 찾지 못했습니다: ' + name + (dept ? ' (' + dept + ')' : '') };
  const key = (e.empNo || '') + '|' + e.name + '|' + e.dept;
  const dup = nhRows_().find(o => (o['사번'] || '') + '|' + o['이름'] + '|' + o['부서'] === key);
  if (dup && dup['상태'] === NH_DELETED) {   // v21.8 삭제했던 사람을 다시 보내면 되살려서 재발송
    nhRestoreRow_(dup);
    const sent = nhSend_(dup, true);
    if (sent) { dup['최근재알림'] = nowKst_(); if (dup['상태'] === '이메일없음') { dup['상태'] = '회신대기'; dup['최초발송'] = dup['최초발송'] || nowKst_(); } }
    nhWrite_(dup);
    return { success: true, status: dup['상태'], id: dup['알림ID'], restored: true };
  }
  if (dup) return { success: false, exists: dup['알림ID'], error: '이미 알림이 있습니다 (' + dup['상태'] + ') — 목록에서 [재발송]을 누르세요' };
  const chems = chemsForDept_(handlingDepts_(), e.dept) || [];
  const jd = normDate_(e.joinDate) || todayKst_();
  const o = { '알림ID': 'NH' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
              '생성일시': nowKst_(), '사번': e.empNo, '이름': e.name, '부서': e.dept, '입사일': jd,
              '취급물질': chems.slice(0, 30).join(', '), '부서장이메일': deptEmail_(e.dept), '재알림횟수': '0',
              '교육기한': addDays_(jd, EDU_PERIOD_DAYS), '회신메모': '관리자 직접 발송' };
  nhSheet_().appendRow(NH_HEADER.map(h => safeCell_(o[h] || '')));
  o._row = nhSheet_().getLastRow();
  o['상태'] = nhSend_(o, false) ? '회신대기' : '이메일없음';
  if (o['상태'] === '회신대기') o['최초발송'] = nowKst_();
  nhWrite_(o);
  return { success: true, status: o['상태'], id: o['알림ID'] };
}
// v21.8 관리자: 고른 알림 삭제 / 되살리기
function nhDelete_(req) {
  const ids = new Set((req.ids || []).map(String));
  if (!ids.size) return { success: false, error: '삭제할 알림을 고르세요' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  let n = 0;
  try {
    nhRows_().forEach(o => {
      if (!ids.has(o['알림ID']) || o['상태'] === NH_DELETED) return;
      o['삭제전상태'] = o['상태']; o['삭제일시'] = nowKst_(); o['상태'] = NH_DELETED;
      nhWrite_(o); n++;
    });
  } finally { lock.releaseLock(); }
  return { success: true, deleted: n };
}
function nhRestoreRow_(o) {
  o['상태'] = o['삭제전상태'] || (o['부서장이메일'] ? '회신대기' : '이메일없음');
  o['삭제전상태'] = ''; o['삭제일시'] = '';
}
function nhRestore_(req) {
  const ids = new Set((req.ids || []).map(String));
  let n = 0;
  nhRows_().forEach(o => {
    if (!ids.has(o['알림ID']) || o['상태'] !== NH_DELETED) return;
    nhRestoreRow_(o); nhWrite_(o); n++;
  });
  return { success: true, restored: n };
}
function nhResend_(req) {
  const o = nhRows_().find(x => x['알림ID'] === req.id);
  if (!o) return { success: false, status: 404, error: '알림을 찾을 수 없습니다' };
  if (o['상태'] === NH_DELETED) return { success: false, error: '삭제된 알림입니다 — 먼저 되살리세요' };
  if (!o['부서장이메일']) o['부서장이메일'] = deptEmail_(o['부서']);
  if (!nhSend_(o, true)) return { success: false, error: '부서장 이메일이 없습니다 (부서인증 시트에 입력)' };
  o['최근재알림'] = nowKst_();
  if (o['상태'] === '이메일없음') { o['상태'] = '회신대기'; o['최초발송'] = o['최초발송'] || nowKst_(); }
  nhWrite_(o);
  return { success: true };
}

// ════════════════════════════════════════════════════════════════
// 매일 아침 자동 확인 (시트 메뉴 ⑤에서 켜기)
//  · 인사 사이트 자동 로그인이 가능할 때만: 직원정보 갱신 → 신규입사자 확인·메일
//  · 재알림(3일 무회신)은 매일 확인
// ════════════════════════════════════════════════════════════════
// ════════════════════════════════════════════════════════════════
// 인사 사이트 데이터 이상 감지 (사이트 구조가 바뀌어도 조용히 틀린 데이터가 들어오지 않게)
//  · 인원이 지난번 정상 조회보다 30% 넘게 줄면 중단
//  · 재직자 중 입사일·부서·사번이 빈 비율이 지난번 정상 때보다 30%p 넘게 늘면 중단 (필드 이름이 바뀐 경우)
//    (원래부터 비어 있는 데이터는 오탐하지 않도록 '지난번 정상값' 기준. 첫 실행은 기준값만 기록)
// ════════════════════════════════════════════════════════════════
const HR_DROP_LIMIT = 0.3;
const HR_FIELD_JUMP = 0.3;
function hrSanity_(list) {
  const cfg = getAdminCfg().data || {};
  const prev = parseInt(cfg.hr_last_count || '0', 10);
  let base = null;
  try { base = JSON.parse(cfg.hr_last_ratios || 'null'); } catch (_) {}
  const active = list.filter(e => !isResigned_(e));
  const ratio = f => active.length ? active.filter(e => !String(e[f] || '').trim()).length / active.length : 1;
  const ratios = { joinDate: ratio('joinDate'), dept: ratio('dept'), empNo: ratio('empNo') };
  const LABEL = { joinDate: '입사일', dept: '부서', empNo: '사번' };
  const SUBJ = { joinDate: '입사일이', dept: '부서가', empNo: '사번이' };
  const problems = [];
  if (!list.length) problems.push('직원을 한 명도 인식하지 못했습니다 (이름 필드가 바뀌었을 수 있음)');
  if (prev && list.length < prev * (1 - HR_DROP_LIMIT)) problems.push('인원이 지난번 ' + prev + '명 → ' + list.length + '명으로 크게 줄었습니다');
  if (base && active.length) Object.keys(LABEL).forEach(f => {
    if (ratios[f] - (base[f] || 0) > HR_FIELD_JUMP) {
      problems.push('재직자 중 ' + SUBJ[f] + ' 빈 비율이 ' + Math.round((base[f] || 0) * 100) + '% → ' + Math.round(ratios[f] * 100) +
                    '%로 늘었습니다 (' + LABEL[f] + ' 필드 이름이 바뀌었을 수 있음)');
    }
  });
  return { ok: !problems.length, problems: problems, count: list.length, prev: prev, ratios: ratios };
}
function saveHrBaseline_(chk) {
  setAdminCfg({ key: 'hr_last_count', value: String(chk.count) });
  setAdminCfg({ key: 'hr_last_ratios', value: JSON.stringify(chk.ratios) });
}

// 자동 확인 실패 시 보건관리자에게 메일 (같은 날 같은 사유는 1번만)
function notifyHrFailure_(msg) {
  const cfg = sysCfg_();
  if (!cfg.adminEmail) return false;
  const key = todayKst_() + '|' + sha256Hex_(msg).slice(0, 12);
  if ((getAdminCfg().data || {}).hr_fail_mail_key === key) return false;
  try {
    MailApp.sendEmail({ to: cfg.adminEmail, name: '부민병원 보건관리',
      subject: '[보건관리] 인사 사이트 자동 확인 실패 - 신규입사 알림이 멈춰 있습니다',
      htmlBody: '<div style="font-family:sans-serif;font-size:14px;line-height:1.6">' +
        '<p>매일 아침 인사 사이트(휴직자관리) 자동 확인이 실패해 <b>직원정보를 반영하지 않았습니다.</b> ' +
        '이 문제가 해결될 때까지 신규입사 알림 메일이 나가지 않습니다.</p>' +
        '<p style="background:#fef2f2;padding:10px;border-radius:6px;color:#b91c1c">' + String(msg).replace(/[<>&]/g, '') + '</p>' +
        '<p>확인할 것: ① 인사 사이트 계정 비밀번호가 바뀌었으면 시트 메뉴 ④에서 다시 저장 ' +
        '② 인사 사이트의 필드 이름·저장 위치가 바뀌었는지 담당자에게 확인 ③ 관리자 모드 → 직원정보관리에서 오류 내용 확인</p>' +
        '<p style="color:#64748b;font-size:12px">같은 사유의 메일은 하루 1번만 보냅니다.</p></div>' });
    setAdminCfg({ key: 'hr_fail_mail_key', value: key });
    return true;
  } catch (e) { return false; }
}

function runAutoCheck_(forceFull) {
  const out = { created: [], reminded: 0 };
  FB_READS = 0;
  try {
    const cfg0 = getAdminCfg().data || {};
    const today = todayKst_();
    const lastFull = String(cfg0.hr_last_full || '').slice(0, 10);
    const sunday = new Date(today + 'T12:00:00Z').getUTCDay() === 0;
    // 전체 동기화: 주 1회(일요일 또는 마지막 전체가 7일 넘음) · 처음 · 요청 시 / 나머지는 부분 조회
    let part = null;
    if (!forceFull && lastFull && !sunday && addDays_(lastFull, 7) > today) {
      try { part = hrPartialFetch_(); } catch (e) { if (String(e.message) === FB_QUOTA_MSG) throw e; part = null; }
    }
    EMP_SYNC_MODE = '자동 확인';
    if (part) {
      const list = part.rows.length ? rowsToEmployees_(part.headers, part.rows) : [];
      out.sync = list.length ? syncEmployees_(list, false) : { added: 0, updated: 0, resigned: 0, unchanged: 0, newEmployees: [], unknownDepts: [] };
      out.sync.leaveChanged = applyLeaveStatus_(part.onLeave);
      out.mode = 'partial';
    } else {
      const r = hrFetchEmployees_(PROPS.getProperty('HR_ID'), PROPS.getProperty('HR_PW'));
      const list = rowsToEmployees_(r.headers, r.rows);
      const chk = hrSanity_(list);
      if (!chk.ok) throw new Error('인사 사이트 데이터가 평소와 달라 반영하지 않았습니다: ' + chk.problems.join(' / '));
      out.sync = syncEmployees_(list, fbCfg_().fullList);
      saveHrBaseline_(chk);
      setAdminCfg({ key: 'hr_last_full', value: today });
      try { r.at = nowKst_(); bigCachePut_('hrfetch', JSON.stringify(r)); } catch (_) {}   // 전체 조회 결과는 화면 [가져오기]에서 재사용
      out.mode = 'full';
    }
    setAdminCfg({ key: 'hr_last_check', value: today });
    out.created = detectNewHires_();
    try { out.reviewMailed = empReviewMail_(); } catch (_) {}
    setAdminCfg({ key: 'hr_last_error', value: '' });
    try { eduCacheClear_(); out.reconciled = nhReconcile_(null, true); } catch (_) {}
    try { out.ppeRepaired = ppeRepair_().added; } catch (_) {}   // v21.31 시트에만 있는 보호구 기록 복구   // v21.23 재알림 전에 교육 현황과 맞춤 (일지 낸 사람에게 재알림 안 감) · 직원 동기화 뒤라 새로 계산
  } catch (e) {
    const msg = String(e.message || e);
    setAdminCfg({ key: 'hr_last_error', value: nowKst_() + ' ' + msg.slice(0, 300) });
    out.error = msg;
    out.mailed = notifyHrFailure_(msg);
  }
  try { out.newChemMailed = newChemAllMail_(); } catch (_) {}   // v21.102 새 물질 전체 사용 2주 전 알림
  out.reminded = sendReminders_();   // 자동 로그인으로 보낸 알림의 재알림
  out.reads = FB_READS;
  return out;
}

// 자동 로그인이 될 때만 진행 (안 되면 아무 메일도 보내지 않음)
function dailyCheck() {
  if (notOwnerRun_()) return;   // v21.104 옛 주인 계정의 예약이면 지우고 멈춤
  ensurePmCheck_();
  try { tmpCleanup_(); } catch (_) {}     // v21.105 하루 지난 업로드 조각 정리
  try { storageCheck_(); } catch (_) {}   // v21.105 드라이브 용량 80 · 90 · 95% 경고 메일 (단계마다 한 번)
  if (hrAutoReady_()) runAutoCheck_();
}
// v21.20 오후 1시 한 번 더 확인 (아침 7시 이후 인사 사이트에 등록된 신규입사자를 그날 안에 잡음 — 부분 조회라 읽기 적음)
//  · 아침 확인이 돌 때 오후 예약이 없으면 스스로 만듦 (메뉴 ⑤를 다시 누르지 않아도 됨)
function dailyCheckPm() {
  if (notOwnerRun_()) return;
  if (hrAutoReady_()) runAutoCheck_();
}
function ensurePmCheck_() {
  try {
    const ts = ScriptApp.getProjectTriggers();
    if (ts.some(t => t.getHandlerFunction() === 'dailyCheck') && !ts.some(t => t.getHandlerFunction() === 'dailyCheckPm'))
      ScriptApp.newTrigger('dailyCheckPm').timeBased().everyDays(1).atHour(13).inTimezone(TZ).create();
  } catch (_) {}
}

function enableDailyCheck() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyCheck').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
  ensurePmCheck_();
  SpreadsheetApp.getUi().alert('매일 아침 7시경 · 오후 1시경 자동 확인을 켰습니다.' +
    (hrAutoReady_() ? '' : '\n(인사 사이트 자동 로그인(메뉴 ④)이 설정되기 전에는 아무 것도 하지 않습니다)'));
}
function disableDailyCheck() {
  ScriptApp.getProjectTriggers().filter(t => /^dailyCheck(Pm)?$/.test(t.getHandlerFunction())).forEach(t => ScriptApp.deleteTrigger(t));
  SpreadsheetApp.getUi().alert('매일 자동 확인을 껐습니다.');
}

// 관리자 화면 요청 처리
function staffOp_(req, s) {
  const deny = requireAdmin_(s);
  switch (req.op) {
    case 'emp.status': return deny || empStatus_();
    case 'emp.review': return deny || Object.assign({ success: true }, empReview_(parseInt(req.days, 10) || 30));
    case 'emp.purgePreview': return deny || empPurge_(req.years, false);
    case 'emp.purge': return deny || (req.confirm === true ? empPurge_(req.years, true) : { success: false, error: '확인이 필요합니다' });
    case 'emp.sync': {
      if (deny) return deny;
      const list = rowsToEmployees_(req.headers || [], req.rows || []);
      if (!list.length) return { success: false, error: '올릴 직원이 없습니다' };
      const summary = syncEmployees_(list, req.fullList === true, req.dry === true);   // 수동 업데이트: 알림 메일 없음
      return Object.assign({ success: true }, summary);
    }
    case 'emp.merge': {   // v20.3 인사 사이트(저장된 계정)와 합치기 — dry면 미리보기
      if (deny) return deny;
      if (!hrAutoReady_()) return { success: false, error: '인사 사이트 자동 로그인이 설정되어야 합니다 (시트 메뉴 ④). 그동안은 ② 엑셀 붙여넣기로 합치세요.' };
      const r = hrFetchSavedCached_(req.fresh === true, req.dry === true ? 10 : 60);
      const list = rowsToEmployees_(r.headers, r.rows);
      const chk = hrSanity_(list);
      if (!chk.ok && !req.force) return { success: false, warnings: chk.problems, error: '인사 사이트 데이터가 평소와 다릅니다: ' + chk.problems.join(' / ') };
      const full = req.fullList === undefined ? !!fbCfg_().fullList : req.fullList === true;
      return Object.assign({ success: true, fullList: full, hrCount: list.length, cached: !!r.cached, at: r.at || '' }, syncEmployees_(list, full, req.dry === true));
    }
    case 'hr.fetch': {
      if (deny) return deny;
      // 비밀번호를 비우면 메뉴 ④에서 저장한 자동 로그인 계정 사용 (수동 가져오기는 메일 없음)
      const useSaved = !req.password;
      const r = useSaved ? hrFetchSavedCached_(req.fresh === true, 10)   // v21.10: 10분 안의 결과만 재사용 (새로 읽기는 fresh)
                         : hrFetchEmployees_(String(req.id || PROPS.getProperty('HR_ID') || ''), String(req.password));
      // 수동 가져오기도 이상 감지 결과를 함께 돌려줌 (화면에서 경고 후 관리자가 판단)
      const chk = hrSanity_(rowsToEmployees_(r.headers, r.rows));
      if (chk.ok && useSaved) saveHrBaseline_(chk);
      return { success: true, headers: r.headers, rows: r.rows, warnings: chk.problems, cached: !!r.cached, at: r.at || '' };
    }
    case 'nh.list':   return requireLogin_(s) || nhList_(s, req);
    case 'nh.delete': return deny || nhDelete_(req);
    case 'nh.restore': return deny || nhRestore_(req);
    case 'nh.answer': return requireLogin_(s) || nhAnswer_(req, s);
    case 'nh.resend': return deny || nhResend_(req);
    case 'nh.detect':   // v21.6 누락 찾기: 인사 사이트를 다시 읽지 않고 지금 직원목록으로 신규입사 확인 · 메일
      if (deny) return deny;
      return { success: true, created: detectNewHires_() };
    case 'nh.add':      // v21.6 직접 보내기: 기간 · 자동 판정과 상관없이 고른 직원에게 신규입사 확인 요청
      return deny || nhAdd_(req);
    case 'nh.run':    // '지금 확인' = 매일 자동 확인과 같은 동작 (자동 로그인 가능할 때만 메일)
      if (deny) return deny;
      if (!hrAutoReady_()) return { success: false, error: '인사 사이트 자동 로그인이 설정되어야 합니다 (시트 메뉴 ④). 알림 메일은 자동 로그인일 때만 발송됩니다.' };
      return Object.assign({ success: true }, runAutoCheck_(req.full === true));
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

// ════════════════════════════════════════════════════════════════
// 2단계: 화학물질 마스터 정비 (AI 판정의 기준 데이터)
//  · 점검: CAS 형식·검증숫자 오류, 날짜로 바뀐 CAS(구글시트 자동 변환) 복원 제안, 같은 CAS 판정 불일치, 빈칸
//  · 법령대조표 시트: CAS 기준 특수건강진단·작업환경측정 주기 (기존 시트 판정으로 시작, 고시 목록 붙여넣기)
//  · 빈칸 채우기는 '제안'만 — 관리자가 승인한 것만, 빈 칸에만 기록 (기존 값 절대 덮어쓰지 않음)
// ════════════════════════════════════════════════════════════════
const LAW_SHEET = '법령대조표';
const LAW_HEADER = ['CAS', '물질명', '특수건강진단', '작업환경측정', '관리대상', '특별관리', '출처', '확인일', '비고'];

function findChemSheet_() {
  return SS.getSheetByName('chemicals') || SS.getSheetByName('Chemicals') || SS.getSheetByName('화학물질')
      || SS.getSheetByName('MSDS목록') || SS.getSheetByName('MSDS');
}

// CAS 검증숫자: 끝자리 = (앞 숫자들을 오른쪽부터 1,2,3…배 한 합) mod 10
function casCheck_(cas) {
  const m = String(cas || '').trim().match(/^(\d{2,7})-(\d{2})-(\d)$/);
  if (!m) return null;
  const digits = (m[1] + m[2]).split('').reverse();
  return digits.reduce((sum, d, i) => sum + (i + 1) * Number(d), 0) % 10 === Number(m[3]);
}
// 시트 셀 값 → CAS 문자열 + 복원 제안 (날짜로 바뀐 값, 끝의 점 등)
function casFromCell_(v) {
  if (v instanceof Date) {
    const y = v.getFullYear(), mo = v.getMonth() + 1, d = v.getDate();
    const guess = y + '-' + ('0' + mo).slice(-2) + '-' + d;
    return { raw: Utilities.formatDate(v, TZ, 'yyyy-MM-dd'), fixed: casCheck_(guess) ? guess : '', why: '날짜로 바뀐 CAS' };
  }
  const raw = String(v == null ? '' : v).trim();
  let m = raw.match(/^(\d{2,7})-(\d{1,2})-(\d{1,2})(?:\s+00:00:00)?$/);   // 날짜 문자열로 바뀐 경우 (9014-01-01)
  if (m && raw.length >= 10 && !casCheck_(raw)) {
    const guess = m[1].replace(/^0+(?=\d{2})/, '') + '-' + ('0' + Number(m[2])).slice(-2) + '-' + Number(m[3]);
    if (Number(m[3]) < 10 && casCheck_(guess)) return { raw: raw, fixed: guess, why: '날짜로 바뀐 CAS' };
  }
  const trimmed = raw.replace(/[.\s]+$/, '');
  if (trimmed !== raw && casCheck_(trimmed)) return { raw: raw, fixed: trimmed, why: '끝에 불필요한 문자' };
  // v19.6: 앞의 점 · 중간 띄어쓰기 · 앞자리 0 (예: .64-02-8, 64-17- 5, 0584-08-07)
  const squeezed = raw.replace(/\s+/g, '').replace(/^[^0-9]+/, '').replace(/[^0-9]+$/, '');
  if (squeezed !== raw && casCheck_(squeezed)) return { raw: raw, fixed: squeezed, why: '불필요한 문자 · 띄어쓰기' };
  m = squeezed.match(/^0*(\d{2,7})-(\d{1,2})-(\d{1,2})$/);
  if (m) {
    const guess = m[1] + '-' + ('0' + Number(m[2])).slice(-2) + '-' + Number(m[3]);
    if (guess !== raw && Number(m[3]) < 10 && casCheck_(guess)) return { raw: raw, fixed: guess, why: '날짜로 바뀐 CAS' };
  }
  if (/^\d{3}-\d{3}-\d$/.test(raw)) return { raw: raw, fixed: '', why: 'EC 번호 (CAS 아님) — MSDS에서 CAS 확인' };
  return { raw: raw, fixed: '', why: '' };
}
// 함유량 칸이 날짜로 바뀐 경우 (예: 9-10 → 2026-09-10) → 원래 '월-일' 범위로 복원
function amountFromCell_(v) {
  if (v instanceof Date) return { raw: Utilities.formatDate(v, TZ, 'yyyy-MM-dd'), fixed: (v.getMonth() + 1) + '-' + v.getDate() };
  const raw = String(v == null ? '' : v).trim();
  const m = raw.match(/^\d{4}-(\d{1,2})-(\d{1,2})(?:[\sT]00:00(?::00)?(?:\.000Z?)?)?$/);
  return m ? { raw: raw, fixed: Number(m[1]) + '-' + Number(m[2]) } : { raw: raw, fixed: '' };
}

// chemicals 시트를 성분 행 단위로 (시트 행 번호 포함)
function chemRows_() {
  const sheet = findChemSheet_();
  if (!sheet) return { sheet: null, rows: [] };
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => String(h).trim());
  const col = {};
  headers.forEach((h, i) => { if (h && col[h] === undefined) col[h] = i; });
  const find = (...keys) => { for (const k of keys) if (col[k] !== undefined) return col[k]; return -1; };
  const c = {
    name: find('name', '물질명', '제품명'), comp: find('compName', '구성성분명', '성분명', '성분'),
    cas: find('casNumber', 'CAS', 'CAS번호', 'cas'), amount: find('amount', '함유량', '함유량(%)', '농도'),
    hc: find('healthCheck', '건강검진', '특수건강검진', '특수건강진단'), we: find('workEnv', '작업환경측정', '작업환경'),
    dept: find('department', 'departments', '부서', '사용부서'),
    memo: find('메모1', '비고', 'memo'),
  };
  const out = [];
  let product = '', dept = '';
  values.slice(1).forEach((r, i) => {
    const nm = c.name >= 0 ? String(r[c.name] || '').trim() : '';
    if (nm) { product = nm; dept = c.dept >= 0 ? String(r[c.dept] || '').trim() : ''; }
    const comp = c.comp >= 0 ? String(r[c.comp] || '').trim() : '';
    const casCell = c.cas >= 0 ? r[c.cas] : '';
    if (!product || (!comp && (casCell === '' || casCell === null))) return;
    const ci = casFromCell_(casCell);
    const ai = c.amount >= 0 ? amountFromCell_(r[c.amount]) : { raw: '', fixed: '' };
    out.push({ row: i + 2, product: product, dept: dept, comp: comp, cas: ci.fixed || ci.raw, casRaw: ci.raw, casFix: ci.fixed, casWhy: ci.why,
               amount: ai.fixed || ai.raw, amountRaw: ai.raw, amountFix: ai.fixed,
               hc: c.hc >= 0 ? String(r[c.hc] || '').trim() : '', we: c.we >= 0 ? String(r[c.we] || '').trim() : '',
               memo: c.memo >= 0 ? String(r[c.memo] || '').trim() : '' });
  });
  return { sheet: sheet, rows: out, col: c };
}

function lawSheet_() {
  let sh = SS.getSheetByName(LAW_SHEET);
  if (!sh) {
    sh = SS.insertSheet(LAW_SHEET);
    sh.appendRow(LAW_HEADER);
    sh.getRange('A:A').setNumberFormat('@');   // CAS가 날짜로 바뀌지 않게
    sh.setFrozenRows(1);
  }
  return sh;
}
function readLaw_() {
  const sh = SS.getSheetByName(LAW_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, LAW_HEADER.length).getDisplayValues().forEach(r => {
    const cas = String(r[0]).trim();
    if (cas) map[cas] = { name: r[1], hc: String(r[2]).trim(), we: String(r[3]).trim(), target: r[4], special: r[5], src: r[6], date: r[7] };
  });
  return map;
}
const isCycle_ = v => /개월|년/.test(String(v || '')) && !/제외/.test(String(v || ''));

// 점검 + 제안
function chemAudit_() {
  const { rows } = chemRows_();
  const law = readLaw_();
  const byCas = {};
  rows.forEach(r => { if (casCheck_(r.cas)) (byCas[r.cas] = byCas[r.cas] || []).push(r); });
  const casIssues = rows.filter(r => r.casRaw && !/영업비밀|trade secret|비공개|자료없음|해당없음|^-$/i.test(r.casRaw) && (r.casFix || !casCheck_(r.casRaw)))
    .map(r => {
      const o = { row: r.row, product: r.product, comp: r.comp, raw: r.casRaw, fix: r.casFix, why: r.casFix ? r.casWhy : (r.casWhy || (casCheck_(r.casRaw) === false ? '검증숫자 틀림' : '형식 아님')) };
      if (!o.fix) {   // v19.6: 오타 추정 — 같은 시트에 있는 CAS 중 앞자리 하나 더하기/빼기로 맞는 것 (관리자가 확인 후 체크)
        const t = String(r.casRaw).replace(/\s+/g, '');
        const cands = [];
        if (/^\d{2,7}-\d{2}-\d$/.test(t)) {
          for (let d = 1; d <= 9; d++) cands.push(d + t);
          if (/^\d{3,}/.test(t)) cands.push(t.slice(1));
        }
        const hit = cands.filter(x => byCas[x]);
        if (hit.length === 1) { o.fix = hit[0]; o.guess = true; o.why = o.why + ' → 같은 시트의 ' + hit[0] + '(' + byCas[hit[0]][0].comp + ')로 추정'; }
      }
      return o;
    });
  const conflicts = [];
  Object.keys(byCas).forEach(cas => {
    ['hc', 'we'].forEach(f => {
      const vals = [...new Set(byCas[cas].map(r => r[f]).filter(isCycle_))];
      if (vals.length > 1) {
        const memos = byCas[cas].filter(r => r.memo).map(r => r.product + ': ' + r.memo);
        conflicts.push({ cas: cas, comp: byCas[cas][0].comp, field: f, values: vals, explained: memos.length > 0, memos: memos,
                         rows: byCas[cas].map(r => r.product + ' (' + (r[f] || '미해당') + ')'),
                         items: byCas[cas].map(r => ({ row: r.row, product: r.product, value: r[f], memo: r.memo })) });
      }
    });
  });
  const amountIssues = rows.filter(r => r.amountFix).map(r => ({ row: r.row, product: r.product, comp: r.comp, raw: r.amountRaw, fix: r.amountFix }));
  // 빈칸 제안: 법령대조표 → 없으면 같은 CAS의 다른 행 판정(값이 하나로 일치할 때만)
  const suggestions = [];
  rows.forEach(r => {
    if (!casCheck_(r.cas)) return;
    ['hc', 'we'].forEach(f => {
      if (r[f]) return;
      let val = '', src = '';
      const lv = law[r.cas] ? String(law[r.cas][f] || '').trim() : '';
      if (NOT_TARGET_RE.test(lv)) return;   // v20.5: 법령대조표에 '미대상'이면 다른 제품 판정으로도 제안하지 않음
      if (law[r.cas] && isCycle_(law[r.cas][f])) { val = law[r.cas][f]; src = '법령대조표(' + (law[r.cas].src || '') + ')'; }
      else {
        const vals = [...new Set((byCas[r.cas] || []).map(x => x[f]).filter(isCycle_))];
        if (vals.length === 1) { val = vals[0]; src = '같은 CAS의 다른 제품 판정'; }
      }
      if (val) suggestions.push({ row: r.row, field: f, product: r.product, comp: r.comp, cas: r.cas, amount: r.amount, value: val, src: src });
    });
  });
  // v20.5: 법령대조표는 '미대상'인데 시트에 주기가 적힌 성분 (시트에서 직접 확인 · 수정)
  const lawMismatch = [];
  rows.forEach(r => {
    if (!casCheck_(r.cas) || !law[r.cas]) return;
    ['hc', 'we'].forEach(f => {
      if (NOT_TARGET_RE.test(String(law[r.cas][f] || '').trim()) && isCycle_(r[f])) lawMismatch.push({ row: r.row, field: f, product: r.product, comp: r.comp, cas: r.cas, value: r[f] });
    });
  });
  const blankHc = rows.filter(r => !r.hc).length, blankWe = rows.filter(r => !r.we).length;
  return { success: true, total: rows.length, products: new Set(rows.map(r => r.product)).size, uniqueCas: Object.keys(byCas).length,
           blankHc: blankHc, blankWe: blankWe, lawCount: Object.keys(law).length,
           casIssues: casIssues, conflicts: conflicts, suggestions: suggestions, amountIssues: amountIssues, lawMismatch: lawMismatch,
           unknownCas: Object.keys(byCas).filter(cas => !law[cas]).length };
}

// 법령대조표 시작값: 기존 시트에서 보건관리자가 이미 판정한 값 (CAS 정상 + 판정이 하나로 일치하는 것만)
function chemSeedLaw_() {
  const { rows } = chemRows_();
  const law = readLaw_();
  const byCas = {};
  rows.forEach(r => { if (casCheck_(r.cas)) (byCas[r.cas] = byCas[r.cas] || []).push(r); });
  const sh = lawSheet_();
  const today = todayKst_();
  const add = [];
  Object.keys(byCas).forEach(cas => {
    if (law[cas]) return;
    const hcs = [...new Set(byCas[cas].map(r => r.hc).filter(isCycle_))];
    const wes = [...new Set(byCas[cas].map(r => r.we).filter(isCycle_))];
    if (hcs.length > 1 || wes.length > 1 || (!hcs.length && !wes.length)) return;
    add.push([cas, byCas[cas][0].comp, hcs[0] || '', wes[0] || '', '', '', '기존 시트(보건관리자 판정)', today, '고시 확인 필요']);
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, LAW_HEADER.length).setValues(add.map(r => r.map(safeCell_)));
  return { success: true, added: add.length };
}

// 관리자가 고른 제안·CAS 수정을 시트에 반영 (빈 칸만 / CAS는 텍스트 형식으로)
function chemApply_(req) {
  const { sheet, rows, col } = chemRows_();
  if (!sheet) return { success: false, error: 'chemicals 시트가 없습니다' };
  const byRow = {};
  rows.forEach(r => { byRow[r.row] = r; });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  let filled = 0, fixed = 0, amounts = 0, skipped = 0, edited = 0;
  try {
    // v20.7: ③ 화면에서 직접 고침 — 주기 바꾸기 / 비우기(미해당) / 메모1에 사유 추가. 그 사이 시트 값이 바뀌었으면(old 불일치) 건너뜀
    (req.edits || []).forEach(e => {
      const r = byRow[e.row];
      const ci = e.field === 'hc' ? col.hc : e.field === 'we' ? col.we : -1;
      const v = String(e.value == null ? '' : e.value).trim();
      const memo = String(e.memo || '').trim().slice(0, 200);
      if (!r || ci < 0 || String(e.old == null ? '' : e.old).trim() !== r[e.field] || (v && !isCycle_(v))) { skipped++; return; }
      let did = false;
      if (v !== r[e.field]) { sheet.getRange(e.row, ci + 1).setValue(safeCell_(v)); did = true; }
      if (memo && col.memo >= 0 && r.memo.indexOf(memo) < 0) { sheet.getRange(e.row, col.memo + 1).setValue(safeCell_(r.memo ? r.memo + ' · ' + memo : memo)); did = true; }
      if (did) edited++;
    });
    (req.fills || []).forEach(f => {
      const r = byRow[f.row];
      const ci = f.field === 'hc' ? col.hc : col.we;
      if (!r || ci < 0 || r[f.field] || !isCycle_(f.value)) { skipped++; return; }   // 그 사이 값이 생겼으면 건너뜀
      sheet.getRange(f.row, ci + 1).setValue(safeCell_(f.value));
      filled++;
    });
    if (col.cas >= 0) sheet.getRange(2, col.cas + 1, Math.max(sheet.getLastRow() - 1, 1), 1).setNumberFormat('@');   // 재발 방지
    (req.casFixes || []).forEach(f => {
      const r = byRow[f.row];
      const fix = String(f.fix || '').trim();
      // 자동 복원값이거나, 문제 있는 칸을 관리자가 검증숫자가 맞는 CAS로 고친 경우만 (정상 CAS는 바꾸지 않음)
      const isIssue = r && (r.casFix || !casCheck_(r.casRaw));
      // v20.5: CAS가 원래 없는 성분(혼합물 · 고분자 · 식품첨가물 등)은 '자료없음 · 영업비밀 · 해당없음'으로 표시 가능
      const marker = /^(자료없음|영업비밀|해당없음)$/.test(fix);
      if (!r || col.cas < 0 || !isIssue || !(marker || casCheck_(fix)) || (f.raw !== undefined && String(f.raw) !== r.casRaw)) { skipped++; return; }
      sheet.getRange(f.row, col.cas + 1).setValue(fix);
      fixed++;
    });
    if ((req.amountFixes || []).length && col.amount >= 0) {
      sheet.getRange(2, col.amount + 1, Math.max(sheet.getLastRow() - 1, 1), 1).setNumberFormat('@');   // 다시 날짜로 바뀌지 않게
      req.amountFixes.forEach(f => {
        const r = byRow[f.row];
        if (!r || !r.amountFix || r.amountFix !== f.fix) { skipped++; return; }
        sheet.getRange(f.row, col.amount + 1).setValue(f.fix);
        amounts++;
      });
    }
  } finally {
    lock.releaseLock();
  }
  return { success: true, filled: filled, fixed: fixed, amounts: amounts, edited: edited, skipped: skipped };
}

// 법령대조표: 고시 목록 붙여넣기 (별표 표를 복사해 붙이면 줄마다 CAS를 찾아 해당 항목에 기록)
//  kind: hc 특수건강진단 · we 작업환경측정 · target 관리대상 · special 특별관리 / value: 주기 또는 '해당'
//  이미 값이 있는 칸은 덮어쓰지 않음 (다르면 '다름'으로 알려줌)
/* v20.6 국가법령정보센터 OPEN API (DRF) — 별표 원문 불러오기
   · OC(API 인증키)는 스크립트 속성 LAW_OC에만 저장 (관리자 화면 설정 또는 물질 마스터 점검 ⑤). 쉼표로 여러 개면 되는 것을 찾아 그것만 남김
   · 불러온 별표 글은 화면 ⑤ 칸에 채워 보여 주고, 관리자가 확인 후 [법령대조표에 넣기] (자동 반영 안 함) */
const LAW_BYL = {
  hc:      { law: '산업안전보건법 시행규칙', no: 22, value: '12개월', src: '산업안전보건법 시행규칙 별표22 (특수건강진단 대상 유해인자)' },
  we:      { law: '산업안전보건법 시행규칙', no: 21, value: '6개월',  src: '산업안전보건법 시행규칙 별표21 (작업환경측정 대상 유해인자)' },
  target:  { law: '산업안전보건기준에 관한 규칙', no: 12, value: '해당', src: '안전보건규칙 별표12 (관리대상 유해물질)' },
  special: { law: '산업안전보건기준에 관한 규칙', no: 12, value: '해당', src: '안전보건규칙 별표12 (특별관리물질 표시 항목)' },
  cycle:   { law: '산업안전보건법 시행규칙', no: 23, value: '', src: '산업안전보건법 시행규칙 별표23 (특수건강진단 시기 · 주기)' },
};
function lawOcMask_() {
  const v = PROPS.getProperty('LAW_OC') || '';
  return v.split(',').filter(Boolean).map(x => x.slice(0, 3) + '*'.repeat(Math.max(1, x.length - 3))).join(', ');
}
// v21.3 법령 API에 보내는 등록 도메인: 관리자설정 '앱주소'(전용 주소로 옮기면 그 주소) — law.go.kr 신청정보에도 같은 도메인을 등록해야 함
function lawReferer_() {
  const m = String(sysCfg_().appUrl || '').match(/^https?:\/\/[^\/?#]+/);
  return m ? m[0] + '/' : 'https://buminhealth.github.io/';
}
function lawGetJson_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { Referer: lawReferer_() } });
  const t = res.getContentText() || '';
  let j = null;
  try { j = JSON.parse(t); } catch (_) {}
  return { code: res.getResponseCode(), json: j, text: t };
}
// JSON 어디에 있든 '별표번호'가 있는 묶음을 모두 찾음 (API 응답 구조가 바뀌어도 동작하도록)
function lawFindByl_(node, out) {
  if (!node || typeof node !== 'object') return out;
  if (Array.isArray(node)) { node.forEach(n => lawFindByl_(n, out)); return out; }
  if (node['별표번호'] !== undefined) out.push(node);
  Object.keys(node).forEach(k => { if (typeof node[k] === 'object') lawFindByl_(node[k], out); });
  return out;
}
function lawFlat_(v) {
  if (v == null) return '';
  if (typeof v === 'string') return v;
  if (Array.isArray(v)) return v.map(lawFlat_).join('\n');
  if (typeof v === 'object') return Object.keys(v).map(k => lawFlat_(v[k])).join('\n');
  return String(v);
}
// OC 하나를 법령 검색 1회로 시험 (성공 여부 + 사유)
function lawTestOc_(oc) {
  try {
    const q = lawGetJson_('https://www.law.go.kr/DRF/lawSearch.do?OC=' + encodeURIComponent(oc) + '&target=law&type=JSON&display=1&query=' + encodeURIComponent('산업안전보건법'));
    if (q.json && q.json.LawSearch) return { ok: true, msg: '사용 가능' };
    const j = q.json || {};
    return { ok: false, msg: String(j.result || '') + (j.msg ? ' ' + j.msg : '') || ('HTTP ' + q.code) };
  } catch (e) { return { ok: false, msg: String(e.message || e).slice(0, 120) }; }
}
function chemLawFetch_(req) {
  const spec = LAW_BYL[req.kind];
  if (!spec) return { success: false, error: '항목을 고르세요' };
  const ocs = String(PROPS.getProperty('LAW_OC') || '').split(',').filter(Boolean);
  if (!ocs.length) return { success: false, noOc: true, error: '국가법령정보 OPEN API 인증키(OC)가 없습니다. 관리자 모드 → 설정에서 OC를 저장하세요.' };
  const base = 'https://www.law.go.kr/DRF/';
  const errs = [];
  for (const oc of ocs) {
    const q = lawGetJson_(base + 'lawSearch.do?OC=' + encodeURIComponent(oc) + '&target=law&type=JSON&display=20&query=' + encodeURIComponent(spec.law));
    if (!q.json) { errs.push(oc + ': ' + (q.code !== 200 ? 'HTTP ' + q.code : '') + ' ' + q.text.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').slice(0, 120)); continue; }
    if (!q.json.LawSearch) { errs.push(oc + ': ' + JSON.stringify(q.json).slice(0, 120)); continue; }   // 인증 실패 등 (예: {"result":"사용자 정보 검증에 실패…"})
    const items = [].concat(((q.json.LawSearch || {}).law) || []);
    const hit = items.find(x => String(x['법령명한글'] || '').replace(/\s/g, '') === spec.law.replace(/\s/g, '')) || items[0];
    if (!hit) { errs.push(oc + ': 법령 검색 결과 없음'); continue; }
    const mst = hit['법령일련번호'] || hit.MST || '';
    const b = lawGetJson_(base + 'lawService.do?OC=' + encodeURIComponent(oc) + '&target=law&type=JSON&MST=' + encodeURIComponent(mst));
    if (!b.json) { errs.push(oc + ': 본문 ' + (b.code !== 200 ? 'HTTP ' + b.code : '') + ' ' + b.text.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').slice(0, 120)); continue; }
    const units = lawFindByl_(b.json, []);
    const unit = units.find(u => parseInt(String(u['별표번호']), 10) === spec.no && !/서식/.test(String(u['별표구분'] || '')));
    if (!unit) { errs.push(oc + ': 별표' + spec.no + '을 찾지 못함 (받은 별표 ' + units.length + '개)'); continue; }
    if (oc !== ocs[0]) PROPS.setProperty('LAW_OC', [oc].concat(ocs.filter(x => x !== oc)).join(','));   // 되는 OC를 맨 앞으로 (지우지 않음)
    const text = lawFlat_(unit['별표내용'] !== undefined ? unit['별표내용'] : unit);
    return { success: true, kind: req.kind, title: String(unit['별표제목'] || ''), law: spec.law, no: spec.no,
             enforce: String(hit['시행일자'] || ''), value: spec.value, src: spec.src + (hit['시행일자'] ? ' · 시행 ' + hit['시행일자'] : ''),
             text: text, casCount: (text.match(/\b\d{2,7}-\d{2}-\d\b/g) || []).length };
  }
  return { success: false, error: '국가법령정보 API 호출 실패 — ' + errs.join(' / ') + ' (OC 값 · 승인 여부 · 등록한 도메인/IP를 확인하세요)' };
}

// v20.7 별표23 주기 자동 반영: 별표22를 넣으면 모두 12개월 → 6개월 물질만 골라 고침 (별표23 원문으로 이름 확인)
//  · 24개월(광물성 분진 · 나무 분진 · 소음)은 CAS가 없는 유해인자라 자동 반영하지 않고 목록만 알려줌
const LAW_CYCLE6 = [
  { cas: '127-19-5', name: 'N,N-디메틸아세트아미드' }, { cas: '68-12-2', name: '디메틸포름아미드' }, { cas: '71-43-2', name: '벤젠' },
  { cas: '79-34-5', name: '1,1,2,2-테트라클로로에탄' }, { cas: '56-23-5', name: '사염화탄소' }, { cas: '107-13-1', name: '아크릴로니트릴' },
  { cas: '75-01-4', name: '염화비닐' }];
function chemLawCycle_(req) {
  const norm = v => String(v || '').replace(/[\s,·\-()]/g, '');
  const f = chemLawFetch_({ kind: 'cycle' });
  const txt = f.success ? norm(f.text) : '';
  const list = LAW_CYCLE6.map(x => Object.assign({ found: !f.success || txt.indexOf(norm(x.name)) >= 0 }, x));
  const sh = lawSheet_();
  const last = sh.getLastRow();
  const cur = last >= 2 ? sh.getRange(2, 1, last - 1, LAW_HEADER.length).getDisplayValues() : [];
  const at = {};
  cur.forEach((r, i) => { if (String(r[0]).trim()) at[String(r[0]).trim()] = i; });
  const src = '산업안전보건법 시행규칙 별표23' + (f.success && f.enforce ? ' · 시행 ' + f.enforce : '');
  const today = todayKst_();
  const changes = [], skip = [], added = [];
  list.forEach(x => {
    if (!x.found) { skip.push(x.name + ' (별표23 원문에서 이름을 찾지 못함 — 법령 확인)'); return; }
    if (at[x.cas] === undefined) {
      const row = [x.cas, x.name, '6개월', '', '', '', src, today, '별표23 주기'];
      cur.push(row); at[x.cas] = cur.length - 1; added.push(x.name + ' ' + x.cas); return;
    }
    const row = cur[at[x.cas]], old = String(row[2] || '').trim();
    if (old === '6개월') return;
    if (old && old !== '12개월') { skip.push(x.name + ' (지금 ' + old + ' — 직접 확인)'); return; }
    changes.push(x.name + ' ' + x.cas + ' : ' + (old || '빈칸') + ' → 6개월');
    row[2] = '6개월'; row[7] = today;
    if (String(row[6] || '').indexOf('별표23') < 0) row[6] = (row[6] ? row[6] + ' · ' : '') + src;
  });
  const dust = cur.filter(r => /분진|소음/.test(String(r[1])) && String(r[2]).trim() !== '24개월').map(r => r[1] + ' ' + r[0] + ' (지금 ' + (r[2] || '빈칸') + ')');
  if (!req.dry && cur.length && (changes.length || added.length)) {
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange(2, 1, cur.length, LAW_HEADER.length).setValues(cur.map(r => r.map(safeCell_)));
  }
  return { success: true, dry: !!req.dry, checked: f.success, lawError: f.success ? '' : (f.error || ''), changes: changes, added: added, skip: skip, dust: dust.slice(0, 30),
           note24: '24개월: 광물성 분진 · 나무 분진 · 소음 및 충격소음 (CAS 없음 — 해당 제품은 chemicals 시트에서 직접 24개월로)' };
}

const NOT_TARGET_RE = /^(미대상|비대상|해당없음|대상아님|대상 아님|X|x|-)$/;
/* v21.67 특별관리물질 표시 바로잡기
   예전 [특별관리물질 — 별표12] 넣기가 별표12 전체(관리대상 유해물질)를 특별관리로 넣어, 법령대조표 '특별관리' 칸이 관리대상과 똑같아졌음
   → AI MSDS 검토가 메탄올 · 이소프로필알코올 등을 특별관리물질로 제안 · chemicals 시트에 o
   · 기준: 별표12 원문에서 '(특별관리물질)' 표시가 있는 줄의 CAS (원문은 붙여넣은 글 또는 법령 API로 불러옴)
   · dry: 바꿀 목록만 · 아니면 고른 CAS만 바꿈 (출처 칸에 정리 기록) */
function specialSetFromText_(text) {
  const out = {};
  String(text || '').split(/\r?\n/).forEach(line => {
    if (!/특별관리물질/.test(line)) return;
    (line.match(/\b\d{2,7}-\d{2}-\d\b/g) || []).forEach(c => { if (casCheck_(c) && !out[c]) out[c] = line.replace(/\b\d{2,7}-\d{2}-\d\b/g, '').replace(/[\t;|]+/g, ' ').replace(/^[\s\d.)]+/, '').replace(/\s{2,}/g, ' ').trim().slice(0, 80); });
  });
  return out;
}
function specialTruth_(req) {
  let text = String(req.text || ''), src = '붙여넣은 별표12 원문';
  if (!/특별관리물질/.test(text)) {
    const f = chemLawFetch_({ kind: 'special' });
    if (!f.success) return f;
    text = f.text; src = f.src;
  }
  const truth = specialSetFromText_(text);
  if (Object.keys(truth).length < 3) return { success: false, error: "별표12 원문에서 '(특별관리물질)' 표시를 찾지 못했습니다 — 안전보건규칙 별표12 원문을 ⑤ 칸에 불러온 뒤 다시 누르세요" };
  return { success: true, truth: truth, src: src };
}
function chemSpecialFix_(req) {
  const t = specialTruth_(req);
  if (!t.success) return t;
  const sh = lawSheet_(), last = sh.getLastRow();
  const cur = last >= 2 ? sh.getRange(2, 1, last - 1, LAW_HEADER.length).getDisplayValues() : [];
  const wrong = [], missing = [];
  cur.forEach((r, i) => {
    const cas = String(r[0]).trim(), v = String(r[5]).trim();
    if (!cas) return;
    if (v === '해당' && !t.truth[cas]) wrong.push({ row: i + 2, cas: cas, name: r[1], target: r[4] });
    if (t.truth[cas] && v !== '해당' && !NOT_TARGET_RE.test(v)) missing.push({ row: i + 2, cas: cas, name: r[1] || t.truth[cas], now: v });
  });
  const known = Object.keys(t.truth).map(c => ({ cas: c, name: t.truth[c] }));
  if (req.dry) return { success: true, dry: true, wrong: wrong, missing: missing, truth: known, src: t.src };
  const pick = new Set((req.cas || []).map(String));
  const today = todayKst_(), note = '특별관리 정리 ' + today;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  let cleared = 0, added = 0;
  try {
    const put = (x, v, why) => {   // 특별관리 · 출처 · 확인일 한 번에
      const s0 = String((cur[x.row - 2] || [])[6] || '');
      sh.getRange(x.row, 6, 1, 3).setValues([[v, safeCell_(((s0 ? s0 + ' · ' : '') + note + ' (' + why + ')').slice(0, 500)), today]]);
    };
    wrong.forEach(x => { if (pick.has(x.cas)) { put(x, '', '원문에 특별관리물질 표시 없음'); cleared++; } });
    missing.forEach(x => { if (pick.has(x.cas)) { put(x, '해당', t.src); added++; } });
  } finally { lock.releaseLock(); }
  return { success: true, cleared: cleared, added: added };
}
/* chemicals 시트: 특별관리물질 o 인데 성분 CAS가 법령대조표 '특별관리 해당'에 하나도 없는 제품 → 목록 (관리자가 골라 체크 풀기) */
function chemSpecialCheck_(req) {
  const sheet = findChemSheet_();
  if (!sheet) return { success: false, error: 'chemicals 시트가 없습니다' };
  const { C } = chemCols_(sheet);
  if (C.sp < 0 || C.name < 0) return { success: false, error: 'chemicals 시트에 특별관리 칸이 없습니다' };
  const law = readLaw_();
  const isSp = cas => !!(law[cas] && String(law[cas].special).trim() === '해당');
  const v = sheet.getDataRange().getValues();
  const prods = [];
  let cur = null;
  for (let i = 1; i < v.length; i++) {
    const nm = String(v[i][C.name] || '').trim();
    if (nm) { cur = { name: nm, row: i + 1, rows: [i + 1], sp: /^(o|O|○|●|예|해당|y|Y|v|V|✓|true|TRUE)$/.test(String(v[i][C.sp] || '').trim()), comps: [] }; prods.push(cur); }
    else if (cur) cur.rows.push(i + 1);
    if (!cur) continue;
    const cas = C.cas >= 0 ? String(v[i][C.cas] || '').trim() : '';
    const cn = C.comp >= 0 ? String(v[i][C.comp] || '').trim() : '';
    if (cas || cn) cur.comps.push({ name: cn, cas: cas, special: casCheck_(cas) === true && isSp(cas) });
  }
  const list = prods.filter(p => p.sp && !p.comps.some(c => c.special))
    .map(p => ({ name: p.name, row: p.row, comps: p.comps.map(c => ({ name: c.name, cas: c.cas })) }));
  const should = prods.filter(p => !p.sp && p.comps.some(c => c.special)).map(p => ({ name: p.name, row: p.row, comps: p.comps.filter(c => c.special).map(c => ({ name: c.name, cas: c.cas })) }));
  if (req.dry) return { success: true, dry: true, wrong: list, missing: should, lawSpecial: Object.keys(law).filter(isSp).length };
  const pick = new Set((req.names || []).map(String)), pickAdd = new Set((req.add || []).map(String));
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  let cleared = 0, added = 0;
  try {
    prods.forEach(p => {
      if (p.sp && pick.has(p.name) && list.some(x => x.name === p.name)) { p.rows.forEach(r => { if (String((v[r - 1] || [])[C.sp] || '').trim()) sheet.getRange(r, C.sp + 1).setValue(''); }); cleared++; }
      if (!p.sp && pickAdd.has(p.name) && should.some(x => x.name === p.name)) { sheet.getRange(p.row, C.sp + 1).setValue('o'); added++; }
    });
  } finally { lock.releaseLock(); }
  try { eduCacheClear_(); } catch (_) {}
  return { success: true, cleared: cleared, added: added };
}
function lawSameCycle_(a, b) {
  const m = v => (String(v || '').match(/^(\d+)\s*개월/) || [])[1];
  return !!m(a) && m(a) === m(b);
}
function chemLawImport_(req) {
  const KIND = { hc: 2, we: 3, target: 4, special: 5 };
  const ci = KIND[req.kind];
  if (ci === undefined) return { success: false, error: '항목을 고르세요' };
  const value = String(req.value || '').trim() || (req.kind === 'hc' || req.kind === 'we' ? '' : '해당');
  if (!value) return { success: false, error: '주기(예: 12개월)를 입력하세요' };
  const src = String(req.src || '').trim().slice(0, 80) || '고시 목록 붙여넣기';
  const lines = String(req.text || '').split(/\r?\n/).slice(0, 3000);
  // v20.5: 앱 화면(④ 제안 목록 · 법령대조표)을 복사해 붙여넣은 경우 거부 — 고시 원문만 받음
  if (/같은 CAS의 다른 제품 판정|법령대조표\(|기존 시트\(보건관리자 판정\)|특수건강진단\s+\d+개월\s+(같은|법령)/.test(String(req.text || ''))) {
    return { success: false, error: '앱 화면(④ 제안 목록)의 내용을 붙여넣으신 것 같습니다. 국가법령정보센터의 별표 원문(물질명 · CAS 번호)을 복사해 붙여넣으세요.' };
  }
  const sh = lawSheet_();
  const today = todayKst_();
  const last = sh.getLastRow();
  const cur = last >= 2 ? sh.getRange(2, 1, last - 1, LAW_HEADER.length).getDisplayValues() : [];
  const at = {};
  cur.forEach((r, i) => { if (String(r[0]).trim()) at[String(r[0]).trim()] = i; });
  let added = 0, updated = 0, same = 0, invalid = 0, keep6 = 0;
  const differ = [], seen = {};
  // v21.67 특별관리물질은 별표12 중 이름 뒤에 '(특별관리물질)' 표시가 있는 줄만 (예전: 별표12 전체 = 관리대상 전부가 특별관리로 들어갔음)
  let notSpecial = 0;
  lines.forEach(line => {
    if (req.kind === 'special' && !/특별관리물질/.test(String(line))) { notSpecial += (String(line).match(/\b\d{2,7}-\d{2}-\d\b/g) || []).length; return; }
    const found = String(line).match(/\b\d{2,7}-\d{2}-\d\b/g) || [];
    found.forEach(cas => {
      if (seen[cas]) return;
      seen[cas] = 1;
      if (!casCheck_(cas)) { invalid++; return; }
      const name = String(line).replace(/\b\d{2,7}-\d{2}-\d\b/g, '').replace(/[\t;|]+/g, ' ').replace(/^[\s\d.)]+/, '').replace(/\s{2,}/g, ' ').trim().slice(0, 80);
      if (at[cas] === undefined) {
        const row = [cas, name, '', '', '', '', src, today, '고시 붙여넣기'];
        row[ci] = value;
        cur.push(row); at[cas] = cur.length - 1; added++;
      } else {
        const row = cur[at[cas]];
        const old = String(row[ci] || '').trim();
        if (!old) { row[ci] = value; row[6] = String(row[6] || '').indexOf(src) >= 0 ? row[6] : (row[6] ? row[6] + ' · ' : '') + src; row[7] = today; if (!row[1]) row[1] = name; updated++; }
        else if (old === value || lawSameCycle_(old, value)) same++;   // '6개월(임/단시)' 와 '6개월'은 같은 주기
        else if (req.kind === 'hc' && LAW_CYCLE6.some(x => x.cas === cas) && lawSameCycle_(old, '6개월')) keep6++;   // 별표23 6개월 물질 — 별표22 기본값(12개월)보다 우선
        else differ.push(cas + ' (지금 ' + old + ' / 붙여넣기 ' + value + ')');
      }
    });
  });
  if (cur.length) {
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange(2, 1, cur.length, LAW_HEADER.length).setValues(cur.map(r => r.map(safeCell_)));
  }
  return { success: true, added: added, updated: updated, same: same, keep6: keep6, invalid: invalid, differ: differ.slice(0, 50), differCount: differ.length, notSpecial: notSpecial };
}

// ════════════════════════════════════════════════════════════════
// 3단계: AI MSDS 자동 해석 (Gemini) — 관리자 업로드 또는 부서 신규사용 보고서의 MSDS
//  · 키: 스크립트 속성 GEMINI_API_KEY (시트 메뉴 ⑥ 또는 관리자 화면) — 화면에는 저장하지 않음
//  · 판정 근거 3가지를 나란히: 법령대조표(CAS) · 기존 시트의 같은 CAS 판정 · MSDS 15번(법적규제) 항목
//  · 결과는 '제안'만 — 관리자가 고쳐서 승인한 것만 chemicals 시트에 새 제품으로 추가 (기존 제품은 바꾸지 않음)
//  · 개인정보는 보내지 않음 (MSDS 문서만)
// ════════════════════════════════════════════════════════════════
const AI_MAX_BYTES = 15 * 1024 * 1024;
function saveGeminiKey() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('AI(Gemini) 키 저장', 'Google AI Studio(aistudio.google.com)에서 만든 API 키를 붙여넣으세요.\n비워 두고 확인하면 저장된 키를 지웁니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const k = r.getResponseText().trim();
  if (k) PROPS.setProperty('GEMINI_API_KEY', k); else PROPS.deleteProperty('GEMINI_API_KEY');
  ui.alert(k ? 'AI 키를 저장했습니다.' : 'AI 키를 지웠습니다.');
}
function aiModel_() { return (getAdminCfg().data || {})['AI모델'] || 'gemini-2.5-flash'; }
function aiBackupModel_() { return (getAdminCfg().data || {})['AI예비모델'] || 'gemini-2.5-flash-lite'; }

// v21.4 Gemini 호출: 잠시 붐빔(503) · 한도(429) · 서버 오류(500/504)면 잠깐 기다렸다 다시, 그래도 안 되면 예비 모델로
//  반환: { code, j, model, tried } — code 200이면 j에 응답
const AI_RETRY_CODES = [429, 500, 502, 503, 504];
// v21.47 Google이 모델을 없애면(404 · 'no longer available') 쓸 수 있는 모델을 찾아 자동으로 바꾸고 스크립트 속성 AI_AUTO_MODEL에 기억
function aiAutoModel_() { const a = PROPS.getProperty('AI_AUTO_MODEL') || ''; return a && PROPS.getProperty('AI_AUTO_FOR') === aiModel_() ? a : ''; }
function aiVer_(m) { const v = String(m).match(/gemini-(\d+(?:\.\d+)?)/); return v ? parseFloat(v[1]) : 0; }
function aiFindModels_(key, msg, gone) {
  const out = [];
  const add = m => { m = String(m || '').replace(/^models\//, '').trim(); if (m && gone.indexOf(m) < 0 && out.indexOf(m) < 0) out.push(m); };
  const sug = String(msg || '').match(/models\/(gemini-[\w.\-]+)/g) || [];
  // 모델 목록: 글 생성(generateContent) 되는 gemini flash 중 새 버전 · lite 아닌 것 먼저 (미리보기 · 이미지 · 음성 · 임베딩 제외)
  try {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
    if (res.getResponseCode() === 200) {
      const ms = (JSON.parse(res.getContentText()).models || [])
        .filter(x => (x.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
        .map(x => String(x.name || '').replace(/^models\//, ''))
        .filter(m => /^gemini-\d/.test(m) && /flash/.test(m) && !/image|tts|audio|live|embed|thinking|exp|preview|\d{3,}$/.test(m));
      ms.sort((a, b) => (/lite/.test(a) - /lite/.test(b)) || (aiVer_(b) - aiVer_(a)) || (a.length - b.length));
      ms.forEach(add);
    }
  } catch (_) {}
  sug.forEach(add);
  return out.slice(0, 3);
}
// v21.48 응답 글: 생각(thought) 조각은 빼고 · JSON은 ``` 표시 · 앞뒤 설명 글 · 끝 쉼표를 정리해서 읽음
function aiText_(j) { return ((((j || {}).candidates || [])[0] || {}).content || { parts: [] }).parts.filter(p => !p.thought).map(p => p.text || '').join(''); }
// v21.49 AI 답 고쳐 읽기: 첫 JSON 덩어리만 · 문자열 안 줄바꿈 · 탭 · 잘못된 역슬래시 · 주석 · NaN · 끝 쉼표 · [ {…} ]로 감싼 답 · 중간에 끊긴 답(닫아 줌)
function aiJsonX_(text) {
  let t = String(text || '').replace(/^﻿/, '').trim().replace(/^```(?:json)?\s*|\s*```$/g, '');
  try { const d0 = JSON.parse(t); return { d: aiUnwrap_(d0), cut: false }; } catch (_) {}
  const a = t.search(/[{\[]/);
  if (a < 0) throw new Error('JSON 없음');
  let o = '', st = [], inS = false, i = a, done = false;
  for (; i < t.length; i++) {
    const ch = t[i];
    if (inS) {
      if (ch === '\\') {
        const n = t[i + 1];
        if (n === undefined) break;
        if ('"\\/bfnrt'.indexOf(n) >= 0) { o += ch + n; i++; }
        else if (n === 'u' && /^[0-9a-fA-F]{4}$/.test(t.substr(i + 2, 4))) { o += t.substr(i, 6); i += 5; }
        else o += '\\\\';
      } else if (ch === '"') { o += ch; inS = false; }
      else if (ch === '\n') o += '\\n'; else if (ch === '\r') o += '\\r'; else if (ch === '\t') o += '\\t';
      else if (ch < ' ') o += ' ';
      else o += ch;
      continue;
    }
    if (ch === '"') { inS = true; o += ch; continue; }
    if (ch === '/' && t[i + 1] === '/') { const e = t.indexOf('\n', i); i = e < 0 ? t.length : e; continue; }
    if (ch === '/' && t[i + 1] === '*') { const e = t.indexOf('*/', i + 2); i = e < 0 ? t.length : e + 1; continue; }
    if (ch === '{' || ch === '[') { st.push(ch === '{' ? '}' : ']'); o += ch; continue; }
    if (ch === '}' || ch === ']') { st.pop(); o += ch; if (!st.length) { done = true; break; } continue; }
    const w = t.slice(i).match(/^(NaN|undefined|-?Infinity)\b/);
    if (w) { o += 'null'; i += w[1].length - 1; continue; }
    o += ch;
  }
  let cut = false;
  if (!done) {   // 끊긴 답: 열린 문자열 · 괄호를 닫고, 끝에 걸린 쉼표 · 키 조각을 버림
    cut = true;
    if (inS) o += '"';
    o = o.replace(/,\s*"[^"]*"\s*:?\s*$/, '').replace(/([{])\s*"[^"]*"\s*:\s*$/, '$1').replace(/([{])\s*"[^"]*"\s*$/, '$1').replace(/[,:]\s*$/, '');
    while (st.length) o += st.pop();
  }
  o = o.replace(/,\s*([}\]])/g, '$1');
  let d;
  try { d = JSON.parse(o); }
  catch (e) {
    if (!cut) throw e;
    // 마지막 미완성 항목을 버리고 다시
    const k = Math.max(o.lastIndexOf('},'), o.lastIndexOf('],'));
    if (k < 0) throw e;
    let o2 = o.slice(0, k + 1), st2 = [], s2 = false;
    for (let q = 0; q < o2.length; q++) { const c = o2[q]; if (s2) { if (c === '\\') q++; else if (c === '"') s2 = false; continue; } if (c === '"') s2 = true; else if (c === '{') st2.push('}'); else if (c === '[') st2.push(']'); else if (c === '}' || c === ']') st2.pop(); }
    while (st2.length) o2 += st2.pop();
    d = JSON.parse(o2);
  }
  if (cut && (!d || typeof d !== 'object' || JSON.stringify(d).length < 40)) throw new Error('끊긴 답에 내용이 거의 없음');
  return { d: aiUnwrap_(d), cut: cut };
}
function aiUnwrap_(d) { return Array.isArray(d) && d.length && d[0] && typeof d[0] === 'object' && !Array.isArray(d[0]) && (d[0].product || d[0].components) ? d[0] : d; }
function aiJson_(text) {
  const x = aiJsonX_(text), d = x.d;
  if (x.cut && d && typeof d === 'object' && !Array.isArray(d)) d.warnings = ['AI 답이 중간에 끊겨 일부만 읽었습니다 — 빈 칸을 확인하세요'].concat(Array.isArray(d.warnings) ? d.warnings : []);
  return d;
}
// 못 읽었을 때 까닭 (모델 · 끝난 이유)
function aiWhy_(r) { const j = (r || {}).j || {}, c = (j.candidates || [])[0] || {}, b = (j.promptFeedback || {}).blockReason; return ' (모델 ' + ((r || {}).model || '') + (c.finishReason && c.finishReason !== 'STOP' ? ' · ' + c.finishReason : '') + (b ? ' · 막힘 ' + b : '') + (!aiText_(j) ? ' · 빈 답' : '') + ')'; }
function geminiCall_(body, key) {
  const auto = aiAutoModel_();
  const models = [auto, aiModel_(), aiBackupModel_()].filter((m, i, a) => m && a.indexOf(m) === i);
  let last = { code: 0, j: null, model: models[0], tried: 0 }, gone = [], found = false, keep = null;
  const t0 = Date.now(), LIMIT_MS = 270000;   // v21.49 Apps Script 6분 제한: 4분 30초가 지나면 더 묻지 않음
  for (let mi = 0; mi < models.length; mi++) {
    if (mi && Date.now() - t0 > LIMIT_MS) { last.timeUp = true; break; }
    const model = models[mi];
    // Gemini 3 이상은 temperature를 낮추면 같은 말을 되풀이하다 잘릴 수 있어 기본값(1.0)으로 둠
    let send = body;
    if (aiVer_(model) >= 3 && body.generationConfig && 'temperature' in body.generationConfig) { send = JSON.parse(JSON.stringify(body)); delete send.generationConfig.temperature; }
    const wantJson = !!(body.generationConfig && body.generationConfig.responseMimeType === 'application/json');
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
    for (let k = 0; k < 3; k++) {
      if (k && Date.now() - t0 > LIMIT_MS) { last.timeUp = true; break; }
      if (k) Utilities.sleep(k === 1 ? 1500 : 4000);
      last.tried++;
      let res;
      try { res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(send), headers: { 'x-goog-api-key': key }, muteHttpExceptions: true }); }
      catch (e) { last = { code: -1, j: null, model: model, tried: last.tried, err: e.message }; if (/timed? ?out|시간/i.test(e.message)) break; continue; }   // 시간 초과는 같은 모델로 되묻지 않고 다음 모델
      let j = null;
      try { j = JSON.parse(res.getContentText()); } catch (_) {}
      last = { code: res.getResponseCode(), j: j, model: model, tried: last.tried };
      if (last.code === 200 && wantJson) {   // v21.49 JSON을 못 읽거나 끊긴 답이면 다음 모델로 (6분 제한 때문에 같은 모델로 다시 묻지 않음) · 끊긴 답은 보관했다가 다 안 되면 고쳐 읽기로
        let ok = true, fix = false; try { fix = true; ok = !aiJsonX_(aiText_(j)).cut; } catch (_) { ok = false; fix = false; }
        if (!ok) {
          if (fix && !keep) keep = Object.assign({}, last);
          if (mi < models.length - 1) break;
          if (keep) { keep.tried = last.tried; return keep; }
          return last;
        }
      }
      if (last.code === 200) {
        if (gone.length && model !== auto) { PROPS.setProperty('AI_AUTO_MODEL', model); PROPS.setProperty('AI_AUTO_FOR', aiModel_()); }
        if (gone.length) last.switched = { from: gone.slice(), to: model };
        return last;
      }
      if (last.code === 404) {   // 없어진 모델 → 다음 모델, 다 없어졌으면 쓸 수 있는 모델을 찾아 붙임
        gone.push(model);
        if (model === auto) PROPS.deleteProperty('AI_AUTO_MODEL');
        if (!found && mi === models.length - 1) { found = true; aiFindModels_(key, ((j || {}).error || {}).message, gone.concat(models)).forEach(m => models.push(m)); }
        break;
      }
      if (last.code === 400) break;          // 모델 이름 문제 → 다음 모델
      if (AI_RETRY_CODES.indexOf(last.code) < 0) return last;      // 키 오류 등은 다시 해도 같음
    }
  }
  if (keep && (last.code === 200 || AI_RETRY_CODES.indexOf(last.code) >= 0 || last.code === 404 || last.code === 400 || last.code === -1)) { keep.tried = last.tried; return keep; }   // 다른 모델이 다 안 되면 끊긴 답이라도 고쳐 읽기로
  return last;
}
// 사용자에게 보여 줄 오류 문구
function geminiErr_(r, tail) {
  tail = tail || '';
  if (r.code === 429) return 'AI 무료 사용 한도를 넘었습니다. 잠시(1분~내일) 후 다시 시도하세요.' + tail;
  if (r.code === 503 || r.code === 500 || r.code === 502 || r.code === 504) return 'AI 서버(Google)가 지금 붐벼서 답하지 못했습니다. 1~2분 뒤 다시 물어봐 주세요.' + tail;
  if (r.code === -1) return 'AI 연결 실패: ' + (r.err || '') + (/timed? ?out|시간/i.test(r.err || '') ? ' — MSDS가 길어 AI가 늦게 답했습니다. 잠시 뒤 다시 하거나 [성분 이름 · CAS로 AI 추정]을 쓰세요' : '') + tail;
  if (r.code === 404) return 'AI 모델(' + (r.model || '') + ')을 Google이 더 이상 제공하지 않고, 쓸 수 있는 다른 모델도 찾지 못했습니다 — 시트 [관리자설정]의 AI모델 칸에 새 모델 이름(예: Google AI Studio에 보이는 gemini-…-flash)을 넣어 주세요.' + tail;
  if (r.code === 401 || r.code === 403) return 'AI 키가 올바르지 않거나 막혔습니다 — 관리자 화면 설정에서 Gemini 키를 확인하세요.' + tail;
  return 'AI 오류 (' + r.code + '): ' + (((r.j || {}).error || {}).message || '').slice(0, 160) + tail;
}

const AI_PROMPT = [
  '너는 산업보건 전문가다. 첨부한 한국어 물질안전보건자료(MSDS) PDF에서 아래 항목만 JSON으로 추출해라.',
  '문서에 없는 값은 빈 문자열로 두고 추측하지 마라. CAS 번호는 문서에 적힌 그대로 옮겨라(영업비밀이면 "영업비밀").',
  '함유량은 문서 표기 그대로(예: "1~5", "<1", "30-40").',
  '{"product":{"name":"제품명","manufacturer":"제조사 또는 공급자","usage":"권고 용도","signalWord":"신호어(위험/경고)",',
  '"pictograms":["MSDS 2번(유해성 · 위험성)의 그림문자를 아래 GHS 코드로만: GHS01 폭발성(터지는 폭탄), GHS02 인화성(불꽃), GHS03 산화성(원 위의 불꽃), GHS04 고압가스(가스 실린더), GHS05 부식성(손 · 금속이 녹음), GHS06 급성독성(해골), GHS07 경고(느낌표), GHS08 건강유해성(사람 가슴 별), GHS09 수생환경유해성(죽은 나무 · 물고기). 문서에 있는 그림만, 예: [\\"GHS02\\",\\"GHS07\\"]"],',
  '"emergency":{"eye":"4번 눈에 들어갔을 때","skin":"피부에 접촉했을 때","inhalation":"흡입했을 때","ingestion":"먹었을 때"},',
  '"sec8":{"resp":"8번 개인보호구 - 호흡기 보호 문구 원문 그대로 (착용 조건 문장까지 빼지 말 것)","eye":"눈 보호 원문","hand":"손 보호 원문","body":"신체 보호 원문"},',
  '"p280":"2번 예방조치 문구 중 보호장갑 · 보호의 · 보안경을 착용하라는 문구 원문(없으면 빈 문자열)",',
  '"ra":{"hcodes":"2번 유해 · 위험 문구의 H코드 전체를 쉼표로(예: H225,H319,H350)","state":"9번 물리적 상태: liquid(액체) · solid(고체) · gas(기체) 중 하나",',
  '"bp":"9번 끓는점 ℃ 숫자만(범위면 낮은 값, 분해 · 해당없음이면 빈칸)","dust":"고체일 때만 비산성: 1(덩어리 · 부스러지지 않음) 2(결정 · 입자, 먼지 조금) 3(고운 가루, 먼지 많음)"}},',
  '"components":[{"name":"구성성분명","cas":"CAS 번호","amount":"함유량(%)",',
  '"reg15":{"workEnv":"15번 법적규제에서 작업환경측정 대상 여부와 주기(예: 6개월, 해당없음)","healthCheck":"특수건강진단 대상 여부와 주기(예: 12개월, 해당없음)",',
  '"managed":"관리대상유해물질 해당 여부(해당/해당없음)","special":"특별관리물질 해당 여부(해당/해당없음)"},',
  '"ra":{"oelPpm":"8번 국내 노출기준 TWA ppm 숫자(없으면 빈칸)","oelMg":"8번 국내 노출기준 TWA mg/㎥ 숫자(없으면 빈칸)",',
  '"c":"발암성 GHS 구분(1A · 1B · 2, 2번 또는 11번 · 15번에 적힌 것, 없으면 빈칸 — IARC 그룹 · ACGIH A등급은 구분으로 옮기지 말 것)","m":"생식세포 변이원성 GHS 구분(1A · 1B · 2)","r":"생식독성 GHS 구분(1A · 1B · 2)",',
  '"hcodes":"이 성분에 해당하는 H코드(문서에 성분별로 없으면 빈칸)","bp":"이 성분의 끓는점 ℃(문서에 있을 때만)"}}],',
  '"warnings":["추출이 불확실한 부분"]}'
].join('\n');

// ════════════════════════════════════════════════════════════════
// v21.15 GHS 그림문자 9종 표준표 — 새로 승인하는 MSDS부터 (기존 시트 줄은 그대로)
//  · AI는 GHS 코드로 답하고, 직접 고친 이름(인화성액체 · 피부부식성 · 환경유해성 …)도 표준 이름으로 맞춤
//  · 그림: GHS01~05는 공식 그림문자(앱 주소 /ghs/GHS0N.png, 보건관리실 제공 원본), GHS06~09는 지금 시트에서 쓰는 드라이브 그림
//    관리자설정 'GHS0N그림주소'에 주소를 넣으면 그 그림을 우선 사용
// ════════════════════════════════════════════════════════════════
const GHS_IMG_BASE = 'https://buminhealth.github.io/health/ghs/';
const GHS_STD = [
  { code: 'GHS01', img: GHS_IMG_BASE + 'GHS01.png', name: '폭발성', id: '', alias: ['폭발', '폭탄', '자기반응성', '유기과산화물', '불안정폭발물'] },
  { code: 'GHS02', img: GHS_IMG_BASE + 'GHS02.png', name: '인화성', id: '1C0bts4wC2wkgD3rr9T0fw8aLKiEU45rx', alias: ['불꽃', '인화성액체', '인화성고체', '인화성가스', '인화성에어로졸', '자연발화성', '물반응성', '자기발열성'] },
  { code: 'GHS03', img: GHS_IMG_BASE + 'GHS03.png', name: '산화성', id: '15j8jY7yAmcnoBP423thC6eFnkgopZ-gq', alias: ['산화성액체', '산화성고체', '산화성가스', '원위의불꽃'] },
  { code: 'GHS04', img: GHS_IMG_BASE + 'GHS04.png', name: '고압가스', id: '1Ji04sVRENXsZwkARsSQWum3r57jJUCPe', alias: ['가스실린더', '압축가스', '액화가스', '용해가스'] },
  { code: 'GHS05', img: GHS_IMG_BASE + 'GHS05.png', name: '부식성', id: '1X8qLeNaNf8SIvWXPlGb1D1dSXTZB63Vh', alias: ['피부부식성', '금속부식성', '금속피부부식성', '피부또는금속부식성', '심한눈손상', '눈손상', '심한눈손상성'] },
  { code: 'GHS06', name: '급성독성', id: '1r1ehmbJ-EzShwiF-oLNw-pAb2mglotMy', alias: ['해골', '흡입독성', '급성독성물질', '경구독성', '경피독성'] },
  { code: 'GHS07', name: '경고', id: '1_EAoAE4_UhLAGtjvelobhkObfI_R0tcv', alias: ['느낌표', '피부과민성', '피부자극성', '눈자극성', '자극성', '마취작용', '오존층유해성'] },
  { code: 'GHS08', name: '건강유해성', id: '11Fy3UgwWs0iVlhKlDYlF1qpNipyBwuek', alias: ['발암성', '생식독성', '생식세포변이원성', '호흡기과민성', '흡인유해성', '흡입유해성', '표적장기독성', '특정표적장기독성'] },
  { code: 'GHS09', name: '수생환경유해성', id: '1kmSmD_Su7h05Dl7IyCdiL4BI14JaoddS', alias: ['환경유해성', '수생환경', '환경', '수생생물유해성'] }
];
// v21.85 H코드 → GHS 그림문자 (GHS 기준 · 우선순위: 해골이면 느낌표 빼고, 부식성이면 피부 · 눈 자극 느낌표 뺌)
function ghsFromH_(txt) {
  const hs = (String(txt || '').match(/H\d{3}/gi) || []).map(x => +x.slice(1));
  const has = list => hs.some(h => list.indexOf(h) >= 0);
  const out = [];
  if (has([200, 201, 202, 203, 204, 205, 240, 241])) out.push('GHS01');
  if (has([220, 221, 222, 223, 224, 225, 226, 228, 241, 242, 250, 251, 252, 260, 261])) out.push('GHS02');
  if (has([270, 271, 272])) out.push('GHS03');
  if (has([280, 281])) out.push('GHS04');
  const g5 = has([290, 314, 318]); if (g5) out.push('GHS05');
  const g6 = has([300, 301, 310, 311, 330, 331]); if (g6) out.push('GHS06');
  const g8 = has([304, 334, 340, 341, 350, 351, 360, 361, 370, 371, 372, 373]);
  const g7c = [302, 312, 332, 317, 335, 336, 420].concat(g5 ? [] : [315, 319]);
  if (!g6 && has(g7c)) out.push('GHS07');
  if (g8) out.push('GHS08');
  if (has([400, 410, 411])) out.push('GHS09');
  return out;
}
function ghsKey_(x) { return String(x || '').replace(/[\s·,()\[\]_\-\/.]/g, '').toLowerCase(); }
// 이름 · 코드 목록 → { names: 표준 이름(코드 순, 중복 없음), unknown: 못 맞춘 것 }
function ghsNormalize_(list) {
  const hit = {}, unknown = [];
  (list || []).forEach(raw => {
    const k = ghsKey_(raw); if (!k) return;
    const g = GHS_STD.find(x => k === x.code.toLowerCase() || k === ghsKey_(x.name) || x.alias.some(a => ghsKey_(a) === k))
           || GHS_STD.find(x => k.indexOf(x.code.toLowerCase()) >= 0)
           || GHS_STD.find(x => x.alias.concat([x.name]).some(a => ghsKey_(a).length >= 3 && k.indexOf(ghsKey_(a)) >= 0));
    if (g) hit[g.code] = g; else unknown.push(String(raw).trim());
  });
  return { names: GHS_STD.filter(x => hit[x.code]).map(x => x.name), codes: GHS_STD.filter(x => hit[x.code]).map(x => x.code), unknown: unknown };
}
function ghsUrl_(name) {
  const g = GHS_STD.find(x => x.name === name); if (!g) return '';
  const own = String((getAdminCfg().data || {})[g.code + '그림주소'] || '').trim();
  return own || g.img || (g.id ? 'https://drive.google.com/uc?export=view&id=' + g.id : 'ghs:' + g.code);
}
function ghsIcons_(names) { return (names || []).map(n => { const u = ghsUrl_(n); return u ? u + '|' + n : ''; }).filter(Boolean).join(','); }

function aiCallGemini_(bytes) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 키가 없습니다 — 시트 메뉴 ⑥ 또는 관리자 화면에서 Gemini 키를 저장하세요. (키 없이도 아래에 직접 입력해 등록할 수 있습니다)' };
  if (bytes.length > AI_MAX_BYTES) return { success: false, error: 'PDF가 너무 큽니다 (15MB 이하)' };
  const body = { contents: [{ parts: [{ inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(bytes) } }, { text: AI_PROMPT }] }],
                 generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) return { success: false, error: geminiErr_(r, ' (직접 입력도 가능)') };
  const text = aiText_(j);
  try { return { success: true, data: aiJson_(text) }; }
  catch (_) { return { success: false, error: 'AI 응답을 읽지 못했습니다' + aiWhy_(r) + ' — 다시 시도하거나 직접 입력하세요' }; }
}

// AI 추출값(또는 직접 입력값)에 판정 근거를 붙임
function aiJudge_(data) {
  const { rows } = chemRows_();
  const law = readLaw_();
  const byCas = {};
  rows.forEach(r => { if (casCheck_(r.cas)) (byCas[r.cas] = byCas[r.cas] || []).push(r); });
  // v21.67 예전 /…|o/i 는 글자 o가 들어간 모든 글(예: 'Methanol')을 '예'로 봤음 → o 한 글자 · 해당 · 대상 · 예 · yes · true 만
  const neg = v => /해당\s*없음|비해당|미해당|아님|없음|\bno\b|\bnot\b|false|N\/A/i.test(String(v || ''));
  const yes = v => (/해당|대상|^\s*예\s*$|\byes\b|\btrue\b|^\s*[oO○●✓v]\s*$/i.test(String(v || ''))) && !neg(v);
  // 특별관리: 법령대조표 '해당' 또는 MSDS 15번에 '특별관리물질'이라는 말이 분명히 있을 때만 ('관리대상유해물질'은 특별관리 아님)
  const yesSp = v => /특별\s*관리\s*물질/.test(String(v || '')) && !neg(v) || /^\s*(해당|예|[oO○●✓])\s*$/.test(String(v || ''));
  const cycleOf = v => { const m = String(v || '').match(/(\d+)\s*개월/); return m ? m[1] + '개월' : ''; };
  const p = data.product || {};
  const comps = (data.components || []).map(c => {
    const ci = casFromCell_(String(c.cas || '').trim());
    const cas = ci.fixed || ci.raw;
    const ok = casCheck_(cas) === true;
    const same = ok ? (byCas[cas] || []) : [];
    const sheetHc = [...new Set(same.map(r => r.hc).filter(Boolean))], sheetWe = [...new Set(same.map(r => r.we).filter(Boolean))];
    const L = ok ? law[cas] : null;
    const r15 = c.reg15 || {};
    // 제안 우선순위: 법령대조표 → 기존 시트(같은 CAS, 값이 하나) → MSDS 15번
    const pick = (lawV, sheetVals, msdsV) => {
      if (lawV && isCycle_(lawV)) return { v: lawV, src: '법령대조표' };
      if (sheetVals.length === 1) return { v: sheetVals[0], src: '기존 시트(같은 CAS)' };
      if (cycleOf(msdsV)) return { v: cycleOf(msdsV), src: 'MSDS 15번' };
      return { v: '', src: '' };
    };
    const hc = pick(L && L.hc, sheetHc, r15.healthCheck), we = pick(L && L.we, sheetWe, r15.workEnv);
    return {
      name: String(c.name || '').trim(), cas: cas, casRaw: String(c.cas || ''), casOk: ok, casNote: ci.fixed ? ci.why : (ok ? '' : (ci.why || '검증숫자 틀림 · MSDS 확인')),
      amount: String(c.amount || '').trim(), ra: chemraCompNorm_(c.ra),
      hc: hc.v, hcSrc: hc.src, we: we.v, weSrc: we.src,
      managed: (L && yes(L.target)) || yes(r15.managed), special: (L && /^\s*해당\s*$/.test(String(L.special || ''))) || (!(L && NOT_TARGET_RE.test(String(L.special || '').trim())) && yesSp(r15.special)),
      evidence: { law: L ? { hc: L.hc, we: L.we, target: L.target, special: L.special } : null,
                  sheet: { hc: sheetHc, we: sheetWe, products: same.slice(0, 3).map(r => r.product) },
                  msds15: { hc: r15.healthCheck || '', we: r15.workEnv || '', managed: r15.managed || '', special: r15.special || '' } }
    };
  });
  const iconMap = {};
  try {
    const sh = findChemSheet_();
    const v = sh ? sh.getDataRange().getValues() : [];
    const ic = v.length ? v[0].map(h => String(h).trim()).indexOf('iconUrl') : -1;
    if (ic >= 0) v.slice(1).forEach(r => String(r[ic] || '').split(',').forEach(part => {
      const pts = part.trim().split('|'); if (pts[1] && !iconMap[pts[1].trim()]) iconMap[pts[1].trim()] = pts[0].trim();
    }));
  } catch (_) {}
  const names = rows.map(r => r.product);
  const pname = String(p.name || '').trim();
  // v21.85 AI가 그림문자를 비워 두면 H코드(2번 유해 · 위험 문구)로 추정 — 화면에서 확인
  const picH = (function(){ const n = ghsNormalize_(p.pictograms).names; if (n.length) return { names: n, fromH: '' };
    const hs = [String((p.ra || {}).hcodes || '')].concat((data.components || []).map(c => String((c.ra || {}).hcodes || ''))).join(',');
    const codes = ghsFromH_(hs); return { names: codes.length ? ghsNormalize_(codes).names : [], fromH: codes.length ? (hs.match(/H\d{3}/gi) || []).map(x => x.toUpperCase()).filter((x, i, a) => a.indexOf(x) === i).join(',') : '' }; })();
  return {
    ppe: (function(){ const s8 = p.sec8 || {}; try { return guidePpe_({ resp: guideStr_(s8.resp, 300), eye: guideStr_(s8.eye, 300), hand: guideStr_(s8.hand, 300), body: guideStr_(s8.body, 300) }, guideStr_(p.p280, 300), []); } catch (_) { return null; } })(),   // v21.73 8번 개인보호구 · 착용 조건
    sec8: p.sec8 || {},
    product: { name: pname, manufacturer: String(p.manufacturer || '').trim(), usage: String(p.usage || '').trim(), signalWord: String(p.signalWord || '').trim(),
               pictograms: picH.names, pictoUnknown: ghsNormalize_(p.pictograms).unknown, pictoFromH: picH.fromH,
               emergency: p.emergency || {}, ra: chemraProdNorm_(p.ra) },
    components: comps,
    targetManage: comps.some(c => c.managed), specialManage: comps.some(c => c.special),
    iconKnown: GHS_STD.map(x => x.name), iconSheet: Object.keys(iconMap), duplicate: pname && names.indexOf(pname) >= 0,
    warnings: (data.warnings || []).map(String).slice(0, 10)
  };
}

function aiBytes_(req) {
  if (req.path) {
    const path = normPath_(req.path);
    if (path.indexOf('records/chem_msds/') !== 0 && path.indexOf('MSDS원본/') !== 0) return { error: '읽을 수 없는 경로' };
    const f = getFile_(path);
    if (!f) return { error: '파일을 찾지 못했습니다' };
    return { bytes: f.getBlob().getBytes(), path: path };
  }
  if (!req.content) return { error: 'PDF가 없습니다' };
  const bytes = Utilities.base64Decode(String(req.content));
  const name = String(req.name || 'msds.pdf').replace(/[\\/:*?"<>|]/g, '_').slice(-80);
  const path = 'MSDS원본/' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') + '_' + Date.now() + '_' + name;
  writeFile_(path, bytes, 'application/pdf', '');   // 관리자 업로드 원본 보관
  return { bytes: bytes, path: path };
}

function aiOp_(req, s) {
  const deny = requireAdmin_(s);
  if (deny) return deny;
  switch (req.op) {
    case 'ai.status':
      return { success: true, hasKey: !!PROPS.getProperty('GEMINI_API_KEY'), model: aiAutoModel_() || aiModel_() };
    case 'ai.setKey': {
      const k = String(req.key || '').trim();
      if (k) PROPS.setProperty('GEMINI_API_KEY', k); else PROPS.deleteProperty('GEMINI_API_KEY');
      return { success: true, hasKey: !!k };
    }
    case 'ai.list': {   // 부서가 신규사용 보고서에 첨부한 MSDS
      const out = [];
      getFolders_(['records', 'chem_msds']).forEach(folder => {
        const it = folder.getFiles();
        while (it.hasNext()) {
          const f = it.next();
          let m = {}; try { m = JSON.parse(f.getDescription() || '{}'); } catch (_) {}
          out.push({ path: 'records/chem_msds/' + f.getName(), name: f.getName(), dept: m.dept || '', size: f.getSize(),
                     date: Utilities.formatDate(f.getLastUpdated(), TZ, 'yyyy-MM-dd'), aiDone: !!m.aiDone });
        }
      });
      out.sort((a, b) => (b.date + b.name).localeCompare(a.date + a.name));
      return { success: true, data: out.slice(0, 100) };
    }
    case 'ai.analyze': {
      const b = aiBytes_(req);
      if (b.error) return { success: false, error: b.error };
      const r = aiCallGemini_(b.bytes);
      if (!r.success) return Object.assign(r, { path: b.path, draft: aiJudge_({ product: {}, components: [] }) });
      return { success: true, path: b.path, model: aiModel_(), draft: aiJudge_(r.data) };
    }
    case 'ai.products': {   // 비교할 기존 제품 목록
      const names = [];
      chemRows_().rows.forEach(r => { if (names.indexOf(r.product) < 0) names.push(r.product); });
      return { success: true, data: names };
    }
    case 'ai.compare': {    // 기존 제품 묶음 (개정 비교용)
      const sh = findChemSheet_();
      const b = sh ? chemBlock_(sh, String(req.name || '').trim()) : null;
      if (!b) return { success: false, error: '기존 제품을 찾지 못했습니다' };
      return { success: true, row: b.row, count: b.count, product: b.product, components: b.components };
    }
    case 'ai.judge':   // 직접 입력 · 고친 값으로 다시 판정 (AI 없이)
      return { success: true, draft: aiJudge_(req.data || {}) };
    case 'ai.apply': {   // v21.86 부서 신규사용 보고서 MSDS를 AI 검토 → 시트 반영하면 그 보고서도 승인(대장 적용)
      const r = aiApply_(req);
      if (r && r.success) { try { r.ledger = aiLedgerAuto_(req, r.mode === 'revise' ? String(req.target || '') : ''); } catch (e) { r.ledger = { error: String(e && e.message || e) }; } }
      return r;
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

// chemicals 시트 열 위치
function chemCols_(sheet) {
  const head = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const ix = (...ks) => { for (const k of ks) { const i = head.indexOf(k); if (i >= 0) return i; } return -1; };
  return { head: head, C: { name: ix('name', '물질명', '제품명'), mf: ix('manufacturer', '제조사'), dept: ix('department', '부서', '사용부서'), usage: ix('usage', '용도'),
    comp: ix('compName', '구성성분명', '성분명'), cas: ix('casNumber', 'CAS', 'CAS번호'), amt: ix('amount', '함유량'),
    tg: ix('targetManage', '관리대상'), sp: ix('specialManage', '특별관리'), we: ix('workEnv', '작업환경측정'), hc: ix('healthCheck', '특수건강검진', '건강검진'),
    em: ix('emergency', '응급처치'), pdf: ix('pdfUrl', 'PDF'), icon: ix('iconUrl', '위험그림문자'), memo: ix('메모1', '비고'), memo2: ix('메모2'),
    sw: ix('signalWord', '신호어') } };
}
// 제품 한 묶음(제품 줄 + 아래 성분 줄)의 위치와 값
function chemBlock_(sheet, name) {
  const { head, C } = chemCols_(sheet);
  const v = sheet.getDataRange().getValues();
  const disp = sheet.getDataRange().getDisplayValues();
  const nm = r => C.name >= 0 ? String(v[r][C.name] || '').trim() : '';
  let start = -1;
  for (let r = 1; r < v.length; r++) if (nm(r) === name) { start = r; break; }
  if (start < 0) {   // v21.84 화면이 같은 이름 물질을 '이름 · 제조사'(제조사가 없으면 '이름 · #2')로 따로 보여 줌 → 그 줄 찾기
    const i = name.lastIndexOf(' · ');
    if (i > 0) {
      const base = name.slice(0, i), mf = name.slice(i + 3).trim(); let k = 0;
      for (let r = 1; r < v.length; r++) if (nm(r) === base) { k++; const m = C.mf >= 0 ? String(disp[r][C.mf] || '').trim() : ''; if (k > 1 && (m === mf || mf === '#' + k)) { start = r; break; } }
    }
  }
  if (start < 0) return null;
  let end = start + 1;
  while (end < v.length && !nm(end) && disp[end].some(x => String(x).trim())) end++;
  const g = (r, k) => C[k] >= 0 ? String(disp[r][C[k]] || '').trim() : '';
  return {
    row: start + 1, count: end - start, raw: v.slice(start, end), width: head.length,
    product: { name: name, manufacturer: g(start, 'mf'), department: g(start, 'dept'), usage: g(start, 'usage'), target: g(start, 'tg'), special: g(start, 'sp'),
               emergency: g(start, 'em'), pdfUrl: g(start, 'pdf'), iconUrl: g(start, 'icon'), signalWord: g(start, 'sw') },
    components: v.slice(start, end).map((_, i) => ({ name: g(start + i, 'comp'), cas: g(start + i, 'cas'), amount: g(start + i, 'amt'),
      hc: g(start + i, 'hc'), we: g(start + i, 'we'), memo: g(start + i, 'memo'), memo2: g(start + i, 'memo2') })).filter(c => c.name || c.cas)
  };
}

// 승인: chemicals 시트에 새 제품 추가 (첫 줄 = 제품 정보 + 첫 성분, 다음 줄 = 성분만)
//  mode 'revise' + target: 기존 제품 묶음을 새 내용으로 바꿈 (이전 줄은 '개정이력' 시트에 보관)
// v21.86 시트 반영한 MSDS가 부서 신규사용 보고서 첨부면 → 그 보고서 승인(신규사용 · 중단 대장 적용). 반환 null = 보고서 첨부 아님
function aiLedgerAuto_(req, target) {
  const path = req.path ? normPath_(req.path) : '';
  if (path.indexOf('records/chem_msds/신규_') !== 0) return null;
  const fname = path.slice('records/chem_msds/'.length), orig = fname.replace(/^신규_\d+_/, '');
  let dept = ''; try { const f = getFile_(path); dept = f ? (JSON.parse(f.getDescription() || '{}').dept || '') : ''; } catch (_) {}
  if (!clLedgerFrom_()) return { skipped: '신규사용 · 중단 대장을 아직 시작하지 않아 보고서 승인은 건너뜀' };
  const dec = clLedgerDecisions_();
  const pend = clLedgerReports_().filter(r => !dec[r.recordId] && r.isNew && String(r.submitted || '') >= clLedgerFrom_())
    .filter(r => !dept || sameDept_(r.newDept || r.dept || '', dept));
  const nm = clLedgerNormName_(String((req.data || {}).product && req.data.product.name || ''));
  const byFile = pend.filter(r => String(r.newMsdsFileName || '') === orig);
  const byName = pend.filter(r => { const k = clLedgerNormName_(r.newProduct || r.product || ''); return k && (k === nm || (target && k === clLedgerNormName_(target))); });
  const hit = (byFile.length ? byFile : byName).sort((a, b) => String(b.submitted).localeCompare(String(a.submitted)))[0];
  if (!hit) return { skipped: '이 MSDS와 맞는 반영 대기 신규사용 보고서가 없음 (이미 처리했거나 대장 시작 전 보고서)' };
  const x = clLedgerApprove_({ recordId: hit.recordId }, '보건관리자 (AI 검토 · 시트 반영 = 승인)');
  return x && x.success ? { approved: true, recordId: hit.recordId, docNo: hit.docNo || '', product: hit.newProduct || hit.product || '' } : { error: (x && x.error) || '보고서 승인 실패' };
}
function aiApply_(req) {
  const d = req.data || {};
  const p = d.product || {};
  const comps = (d.components || []).filter(c => String(c.name || '').trim());
  const name = String(p.name || '').trim();
  if (!name) return { success: false, error: '제품명을 입력하세요' };
  if (!comps.length) return { success: false, error: '구성성분을 1개 이상 입력하세요' };
  const bad = comps.filter(c => /^\d/.test(String(c.cas || '').trim()) && !casCheck_(String(c.cas).trim()));
  if (bad.length) return { success: false, error: 'CAS 검증숫자가 맞지 않습니다: ' + bad.map(c => c.cas).join(', ') };
  const sheet = findChemSheet_();
  if (!sheet) return { success: false, error: 'chemicals 시트가 없습니다' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  try {
    const { rows } = chemRows_();
    const revise = req.mode === 'revise';
    const target = String(req.target || '').trim();
    let old = null;
    if (revise) {
      old = chemBlock_(sheet, target);
      if (!old) return { success: false, error: '개정할 기존 제품을 찾지 못했습니다: ' + target };
      if (name !== target && rows.some(r => r.product === name)) return { success: false, error: '바꿀 제품명과 같은 이름의 다른 제품이 있습니다' };
    } else if (rows.some(r => r.product === name)) {
      return { success: false, error: '같은 이름의 제품이 이미 있습니다 — [기존 제품과 비교]로 개정 반영하세요' };
    }
    if (chemCols_(sheet).C.sw < 0) sheet.getRange(1, sheet.getLastColumn() + 1).setValue('signalWord');   // v21.15 신호어 칸 (기존 줄은 비어 있음)
    const { head, C } = chemCols_(sheet);
    // 원본 PDF 링크 (보기 전용 공유 — 실패해도 진행). 직접 입력 + PDF면 여기서 보관
    if (!req.path && req.content) { const b = aiBytes_(req); if (!b.error) req.path = b.path; }
    let pdfUrl = '';
    if (req.path) {
      try {
        const f = getFile_(normPath_(req.path));
        if (f) { try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (_) {} pdfUrl = f.getUrl();
                 let m = {}; try { m = JSON.parse(f.getDescription() || '{}'); } catch (_) {} m.aiDone = 1; f.setDescription(JSON.stringify(m)); }
      } catch (_) {}
    }
    // 그림문자: 시트에 이미 있는 같은 이름 그림의 주소 재사용
    const iconMap = {};
    if (C.icon >= 0) sheet.getRange(2, C.icon + 1, Math.max(sheet.getLastRow() - 1, 1), 1).getValues().forEach(r => String(r[0] || '').split(',').forEach(part => {
      const pts = part.trim().split('|'); if (pts[1] && !iconMap[pts[1].trim()]) iconMap[pts[1].trim()] = pts[0].trim();
    }));
    // v21.15 표준 9종으로 맞춰 그림 연결 (예전: 시트에 같은 이름이 있는 그림만 → 이름이 다르면 빠졌음)
    const pic = ghsNormalize_(p.pictograms);
    let icons = ghsIcons_(pic.names);
    let signal = /위험/.test(String(p.signalWord || '')) ? '위험' : (/경고/.test(String(p.signalWord || '')) ? '경고' : '');
    if (revise) {   // 개정: 비어 있는 값은 기존 값 유지
      if (!icons) icons = old.product.iconUrl;
      if (!signal) signal = old.product.signalWord || '';
      if (!pdfUrl) pdfUrl = old.product.pdfUrl;
      if (!(d.departments || []).length) d.departments = old.product.department.split(/[,\/]/).map(x => x.trim()).filter(Boolean);
    }
    const em = p.emergency || {};
    let emText = [em.eye || em.skin ? '[피부,눈] ' + [em.eye, em.skin].filter(Boolean).join(' ') : '', em.inhalation ? '[흡입] ' + em.inhalation : '',
                    em.ingestion ? '[먹었을때] ' + em.ingestion : ''].filter(Boolean).join('\n');
    if (revise && !emText) emText = old.product.emergency;
    const width = head.length;
    const out = comps.map((c, i) => {
      const r = new Array(width).fill('');
      const set = (k, v) => { if (C[k] >= 0) r[C[k]] = safeCell_(String(v == null ? '' : v)); };
      if (i === 0) {
        set('name', name); set('mf', p.manufacturer); set('dept', (d.departments || []).join(',')); set('usage', p.usage);
        set('tg', d.targetManage ? 'o' : ''); set('sp', d.specialManage ? 'o' : ''); set('em', emText); set('pdf', pdfUrl); set('icon', icons); set('sw', signal);
      }
      set('comp', c.name); set('cas', String(c.cas || '').trim()); set('amt', c.amount); set('we', c.we); set('hc', c.hc); set('memo', c.memo); set('memo2', c.memo2);
      return r;
    });
    let start = sheet.getLastRow() + 1;
    if (revise) {
      // 이전 줄 보관 → 묶음 크기 맞춘 뒤 덮어쓰기
      let hist = SS.getSheetByName('개정이력');
      if (!hist) { hist = SS.insertSheet('개정이력'); hist.appendRow(['개정일시', '제품명', '새 제품명', '원본 PDF'].concat(head)); hist.setFrozenRows(1); }
      const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
      hist.getRange(hist.getLastRow() + 1, 1, old.raw.length, 4 + width).setValues(
        old.raw.map((r, i) => [i ? '' : now, i ? '' : target, i ? '' : name, i ? '' : pdfUrl].concat(r.map(x => x instanceof Date ? fmtDate_(x) : safeCell_(x)))));
      start = old.row;
      if (out.length > old.count) sheet.insertRowsAfter(old.row + old.count - 1, out.length - old.count);
      if (out.length < old.count) sheet.deleteRows(old.row + out.length, old.count - out.length);
    }
    [C.cas, C.amt].forEach(ci => { if (ci >= 0) sheet.getRange(start, ci + 1, out.length, 1).setNumberFormat('@'); });
    sheet.getRange(start, 1, out.length, width).setValues(out);
    // v20.0: 새 물질 → 사용 부서 교육 대상 (개정은 성분이 새로 들어온 경우만)
    let eduAdded = 0;
    try {
      const depts = d.departments || [];
      if (!revise) eduAdded = newChemAdd_(name, depts, 'AI MSDS 검토 승인', '');
      else {
        const oldKeys = old.components.map(c => casCheck_(c.cas) ? c.cas : normChem_(c.name));
        const added = comps.filter(c => oldKeys.indexOf(casCheck_(String(c.cas || '').trim()) ? String(c.cas).trim() : normChem_(c.name)) < 0).map(c => c.name);
        if (added.length) eduAdded = newChemAdd_(name, depts, 'MSDS 개정 승인', '성분 추가: ' + added.join(', '));
      }
    } catch (_) {}
    let raSaved = '';
    if (d.ra && typeof d.ra === 'object') {   // v21.40 AI MSDS 검토에서 함께 계산한 위험성평가 → 목록 갱신
      try { const rr = chemraPut_(Object.assign({}, d.ra, { product: name, dept: (d.departments || []).join(','), src: revise ? 'MSDS 개정 승인' : 'AI MSDS 검토' }), revise ? target : ''); raSaved = rr.success ? '저장' : (rr.error || ''); }
      catch (e) { raSaved = '실패: ' + e.message; }
    }
    return { success: true, raSaved: raSaved, eduAdded: eduAdded, mode: revise ? 'revise' : 'new', row: start, rows: out.length, oldRows: old ? old.count : 0, pdfUrl: pdfUrl, icons: icons ? icons.split(',').length : 0, iconNames: pic.names, iconsUnknown: pic.unknown, signalWord: signal };
  } finally {
    lock.releaseLock();
  }
}

// ════════════════════════════════════════════════════════════════
// v21.40 화학물질 위험성평가 (KRAS 화학물질 위험성 평가표 양식 · 지침해설서 부록3 곱셈법)
//  · 시트 [화학물질위험성평가]: 제품 1줄 (성분 · 조치는 '데이터' 칸 JSON) — 다시 저장하면 이전 줄은 [화학물질위험성평가_이력]
//  · 점수 계산은 화면(같은 지침 표)에서 하고 서버는 숫자 범위만 확인해 보관
//  · AI는 MSDS에서 값만 읽음: AI MSDS 검토(새 물질) 또는 [MSDS 읽기](목록에 있는 물질, 하루 CHEMRA_LIMIT회 · 기본 50)
// ════════════════════════════════════════════════════════════════
const CHEMRA_SHEET = '화학물질위험성평가', CHEMRA_HIST = '화학물질위험성평가_이력';
const CHEMRA_ANNUAL = '화학물질위험성평가_정기';
const CHEMRA_ANNUAL_HEADER = ['차수', '확정일시', '확정자', '제품명', '부서', '공정명', '평가일', '출처', '노출수준', '유해성', '위험성', '등급', '개선후위험성', '데이터', '점검'];
const CHEMRA_HEADER = ['제품명', '부서', '공정명', '평가일', '평가자', '출처', '노출수준', '유해성', '위험성', '등급', '개선후위험성', '데이터', '수정일시'];
const CHEMRA_LIMIT = 50;
function chemraNum_(v) { const m = String(v == null ? '' : v).replace(/,/g, '').match(/-?\d+(\.\d+)?/); return m ? m[0] : ''; }
function chemraCat_(v) { const m = String(v || '').toUpperCase().match(/\b(1A|1B|1|2)\b/); return m ? m[1] : ''; }
function chemraCodes_(v) { const a = String(v || '').toUpperCase().match(/H\d{3}[A-Z]{0,2}/g) || []; return a.filter((x, i) => a.indexOf(x) === i).join(','); }
function chemraCompNorm_(r) {
  r = r || {};
  return { oelPpm: chemraNum_(r.oelPpm), oelMg: chemraNum_(r.oelMg), c: chemraCat_(r.c), m: chemraCat_(r.m), r: chemraCat_(r.r), hcodes: chemraCodes_(r.hcodes), bp: chemraNum_(r.bp) };
}
function chemraProdNorm_(r) {
  r = r || {};
  const st = String(r.state || '').toLowerCase();
  return { hcodes: chemraCodes_(r.hcodes), state: /gas|기체|가스/.test(st) ? 'gas' : /solid|고체|분말|가루|결정/.test(st) ? 'solid' : /liquid|액체|액상/.test(st) ? 'liquid' : '',
           bp: chemraNum_(r.bp), dust: /^[123]$/.test(String(r.dust || '').trim()) ? String(r.dust).trim() : '' };
}
function chemraSheet_(name, head) {
  let sh = SS.getSheetByName(name);
  if (!sh) { sh = SS.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
function chemraRows_() {
  const sh = SS.getSheetByName(CHEMRA_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(1, 1, sh.getLastRow(), CHEMRA_HEADER.length).getDisplayValues();
  const H = v[0].map(String);
  const ix = k => H.indexOf(k);
  return v.slice(1).map((r, i) => {
    let data = {}; try { data = JSON.parse(r[ix('데이터')] || '{}'); } catch (_) {}
    return { _row: i + 2, product: r[ix('제품명')], dept: r[ix('부서')], proc: r[ix('공정명')], date: r[ix('평가일')], by: r[ix('평가자')], src: r[ix('출처')],
             e: +r[ix('노출수준')] || 0, sv: +r[ix('유해성')] || 0, risk: +r[ix('위험성')] || 0, grade: r[ix('등급')], after: +r[ix('개선후위험성')] || 0, at: r[ix('수정일시')], data: data };
  }).filter(o => o.product);
}
// 저장(같은 제품명이면 바꿈 · 이전 줄은 이력). oldName: 개정으로 제품명이 바뀐 경우 예전 이름
// v21.57 안전보건공단 화학물질정보(MSDS) 오픈API — CAS로 찾고 유해성 · 노출기준 · 물리화학적 특성 · 법적규제 항목 글을 모음 (공공데이터포털 인증키 KOSHA_KEY)
const KOSHA_MSDS_BASE = ['https://msds.kosha.or.kr/openapi/service/msdschem', 'http://msds.kosha.or.kr/openapi/service/msdschem'];
function koshaMsdsGet_(path) {
  const key = PROPS.getProperty('KOSHA_KEY');
  let last = '';
  for (const base of KOSHA_MSDS_BASE) {
    try {
      const res = UrlFetchApp.fetch(base + path + (path.indexOf('?') >= 0 ? '&' : '?') + 'serviceKey=' + encodeURIComponent(key), { muteHttpExceptions: true });
      const t = res.getContentText() || '';
      if (res.getResponseCode() === 200 && /<item>|<items/.test(t)) return { ok: true, text: t };
      last = (t.match(/<returnAuthMsg>([^<]+)/) || t.match(/<resultMsg>([^<]+)/) || [])[1] || ('응답 ' + res.getResponseCode());
    } catch (e) { last = e.message; }
  }
  return { ok: false, why: last };
}
function xmlTag_(x, tag) { const m = String(x).match(new RegExp('<' + tag + '>([\\s\\S]*?)</' + tag + '>')); return m ? m[1].replace(/<!\[CDATA\[|\]\]>/g, '').replace(/<[^>]+>/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim() : ''; }
function koshaMsds_(cas) {
  if (!PROPS.getProperty('KOSHA_KEY')) return { ok: false, why: '공공데이터포털 인증키 없음' };
  const ck = 'kmsds_' + cas, cache = CacheService.getScriptCache(), hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (_) {} }
  const ls = koshaMsdsGet_('/chemlist?searchWrd=' + encodeURIComponent(cas) + '&searchCnd=1&numOfRows=5&pageNo=1');
  if (!ls.ok) return { ok: false, why: '공단 목록 조회 실패: ' + ls.why };
  const items = ls.text.match(/<item>[\s\S]*?<\/item>/g) || [];
  const hitItem = items.find(x => xmlTag_(x, 'casNo') === cas) || items[0];
  if (!hitItem) return { ok: false, why: '공단 자료에 없는 CAS' };
  const id = xmlTag_(hitItem, 'chemId'), name = xmlTag_(hitItem, 'chemNameKor');
  if (!id) return { ok: false, why: '공단 자료 번호 없음' };
  const parts = [];
  ['02', '08', '09', '11', '15'].forEach(no => {   // 02 유해성 · 위험성 · 08 노출방지(노출기준) · 09 물리화학적 특성 · 11 독성(발암성 등) · 15 법적규제
    const d = koshaMsdsGet_('/chemdetail' + no + '?chemId=' + encodeURIComponent(id));
    if (!d.ok) return;
    const rows = (d.text.match(/<item>[\s\S]*?<\/item>/g) || []).map(x => { const k = xmlTag_(x, 'msdsItemNameKor'), v = xmlTag_(x, 'itemDetail'); return v && v !== '자료없음' ? (k ? k + ': ' : '') + v : ''; }).filter(Boolean);
    if (rows.length) parts.push('[' + { '02': '유해성 · 위험성', '08': '노출기준 · 보호구', '09': '물리화학적 특성', '11': '독성 정보', '15': '법적 규제' }[no] + ']\n' + rows.join('\n').slice(0, 2500));
  });
  const out = parts.length ? { ok: true, name: name, text: parts.join('\n\n').slice(0, 9000) } : { ok: false, why: '공단 상세 자료를 읽지 못함' };
  try { cache.put(ck, JSON.stringify(out), 6 * 3600); } catch (_) {}
  return out;
}
// 성분마다 빈 칸 값: 공단 자료가 있으면 그 글에서만 · 없으면 일반적으로 알려진 값(추정)
const CHEMRA_COMP_PROMPT = [
  '너는 산업보건 전문가다. 아래 성분마다 화학물질 위험성평가에 쓸 값을 JSON으로만 답하라.',
  '[공단 자료]가 붙은 성분은 그 자료에 적힌 값만 쓰고 src를 "공단"으로, 자료가 없는 성분은 한국 기준(고용노동부 노출기준 고시 · GHS)에서 일반적으로 알려진 값을 쓰고 src를 "추정"으로 하라.',
  '발암성 c · 생식세포 변이원성 m · 생식독성 r는 GHS 분류 구분(1A · 1B · 2)만 적는다. IARC 그룹(1 · 2A · 2B · 3), ACGIH(A1~A5), NTP 같은 다른 기관 등급은 구분으로 옮기지 말고, 분류되지 않음 · 해당없음 · 자료없음이면 빈칸으로 둔다. 근거 글을 cmrWhy에 짧게 적는다.',
  '끓는점 bp는 ℃ 숫자만(범위면 낮은 값, 분해 · 해당없음이면 빈칸). 노출기준은 국내 TWA 우선(oelPpm 또는 oelMg 숫자). 모르면 빈칸 — 지어내지 마라.',
  '{"comps":[{"cas":"CAS 그대로","name":"성분명 그대로","src":"공단 또는 추정","state":"liquid · solid · gas","bp":"","oelPpm":"","oelMg":"","c":"","m":"","r":"","cmrWhy":"","hcodes":"H코드 쉼표로","note":"짧은 메모"}]}'
].join('\n');
function chemraCompAi_(list, kosha) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 키가 없습니다 — 관리자 화면 설정에서 Gemini 키를 저장하세요' };
  const info = list.map((c, i) => '■ 성분 ' + (i + 1) + ': ' + c.name + ' (CAS ' + (c.cas || '모름') + ')' + (c.need.length ? ' — 특히 필요한 칸: ' + c.need.join(', ') : '') +
    (kosha[i] && kosha[i].ok ? '\n[공단 자료 — ' + (kosha[i].name || '') + ']\n' + kosha[i].text : '\n(공단 자료 없음: ' + ((kosha[i] && kosha[i].why) || '') + ')')).join('\n\n');
  const body = { contents: [{ parts: [{ text: CHEMRA_COMP_PROMPT + '\n\n' + info }] }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) return { success: false, error: geminiErr_(r, ' (값을 직접 입력해도 됩니다)') };
  let d; try { d = aiJson_(aiText_(j)); } catch (_) { return { success: false, error: 'AI 응답을 읽지 못했습니다' + aiWhy_(r) + ' — 다시 시도하거나 직접 입력하세요' }; }
  const cm = v => { v = String(v || '').trim().toUpperCase(); return /^(1A|1B|2)$/.test(v) ? v : (v === '1' ? '1A' : ''); };
  const num = v => { const m = String(v == null ? '' : v).replace(/,/g, '').match(/-?\d+(\.\d+)?/); return m ? m[0] : ''; };
  const comps = (Array.isArray(d.comps) ? d.comps : []).slice(0, list.length).map((c, i) => {
    const k = kosha[i] && kosha[i].ok;
    return { cas: list[i].cas, name: list[i].name, src: k && c.src !== '추정' ? '공단' : '추정',
             state: /^(liquid|solid|gas)$/.test(c.state) ? c.state : '', bp: num(c.bp), oelPpm: num(c.oelPpm), oelMg: num(c.oelMg),
             c: cm(c.c), m: cm(c.m), r: cm(c.r), cmrWhy: String(c.cmrWhy || '').slice(0, 200),
             hcodes: (String(c.hcodes || '').toUpperCase().match(/H\d{3}[A-Z]{0,2}/g) || []).join(','), note: String(c.note || '').slice(0, 200) };
  });
  return { success: true, comps: comps };
}
function chemraKey_(k) { return String(k || '').replace(/[^\w-]/g, '').slice(0, 40); }
function chemraPut_(o, oldName) {
  const product = String(o.product || '').trim().slice(0, 150);
  if (!product) return { success: false, error: '제품명이 없습니다' };
  const comps = Array.isArray(o.comps) ? o.comps.slice(0, 40) : [];
  if (!comps.length) return { success: false, error: '성분이 없습니다' };
  const n4 = v => { const x = parseInt(v, 10); return x >= 0 && x <= 4 ? x : 0; }, n16 = v => { const x = parseInt(v, 10); return x >= 0 && x <= 16 ? x : 0; };
  const data = { comps: comps, vent: n4(o.vent) > 2 ? 0 : n4(o.vent), now: (o.now || []).slice(0, 40).map(String), plan: (o.plan || []).slice(0, 40).map(String),
                 due: String(o.due || '').slice(0, 10), done: String(o.done || '').slice(0, 10), owner: String(o.owner || '').slice(0, 40),
                 qty: n4(o.qty) || 1, temp: chemraNum_(o.temp) || '25', amt: String(o.amt || '').slice(0, 30), usage: String(o.usage || '').slice(0, 200), scores: o.scores || [],
                 qtySrc: String(o.qtySrc || '').slice(0, 120), qtyManual: !!o.qtyManual, deptManual: !!o.deptManual, aiGuess: !!o.aiGuess, ovWhy: String(o.ovWhy || '').slice(0, 300),
                 key: chemraKey_(o.key), deptAll: o.deptAll !== false && !o.deptManual, ppe8: String(o.ppe8 || '').slice(0, 300),   // v21.73 MSDS 8번 개인보호구(착용 조건)
                 measLog: (Array.isArray(o.measLog) ? o.measLog : []).slice(-12).map(x => { x = x || {}; const pr = a => [n16(Array.isArray(a) ? a[0] : 0), n16(Array.isArray(a) ? a[1] : 0)];
                   return { period: String(x.period || '').slice(0, 40), date: String(x.date || '').slice(0, 10), from: pr(x.from), to: pr(x.to), text: String(x.text || '').slice(0, 300) }; }) };
  const json = JSON.stringify(data);
  if (json.length > 45000) return { success: false, error: '내용이 너무 깁니다' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  try {
    const sh = chemraSheet_(CHEMRA_SHEET, CHEMRA_HEADER);
    const rows = chemraRows_(), key = data.key;
    const same = (r, nm) => r.product === nm && chemraKey_(r.data.key) === key;
    const cur = rows.find(r => same(r, product)) || (oldName ? rows.find(r => same(r, String(oldName).trim())) : null);
    const now = nowKst_().replace('T', ' ');
    // 전체 부서 평가: 같은 물질의 다른 평가 부서는 뺌 (예: 뉴젠자임폼 병동 · 중환자실 · 수술실 → 수술실을 따로 평가하면 이 평가는 병동 · 중환자실)
    let dept = String(o.dept || (cur && cur.dept) || '');
    const oldNm = cur && cur.product !== product ? cur.product : '';
    if (data.deptAll) {
      const others = [];
      rows.filter(r => (r.product === product || (oldNm && r.product === oldNm)) && chemraKey_(r.data.key) !== key).forEach(r => String(r.dept || '').split(/\s*,\s*/).forEach(d => d && others.push(d)));
      if (others.length) dept = dept.split(/\s*,\s*/).filter(d => d && others.indexOf(d) < 0).join(',');
    }
    const row = [product, dept.slice(0, 200), String(o.proc || '').slice(0, 100), String(o.date || todayKst_()).slice(0, 10), String(o.by || '보건관리자').slice(0, 40),
                 String(o.src || '직접 평가').slice(0, 60), n4(o.e), n4(o.s), n16(o.risk), String(o.grade || '').slice(0, 20), n16(o.after), json, now].map(safeCell_);
    if (cur) {
      const old = sh.getRange(cur._row, 1, 1, CHEMRA_HEADER.length).getValues()[0];
      chemraSheet_(CHEMRA_HIST, ['보관일시'].concat(CHEMRA_HEADER)).appendRow([now].concat(old.map(x => x instanceof Date ? fmtDate_(x) : safeCell_(x))));
      sh.getRange(cur._row, 1, 1, row.length).setValues([row]);
      // 제품명이 바뀐 개정: 같은 물질의 다른 부서 평가도 새 이름으로
      if (oldNm) rows.filter(r => r.product === oldNm && r._row !== cur._row).forEach(r => sh.getRange(r._row, 1).setValue(safeCell_(product)));
    } else sh.appendRow(row);
    return { success: true, product: product, key: key, dept: dept, updated: !!cur };
  } finally { lock.releaseLock(); }
}
function chemraOp_(req, s) {
  const deny = requireAdmin_(s);
  if (deny) return deny;
  switch (req.op) {
    case 'chemra.list': return { success: true, data: chemraRows_().map(o => { const c = Object.assign({}, o); delete c._row; return c; }), cfg: chemraCfg_(), meas: chemraMeasRows_(), qtys: chemraQtyRows_(), qtyInfo: CHEMRA_QTY_INFO };
    case 'chemra.measSave': {   // v21.41 작업환경측정 결과표 한 차수(예: 2026 상반기)를 통째로 저장 (같은 차수는 바꿈)
      const period = String(req.period || '').trim().slice(0, 40);
      if (!period) return { success: false, error: '차수(예: 2026 상반기)를 넣으세요' };
      const list = (Array.isArray(req.rows) ? req.rows : []).slice(0, 2000).filter(r => String(r.sub || '').trim());
      if (!list.length) return { success: false, error: '저장할 측정 결과가 없습니다' };
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
      try {
        const sh = chemraSheet_(CHEMRA_MEAS, CHEMRA_MEAS_HEADER);
        const old = chemraMeasDel_(sh, period);
        const now = nowKst_().replace('T', ' ');
        const rows = list.map(r => [period, String(req.date || '').slice(0, 10), String(req.org || '').slice(0, 60), String(r.dept || '').slice(0, 60), String(r.place || '').slice(0, 80),
          String(r.sub || '').slice(0, 80), chemraNum_(r.val), /mg/i.test(String(r.unit || '')) ? 'mg/㎥' : 'ppm', chemraNum_(r.tlv), String(r.ev || '').slice(0, 20), String(r.note || '').slice(0, 60), now].map(safeCell_));
        sh.getRange(sh.getLastRow() + 1, 1, rows.length, CHEMRA_MEAS_HEADER.length).setValues(rows);
        return { success: true, saved: rows.length, replaced: old };
      } finally { lock.releaseLock(); }
    }
    case 'chemra.measDelete': {
      const period = String(req.period || '').trim();
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
      try {
        const sh = SS.getSheetByName(CHEMRA_MEAS);
        const n = sh ? chemraMeasDel_(sh, period) : 0;
        return n ? { success: true, deleted: n } : { success: false, error: '그 차수의 측정 결과가 없습니다' };
      } finally { lock.releaseLock(); }
    }
    case 'chemra.save': {
      const list = Array.isArray(req.items) ? req.items.slice(0, 300) : [req.item || req];
      const out = list.map(o => { try { return chemraPut_(o, ''); } catch (e) { return { success: false, error: e.message, product: o.product }; } });
      const bad = out.filter(x => !x.success);
      return { success: !bad.length || bad.length < out.length, saved: out.length - bad.length, failed: bad.map(x => (x.product || '') + ' ' + x.error) };
    }
    case 'chemra.delete': {
      const name = String(req.product || '').trim();
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
      try {
        const key = chemraKey_(req.key);
        const cur = chemraRows_().find(r => r.product === name && chemraKey_(r.data.key) === key);
        if (!cur) return { success: false, error: '평가를 찾지 못했습니다' };
        const sh = SS.getSheetByName(CHEMRA_SHEET);
        const old = sh.getRange(cur._row, 1, 1, CHEMRA_HEADER.length).getValues()[0];
        chemraSheet_(CHEMRA_HIST, ['보관일시'].concat(CHEMRA_HEADER)).appendRow([nowKst_().replace('T', ' ') + ' (삭제)'].concat(old.map(x => x instanceof Date ? fmtDate_(x) : safeCell_(x))));
        sh.deleteRow(cur._row);
        return { success: true };
      } finally { lock.releaseLock(); }
    }
    case 'chemra.read': {   // MSDS 목록에 있는 물질: 등록된 PDF를 AI로 읽어 위험성평가 칸을 채움
      const name = String(req.name || '').trim();
      const sh = findChemSheet_();
      const blk = sh ? chemBlock_(sh, name) : null;
      if (!blk) return { success: false, error: 'MSDS 목록에서 물질을 찾지 못했습니다' };
      const pdfId = guidePdfId_(blk.product.pdfUrl);
      const cache = CacheService.getScriptCache(), dayKey = 'chemra_read_' + todayKst_();
      const n = parseInt(cache.get(dayKey) || '0', 10), lim = parseInt(PROPS.getProperty('CHEMRA_LIMIT') || '', 10) || CHEMRA_LIMIT;
      if (n >= lim) return { success: false, limit: true, error: '오늘 MSDS 읽기 ' + lim + '회를 다 썼습니다 — 내일 다시 하거나 값을 직접 입력하세요' };
      const sheetInfo = { usage: blk.product.usage || '', dept: blk.product.department || '', comps: blk.components.map(c => ({ name: c.name, cas: c.cas, amount: c.amount })) };
      if (!pdfId || req.guess) {   // v21.45 (v21.49 PDF 읽기 실패 때 [성분으로 추정]도) MSDS PDF가 없으면 MSDS 목록의 성분 이름 · CAS로 AI가 추정 (화면에 'AI 추정'으로 표시)
        if (!sheetInfo.comps.length) return { success: false, noPdf: true, error: '이 물질은 MSDS PDF도 성분도 없습니다 — 물질 마스터에서 성분 · CAS를 넣거나 값을 직접 입력하세요' };
        cache.put(dayKey, String(n + 1), 86400);
        const g = chemraGuess_(blk);
        if (!g.success) return g;
        return { success: true, guess: true, model: aiModel_(), draft: aiJudge_(g.data), sheet: sheetInfo, left: lim - n - 1 };
      }
      let bytes;
      try { bytes = DriveApp.getFileById(pdfId).getBlob().getBytes(); }
      catch (e) { return { success: false, error: 'MSDS PDF를 열지 못했습니다 (드라이브 권한)' }; }
      cache.put(dayKey, String(n + 1), 86400);
      const r = aiCallGemini_(bytes);
      if (!r.success) return r;
      const dr = aiJudge_(r.data);
      return { success: true, model: aiModel_(), draft: dr, sheet: sheetInfo, left: lim - n - 1 };
    }
    case 'chemra.cfg': return { success: true, cfg: chemraCfg_() };
    case 'chemra.compFill': {   // v21.57 성분 빈 칸 찾기
      const list = (Array.isArray(req.comps) ? req.comps : []).slice(0, 12).map(c => ({ name: String(c.name || '').trim().slice(0, 120), cas: String(c.cas || '').trim().slice(0, 30), need: (Array.isArray(c.need) ? c.need : []).map(String).slice(0, 12) })).filter(c => c.name || c.cas);
      if (!list.length) return { success: false, error: '찾을 성분이 없습니다' };
      const cache = CacheService.getScriptCache(), dayKey = 'chemra_read_' + todayKst_();
      const n = parseInt(cache.get(dayKey) || '0', 10), lim = parseInt(PROPS.getProperty('CHEMRA_LIMIT') || '', 10) || CHEMRA_LIMIT;
      if (n >= lim) return { success: false, limit: true, error: '오늘 AI 읽기 ' + lim + '회를 다 썼습니다 — 내일 다시 하거나 값을 직접 입력하세요' };
      const kosha = list.map(c => casCheck_(c.cas) === true ? koshaMsds_(c.cas) : { ok: false, why: c.cas ? 'CAS 확인 필요' : 'CAS 없음' });
      cache.put(dayKey, String(n + 1), 86400);
      const r = chemraCompAi_(list, kosha);
      if (!r.success) return r;
      return { success: true, comps: r.comps, kosha: kosha.map(k => ({ ok: !!k.ok, why: k.why || '', name: k.name || '' })), hasKey: !!PROPS.getProperty('KOSHA_KEY'), left: lim - n - 1 };
    }
    // v21.59 정기평가 확정: 지금 평가를 '2027 정기' 같은 차수로 시트 '화학물질위험성평가_정기'에 통째로 복사 (나중에 평가를 고쳐도 그대로)
    case 'chemra.annualSave': {
      const period = String(req.period || '').trim().slice(0, 40);
      if (!/^\d{4}/.test(period)) return { success: false, error: '차수가 없습니다 (예: 2027 정기)' };
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
      try {
        const sh = chemraSheet_(CHEMRA_ANNUAL, CHEMRA_ANNUAL_HEADER);
        if (sh.getLastRow() > 1 && sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().some(r => String(r[0]).trim() === period)) return { success: false, exists: true, error: period + '는 이미 확정했습니다 — 다시 확정하려면 차수 이름을 바꾸세요 (예: ' + period + ' 2차)' };
        const rows = chemraRows_();
        if (!rows.length) return { success: false, error: '확정할 평가가 없습니다' };
        const now = nowKst_().replace('T', ' '), by = String(req.by || '보건관리자').slice(0, 40), chk = JSON.stringify(req.check || {}).slice(0, 20000);
        const sv = rows.map((r, i) => [period, now, by, r.product, r.dept, r.proc, r.date, r.src, r.e, r.sv, r.risk, r.grade, r.after, JSON.stringify(r.data || {}), i ? '' : chk].map(safeCell_));
        sh.getRange(sh.getLastRow() + 1, 1, sv.length, CHEMRA_ANNUAL_HEADER.length).setValues(sv);
        return { success: true, period: period, saved: sv.length };
      } finally { lock.releaseLock(); }
    }
    case 'chemra.annualList': {
      const sh = SS.getSheetByName(CHEMRA_ANNUAL);
      if (!sh || sh.getLastRow() < 2) return { success: true, list: [] };
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, CHEMRA_ANNUAL_HEADER.length).getDisplayValues(), m = {};
      v.forEach(r => { const k = String(r[0]).trim(); if (!k) return; const o = m[k] = m[k] || { period: k, date: r[1], by: r[2], n: 0, risk: [], check: null };
        o.n++; o.risk.push([+r[10] || 0, +r[12] || 0]); if (r[14] && !o.check) { try { o.check = JSON.parse(r[14]); } catch (_) {} } });
      return { success: true, list: Object.keys(m).map(k => m[k]).sort((a, b) => String(b.date).localeCompare(String(a.date))) };
    }
    case 'chemra.annualGet': {
      const period = String(req.period || '').trim(), sh = SS.getSheetByName(CHEMRA_ANNUAL);
      if (!sh || sh.getLastRow() < 2) return { success: false, error: '확정본이 없습니다' };
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, CHEMRA_ANNUAL_HEADER.length).getDisplayValues().filter(r => String(r[0]).trim() === period);
      if (!v.length) return { success: false, error: period + ' 확정본을 찾지 못했습니다' };
      return { success: true, period: period, date: v[0][1], rows: v.map(r => { let d = {}; try { d = JSON.parse(r[13] || '{}'); } catch (_) {}
        return { product: r[3], dept: r[4], proc: r[5], date: r[6], src: r[7], e: +r[8] || 0, sv: +r[9] || 0, risk: +r[10] || 0, grade: r[11], after: +r[12] || 0, data: d }; }) };
    }
    case 'chemra.setCfg': {
      const j = JSON.stringify(req.cfg || {});
      if (j.length > 8800) return { success: false, error: '설정이 너무 깁니다' };
      if (req.cfg) PROPS.setProperty('CHEMRA_CFG', j); else PROPS.deleteProperty('CHEMRA_CFG');
      return { success: true, cfg: chemraCfg_() };
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}
// v21.41 작업환경측정 결과 (차수마다 여러 줄)
const CHEMRA_MEAS = '작업환경측정결과';
const CHEMRA_MEAS_HEADER = ['차수', '측정일', '측정기관', '부서', '단위작업장소', '유해인자', '측정치', '단위', '노출기준', '평가', '비고', '올린 날짜'];
function chemraMeasRows_() {
  const sh = SS.getSheetByName(CHEMRA_MEAS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, CHEMRA_MEAS_HEADER.length).getDisplayValues().filter(r => r[0] && r[5])
    .map(r => ({ period: r[0], date: r[1], org: r[2], dept: r[3], place: r[4], sub: r[5], val: r[6], unit: r[7], tlv: r[8], ev: r[9], note: r[10], at: r[11] }));
}
function chemraMeasDel_(sh, period) {
  if (sh.getLastRow() < 2) return 0;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  let n = 0;
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]).trim() === period) { sh.deleteRow(i + 2); n++; }
  return n;
}
// v21.42 시트 [공정별 화학물질 사용 상태]: 부서(병합 → 빈칸은 위 부서) · 화학물질명 · 사용여부 · 용도 · 월 취급량 · 일취급량 · 단위 · 비고
let CHEMRA_QTY_INFO = null;   // v21.43 화면에 왜 못 읽었는지 알려 줌 (시트 이름 · 칸 · 읽은 줄 수)
function chemraQtyRows_() {
  const sh = SS.getSheetByName('공정별 화학물질 사용 상태') || (SS.getSheets ? SS.getSheets() : []).find(x => /공정별|취급량/.test(x.getName()) && !/위험성/.test(x.getName()));
  CHEMRA_QTY_INFO = { sheet: sh ? sh.getName() : '', header: false, rows: 0 };
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 12)).getDisplayValues();
  const H = v[0].map(h => String(h).replace(/\s/g, ''));
  const ix = re => H.findIndex(h => re.test(h));
  const c = { dept: ix(/부서|공정/), name: ix(/화학물질명|물질명|제품명/), use: ix(/사용여부|사용/), usage: ix(/용도/), month: ix(/월/), day: ix(/일취급|하루|일사용/), unit: ix(/단위/), note: ix(/비고/) };
  if (c.name < 0 || c.day < 0) return [];
  CHEMRA_QTY_INFO.header = true;
  let last = '';
  const out = v.slice(1).map(r => {
    const g = k => c[k] >= 0 ? String(r[c[k]] || '').trim() : '';
    const dept = g('dept') || last; last = dept;
    return { dept: dept, name: g('name'), use: g('use'), usage: g('usage'), month: g('month'), day: g('day'), unit: g('unit'), note: g('note') };
  }).filter(o => o.name && o.day && !/미사용|중단/.test(o.use));
  CHEMRA_QTY_INFO.rows = out.length;
  return out;
}
// v21.45 MSDS PDF 없는 물질: 제품명 · 용도 · 성분 이름 · CAS · 함유량만 AI에 보내 일반적으로 알려진 값(국내 노출기준 · GHS 분류)을 받음
const CHEMRA_GUESS_PROMPT = [
  '너는 산업보건 전문가다. 아래 제품은 물질안전보건자료(MSDS) PDF가 없다. 성분 이름과 CAS 번호로, 한국 기준(고용노동부 화학물질 및 물리적 인자의 노출기준, GHS 분류 · 표시)에서 일반적으로 알려진 값을 JSON으로만 답하라.',
  '모르거나 확실하지 않으면 빈 문자열로 두고 warnings에 적어라. 제품 전체 값은 성분 값으로 판단하라.',
  '{"product":{"name":"제품명 그대로","usage":"용도 그대로","ra":{"hcodes":"제품 전체 H코드 쉼표로","state":"liquid · solid · gas 중 하나","bp":"끓는점 ℃ 숫자(가장 낮은 성분 기준, 모르면 빈칸)","dust":"고체일 때만 1 · 2 · 3"}},',
  '"components":[{"name":"성분명 그대로","cas":"CAS 그대로","amount":"함유량 그대로","ra":{"oelPpm":"국내 TWA ppm 숫자","oelMg":"국내 TWA mg/㎥ 숫자","c":"발암성 구분(1A · 1B · 2)","m":"생식세포 변이원성 구분","r":"생식독성 구분","hcodes":"이 성분 H코드 쉼표로","bp":"끓는점 ℃"}}],',
  '"warnings":["추정이 불확실한 부분"]}'
].join('\n');
function chemraGuess_(blk) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 키가 없습니다 — 관리자 화면 설정에서 Gemini 키를 저장하세요' };
  const p = blk.product;
  const info = '제품명: ' + p.name + '\n용도: ' + (p.usage || '') + '\n성분:\n' + blk.components.map(c => '- ' + c.name + ' (CAS ' + (c.cas || '모름') + ', 함유량 ' + (c.amount || '모름') + ')').join('\n');
  const body = { contents: [{ parts: [{ text: CHEMRA_GUESS_PROMPT + '\n\n' + info }] }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) return { success: false, error: geminiErr_(r, ' (값을 직접 입력해도 됩니다)') };
  const text = aiText_(j);
  try { const d = aiJson_(text); d.warnings = ['MSDS 없이 성분 이름 · CAS로 추정한 값 — MSDS를 받으면 다시 읽어 주세요'].concat(d.warnings || []); return { success: true, data: d }; }
  catch (_) { return { success: false, error: 'AI 응답을 읽지 못했습니다' + aiWhy_(r) + ' — 다시 시도하거나 직접 입력하세요' }; }
}
function chemraCfg_() { try { return JSON.parse(PROPS.getProperty('CHEMRA_CFG') || 'null'); } catch (_) { return null; } }

// ════════════════════════════════════════════════════════════════
// 교육이력대장 중복 정리: 같은 사람(사번, 없으면 성명) · 교육구분 · 부서 · 시작일 · 종료일
//  · 남길 줄: 서명완료 우선 → 먼저 제출한 줄 / 나머지는 관리자가 확인한 것만 삭제
// ════════════════════════════════════════════════════════════════
function eduDupes_() {
  const sh = SS.getSheetByName('교육이력대장');
  if (!sh || sh.getLastRow() < 3) return { groups: [], total: 0 };
  const v = sh.getDataRange().getDisplayValues();
  const h = v[0].map(x => String(x).trim());
  const c = k => h.indexOf(k);
  const C = { sub: c('제출일시'), type: c('교육구분'), dept: c('교육부서'), ds: c('교육시작일'), de: c('교육종료일'), no: c('사번'), name: c('성명'), sig: c('서명여부'), hrs: c('총교육시간') };
  if (C.type < 0 || C.name < 0) return { groups: [], total: v.length - 1, error: '교육이력대장 제목 줄을 찾지 못했습니다' };
  const g = {};
  v.slice(1).forEach((r, i) => {
    const name = String(r[C.name] || '').trim();
    if (!name) return;
    const no = C.no >= 0 ? String(r[C.no] || '').trim() : '';
    const who = /^\d{6,}$/.test(no) ? 'no:' + no : 'nm:' + name;
    const k = [who, r[C.type], r[C.dept], r[C.ds], r[C.de]].map(x => String(x).trim()).join('|');
    (g[k] = g[k] || []).push({ row: i + 2, sub: String(r[C.sub] || ''), signed: /서명완료/.test(String(r[C.sig] || '')),
      name: name, no: no, type: r[C.type], dept: r[C.dept], ds: r[C.ds], de: r[C.de], hrs: C.hrs >= 0 ? r[C.hrs] : '' });
  });
  const groups = Object.keys(g).filter(k => g[k].length > 1).map(k => {
    const rows = g[k].slice().sort((a, b) => (b.signed - a.signed) || a.sub.localeCompare(b.sub));
    return { key: k, keep: rows[0], remove: rows.slice(1) };
  }).sort((a, b) => a.keep.row - b.keep.row);
  return { groups: groups, total: v.length - 1, removeCount: groups.reduce((n, x) => n + x.remove.length, 0) };
}
// ════════════════════════════════════════════════════════════════
// 교육 보완 (v20.0): 이수 현황 · 교육 제외 · 새 물질 교육
//  · 대상: 재직자 중 화학물질 사용 부서 직원 — 기본은 모두 대상
//  · 제외: 관리자 또는 부서장이 '취급 안 함'으로 확인한 사람만 (교육제외 시트, 신규입사 '아니오' 회신 포함)
//          단, 교육일지를 작성한 사람은 제외 확인이 있어도 대상으로 봄
//  · 특별교육: 현장 교육 시간 + 공통 온라인 8시간 ≥ 16시간이면 이수, 남은 시간은 첫 교육일부터 3개월 안에
//  · 새 물질: AI MSDS 검토에서 새 제품 · 성분을 승인하면 사용 부서에 교육 대상 생성 (기한: 취급 전 = 등록일)
// ════════════════════════════════════════════════════════════════
const EXCL_SHEET = '교육제외', EXCL_HEADER = ['사번', '이름', '부서', '사유', '확인자', '확인일', '경로', '해제일', '적용일', '처리'];
/* v21.106 업무 변경: 경로 '업무 변경(…)' 줄 · 적용일(이날부터) · 처리('제외' 또는 'MSDS 교육으로 변경')
   · 복귀: 해제일 칸에 'YYYY-MM-DD 복귀 …' → 그날부터 다시 대상, 업무 변경 적용일 전 교육은 인정 안 함 (새로 교육)
   · 예전 줄(적용일 · 처리 비어 있음)은 그대로 '제외' (확인일 기준) */
const realYmd_ = v => { const d = ymdOnly_(v); if (!d) return ''; const t = new Date(d + 'T00:00:00Z'); return !isNaN(t) && t.toISOString().slice(0, 10) === d ? d : ''; };   // 2026-13-40 같은 없는 날 거부
function exclHead_(sh) {
  if (sh.getLastColumn() < EXCL_HEADER.length) sh.getRange(1, 1, 1, EXCL_HEADER.length).setValues([EXCL_HEADER]);
}
const NEWCHEM_SHEET = '새물질교육', NEWCHEM_HEADER = ['등록일', '물질', '부서', '기한', '출처', '비고', '대상사번', '전체적용일', '전체알림'];
// v21.102 새 물질을 일부 직원만 먼저 쓰는 경우: 대상사번(쉼표)만 지금 교육 · 전체적용일 14일 전부터 나머지도 교육 대상(기한 = 전체적용일)
const NEWCHEM_ALL_LEAD = 14;
const ymdOnly_ = v => { const d = normDate_(v); return /^\d{4}-\d{2}-\d{2}$/.test(d) ? d : ''; };
const SPECIAL_HOURS = 16, SPECIAL_ONLINE = 8, SPECIAL_MONTHS = 3, NEWCHEM_DAYS = 0, NEWHIRE_WINDOW = 90;   // v21.2: 새 물질은 취급 전 교육 (사내 규정) → 기한 = 등록일

function eduSheet_(name, header) {
  let sh = SS.getSheetByName(name);
  if (!sh) { sh = SS.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
function addMonths_(ymd, n) {
  const d = new Date(ymd + 'T00:00:00');
  d.setMonth(d.getMonth() + n);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}
const eduKey_ = (no, name, dept) => /^\d{6,}$/.test(String(no || '').trim()) ? 'no:' + String(no).trim() : 'nm:' + String(name || '').trim() + '|' + normDept_(dept);
const normChem_ = x => String(x || '').toLowerCase().replace(/[\s()（）\[\]_\-.,·%]/g, '');

function exclMap_() {
  const out = {};
  const sh = SS.getSheetByName(EXCL_SHEET);
  const today = todayKst_();
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, EXCL_HEADER.length).getDisplayValues().forEach((r, i) => {
      const bp = String(r[7]).match(/^(\d{4}-\d{2}-\d{2}) 복귀/), backPlan = bp && bp[1] > today && /^업무 변경/.test(String(r[6])) ? bp[1] : '';
      if (!String(r[1]).trim() || (String(r[7]).trim() && !backPlan)) return;   // 해제된 줄은 무시 (v21.106 복귀일이 앞날이면 그때까지 열린 줄)
      if (/^대상 포함/.test(String(r[6]))) return;               // v20.3 개별 포함 줄은 inclMap_
      const o = { row: i + 2, reason: r[3], by: r[4], date: r[5], route: r[6] };
      if (/^업무 변경/.test(String(r[6]))) { o.job = true; o.from = ymdOnly_(r[8]) || String(r[5]).slice(0, 10); if (/MSDS/i.test(String(r[9]))) o.mode = 'msds'; if (backPlan) o.backPlan = backPlan; }
      out[eduKey_(r[0], r[1], r[2])] = o;
      out['nm:' + String(r[1]).trim() + '|' + normDept_(r[2])] = o;
    });
  }
  try {   // 신규입사 알림에서 '취급 안 함'으로 회신한 직원
    nhRows_().forEach(o => {
      if (o['상태'] !== '미취급') return;
      const x = { reason: nhKind_(o) + ' 회신: 취급 안 함', by: o['부서'] + ' 부서장', date: String(o['회신일시'] || '').slice(0, 10), route: '신규입사 회신' };
      const k1 = eduKey_(o['사번'], o['이름'], o['부서']), k2 = 'nm:' + o['이름'] + '|' + normDept_(o['부서']);
      if (!out[k1]) out[k1] = x;
      if (!out[k2]) out[k2] = x;
    });
  } catch (_) {}
  return out;
}
// v20.3 개별 포함: 규칙 · 신규입사 회신으로 제외된 사람도 관리자 · 부서장이 '대상으로 포함'하면 대상 (개인 결정 > 규칙)
function inclMap_() {
  const out = {};
  const sh = SS.getSheetByName(EXCL_SHEET);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, EXCL_HEADER.length).getDisplayValues().forEach((r, i) => {
    if (!String(r[1]).trim() || String(r[7]).trim() || !/^대상 포함/.test(String(r[6]))) return;
    const o = { row: i + 2, reason: r[3], by: r[4], date: r[5], route: r[6] };
    out[eduKey_(r[0], r[1], r[2])] = o;
    out['nm:' + String(r[1]).trim() + '|' + normDept_(r[2])] = o;
  });
  return out;
}
// v21.106 업무 변경 뒤 취급 업무로 복귀한 사람 (가장 최근 복귀 하나)
function jobBackMap_() {
  const out = {};
  const sh = SS.getSheetByName(EXCL_SHEET);
  if (!sh || sh.getLastRow() < 2) return out;
  const today = todayKst_();
  sh.getRange(2, 1, sh.getLastRow() - 1, EXCL_HEADER.length).getDisplayValues().forEach(r => {
    const m = String(r[7]).match(/^(\d{4}-\d{2}-\d{2}) 복귀/);
    if (!String(r[1]).trim() || !m || !/^업무 변경/.test(String(r[6])) || m[1] > today) return;   // 앞날 복귀는 exclMap_이 열린 줄로 (그날까지 업무 변경 중)
    const o = { from: ymdOnly_(r[8]) || String(r[5]).slice(0, 10), back: m[1], reason: r[3], msds: /MSDS/i.test(String(r[9])) };
    [eduKey_(r[0], r[1], r[2]), 'nm:' + String(r[1]).trim() + '|' + normDept_(r[2])].forEach(k => { if (!out[k] || out[k].back < o.back) out[k] = o; });
  });
  return out;
}
function ledgerRows_() {
  const sh = SS.getSheetByName('교육이력대장');
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues();
  const h = v[0].map(x => String(x).trim());
  const c = k => h.indexOf(k);
  const C = { type: c('교육구분'), dept: c('교육부서'), chem: c('취급물질'), ds: c('교육시작일'), de: c('교육종료일'), hrs: c('총교육시간'), no: c('사번'), name: c('성명'), sig: c('서명여부'), join: c('입사일') };
  if (C.name < 0 || C.type < 0) return [];
  return v.slice(1).map((r, i) => [r, i + 2]).filter(x => String(x[0][C.name] || '').trim()).map(([r, row]) => ({
    row: row, sig: C.sig >= 0 ? String(r[C.sig] || '') : '',
    manual: C.sig >= 0 && /^수기/.test(String(r[C.sig] || '')), bulk: C.sig >= 0 && /^수기.*일괄/.test(String(r[C.sig] || '')),
    no: C.no >= 0 ? String(r[C.no] || '').trim() : '', name: String(r[C.name]).trim(), dept: C.dept >= 0 ? String(r[C.dept] || '').trim() : '',
    type: String(r[C.type] || ''), special: /특별/.test(String(r[C.type] || '')), chem: C.chem >= 0 ? String(r[C.chem] || '') : '',
    ds: C.ds >= 0 ? String(r[C.ds] || '').trim() : '', de: C.de >= 0 ? String(r[C.de] || '').trim() : '',
    join: C.join >= 0 ? String(r[C.join] || '').trim() : '',
    hrs: (() => { const m = String(C.hrs >= 0 ? r[C.hrs] : '').match(/(\d+(?:\.\d+)?)/); return m ? Number(m[1]) : 0; })()
  }));
}
function newChemRows_() {
  const sh = SS.getSheetByName(NEWCHEM_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const w = Math.max(6, Math.min(NEWCHEM_HEADER.length, sh.getLastColumn()));
  return sh.getRange(2, 1, sh.getLastRow() - 1, w).getDisplayValues()
    .map((r, i) => [r, i + 2]).filter(([r]) => String(r[1]).trim() && String(r[2]).trim())
    .map(([r, row]) => ({ row: row, date: String(r[0]).trim(), chem: String(r[1]).trim(), dept: String(r[2]).trim(), due: String(r[3]).trim() || addDays_(String(r[0]).trim(), NEWCHEM_DAYS), src: r[4], note: String(r[5] || ''),
                          who: String(r[6] || '').split(/[,\s]+/).map(x => x.replace(/^'/, '').trim()).filter(Boolean), allFrom: ymdOnly_(String(r[7] || '').trim()), allMailed: String(r[8] || '').trim() }));
}
function newChemSheet_() {
  const sh = eduSheet_(NEWCHEM_SHEET, NEWCHEM_HEADER);
  const h = sh.getRange(1, 1, 1, NEWCHEM_HEADER.length).getDisplayValues()[0];
  if (NEWCHEM_HEADER.some((x, i) => String(h[i] || '').trim() !== x)) sh.getRange(1, 1, 1, NEWCHEM_HEADER.length).setValues([NEWCHEM_HEADER]);   // v21.102 예전 시트에 열 추가
  return sh;
}
function newChemAdd_(chem, depts, src, note, who, allFrom) {
  const sh = newChemSheet_();
  const today = todayKst_();
  const have = newChemRows_().map(x => normChem_(x.chem) + '|' + normDept_(x.dept) + '|' + x.date);
  const w = (who || []).map(x => String(x).trim()).filter(Boolean).join(', '), af = w ? ymdOnly_(allFrom || '') : '';
  const rows = (depts || []).map(d => String(d).trim()).filter(Boolean)
    .filter(d => have.indexOf(normChem_(chem) + '|' + normDept_(d) + '|' + today) < 0)
    .map(d => [today, chem, d, addDays_(today, NEWCHEM_DAYS), src || '', note || '', w ? "'" + w : '', af, ''].map((v, i) => i === 6 ? v : safeCell_(v)));
  if (rows.length) { sh.getRange(sh.getLastRow() + 1, 1, rows.length, NEWCHEM_HEADER.length).setValues(rows); eduCacheClear_(); }
  return rows.length;
}
// v21.102 새 물질 대상 고치기: 지금 쓰는 직원(사번) · 부서 전체 사용 시작일 (비우면 전체 = 예전과 같음)
function newChemTarget_(req) {
  const row = parseInt(req.row, 10);
  const cur = newChemRows_().find(x => x.row === row);
  if (!cur || normChem_(cur.chem) !== normChem_(req.chem || '') || !sameDept_(cur.dept, req.dept || '')) return { success: false, error: '그 사이 새 물질 목록이 바뀌었습니다. 새로고침 후 다시 하세요' };
  const who = (req.who || []).map(x => String(x).trim()).filter(Boolean);
  const af = ymdOnly_(req.allFrom || '');
  if (req.allFrom && !af) return { success: false, error: '전체 사용 시작일 형식 (예: 2027-05-01)' };
  if (!who.length && af) return { success: false, error: '지금 쓰는 직원을 1명 이상 고르세요 (전체가 지금 쓰면 시작일을 비우세요)' };
  // v21.104 부서도 고침 (예: 인사 사이트 이름 진단검사의학실 → 앱 부서 진단검사의학과)
  const nd = String(req.newDept || '').trim();
  if (nd && !sameDept_(nd, cur.dept)) {
    if (newChemRows_().some(x => x.row !== row && x.date === cur.date && normChem_(x.chem) === normChem_(cur.chem) && sameDept_(x.dept, nd)))
      return { success: false, error: '같은 날 같은 물질이 ' + nd + '에 이미 있습니다' };
  }
  const sh = newChemSheet_();
  if (nd && !sameDept_(nd, cur.dept)) sh.getRange(row, 3).setValue(safeCell_(nd));
  sh.getRange(row, 7, 1, 3).setValues([[who.length ? "'" + who.join(', ') : '', af, af === cur.allFrom ? cur.allMailed : '']]);
  return { success: true, who: who.length, allFrom: af, dept: nd || cur.dept };
}
// v21.102 전체 사용 시작일 14일 전: 부서장 · 보건관리자에게 한 번 (인원 수만, 이름 없음)
function newChemAllMail_() {
  const today = todayKst_(), cfg = sysCfg_();
  const due = newChemRows_().filter(n => n.who.length && n.allFrom && !n.allMailed && today >= addDays_(n.allFrom, -NEWCHEM_ALL_LEAD));
  if (!due.length) return 0;
  const st = eduStatus_({ role: 'admin' });
  const sh = newChemSheet_();
  let sent = 0;
  due.forEach(n => {
    const left = (st.people || []).filter(p => (p.newChem || []).some(c => c.row === n.row && !c.done)).length;
    const to = [deptEmail_(deptAlias_(n.dept)) || deptEmail_(n.dept), cfg.adminEmail].filter(Boolean).filter((x, i, a) => a.indexOf(x) === i);
    if (to.length) {
      MailApp.sendEmail({ to: to.join(','), name: '부민병원 보건관리', subject: '[보건관리] 새 물질 ' + n.chem + ' — ' + n.dept + ' 전체 사용 ' + n.allFrom + ' 시작 · 교육 필요 ' + left + '명',
        htmlBody: '<div style="font-family:sans-serif;font-size:14px;line-height:1.6"><p>' + n.dept + '에서 지금 일부 직원만 쓰던 새 물질 <b>' + n.chem + '</b>을(를) <b>' + n.allFrom + '</b>부터 부서 전체가 사용합니다.</p>' +
          '<p>아직 이 물질 교육 기록이 없는 직원: <b>' + left + '명</b> · 사용 시작 전까지 MSDS 교육을 하고 교육일지에 물질을 적어 주세요.</p>' +
          '<p style="color:#64748b;font-size:12px">이름은 앱 교육 현황(새 물질 교육 대기)에서 확인하세요.</p></div>' });
      sent++;
    }
    sh.getRange(n.row, 9).setValue(nowKst_());
  });
  return sent;
}

/* ── v20.3 교육 대상 규칙 (부서 · 직종별 예외) ──
   시트 '교육대상규칙': 위에 있는 줄부터 보고 처음 맞는 줄 하나만 적용. 맞는 줄이 없으면 chemicals 부서 기준(기본).
   부서: 앱 부서명 여러 개는 쉼표, '병동' = 모든 병동, '*' = 전체 / 직종: 직위에 들어 있는 글자(간호사 · 간호조무사 · 의사 …), 비우면 전체
   판정: 대상 | 제외 / 교육구분: 비우면 물질 기준 자동, MSDS | 특별 / 물질: 대상인데 chemicals에 없는 부서일 때 교육 물질(쉼표) */
const RULE_SHEET = '교육대상규칙', RULE_HEADER = ['사용', '부서', '직종', '판정', '교육구분', '물질', '비고'];
const RULE_SEED = [
  ['Y', '응급센터', '', '제외', '', '', '응급센터(의사)는 뉴젠자임폼 사용 안 함'],
  ['Y', '응급실', '간호사', '대상', '', '', '응급실 간호사는 뉴젠자임폼 사용'],
  ['Y', '8병동,9병동', '간호조무사', '대상', '', '', '8·9병동은 간호조무사만 뉴젠자임폼 사용'],
  ['Y', '8병동,9병동', '', '제외', '', '', '8·9병동 그 외 직종은 사용 안 함'],
];
function eduRulesSheet_() {
  let sh = SS.getSheetByName(RULE_SHEET);
  if (!sh) {
    sh = eduSheet_(RULE_SHEET, RULE_HEADER);
    sh.getRange(2, 1, RULE_SEED.length, RULE_HEADER.length).setValues(RULE_SEED);
  }
  return sh;
}
function eduRules_() {
  const sh = eduRulesSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, RULE_HEADER.length).getDisplayValues().map((r, i) => ({
    row: i + 2, use: !/^(N|아니오|x|0)$/i.test(String(r[0]).trim()), dept: String(r[1]).trim(), job: String(r[2]).trim(),
    decision: String(r[3]).trim() === '제외' ? '제외' : '대상', kind: /특별/.test(r[4]) ? '특별' : (/MSDS/i.test(r[4]) ? 'MSDS' : ''),
    chem: String(r[5]).trim(), note: String(r[6]).trim()
  })).filter(r => r.dept || r.job);
}
const splitList_ = v => String(v || '').split(/[,，\/]/).map(x => x.trim()).filter(Boolean);
function isWardDept_(dept) {
  return WARDS.some(w => sameDept_(w, dept)) || /병동(\(.*\))?$/.test(normDept_(dept));
}
// 직위 '간호사6급' · '의사진료과장' → 직종 '간호사' · '의사'
function jobOf_(pos) {
  const p = String(pos || '').replace(/\s+/g, '');
  if (!p) return '';
  if (/^의사/.test(p)) return '의사';
  if (/전공의$/.test(p)) return '전공의';
  return p.replace(/\d+급$/, '').replace(/(부장|약사|사무직)$/, m => p === m ? m : '') || p;
}
/* v20.3 근무지 지정: 인사 부서 안에 여러 작업장이 섞인 경우(예: 외래 = 인터벤션 · 소아과 · 부인과)
   직원별로 실제 근무지를 정하면 그 근무지의 물질 · 교육구분 · 규칙으로 판정 (부서 규칙보다 우선) */
const UNIT_SHEET = '근무지지정', UNIT_HEADER = ['사번', '이름', '부서', '근무지', '비고', '지정일', '지정자', '해제일'];
function unitMap_() {
  const out = {};
  const sh = SS.getSheetByName(UNIT_SHEET);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, UNIT_HEADER.length).getDisplayValues().forEach((r, i) => {
    if (!String(r[1]).trim() || !String(r[3]).trim() || String(r[7]).trim()) return;
    const o = { row: i + 2, unit: String(r[3]).trim(), note: r[4], date: r[5], by: r[6], dept: String(r[2]).trim() };
    out[eduKey_(r[0], r[1], r[2])] = o;
    out['nm:' + String(r[1]).trim() + '|' + normDept_(deptAlias_(r[2]))] = o;
  });
  return out;
}
// v21.44 직원의 지금 근무지: 지정할 때의 인사 부서와 지금 인사 부서가 같을 때만 (인사 부서이동하면 근무지는 적용 안 함)
function unitOf_(units, e) {
  const u = units[eduKey_(e.empNo, e.name, e.dept)] || units['nm:' + e.name + '|' + normDept_(deptAlias_(e.dept))];
  if (!u) return null;
  return !u.dept || sameDept_(deptAlias_(u.dept), deptAlias_(e.dept)) || baseDept_(u.dept) === baseDept_(e.dept) ? u : null;
}
/* v20.3 수기(종이) 기록 삭제 — 수기로 넣은 줄만 (앱에서 쓴 서명 일지는 삭제 불가).
   지우기 전에 '교육이력_삭제' 시트에 그대로 옮겨 보관 (누가 · 언제 · 사유) → 필요하면 되살릴 수 있음 */
function eduManualDelete_(req, s) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  try {
    const sh = SS.getSheetByName('교육이력대장');
    if (!sh) return { success: false, error: '교육이력대장 시트가 없습니다' };
    const recs = ledgerRows_();
    const byRow = {};
    recs.forEach(r => { byRow[r.row] = r; });
    const ok = [], skip = [];
    (req.items || []).slice(0, 2000).forEach(x => {
      const r = byRow[Number(x.row)];
      if (!r || !r.manual || r.name !== String(x.name || '').trim() || r.ds !== String(x.ds || '').trim()) { skip.push(x.name || x.row); return; }
      if (ok.indexOf(r.row) < 0) ok.push(r.row);
    });
    if (!ok.length) return { success: true, deleted: 0, skipped: skip.length };
    const width = sh.getLastColumn();
    const head = sh.getRange(1, 1, 1, width).getDisplayValues()[0];
    const bak = eduSheet_('교육이력_삭제', head.concat(['삭제일시', '삭제자', '삭제사유']));
    const by = s.role === 'admin' ? '보건관리자' : s.dept;
    const reason = String(req.reason || '').trim().slice(0, 200);
    const rows = ok.sort((a, b) => a - b).map(r => sh.getRange(r, 1, 1, width).getDisplayValues()[0].concat([nowKst_(), by, reason]).map(safeCell_));
    bak.getRange(bak.getLastRow() + 1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
    ok.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));   // 아래 줄부터 지워야 행 번호가 안 밀림
    return { success: true, deleted: ok.length, skipped: skip.length };
  } finally {
    lock.releaseLock();
  }
}
function eduUnit_(req, s) {
  const sh = eduSheet_(UNIT_SHEET, UNIT_HEADER);
  const today = todayKst_(), by = s.role === 'admin' ? '보건관리자' : (s.dept + ' 부서장');
  const emps = (readEmployees_() || []).filter(e => !isResigned_(e)).map(e => Object.assign({}, e, { dept: deptAlias_(e.dept) }));
  let set = 0, cleared = 0;
  const miss = [];
  (req.rows || []).slice(0, 1000).forEach(x => {
    const name = String(x.name || '').trim(), no = String(x.no || '').trim(), dept = String(x.dept || '').trim();
    const e = findEmpByName_(emps, name, v => sameDept_(v.dept, dept) && (!no || !v.empNo || v.empNo === no));
    if (!e) { miss.push(name); return; }
    if (s.role === 'dept' && !sameDept_(e.dept, s.dept)) { miss.push(name); return; }
    const cur = unitMap_()[eduKey_(e.empNo, e.name, e.dept)] || unitMap_()['nm:' + e.name + '|' + normDept_(e.dept)];
    if (cur) sh.getRange(cur.row, 8).setValue(today + ' ' + by);
    const unit = String(x.unit || '').trim();
    if (unit) { sh.appendRow([e.empNo || '', e.name, e.dept, unit, String(x.note || ''), today, by, ''].map(safeCell_)); set++; }
    else if (cur) cleared++;
  });
  return { success: true, set: set, cleared: cleared, missing: miss };
}
function ruleMatch_(r, e) {
  if (!r.use) return false;
  const depts = splitList_(r.dept);
  const dOk = !depts.length || depts.some(d => d === '*' || d === '전체' || (d === '병동' ? isWardDept_(e.dept) : sameDept_(d, e.dept)));
  if (!dOk) return false;
  const jobs = splitList_(r.job).filter(j => j !== '*' && j !== '전체');
  const pos = String(e.position || '').replace(/\s+/g, '');
  return !jobs.length || jobs.some(j => pos.indexOf(j) >= 0);
}

/* v20.3: 교육이력대장 한 줄이 '재직 직원 누구의 기록인지' 정함 (사번만 믿지 않음)
   ① 사번 주인이 같은 이름 · 같은 부서 → 그 사람
   ② 기록 부서(괄호 · 띄어쓰기 무시, 부서매핑 반영)에 같은 이름 재직자가 한 명 → 그 사람
      (일지 작성 때 동명이인 사번을 잘못 고름 · 재입사로 사번 바뀜 · 사번 빈칸 · '51병동(신관)' 같은 부서 표기)
   ③ 사번 주인이 같은 이름 → 그 사람 (부서를 옮긴 경우 — 부서 이동 판정은 covers가 함)
   그 외(다른 부서 동명이인 · 퇴사자 사번)는 아무에게도 붙이지 않음 */
const baseDept_ = d => normDept_(deptAlias_(d)).replace(/\(.*\)$/, '');
/* v21.31 보호구 기록 복구: 지급수령증은 ①기록 파일(ppe_records.json · 화면들이 읽음)과 ②보호구이력대장 시트에 따로 저장됨.
   ①이 실패하면(서희원 11-17 고글) 시트에만 남아 부서현황 · 관리자 화면에 안 보였음 → 최근 180일 · 시스템 제출 줄 중 기록 파일에 없는 사람을 채움
   · 관리자가 지운 기록(묘비 ppe_deleted_ids)은 되살리지 않음 · 일지 PDF는 드라이브 보호구/연-월 폴더에서 이름으로 찾아 연결 */
function ppeRepair_() {
  const sh = SS.getSheetByName('보호구이력대장');
  if (!sh || sh.getLastRow() < 2) return { success: true, added: 0, names: [] };
  const v = sh.getDataRange().getDisplayValues(), h = v[0].map(x => String(x).trim()), c = k => h.indexOf(k);
  if (c('이름') < 0 || c('지급일') < 0) return { success: true, added: 0, names: [] };
  const cutoff = addDays_(todayKst_(), -180);
  const path = 'records/ppe_records.json', file = getFile_(path);
  let cur = { records: [] };
  try { if (file) cur = JSON.parse(file.getBlob().getDataAsString('UTF-8')) || cur; } catch (_) { return { success: false, error: '보호구 기록 파일을 읽지 못했습니다' }; }
  const list = recordList_(cur, 'records') || [];
  const day = d => String(d || '').slice(0, 10);
  const have = new Set(list.map(r => String(r.name || '').trim() + '|' + day(r.date || r.dateStart)));
  // 묘비: 관리자가 지운 기록 (날짜가 하루 어긋나 저장된 예전 묘비도 같이)
  const tomb = new Set();
  try {
    const cfg = getAdminCfg().data || {};
    JSON.parse(cfg['ppe_deleted_ids'] || '[]').forEach(id => { const a = String(id).split('|'); if (a.length >= 5) { tomb.add(a[2] + '|' + a[4]); tomb.add(a[2] + '|' + addDays_(a[4], 1)); } });
  } catch (_) {}
  const add = [];
  v.slice(1).forEach(r => {
    const date = day(r[c('지급일')]), sub = String(r[c('제출일시')] || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || day(sub) < cutoff) return;
    if (c('제출계정') < 0 || !String(r[c('제출계정')] || '').trim()) return;   // 시스템으로 제출한 줄만 (예전 수동 줄 제외)
    const names = String(r[c('이름')] || '').split('|').map(x => x.trim()), depts = String(r[c('부서')] || '').split(/\s*,\s*/);
    const items = String(r[c('지급물품')] || '');
    names.forEach((nm, i) => {
      if (!nm) return;
      const k = nm + '|' + date;
      if (have.has(k) || tomb.has(k)) return;
      have.add(k);
      const dept = (depts[i] || depts[0] || '').trim();
      const pdf = ppeFindPdf_(nm, date, sub);
      add.push({ recordId: 'sheet|' + sub + '|' + nm + '|' + dept + '|' + date, submitted: sub, type: '보호구지급', name: nm, dept: dept, date: date, dateStart: date,
                 items: [], itemsStr: /object Object/.test(items) ? '' : items, giver: c('지급자') >= 0 ? (r[c('지급자')] || '안전관리자') : '안전관리자',
                 signed: c('서명여부') >= 0 ? r[c('서명여부')] : '', pdfFileName: pdf ? pdf.name : '', pdfYm: pdf ? pdf.ym : '', restored: '시트에서 복구 ' + todayKst_() });
    });
  });
  if (!add.length) return { success: true, added: 0, names: [] };
  const body = recordShape_(cur, list.concat(add), 'records');
  writeFile_(path, Utilities.newBlob(JSON.stringify(body)).getBytes(), 'application/json', '');
  return { success: true, added: add.length, names: add.map(x => x.dept + ' ' + x.name + ' ' + x.date) };
}
function ppeFindPdf_(name, date, submitted) {
  const yms = [String(submitted || '').slice(0, 7), date.slice(0, 7)].filter((x, i, a) => /^\d{4}-\d{2}$/.test(x) && a.indexOf(x) === i);
  for (const ym of yms) {
    let hit = null;
    getFolders_(['보호구', ym]).forEach(f => { const it = f.getFiles(); while (it.hasNext() && !hit) { const x = it.next(), n = x.getName(); if (/^보호구지급수령증-/.test(n) && n.indexOf(name) >= 0 && /\.pdf$/i.test(n)) hit = n; } });
    if (hit) return { name: hit, ym: ym };
  }
  return null;
}
function viaKind_(r) { return r.bulk ? '수기 일괄' : (r.manual ? '수기(종이)' : '교육일지'); }
/* v21.99 동명이인 구분 글자: 인사 사이트는 같은 이름을 '박서영A' · '박서영B'처럼 끝에 영문(또는 숫자)을 붙여 구분
   → 교육일지에는 '박서영'으로 적히므로 맞출 때는 끝 글자를 떼고 비교 (한글 이름 2~5자 + 영문/숫자 1~2자만, 괄호 · 띄어쓰기 허용) */
function baseName_(n) {
  const t = String(n == null ? '' : n).replace(/\s+/g, '').trim();
  const m = /^([가-힣]{2,5})[\(\[\-_]?[A-Za-z0-9]{1,2}[\)\]]?$/.exec(t);
  return m ? m[1] : t;
}
/* 교육 기록 → 직원 맞추기 (v21.99)
   ① 사번이 같고 이름(구분 글자 뗀) · 부서가 같으면 그 사람
   ② 같은 부서에 이름(구분 글자 뗀)이 같은 사람이 1명이면 그 사람
   ③ 2명 이상(진짜 동명이인)이면: 기록의 입사일이 같은 사람 1명 → 이름 글자까지 똑같은 사람 1명 → 못 정하면 붙이지 않음
   ④ 사번만 맞고 부서가 다르면(부서 이동) 그 사람 */
// v21.100 이름으로 직원 찾기: 인사 이름 그대로 먼저 · 없으면 구분 글자 뗀 이름이 딱 한 명일 때 (ok: 부서 · 사번 조건)
function findEmpByName_(list, name, ok) {
  ok = ok || (() => true);
  const ex = list.filter(e => e.name === name && ok(e));
  if (ex.length) return ex[0];
  const b = baseName_(name);
  const bs = list.filter(e => baseName_(e.name) === b && ok(e));
  return bs.length === 1 ? bs[0] : null;
}
function ledgerOwners_(recs, emps) {
  const valid = no => /^\d{6,}$/.test(String(no || ''));
  const byNo = {}, byNameDept = {};
  emps.forEach(e => {
    if (valid(e.empNo)) byNo[e.empNo] = e;
    const k = baseName_(e.name) + '|' + baseDept_(e.dept);
    (byNameDept[k] = byNameDept[k] || []).push(e);
  });
  const out = new Map();
  const give = (e, r) => { if (!out.has(e)) out.set(e, []); out.get(e).push(r); };
  recs.forEach(r => {
    const bn = baseName_(r.name);
    const byN = valid(r.no) ? byNo[r.no] : null;
    if (byN && baseName_(byN.name) === bn && baseDept_(byN.dept) === baseDept_(r.dept)) return give(byN, r);
    const same = byNameDept[bn + '|' + baseDept_(r.dept)] || [];
    if (same.length === 1) return give(same[0], r);
    if (same.length > 1) {
      const jd = normDate_(r.join || '');
      const byJoin = jd ? same.filter(e => normDate_(e.joinDate) === jd) : [];
      if (byJoin.length === 1) return give(byJoin[0], r);
      const exact = same.filter(e => String(e.name).trim() === String(r.name).trim());
      if (exact.length === 1) return give(exact[0], r);
      return;
    }
    if (byN && baseName_(byN.name) === bn) return give(byN, r);
  });
  return out;
}

function eduStatus_(s) {
  const today = todayKst_();
  const map = handlingDepts_();
  const chems = getChemicals().data || [];
  const yes = c => c.targetManage || c.specialManage;
  const deptInfo = {};
  const info = dept => {
    const k = normDept_(dept);
    if (deptInfo[k] !== undefined) return deptInfo[k];
    const names = chemsForDept_(map, dept);
    if (!names) return (deptInfo[k] = null);
    const special = chems.some(c => names.indexOf(c.name) >= 0 && yes(c));
    return (deptInfo[k] = { need: special ? '특별' : 'MSDS', chems: names });
  };
  const excl = exclMap_(), incl = inclMap_(), units = unitMap_(), jobBack = jobBackMap_();
  const recs = ledgerRows_();
  const newChems = newChemRows_();
  const rules = eduRules_(), hits = rules.map(() => 0);
  const specialOf = names => chems.some(c => names.indexOf(c.name) >= 0 && yes(c));
  // v20.3 부서 이동: 기록의 부서(또는 기록에 적힌 물질)가 지금 부서의 물질을 모두 포함해야 이수로 인정
  const covers = (r, di, e) => {
    if (baseDept_(r.dept) === baseDept_(e.dept) || (e.unit && baseDept_(r.dept) === baseDept_(e.unit)) || !di.chems.length) return true;
    const from = info(r.dept);
    const have = (from ? from.chems : []).map(normChem_), txt = normChem_(r.chem);
    return di.chems.every(c => { const k = normChem_(c); return !k || have.indexOf(k) >= 0 || txt.indexOf(k) >= 0; });
  };
  const emps = (readEmployees_() || []).filter(e => !isResigned_(e) && e.dept)
    .map(e => Object.assign({}, e, { dept: deptAlias_(e.dept) }))
    .filter((e, i, a) => !/^\d{6,}$/.test(e.empNo) || a.map(x => x.empNo).lastIndexOf(e.empNo) === i);   // 직원목록에 같은 사번 줄이 두 번 → 아래(최근) 줄 한 명
  const own = ledgerOwners_(recs, emps);
  /* v21.101 사번 불일치: 교육일지에 적힌 사번이 실제 주인(이름 · 부서 · 입사일로 맞춘 직원)과 다른 기록
     (예: 중환자실 김현정A의 일지에 51병동 김현정 사번 → 예전 방식은 사번 주인을 이수로 봄) → 관리자 화면에 [사번 고치기] */
  const noMismatch = [];
  if (s.role === 'admin') {
    const vno = v => /^\d{6,}$/.test(String(v || ''));
    const byNoAll = {}; (readEmployees_() || []).forEach(e => { if (vno(e.empNo)) byNoAll[e.empNo] = e; });
    own.forEach((rs, e) => rs.forEach(r => {
      if (!vno(r.no) || !vno(e.empNo) || r.no === e.empNo) return;
      const o = byNoAll[r.no] || {};
      noMismatch.push({ row: r.row, ds: r.ds, dept: r.dept, name: r.name, join: r.join, recNo: r.no, otherName: o.name || '', otherDept: o.dept || '', otherStatus: o.status || '',
                        toNo: e.empNo, toName: e.name, toDept: e.dept, toJoin: e.joinDate });
    }));
  }
  let backOf = {};
  try { backOf = returnDates_(); } catch (_) {}
  const lastMove = moveLatest_(), mvc = moveConfirms_();   // v21.25 부서이동 확인
  const people = [];
  emps.forEach(e => {
    if (s.role === 'dept' && !sameDept_(e.dept, s.dept)) return;
    const inc = incl[eduKey_(e.empNo, e.name, e.dept)] || incl['nm:' + e.name + '|' + normDept_(e.dept)];
    const un = unitOf_(units, e);
    const eR = un ? Object.assign({}, e, { dept: un.unit }) : e;   // 근무지가 있으면 규칙도 근무지로 판단
    const ri = rules.findIndex(r => ruleMatch_(r, eR));
    const rule = ri >= 0 && !(inc && rules[ri].decision === '제외') ? rules[ri] : null;
    if (rule) hits[ri]++;
    let di = (un && info(un.unit)) || info(e.dept);
    if (inc && !di) di = { need: 'MSDS', chems: [] };
    if (rule && rule.decision === '대상') {
      const names = rule.chem ? splitList_(rule.chem) : (di ? di.chems : []);
      di = { need: rule.kind || (di && !rule.chem ? di.need : (specialOf(names) ? '특별' : 'MSDS')), chems: names };
    }
    if (!di) return;
    const all = own.get(e) || [];
    const mine = all.filter(r => covers(r, di, un ? Object.assign({}, e, { unit: un.unit }) : e));
    const ruleEx = rule && rule.decision === '제외'
      ? { reason: '대상 규칙 ' + (ri + 1) + (rule.note ? ': ' + rule.note : ''), by: '관리자 규칙', date: '', route: '대상 규칙' } : null;
    /* v20.3 제외 판정 (교육 기록은 지우지 않고 보존):
       · 개별 제외(관리자 · 부서장 · 신규입사 회신): 확인일 이후(같은 날 포함)에 지금 부서에서 받은 교육이 있으면 대상, 아니면 제외
         → 부서를 옮겨 더 이상 취급하지 않는 사람은 예전 기록이 있어도 '해당 없음'
       · 규칙 제외: 지금 부서(근무지)에서 직접 쓴 일지 · 개별 수기 기록이 있으면 대상, 일괄 수기 기록만 있거나 다른 부서 기록이면 제외 */
    const cur = un ? un.unit : e.dept;
    const here = r => !r.bulk && (baseDept_(r.dept) === baseDept_(cur) || baseDept_(r.dept) === baseDept_(e.dept));
    let pex = inc ? null : (excl[eduKey_(e.empNo, e.name, e.dept)] || excl['nm:' + e.name + '|' + normDept_(e.dept)]);
    // v21.106 업무 변경: 적용일 전이면 아직 대상(예정 표시) · 'MSDS 교육으로 변경'이면 제외 대신 교육 종류만 MSDS
    let jobPlan = null, jobMsds = null;
    if (pex && pex.job && pex.from > today) { jobPlan = pex; pex = null; }
    else if (pex && pex.job && pex.mode === 'msds') { jobMsds = pex; pex = null; if (di.need === '특별') di = { need: 'MSDS', chems: di.chems }; }
    let ex = null;
    if (pex) ex = mine.some(r => here(r) && r.ds >= String(pex.from || pex.date || '').slice(0, 10)) ? null : pex;
    else if (ruleEx && !inc && !jobMsds) ex = mine.some(here) ? null : ruleEx;
    // v21.106 업무 변경 뒤 취급 업무 복귀: 업무 변경 적용일 전 교육은 인정 안 함 (복귀 전 · 후 새 교육 필요)
    const jb = ex || jobMsds ? null : (jobBack[eduKey_(e.empNo, e.name, e.dept)] || jobBack['nm:' + e.name + '|' + normDept_(e.dept)] || null);
    const cnt = jb ? mine.filter(r => String(r.ds) >= jb.from) : mine;
    const p = { no: e.empNo, name: e.name, dept: e.dept, joinDate: e.joinDate, need: di.need, records: mine.length,
                lastEdu: mine.map(r => r.ds).sort().pop() || '', job: jobOf_(e.position) };
    if (mine.length) { const lr = mine.slice().sort((a, b) => String(a.ds).localeCompare(String(b.ds))).pop(); p.via = { kind: viaKind_(lr), dept: deptAlias_(lr.dept), type: lr.special ? '특별' : 'MSDS' }; }
    if (/휴직/.test(e.status || '')) p.onLeave = true;
    if (jobPlan) p.jobPlan = jobPlan;
    if (jobMsds) p.jobChange = jobMsds;
    if (rule && rule.decision === '대상') p.rule = ri + 1;
    if (inc) p.included = inc;
    if (un) p.unit = un.unit;
    if (all.length && !mine.length) p.moved = all.map(r => r.dept).filter(Boolean).pop() || '이전 부서';
    p.manualRows = all.filter(r => r.manual).map(r => ({ row: r.row, ds: r.ds, type: r.special ? '특별' : 'MSDS', bulk: r.bulk, dept: r.dept }));
    if (ex) { p.status = '제외'; p.excluded = ex; if (all.length) p.kept = { n: all.length, last: all.map(r => r.ds).sort().pop() || '' }; people.push(p); return; }
    const isNew = e.joinDate && e.joinDate >= addDays_(today, -NEWHIRE_WINDOW);
    if (di.need === '특별') {
      const sp = cnt.filter(r => r.special);
      const seen = {};
      let h = 0;
      sp.forEach(r => { const k = r.ds + '|' + r.de; if (!seen[k]) { seen[k] = 1; h += r.hrs; } });
      const first = sp.map(r => r.ds).filter(Boolean).sort()[0] || '';
      p.hours = sp.length ? h + SPECIAL_ONLINE : 0;
      if (!sp.length) { p.status = '미이수'; p.deadline = isNew ? e.joinDate : ''; }
      else if (p.hours >= SPECIAL_HOURS) p.status = '이수';
      else { p.status = '진행중'; p.remain = SPECIAL_HOURS - p.hours; p.deadline = addMonths_(first, SPECIAL_MONTHS); }
    } else {
      if (cnt.length) p.status = '이수';
      else { p.status = '미이수'; p.deadline = isNew ? addDays_(e.joinDate, EDU_PERIOD_DAYS) : ''; }
    }
    if (jb) {   // v21.106 복귀: 기한 = 복귀일(특별 · 취급 전) / 복귀일 + 3일(MSDS)
      p.jobBack = jb;
      if (p.status === '미이수') p.deadline = di.need === '특별' ? jb.back : addDays_(jb.back, EDU_PERIOD_DAYS);
    }
    // v21.101 복직: 복직일이 입사일 뒤면 교육 기한 = 복직일 + 기한 (휴직 중 지난 입사 기한으로 바로 '초과'가 되지 않게)
    const back = /^\d{6,}$/.test(String(e.empNo || '')) ? backOf[e.empNo] : '';
    if (back && p.status !== '이수' && !p.onLeave && back > normDate_(e.joinDate || '')) {
      const d2 = addDays_(back, EDU_PERIOD_DAYS);
      if (!p.deadline || p.deadline < d2) p.deadline = d2;
      p.backDate = back;
    }
    if (p.deadline && p.status !== '이수' && today > p.deadline) p.overdue = true;
    // v21.101 휴직 중 미이수 · 진행중: 교육할 수 없으므로 기한 초과로 세지 않음 (복직하면 복직일부터 기한)
    if (p.onLeave && p.status !== '이수') { p.leaveHold = true; delete p.overdue; }
    /* v21.25 부서이동 확인: 인사 사이트 동기화로 기록된 이동(부서이동기록) 뒤에
       · 새 부서에서 교육 기록이 있으면 → 확인 끝 (새 부서 교육)
       · 관리자 · 부서장이 [기존 교육으로 충분]을 눌렀으면 → 확인 끝 (미이수였다면 이수로)
       · 둘 다 없으면 → '이동 확인 필요' */
    const mv = lastMove[pkey_(e.empNo, e.name)];
    if (mv && sameDept_(deptAlias_(mv.to), e.dept)) {
      const base = { from: mv.from, to: mv.to, date: mv.date };
      const fresh = all.some(r => !r.bulk && (baseDept_(r.dept) === baseDept_(e.dept) || (un && baseDept_(r.dept) === baseDept_(un.unit))) && r.ds >= mv.date);
      const cf = mvc[pkey_(e.empNo, e.name) + '|' + normDept_(e.dept) + '|' + mv.date];
      if (fresh) p.moveOk = Object.assign(base, { how: '새 부서에서 교육' });
      else if (cf) {
        p.moveOk = Object.assign(base, cf);
        if (p.status === '미이수' && all.length && !jb) { p.status = '이수'; p.byMove = true; delete p.deadline; delete p.overdue; }
      } else if (p.status === '이수') {
        /* v21.29 김민상 사례: 중환자실(수기 이수) → 혈관센터 → 중환자실. 기존 기록이 지금 부서 물질을 이미 포함해 이수면
           따로 확인할 것 없음 → 자동으로 확인 끝 (부서이동 확인 숫자 · 미이수처럼 보이던 표시 없앰) */
        p.moveOk = Object.assign(base, { how: '기존 교육 기록이 지금 부서 물질 포함 (자동 확인)', auto: true });
      } else p.moveCheck = base;
    }
    // 새 물질 교육
    const ncPick = n => n.who.indexOf(String(e.empNo || '')) >= 0 || n.who.indexOf(e.name) >= 0 || n.who.indexOf(baseName_(e.name)) >= 0;
    // v21.103 새 물질 부서가 인사 사이트 이름(진단검사의학실)이어도 부서매핑으로 앱 부서(진단검사의학과)와 맞춤 — 예전엔 대상 0명
    p.newChem = newChems.filter(n => (sameDept_(deptAlias_(n.dept), e.dept) || sameDept_(n.dept, e.dept) || (n.dept === '병동' && (WARDS.some(w => sameDept_(w, e.dept)) || /병동/.test(e.dept))))
                                   && !(e.joinDate && e.joinDate >= n.date))
      .map(n => {
        const done = mine.some(r => r.ds >= n.date && normChem_(r.chem).indexOf(normChem_(n.chem)) >= 0);
        // v21.102 일부 직원만 먼저: 고른 직원 = 지금 대상 / 나머지 = 전체 사용 시작일 14일 전부터 대상(기한 = 시작일) · 그 전엔 '사용 예정'만 표시
        if (n.who.length && !ncPick(n)) {
          if (!n.allFrom) return null;
          if (today < addDays_(n.allFrom, -NEWCHEM_ALL_LEAD)) return { row: n.row, chem: n.chem, date: n.date, planned: n.allFrom, done: done };
          return { row: n.row, chem: n.chem, date: n.date, due: n.allFrom, all: true, done: done, overdue: !done && today > n.allFrom };
        }
        return { row: n.row, chem: n.chem, date: n.date, due: n.due, pick: n.who.length ? true : undefined, done: done, overdue: !done && today > n.due };
      }).filter(Boolean);
    if (p.newChem.some(n => !n.done && !n.planned)) p.newChemPending = true;
    people.push(p);
  });
  const depts = {};
  people.forEach(p => {
    const d = depts[p.dept] = depts[p.dept] || { dept: p.dept, need: p.need, total: 0, done: 0, progress: 0, missing: 0, overdue: 0, excluded: 0, newChem: 0, staff: 0, leave: 0, moveCheck: 0 };
    if (p.moveCheck) d.moveCheck++;
    d.staff++;                       // v21.9 이 부서 직원(재직 + 휴직, 제외 포함) — 인사 사이트 인원과 맞춰 보기용
    if (p.onLeave) d.leave++;
    if (p.status === '제외') { d.excluded++; return; }
    d.total++;
    if (p.status === '이수') d.done++; else if (p.status === '진행중') d.progress++; else d.missing++;
    if (p.overdue) d.overdue++;
    if (p.newChemPending) d.newChem++;
  });
  // v21.29 퇴사자: 숫자에는 넣지 않고 [퇴사자도 보기]용으로만 (화학물질 쓰는 부서 · 교육 기록 유무 · 최근 교육 · 근거)
  const resigned = [];
  if (s.role === 'admin') {
    const allRecBy = {};
    recs.forEach(r => { const k = /^\d{6,}$/.test(String(r.no || '')) ? 'no:' + r.no : 'nm:' + baseName_(r.name) + '|' + baseDept_(r.dept); (allRecBy[k] = allRecBy[k] || []).push(r); });
    const seenR = {};
    (readEmployees_() || []).filter(e => e.dept && isResigned_(e)).forEach(e => {
      const d = deptAlias_(e.dept);
      if (!info(d)) return;
      const k = /^\d{6,}$/.test(String(e.empNo || '')) ? 'no:' + e.empNo : 'nm:' + baseName_(e.name) + '|' + baseDept_(d);
      if (seenR[k]) return; seenR[k] = 1;
      const rs = allRecBy[k] || [];
      const lr = rs.slice().sort((a, b) => String(a.ds).localeCompare(String(b.ds))).pop();
      resigned.push({ no: e.empNo, name: e.name, dept: d, joinDate: e.joinDate, leaveDate: e.leaveDate || '', records: rs.length, lastEdu: lr ? lr.ds : '', via: lr ? { kind: viaKind_(lr), dept: deptAlias_(lr.dept), type: lr.special ? '특별' : 'MSDS' } : null });
    });
  }
  return { success: true, today: today, serverVersion: SERVER_VERSION, people: people, resigned: resigned, noMismatch: noMismatch,
           newChems: newChems.filter(n => n.date >= addDays_(today, -365) || (n.allFrom && n.allFrom >= today)).map(n => ({ row: n.row, date: n.date, chem: n.chem, dept: n.dept, appDept: deptAlias_(n.dept), due: n.due, who: n.who, allFrom: n.allFrom, src: String(n.src || '') })), depts: Object.keys(depts).sort().map(k => depts[k]), ruleHits: hits,
           unitOptions: Object.keys(map).filter(k => k !== '병동').sort(),
           rules: { specialHours: SPECIAL_HOURS, online: SPECIAL_ONLINE, months: SPECIAL_MONTHS, newChemDays: NEWCHEM_DAYS } };
}

// 관리자 > 직원정보관리 '부서 매칭 · 교육 대상 규칙' 화면용
function eduRulesInfo_() {
  const rules = eduRules_();
  const st = eduStatus_({ role: 'admin' });
  const map = deptMapSheet_();
  const raw = (readEmployees_() || []).filter(e => !isResigned_(e) && e.dept);
  const staffRaw = {}, jobs = {};
  raw.forEach(e => {
    staffRaw[normDept_(e.dept)] = (staffRaw[normDept_(e.dept)] || 0) + 1;
    const d = deptAlias_(e.dept), j = jobOf_(e.position) || '(직위 없음)';
    (jobs[d] = jobs[d] || {})[j] = (jobs[d][j] || 0) + 1;
  });
  const deptMap = map.getLastRow() >= 2 ? map.getRange(2, 1, map.getLastRow() - 1, 3).getDisplayValues()
    .filter(r => String(r[0]).trim()).map(r => ({ raw: r[0], app: r[1], note: r[2], staff: staffRaw[normDept_(r[0])] || 0 })) : [];
  const appDepts = {};
  (getChemicals().data || []).forEach(c => (c.departments || []).forEach(d => { appDepts[d] = 1; }));
  try { SS.getSheetByName('부서인증').getDataRange().getDisplayValues().slice(1).forEach(r => { if (String(r[0]).trim()) appDepts[String(r[0]).trim()] = 1; }); } catch (_) {}
  return { success: true, rules: rules, hits: st.ruleHits || [], jobs: jobs, deptMap: deptMap, appDepts: Object.keys(appDepts).sort(),
           summary: st.depts.reduce((a, d) => ({ total: a.total + d.total, done: a.done + d.done, missing: a.missing + d.missing + d.progress, excluded: a.excluded + d.excluded }), { total: 0, done: 0, missing: 0, excluded: 0 }) };
}

// ════════════════════════════════════════════════════════════════
// v21.25 부서이동 확인 · 오늘 할 일 · 통합 검색 · 연간 보고서
// ════════════════════════════════════════════════════════════════
const MOVE_SHEET = '부서이동기록';
const MVC_SHEET = '부서이동확인', MVC_HEADER = ['사번', '이름', '새 부서', '이전 부서', '이동일', '확인 내용', '확인자', '확인일시'];
function pkey_(no, name) { const n = String(no || '').replace(/^'/, '').trim(); return /^\d{6,}$/.test(n) ? 'no:' + n : 'nm:' + String(name || '').trim(); }
function deptMoves_() {
  const sh = SS.getSheetByName(MOVE_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getDisplayValues().filter(r => String(r[2]).trim())
    .map(r => ({ date: String(r[0]).trim().slice(0, 10), no: String(r[1]).replace(/^'/, '').trim(), name: String(r[2]).trim(),
                 from: String(r[3]).trim(), to: String(r[4]).trim(), note: String(r[5] || '') }));
}
function moveLatest_() {
  const m = {};
  deptMoves_().forEach(x => { const k = pkey_(x.no, x.name); if (!m[k] || m[k].date <= x.date) m[k] = x; });
  return m;
}
function moveConfirms_() {
  const sh = SS.getSheetByName(MVC_SHEET), m = {};
  if (!sh || sh.getLastRow() < 2) return m;
  sh.getRange(2, 1, sh.getLastRow() - 1, MVC_HEADER.length).getDisplayValues().forEach((r, i) => {
    if (!String(r[1]).trim()) return;
    m[pkey_(r[0], r[1]) + '|' + normDept_(deptAlias_(r[2])) + '|' + String(r[4]).trim().slice(0, 10)] = { how: r[5], by: r[6], at: r[7], row: i + 2 };
  });
  return m;
}
// [기존 교육으로 충분] — 관리자 · 그 부서장 / undo: 확인 취소
// v21.101 교육일지 사번 고치기 (관리자): 적힌 사번(from)이 그대로이고 이름(구분 글자 뗀)이 새 사번(to) 직원과 같을 때만
function eduFixNo_(req) {
  const row = parseInt(req.row, 10), from = String(req.from || '').trim(), to = String(req.to || '').trim();
  if (!(row >= 2) || !/^\d{6,}$/.test(to)) return { success: false, error: '고칠 기록을 고르세요' };
  const sh = SS.getSheetByName('교육이력대장');
  if (!sh || row > sh.getLastRow()) return { success: false, error: '교육이력대장에서 찾지 못했습니다' };
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(x => String(x).trim());
  const cNo = h.indexOf('사번'), cNm = h.indexOf('성명');
  if (cNo < 0 || cNm < 0) return { success: false, error: '교육이력대장에 사번 · 성명 열이 없습니다' };
  const v = sh.getRange(row, 1, 1, h.length).getDisplayValues()[0];
  if (String(v[cNo]).replace(/^'/, '').trim() !== from) return { success: false, error: '그 사이 기록이 바뀌었습니다. 새로고침 후 다시 하세요' };
  const e = (readEmployees_() || []).find(x => x.empNo === to);
  if (!e || baseName_(e.name) !== baseName_(v[cNm])) return { success: false, error: '이름이 다른 직원의 사번입니다' };
  sh.getRange(row, cNo + 1).setValue("'" + to);
  return { success: true, row: row, from: from, to: to };
}
function eduMoveOk_(req, s) {
  const name = String(req.name || '').trim(), dept = String(req.dept || '').trim(), no = String(req.no || '').trim();
  if (!name || !dept) return { success: false, error: '직원을 고르세요' };
  if (s.role === 'dept' && !sameDept_(dept, s.dept)) return { success: false, status: 403, error: '다른 부서 직원입니다' };
  const mv = moveLatest_()[pkey_(no, name)];
  if (!mv || !sameDept_(deptAlias_(mv.to), dept)) return { success: false, error: '이 부서로 옮긴 부서이동 기록이 없습니다' };
  const key = pkey_(no, name) + '|' + normDept_(dept) + '|' + mv.date;
  const old = moveConfirms_()[key];
  const sh = eduSheet_(MVC_SHEET, MVC_HEADER);
  if (req.undo) {
    if (!old) return { success: false, error: '취소할 확인 기록이 없습니다' };
    sh.deleteRow(old.row);
    return { success: true, undone: true };
  }
  if (old) return { success: true, already: true };
  const how = String(req.how || '').trim() || '기존 교육으로 충분 (이전 부서 교육에 같은 물질 포함)';
  const by = s.role === 'admin' ? '보건관리자' : (deptHead_(s.dept) || s.dept + ' 부서장');
  sh.appendRow(["'" + no, name, dept, mv.from, mv.date, how, by, nowKst_()].map((v, i) => i === 0 ? v : safeCell_(v)));
  return { success: true, from: mv.from, date: mv.date };
}

// 대시보드 '오늘 할 일' (결재 대기는 화면이 가진 기록으로 셈)
function dashToday_() {
  const st = eduStatusCached_({ role: 'admin' });
  const out = { success: true, today: todayKst_(), nhNoReply: 0, nhEduWait: 0, eduOver: 0, eduSoon: 0, moveCheck: 0, newChem: 0, ledger: 0 };
  const soon = addDays_(out.today, 7);
  (st.people || []).forEach(p => {
    if (p.moveCheck) out.moveCheck++;
    if (p.newChemPending) out.newChem++;
    if (p.status === '이수' || p.status === '제외') return;
    if (p.overdue) out.eduOver++;
    else if (p.deadline && p.deadline <= soon) out.eduSoon++;
  });
  try {
    nhReconcile_(st);
    nhRows_().forEach(o => {
      if (o['상태'] === '회신대기' || o['상태'] === '이메일없음') out.nhNoReply++;
      else if (o['상태'] === '취급-교육대기') out.nhEduWait++;
    });
  } catch (_) {}
  try { out.ledger = clLedgerPending_(clLedgerRows_(), clLedgerDecisions_()).length; } catch (_) {}
  // v21.26 대시보드가 교육 현황 · 신규입사 목록을 따로 부르지 않도록 같이 보냄 (요청 3개 → 1개)
  out.depts = (st.depts || []).map(d => ({ dept: d.dept, total: d.total, done: d.done, missing: d.missing, progress: d.progress, overdue: d.overdue }));
  try {
    const all = nhRows_().filter(o => o['상태'] !== NH_DELETED);
    out.nhTotal = all.length;
    out.nhWait = all.filter(o => ['회신대기', '이메일없음', '취급-교육대기'].indexOf(o['상태']) >= 0)
      .map(o => ({ '상태': o['상태'], '부서': o['부서'], '이름': o['이름'], '입사일': o['입사일'], '교육기한': o['교육기한'], '구분': o['구분'] || '', '이전부서': o['이전부서'] || '',
                   '생성일시': o['생성일시'], '최초발송': o['최초발송'] || '', '관리자알림': o['관리자알림'] || '', '교육일지제출일': o['교육일지제출일'] || '', '회신메모': o['회신메모'] || '' }));
    // v21.91 최근 14일 안에 발견한 신규입사 · 부서이동 (교육일지가 있어 메일을 안 보낸 사람 포함) → 대시보드 '새로 발견'
    const since = addDays_(out.today, -14);
    out.nhRecent = all.filter(o => String(o['생성일시']).slice(0, 10) >= since).reverse().slice(0, 30)
      .map(o => ({ '상태': o['상태'], '부서': o['부서'], '이름': o['이름'], '입사일': o['입사일'], '교육기한': o['교육기한'], '구분': o['구분'] || '',
                   '생성일시': o['생성일시'], '최초발송': o['최초발송'] || '', '관리자알림': o['관리자알림'] || '', '교육일지제출일': o['교육일지제출일'] || '', '회신메모': o['회신메모'] || '' }));
  } catch (_) {}
  return out;
}

function recJson_(path) {
  try {
    const f = getFile_(path);
    if (!f) return [];
    const j = JSON.parse(f.getBlob().getDataAsString('UTF-8'));
    return Array.isArray(j) ? j : (j && Array.isArray(j.records) ? j.records : []);
  } catch (_) { return []; }
}
// 직원 · 일지 통합 검색: 이름 일부 또는 사번 → 부서 · 재직 · 교육 판정 · 교육 기록 · 일지 PDF · 보호구 · 부서이동 · 신규입사 알림 (퇴사자 포함)
function searchPerson_(req) {
  const q = String(req.q || '').trim();
  if (!q || (q.length < 2 && !/^\d+$/.test(q))) return { success: false, error: '이름 2글자 이상 또는 사번을 넣으세요' };
  const emps = (readEmployees_() || []).filter(e => e.name.indexOf(q) >= 0 || String(e.empNo || '').indexOf(q) >= 0);
  const seen = {}, hits = [];
  emps.reverse().forEach(e => { let k = pkey_(e.empNo, e.name); if (k.indexOf('nm:') === 0) k += '|' + e.dept; if (!seen[k]) { seen[k] = 1; hits.push(e); } });   // 같은 사번 줄이 여러 개면 아래(최근) 줄
  hits.reverse();
  const more = hits.length > 20;
  const list = hits.slice(0, 20);
  if (!list.length) return { success: true, q: q, people: [] };
  const st = eduStatusCached_({ role: 'admin' });
  const recs = ledgerRows_(), moves = deptMoves_(), mvc = moveConfirms_();
  const jEdu = recJson_('records/edu_records.json'), jPpe = recJson_('records/ppe_records.json');
  let nh = []; try { nh = nhRows_(); } catch (_) {}
  const people = list.map(e => {
    const no = String(e.empNo || '').trim(), hasNo = /^\d{6,}$/.test(no), dept = deptAlias_(e.dept);
    const sameNm = n => baseName_(n) === baseName_(e.name);   // v21.99 동명이인 구분 글자(박서영A) 떼고
    const me = r => hasNo && /^\d{6,}$/.test(String(r.no || r.empNo || '').trim()) ? String(r.no || r.empNo).trim() === no : (sameNm(r.name) && inDepts(r.dept));
    const myMoves = moves.filter(m => (hasNo && m.no === no) || (!hasNo && m.name === e.name)).sort((a, b) => b.date.localeCompare(a.date));
    const depts = [dept].concat(myMoves.map(m => deptAlias_(m.from)), myMoves.map(m => deptAlias_(m.to)));
    const inDepts = d => depts.some(x => sameDept_(x, deptAlias_(d)));
    const p = (st.people || []).find(x => hasNo ? String(x.no) === no : (x.name === e.name && sameDept_(x.dept, dept)));
    const jr = {};
    jEdu.filter(r => r && (hasNo && r.empNo ? String(r.empNo) === no : (sameNm(r.name) && inDepts(r.dept)))).forEach(r => {
      const k = (r.pdfFileName || '') + '|' + r.dateStart + '|' + r.type;
      if (!jr[k]) jr[k] = { date: r.dateStart || '', type: r.type || '', dept: r.dept || '', pdf: r.pdfFileName || '', ym: r.pdfYm || '', approved: !!r.approved, rejected: !!r.rejected, submitted: String(r.submitted || '').slice(0, 10) };
    });
    return {
      no: no, name: e.name, dept: dept, rawDept: e.dept, status: isResigned_(e) ? '퇴사' : (/휴직/.test(e.status || '') ? '휴직' : '재직'),
      joinDate: e.joinDate || '', leaveDate: e.leaveDate || '', position: e.position || '',
      edu: p ? { status: p.status, need: p.need, lastEdu: p.lastEdu, deadline: p.deadline || '', overdue: !!p.overdue, hours: p.hours || 0,
                 excluded: p.excluded ? p.excluded.reason : '', moveCheck: p.moveCheck || null, moveOk: p.moveOk || null } : null,
      recs: recs.filter(me).map(r => ({ ds: r.ds, de: r.de, type: r.type, dept: r.dept, hrs: r.hrs, chem: r.chem, manual: r.manual, sig: r.sig })).sort((a, b) => String(b.ds).localeCompare(String(a.ds))),
      journals: Object.keys(jr).map(k => jr[k]).sort((a, b) => String(b.date).localeCompare(String(a.date))),
      ppe: jPpe.filter(r => r && (hasNo && r.empNo ? String(r.empNo) === no : (sameNm(r.name) && inDepts(r.dept)))).map(r => ({ date: r.date || r.dateStart || '', dept: r.dept || '', items: r.itemsStr ? r.itemsStr : Array.isArray(r.items) ? r.items.map(i => (i.name || i.item || '') + (i.qty ? 'x' + i.qty : '')).join(', ') : String(r.items || r.item || ''), pdf: r.pdfFileName || '', ym: r.pdfYm || '' }))
        .sort((a, b) => String(b.date).localeCompare(String(a.date))),
      moves: myMoves.map(m => {
        const cf = mvc[pkey_(m.no, m.name) + '|' + normDept_(deptAlias_(m.to)) + '|' + m.date];
        return { date: m.date, from: m.from, to: m.to, confirm: cf ? cf.how + ' · ' + cf.by + ' ' + String(cf.at).slice(0, 10) : '' };
      }),
      nh: nh.filter(o => o['상태'] !== NH_DELETED && (hasNo ? String(o['사번']) === no : (o['이름'] === e.name && inDepts(o['부서']))))
        .map(o => ({ status: o['상태'], dept: o['부서'], join: o['입사일'], sent: String(o['최초발송'] || '').slice(0, 10), reply: String(o['회신일시'] || '').slice(0, 10), handles: o['취급여부'] }))
    };
  });
  return { success: true, q: q, more: more, people: people };
}

/* 연간 보건관리 보고서 — 지금 시트(월별 백업과 같은 원본)로 그 해 교육 · 물질 변동 · 보호구 지급을 모아
   엑셀(요약 + 상세) · PDF(요약 장표) 두 파일을 드라이브 「월별백업」 폴더 안 '연간 보고서'에 저장 */
function annualReport_(req) {
  const year = String(req.year || todayKst_().slice(0, 4)).trim();
  if (!/^20\d\d$/.test(year)) return { success: false, error: '연도를 확인하세요 (예: 2026)' };
  const inY = d => String(d || '').slice(0, 4) === year;
  const today = todayKst_();
  const st = eduStatus_({ role: 'admin' });
  const T = { total: 0, done: 0, progress: 0, missing: 0, overdue: 0, excluded: 0, moveCheck: 0 };
  (st.depts || []).forEach(d => Object.keys(T).forEach(k => { T[k] += d[k] || 0; }));
  const recs = ledgerRows_().filter(r => inY(r.ds));
  const sp = recs.filter(r => r.special), ms = recs.filter(r => !r.special);
  const persons = rs => Object.keys(rs.reduce((m, r) => { m[pkey_(r.no, r.name)] = 1; return m; }, {})).length;
  let ledger = []; try { ledger = clLedgerRows_().filter(o => o.status !== '삭제' && (inY(o.start) || inY(o.stop))); } catch (_) {}
  const ppeSh = SS.getSheetByName('보호구이력대장');
  let ppe = [];
  if (ppeSh && ppeSh.getLastRow() >= 2) {
    const v = ppeSh.getDataRange().getDisplayValues(), h = v[0].map(x => String(x).trim()), c = k => h.indexOf(k);
    ppe = v.slice(1).filter(r => inY(r[c('지급일')])).map(r => ({ date: r[c('지급일')], dept: r[c('부서')], name: r[c('이름')], items: r[c('지급물품')] }));
  }
  let nh = []; try { nh = nhRows_().filter(o => o['상태'] !== NH_DELETED && inY(o['입사일'])); } catch (_) {}
  const moves = deptMoves_().filter(m => inY(m.date)), mvc = moveConfirms_();
  const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 + '%' : '-';
  const cnt = (arr, f) => arr.filter(f).length;

  const summary = [['항목', '값', '비고'],
    ['보고 연도', year, '작성일 ' + today],
    ['[교육 이수 현황 — 작성일 기준]', '', ''],
    ['교육 대상 (재직 · 휴직)', T.total, '제외 ' + T.excluded + '명 별도'],
    ['이수', T.done, '이수율 ' + pct(T.done, T.total)],
    ['특별교육 진행중', T.progress, '16시간 미달'],
    ['미이수', T.missing, '기한 초과 ' + T.overdue + '명'],
    ['부서이동 확인 필요', T.moveCheck, ''],
    ['[' + year + '년 교육 실시]', '', ''],
    ['교육 실시 (연인원)', recs.length, '실인원 ' + persons(recs) + '명'],
    ['  MSDS 교육', ms.length, '실인원 ' + persons(ms) + '명'],
    ['  특별안전보건교육', sp.length, '실인원 ' + persons(sp) + '명'],
    ['  수기(종이) 기록', cnt(recs, r => r.manual), ''],
    ['교육 실시 부서', Object.keys(recs.reduce((m, r) => { m[normDept_(r.dept)] = 1; return m; }, {})).length, ''],
    ['[' + year + '년 신규입사 · 부서이동]', '', ''],
    ['신규입사 알림', nh.length, '교육완료 ' + cnt(nh, o => o['상태'] === '취급-교육완료') + ' · 미취급 ' + cnt(nh, o => o['상태'] === '미취급') + ' · 대기 ' + cnt(nh, o => /대기|이메일없음/.test(o['상태']))],
    ['부서이동', moves.length, '확인 완료 ' + cnt(moves, m => mvc[pkey_(m.no, m.name) + '|' + normDept_(deptAlias_(m.to)) + '|' + m.date]) + '건 (새 부서 교육으로 끝난 경우는 교육 실시에 포함)'],
    ['[' + year + '년 화학물질 · 보호구]', '', ''],
    ['신규 사용 물질 (부서별)', cnt(ledger, o => inY(o.start)), '신규사용 · 중단 대장 기준'],
    ['사용 중단 물질 (부서별)', cnt(ledger, o => inY(o.stop)), ''],
    ['보호구 지급 (건)', ppe.length, '지급 인원 ' + Object.keys(ppe.reduce((m, r) => { m[r.name + '|' + r.dept] = 1; return m; }, {})).length + '명']];
  const monthly = [['월', 'MSDS 교육 (명)', '특별안전보건교육 (명)', '합계', '총 교육시간', '보호구 지급 (건)', '신규 사용 물질', '사용 중단 물질']];
  for (let m = 1; m <= 12; m++) {
    const ym = year + '-' + ('0' + m).slice(-2), inM = d => String(d || '').slice(0, 7) === ym;
    const rm = recs.filter(r => inM(r.ds));
    monthly.push([m + '월', cnt(rm, r => !r.special), cnt(rm, r => r.special), rm.length, rm.reduce((a, r) => a + (r.hrs || 0), 0),
                  cnt(ppe, r => inM(r.date)), cnt(ledger, o => inM(o.start)), cnt(ledger, o => inM(o.stop))]);
  }
  const byDept = [['부서', '교육', '대상', '이수', '진행중', '미이수', '이수율', '기한 초과', '제외', year + '년 교육 (연인원)']];
  (st.depts || []).forEach(d => byDept.push([d.dept, d.need === '특별' ? '특별안전보건' : 'MSDS', d.total || 0, d.done || 0, d.progress || 0, d.missing || 0, pct(d.done || 0, d.total || 0), d.overdue || 0, d.excluded || 0,
    cnt(recs, r => sameDept_(deptAlias_(r.dept), d.dept))]));
  const chem = [['부서', '물질명', '업체', '신규사용일', '사용중단일', '상태', '출처']].concat(
    ledger.sort((a, b) => String(a.dept).localeCompare(String(b.dept), 'ko')).map(o => [o.dept, o.name, o.sup || '', o.start || '', o.stop || '', o.status, o.src || '']));
  const ppeAgg = {};
  ppe.forEach(r => { const k = r.dept; (ppeAgg[k] = ppeAgg[k] || { n: 0, items: {} }).n++; String(r.items || '').split(/[,·]/).map(x => x.trim()).filter(Boolean).forEach(it => { const nm = it.replace(/\s*[x×]\s*\d+$/, ''); ppeAgg[k].items[nm] = (ppeAgg[k].items[nm] || 0) + 1; }); });
  const ppeSum = [['부서', '지급 (건)', '주요 물품']].concat(Object.keys(ppeAgg).sort((a, b) => a.localeCompare(b, 'ko')).map(k =>
    [k, ppeAgg[k].n, Object.keys(ppeAgg[k].items).sort((a, b) => ppeAgg[k].items[b] - ppeAgg[k].items[a]).slice(0, 5).map(x => x + ' ' + ppeAgg[k].items[x]).join(', ')]));

  const name = '보건관리_연간보고서_' + year;
  const ss = SpreadsheetApp.create(name);
  const first = ss.getSheets()[0], used = {};
  const put = (title, rows, widths) => {
    const sh = ss.insertSheet(xlsxSheetName_(title, used));
    if (rows.length && rows[0].length) sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows.map(r => r.map(v => v == null ? '' : v)));
    try { sh.setFrozenRows(1); sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#E2F0D5'); (widths || []).forEach((w, i) => sh.setColumnWidth(i + 1, w)); } catch (_) {}
    return sh;
  };
  put('요약', summary, [240, 90, 420]);
  put('월별', monthly);
  put('부서별 이수율', byDept, [150]);
  put('화학물질 변동', chem, [120, 220, 120]);
  put('보호구 지급 집계', ppeSum, [150, 80, 400]);
  try { ss.deleteSheet(first); } catch (_) {}
  SpreadsheetApp.flush();
  const exportAs = (fmt, extra) => {
    const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=' + fmt + (extra || ''),
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error((fmt === 'pdf' ? 'PDF' : '엑셀') + ' 변환 실패 (HTTP ' + res.getResponseCode() + ')');
    return res.getBlob();
  };
  migGuard_();
  const dir = backupSub_(backupRoot_(), '연간 보고서');
  const save = blob => {   // 같은 이름 예전 파일은 휴지통으로 (다시 만들면 최신본 하나)
    const it = dir.getFilesByName(blob.getName()); while (it.hasNext()) it.next().setTrashed(true);
    return dir.createFile(blob);
  };
  let pdf, xlsx;
  try {
    pdf = save(exportAs('pdf', '&size=A4&portrait=true&fitw=true&gridlines=false&sheetnames=true&printtitle=true&pagenum=CENTER').setName(name + '.pdf'));
    // 엑셀에는 상세 명단도 (교육 실시 내역 · 보호구 지급 · 신규입사 · 부서이동)
    put('교육 실시 내역', [['교육일', '종료일', '구분', '부서', '사번', '이름', '시간', '물질', '서명']].concat(recs.map(r => [r.ds, r.de, r.type, r.dept, "'" + (r.no || ''), r.name, r.hrs, r.chem, r.sig])));
    put('보호구 지급 내역', [['지급일', '부서', '이름', '지급물품']].concat(ppe.map(r => [r.date, r.dept, r.name, r.items])));
    put('신규입사', [['입사일', '부서', '이름', '상태', '최초발송', '회신일시', '취급', '교육일지']].concat(nh.map(o => [o['입사일'], o['부서'], o['이름'], o['상태'], o['최초발송'], o['회신일시'], o['취급여부'], o['교육일지제출일']])));
    put('부서이동', [['이동일', '사번', '이름', '이전 부서', '새 부서', '확인']].concat(moves.map(m => { const cf = mvc[pkey_(m.no, m.name) + '|' + normDept_(deptAlias_(m.to)) + '|' + m.date]; return [m.date, "'" + m.no, m.name, m.from, m.to, cf ? cf.how + ' · ' + cf.by : '']; })));
    SpreadsheetApp.flush();
    xlsx = save(exportAs('xlsx').setName(name + '.xlsx'));
  } finally {
    try { DriveApp.getFileById(ss.getId()).setTrashed(true); } catch (_) {}
  }
  setAdminCfg({ key: 'report_last', value: today + ' ' + year + '년' });
  return { success: true, year: year, pdfUrl: pdf.getUrl(), xlsxUrl: xlsx.getUrl(), folderUrl: dir.getUrl(), name: name,
           summary: { total: T.total, done: T.done, rate: pct(T.done, T.total), edu: recs.length, special: sp.length, msds: ms.length, chemNew: cnt(ledger, o => inY(o.start)), chemStop: cnt(ledger, o => inY(o.stop)), ppe: ppe.length, nh: nh.length, moves: moves.length } };
}

/* ════════════════════════════════════════════════════════════════
   v21.27 월 보고서 — 보건관리자가 매달 결재 올리는 양식 그대로
   · 교육 대상자: 그 달 신규입사자 + 그 달 부서이동자 (교육 대상 부서 · 제외 아님)
       부서이동은 [기존 교육으로 충분] 확인된 사람은 대상 아님
   · 이수: 지금 교육 현황 기준 이수 (그 달 뒤에 받은 교육도 포함 — 보고서를 만드는 날 기준)
   · 교육자 명단: 그 달 교육일인 교육이력대장 줄 (MSDS 먼저 · 특별 · 교육일 순), 부서이동자는 '(부서이동)'
   · 보호구 지급 · 화학물질 보고서: 그 달 지급일 · 제출일
   · 그래프용: 그 해 1월 ~ 고른 달까지 월별 · 분기별 · 연간, 부서별 같은 숫자
   · xlsx: true 면 엑셀(요약 · 명단 · 월별 · 부서별 · 보호구 · 화학물질)도 드라이브 '월 보고서'에 저장
   ════════════════════════════════════════════════════════════════ */
function monthlyReport_(req) {
  // v21.28 기간 보고서: from ~ to (예전 year · month 요청도 그 달로 받음) · 최대 3년
  const dre = /^\d{4}-\d{2}-\d{2}$/;
  let from = String(req.from || '').slice(0, 10), to = String(req.to || '').slice(0, 10);
  if (!from && req.year && req.month) {
    const y0 = parseInt(req.year, 10), m0 = parseInt(req.month, 10);
    if (!(y0 >= 2020 && y0 <= 2100) || !(m0 >= 1 && m0 <= 12)) return { success: false, error: '연도 · 월을 확인하세요' };
    from = y0 + '-' + ('0' + m0).slice(-2) + '-01';
    to = y0 + '-' + ('0' + m0).slice(-2) + '-' + ('0' + new Date(Date.UTC(y0, m0, 0)).getUTCDate()).slice(-2);
  }
  if (!dre.test(from) || !dre.test(to)) return { success: false, error: '기간(시작일 · 종료일)을 확인하세요' };
  if (from > to) return { success: false, error: '시작일이 종료일보다 늦습니다' };
  if ((Date.parse(to) - Date.parse(from)) / 86400000 > 1100) return { success: false, error: '기간은 3년까지 볼 수 있습니다' };
  const inR = (d, a, b) => { d = String(d || '').slice(0, 10); return !!d && d >= a && d <= b; };
  const st = eduStatusCached_({ role: 'admin' });
  const people = st.people || [];
  const emps = (readEmployees_() || []).map(e => Object.assign({}, e, { dept: deptAlias_(e.dept) }));
  const empBy = {};
  emps.forEach(e => { empBy[pkey_(e.empNo, e.name)] = e; });
  const recsAll = ledgerRows_(), orphan = eduOrphans_(recsAll);
  // v21.65 ① 사번 없이 낸 일지(예: 인사 등록 전 신규입사자)도 직원목록의 그 사람으로 붙임 (교육 현황과 같은 규칙) → 입사일 · 구분이 '확인 필요'로 빠지지 않음
  //        ② 같은 일지를 두 번 제출한 줄(같은 사람 · 교육구분 · 부서 · 시작일 · 종료일)은 한 줄만 셈
  const recs = (() => {
    const live = recsAll.filter(r => !orphan.has(r.row)).map(r => Object.assign({}, r));
    try {
      ledgerOwners_(live, emps.filter(e => e.name)).forEach((rs, e) => {
        if (!/^\d{6,}$/.test(String(e.empNo || ''))) return;
        rs.forEach(r => { if (!/^\d{6,}$/.test(String(r.no || ''))) r.no = String(e.empNo); });
      });
    } catch (_) {}
    const seen = {};
    return live.filter(r => {
      const k = pkey_(r.no, r.name) + '|' + (r.special ? 'S' : 'M') + '|' + baseDept_(r.dept) + '|' + String(r.ds).slice(0, 10) + '|' + String(r.de || r.ds).slice(0, 10);
      if (seen[k]) return false; seen[k] = 1; return true;
    });
  })();
  const moves = deptMoves_();
  const mvc = moveConfirms_();
  const pBy = {};
  people.forEach(p => { pBy[pkey_(p.no, p.name)] = p; });
  const recsOf = k => recs.filter(r => pkey_(r.no, r.name) === k);
  const joinOf = r => { const e = empBy[pkey_(r.no, r.name)]; return (e && normDate_(e.joinDate)) || normDate_(r.join) || ''; };   // v21.65 직원목록에 없으면 일지의 입사일
  const movedIn = (r) => moves.some(m => pkey_(m.no, m.name) === pkey_(r.no, r.name) && inR(m.date, from, to) && String(r.ds) >= m.date && sameDept_(deptAlias_(m.to), deptAlias_(r.dept)));
  // v21.62 교육 실시 구분: 신규입사(입사 30일 안) · 부서이동(이동 기록) · 부서이동 추정(입사 30일 넘었는데 이동 기록 없음) · 확인 필요(입사일 없음)
  // v21.64 신규입사 알림 시트: 신규입사로 알림 보낸 사람은 교육이 늦어도(입사 30일 넘음) 신규입사 · 부서이동 알림은 부서이동
  const nhKind = {};
  try {
    nhRows_().forEach(o => {
      if (o['상태'] === NH_DELETED) return;
      const k = pkey_(o['사번'], o['이름']), d = normDate_(o['입사일']) || '';
      (nhKind[k] = nhKind[k] || []).push({ kind: o['구분'] === '부서이동' ? '부서이동' : '신규입사', dept: deptAlias_(o['부서']), date: d });
    });
  } catch (_) {}
  const kindOf = r => {
    if (movedIn(r)) return '부서이동';
    const k = pkey_(r.no, r.name), j = joinOf(r), ds = String(r.ds || '').slice(0, 10);
    if (moves.some(m => pkey_(m.no, m.name) === k && m.date <= ds && sameDept_(deptAlias_(m.to), deptAlias_(r.dept)))) return '부서이동';
    // v21.64 알림 기록 중 이 교육 부서 · 교육일 전 것이 가장 늦은 것을 따름
    const nh = (nhKind[k] || []).filter(x => (!x.date || x.date <= ds) && sameDept_(x.dept, deptAlias_(r.dept))).sort((a, b) => String(a.date).localeCompare(String(b.date))).pop();
    if (nh) return nh.kind;
    if (!j || !/^\d{4}-\d{2}-\d{2}$/.test(ds)) return '확인 필요';
    if (j >= from) return '신규입사';   // v21.64 보고 기간 안 입사자는 교육이 늦어도 신규입사
    return ds <= addDays_(j, NH_LATE_DAYS) ? '신규입사' : '부서이동 추정';
  };

  // 기간 안 교육 대상자: 신규입사(입사일) + 부서이동(이동일)
  const targetsOf = (a, b) => {
    const out = {}, list = [];
    const add = o => { if (out[o.key]) return; out[o.key] = o; list.push(o); };
    people.forEach(p => {
      const was = p.status === '제외' && p.excluded && p.excluded.job && p.excluded.from > b;   // v21.106 업무 변경 적용일 전 기간 = 그때는 대상
      if ((p.status === '제외' && !was) || !inR(p.joinDate, a, b)) return;
      const st0 = was ? (p.records ? '이수' : '미이수') : p.status;
      add({ key: pkey_(p.no, p.name), name: p.name, no: p.no, dept: p.dept, need: p.need, kind: '신규입사', date: p.joinDate,
            done: st0 === '이수', status: st0, lastEdu: p.lastEdu || '', deadline: p.deadline || '' });
    });
    emps.forEach(e => {   // 퇴사한 신규입사자: 기간 안 입사 · 교육 기록이 있으면 대상 · 이수
      if (!isResigned_(e) || !inR(normDate_(e.joinDate), a, b)) return;
      const k = pkey_(e.empNo, e.name), rs = recsOf(k);
      if (!rs.length || out[k]) return;
      add({ key: k, name: e.name, no: e.empNo, dept: e.dept, need: rs.some(r => r.special) ? '특별' : 'MSDS', kind: '신규입사', date: normDate_(e.joinDate),
            done: true, status: '이수', lastEdu: rs.map(r => r.ds).sort().pop(), resigned: true });
    });
    moves.forEach(m => {
      if (!inR(m.date, a, b)) return;
      const k = pkey_(m.no, m.name), p = pBy[k];
      if (!p || p.status === '제외' || !sameDept_(p.dept, deptAlias_(m.to))) return;
      if (mvc[k + '|' + normDept_(p.dept) + '|' + m.date]) return;   // 기존 교육으로 충분 — 교육 대상 아님
      if (p.moveOk && p.moveOk.auto && p.moveOk.date === m.date) return;   // v21.29 기존 기록이 새 부서 물질 포함 — 교육 대상 아님
      const fresh = recsOf(k).filter(r => !r.bulk && baseDept_(r.dept) === baseDept_(p.dept) && r.ds >= m.date).map(r => r.ds).sort();
      add({ key: k, name: p.name, no: p.no, dept: p.dept, need: p.need, kind: '부서이동', date: m.date, from: m.from,
            done: fresh.length > 0, status: fresh.length ? '이수' : '미이수', lastEdu: fresh[0] || '' });
    });
    // v21.63 이 기간에 교육했는데 대상에 없는 사람 중 부서이동(기록) · 부서이동 추정(입사 30일 넘음 · 이동 기록 없음)은 그 부서의 부서이동 대상 · 이수로 셈
    //  (예: 공급실 교육 실시 1명인데 대상 0 · 이수 0으로 보이던 문제)
    recs.filter(r => inR(r.ds, a, b)).forEach(r => {
      const k = pkey_(r.no, r.name); if (out[k]) return;
      const kd = kindOf(r), j = joinOf(r);
      if (kd === '신규입사' && inR(j, a, b)) {   // v21.64 기간 안 입사 · 교육했는데 교육 현황 대상에 없던 사람(취급 없음 등)도 신규입사 대상 · 이수
        add({ key: k, name: r.name, no: r.no, dept: deptAlias_(r.dept), need: r.special ? '특별' : 'MSDS', kind: '신규입사', date: j, done: true, status: '이수', lastEdu: String(r.ds || '').slice(0, 10) });
        return;
      }
      if (kd !== '부서이동' && kd !== '부서이동 추정') return;
      add({ key: k, name: r.name, no: r.no, dept: deptAlias_(r.dept), need: r.special ? '특별' : 'MSDS', kind: '부서이동', est: kd === '부서이동 추정',
            date: String(r.ds || '').slice(0, 10), done: true, status: '이수', lastEdu: String(r.ds || '').slice(0, 10) });
    });
    return list;
  };
  const conductedOf = (a, b) => recs.filter(r => inR(r.ds, a, b));
  const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 : null;
  const persons = rs => Object.keys(rs.reduce((o, r) => { o[pkey_(r.no, r.name)] = 1; return o; }, {})).length;

  const targets = targetsOf(from, to), conducted = conductedOf(from, to);
  const typeStat = need => {
    const t = targets.filter(x => x.need === need), c = conducted.filter(r => (need === '특별') === !!r.special);
    return { target: t.length, done: t.filter(x => x.done).length, rate: pct(t.filter(x => x.done).length, t.length), rows: c.length, persons: persons(c) };
  };
  const roster = conducted.map(r => ({ type: r.special ? '특별안전보건교육' : 'MSDS교육', special: r.special, moved: movedIn(r), kind: kindOf(r), dept: deptAlias_(r.dept), name: r.name, no: r.no,
             join: joinOf(r), ds: r.ds, de: r.de, hrs: r.hrs, chem: r.chem, manual: r.manual }))
    .sort((a, b) => (a.special - b.special) || String(a.ds).localeCompare(String(b.ds)) || String(a.dept).localeCompare(String(b.dept), 'ko') || String(a.name).localeCompare(String(b.name), 'ko'));
  const missing = targets.filter(x => !x.done).map(x => ({ name: x.name, no: x.no, dept: x.dept, need: x.need, kind: x.kind, date: x.date, status: x.status, deadline: x.deadline || '', from: x.from || '' }));

  let ppe = [];
  const ppeSh = SS.getSheetByName('보호구이력대장');
  if (ppeSh && ppeSh.getLastRow() >= 2) {
    const v = ppeSh.getDataRange().getDisplayValues(), h = v[0].map(x => String(x).trim()), c = k => h.indexOf(k);
    ppe = v.slice(1).filter(r => inR(r[c('지급일')], from, to) && String(r[c('이름')] || '').trim())
      .map(r => ({ date: r[c('지급일')], dept: deptAlias_(r[c('부서')]), name: r[c('이름')], items: r[c('지급물품')], sig: c('서명여부') >= 0 ? r[c('서명여부')] : '' }))
      .sort((a, b) => String(a.date).localeCompare(String(b.date)));
  }
  let chem = [];
  try {
    const dec = clLedgerDecisions_();
    clLedgerReports_().filter(r => inR(r.submitted, from, to)).forEach(r => {
      const d = dec[r.recordId];
      clLedgerSides_(r).forEach(x => chem.push({ date: String(r.submitted || '').slice(0, 10), docNo: r.docNo || '', kind: x.side === 'new' ? '신규사용' : '사용중단',
        dept: deptAlias_(x.dept), name: x.name, useDate: x.date, status: d ? (d['처리'] === '승인' ? '대장 반영' : d['처리']) : '검토 대기' }));
    });
  } catch (_) {}
  chem.sort((a, b) => String(a.date).localeCompare(String(b.date)));

  // 그래프 · 표: 기간 안 달마다 (달의 앞뒤는 기간으로 자름) · 분기 · 기간 누계 · 부서별
  const fy = +from.slice(0, 4), fm = +from.slice(5, 7), ty = +to.slice(0, 4), tm = +to.slice(5, 7);
  const multiYear = fy !== ty;
  const months = [];
  for (let y = fy, m = fm; y < ty || (y === ty && m <= tm); m === 12 ? (y++, m = 1) : m++) {
    const ms = y + '-' + ('0' + m).slice(-2) + '-01', me = y + '-' + ('0' + m).slice(-2) + '-' + ('0' + new Date(Date.UTC(y, m, 0)).getUTCDate()).slice(-2);
    months.push({ y: y, m: m, a: ms < from ? from : ms, b: me > to ? to : me, label: multiYear ? String(y).slice(2) + '.' + m + '월' : m + '월' });
  }
  const deptAgg = {};
  const dAdd = (dept, i, k) => { const d = deptAgg[dept] = deptAgg[dept] || { dept: dept, target: Array(months.length).fill(0), done: Array(months.length).fill(0), conducted: Array(months.length).fill(0) }; d[k][i]++; };
  // v21.64 달별 숫자는 기간 전체 숫자를 나눈 것: 대상자는 대상이 된 날(입사일 · 이동일 · 추정은 교육일)의 달에 한 번,
  //  실시 인원은 그 사람이 기간 안 처음 교육받은 달에 한 번 → 달 합계 = 분기 합계 = 기간 합계 (두 달에 걸쳐 두 번 세던 문제)
  const mIdx = d => months.findIndex(mo => inR(d, mo.a, mo.b));
  const firstBy = (rs, kf) => { const o = {}; rs.forEach(r => { const k = kf(r); if (!o[k] || String(r.ds) < String(o[k].ds)) o[k] = r; }); return Object.keys(o).map(k => o[k]); };
  const pk = r => pkey_(r.no, r.name);
  months.forEach(mo => Object.assign(mo, { target: 0, done: 0, conducted: 0, rows: 0, special: 0, msds: 0 }));
  targets.forEach(x => { const i = mIdx(x.date); if (i < 0) return; months[i].target++; dAdd(x.dept, i, 'target'); if (x.done) { months[i].done++; dAdd(x.dept, i, 'done'); } });
  conducted.forEach(r => { const i = mIdx(r.ds); if (i >= 0) months[i].rows++; });
  firstBy(conducted, pk).forEach(r => { const i = mIdx(r.ds); if (i >= 0) months[i].conducted++; });
  firstBy(conducted.filter(r => r.special), pk).forEach(r => { const i = mIdx(r.ds); if (i >= 0) months[i].special++; });
  firstBy(conducted.filter(r => !r.special), pk).forEach(r => { const i = mIdx(r.ds); if (i >= 0) months[i].msds++; });
  firstBy(conducted, r => pk(r) + '|' + deptAlias_(r.dept)).forEach(r => { const i = mIdx(r.ds); if (i >= 0) dAdd(deptAlias_(r.dept), i, 'conducted'); });
  months.forEach(mo => { mo.rate = pct(mo.done, mo.target); delete mo.a; delete mo.b; });
  const sum = (arr, k) => arr.reduce((a, x) => a + (x[k] || 0), 0);
  const qMap = {}, quarters = [];
  months.forEach((mo, i) => {
    const key = mo.y + '-' + Math.ceil(mo.m / 3);
    if (!qMap[key]) { qMap[key] = { y: mo.y, q: Math.ceil(mo.m / 3), label: (multiYear ? String(mo.y).slice(2) + '년 ' : '') + Math.ceil(mo.m / 3) + '분기', idx: [] }; quarters.push(qMap[key]); }
    qMap[key].idx.push(i);
  });
  quarters.forEach(q => {
    const ms = q.idx.map(i => months[i]);
    Object.assign(q, { target: sum(ms, 'target'), done: sum(ms, 'done'), conducted: sum(ms, 'conducted'), rate: pct(sum(ms, 'done'), sum(ms, 'target')) });
  });
  const total = { target: targets.length, done: targets.filter(x => x.done).length, conducted: persons(conducted), rows: conducted.length, rate: pct(targets.filter(x => x.done).length, targets.length) };
  const depts = Object.keys(deptAgg).map(k => deptAgg[k]).sort((a, b) => a.dept.localeCompare(b.dept, 'ko'));
  const oneMonth = months.length === 1 && from.slice(8) === '01' && to === from.slice(0, 8) + ('0' + new Date(Date.UTC(fy, fm, 0)).getUTCDate()).slice(-2);
  const label = oneMonth ? fy + '년 ' + fm + '월' : from.replace(/-/g, '.') + ' ~ ' + to.replace(/-/g, '.');
  const tag = oneMonth ? from.slice(0, 7) : from + '~' + to;

  const out = {
    success: true, from: from, to: to, label: label, tag: tag, oneMonth: oneMonth, year: fy, month: fm, ym: tag, made: todayKst_(),
    summary: { target: targets.length, newHire: targets.filter(x => x.kind === '신규입사').length, moved: targets.filter(x => x.kind === '부서이동').length, movedEst: targets.filter(x => x.est).length,
               done: total.done, rate: total.rate, conducted: total.conducted, rows: total.rows,
               byKind: ['신규입사', '부서이동', '부서이동 추정', '확인 필요'].reduce((o, k) => { o[k] = Object.keys(roster.filter(x => x.kind === k).reduce((a, x) => { a[pkey_(x.no, x.name)] = 1; return a; }, {})).length; return o; }, {}) },
    excluded: recsAll.filter(r => orphan.has(r.row) && inR(r.ds, from, to)).map(r => ({ name: r.name, dept: deptAlias_(r.dept), ds: r.ds, type: r.special ? '특별안전보건교육' : 'MSDS교육' })),
    byType: { '특별': typeStat('특별'), 'MSDS': typeStat('MSDS') },
    targets: targets.map(x => ({ name: x.name, dept: x.dept, need: x.need, kind: x.kind, est: !!x.est, date: x.date, done: x.done })),
    roster: roster, missing: missing, ppe: ppe, chem: chem,
    deptNow: (st.depts || []).map(d => ({ dept: d.dept, total: d.total || 0, done: d.done || 0, rate: pct(d.done || 0, d.total || 0) })),   // v21.31 부서 전체 이수율 (지금 직원 기준)
    series: { months: months, quarters: quarters.map(q => { const c = Object.assign({}, q); delete c.idx; return c; }), year: total, total: total, depts: depts }
  };
  // 한 달 보고서는 결재 문서의 [참고] 그래프를 그 해 1월 ~ 그 달 추이로 (화면은 고른 기간 그대로)
  if (oneMonth && !req._inner && fm > 1) {
    try { const y2 = monthlyReport_({ from: fy + '-01-01', to: to, _inner: true }); if (y2.success) out.ytd = { label: fy + '년 1월 ~ ' + fm + '월', series: y2.series }; } catch (_) {}
  }
  if (req.xlsx) {
    try { Object.assign(out, monthlyXlsx_(out)); } catch (e) { out.xlsxError = String(e.message || e); }
  }
  return out;
}
// v21.62 지운 교육 기록: 관리자가 지운 기록(묘비)인데 교육이력대장에 줄이 남았고, 남은 기록 파일에는 그 사람 · 날짜 · 종류 기록이 없는 줄 (수기 등록은 제외)
function eduOrphans_(recs) {
  const out = new Set();
  try {
    const tomb = deletedIds_('edu'); if (!tomb.size) return out;
    const nm = v => String(v || '').replace(/\s+/g, ''), dy = v => String(v || '').slice(0, 10), sp = t => /특별/.test(String(t || '')) ? 'S' : 'M';
    const dead = new Set(); tomb.forEach(id => { const a = String(id).split('|'); if (a.length >= 6) dead.add(nm(a[1]) + '|' + dy(a[5]) + '|' + sp(a[4])); });
    const live = new Set(recJson_('records/edu_records.json').filter(r => !tomb.has(r.recordId)).map(r => nm(r.name) + '|' + dy(r.dateStart || r.date) + '|' + sp(r.type)));
    recs.forEach(r => { if (r.manual) return; const k = nm(r.name) + '|' + dy(r.ds) + '|' + (r.special ? 'S' : 'M'); if (dead.has(k) && !live.has(k)) out.add(r.row); });
  } catch (_) {}
  return out;
}
function monthlyXlsx_(r) {
  const name = '유해화학물질_교육결과_보고_' + r.tag.replace('~', '_');
  const ss = SpreadsheetApp.create(name);
  const first = ss.getSheets()[0], used = {};
  const put = (title, rows) => {
    const sh = ss.insertSheet(xlsxSheetName_(title, used));
    if (rows.length && rows[0].length) sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows.map(x => x.map(v => v == null ? '' : v)));
    try { sh.setFrozenRows(1); sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#E2F0D5'); } catch (_) {}
  };
  const P = v => v == null ? '-' : v + '%';
  const S = r.summary, T = r.byType;
  put('요약', [['항목', '값'], ['보고 기간', r.from + ' ~ ' + r.to], ['교육 대상자', S.target + '명 (신규입사 ' + S.newHire + ' · 부서이동 ' + S.moved + ')'],
    ['이수', S.done + '명'], ['이수율', P(S.rate)], ['교육 실시 (실인원)', S.conducted + '명'],
    ['특별안전보건교육 대상 · 이수 · 이수율', T['특별'].target + ' · ' + T['특별'].done + ' · ' + P(T['특별'].rate)], ['MSDS 교육 대상 · 이수 · 이수율', T['MSDS'].target + ' · ' + T['MSDS'].done + ' · ' + P(T['MSDS'].rate)],
    ['보호구 지급', r.ppe.length + '건'], ['화학물질 보고서', r.chem.length + '건'], ['작성일', r.made]]);
  put('교육자 명단', [['번호', '교육구분', '교육부서', '성명', '사번', '입사일', '교육일', '교육시간', '취급물질']].concat(r.roster.map((x, i) =>
    [i + 1, x.type + (x.moved ? '(부서이동)' : ''), x.dept, x.name, "'" + (x.no || ''), x.join, x.ds + (x.de && x.de !== x.ds ? '~' + x.de : ''), x.hrs ? x.hrs + '시간' : '', x.chem])));
  put('미이수자', [['성명', '부서', '교육', '구분', '입사 · 이동일', '기한', '상태']].concat(r.missing.map(x => [x.name, x.dept, x.need === '특별' ? '특별안전보건' : 'MSDS', x.kind, x.date, x.deadline, x.status])));
  put('월별 현황', [['구분', '교육 대상자', '이수', '이수율', '교육 실시 (실인원)', '특별', 'MSDS']].concat(r.series.months.map(m => [m.label, m.target, m.done, P(m.rate), m.conducted, m.special, m.msds]))
    .concat(r.series.quarters.map(q => [q.label, q.target, q.done, P(q.rate), q.conducted, '', ''])).concat([['기간 누계', r.series.total.target, r.series.total.done, P(r.series.total.rate), r.series.total.conducted, '', '']]));
  const mh = r.series.months.map(m => m.label);
  put('부서별 교육 실시', [['부서'].concat(mh, ['누계'])].concat(r.series.depts.map(d => [d.dept].concat(d.conducted, [d.conducted.reduce((a, b) => a + b, 0)]))));
  put('부서별 대상 · 이수', [['부서'].concat(mh.map(x => x + ' 대상'), mh.map(x => x + ' 이수'))].concat(r.series.depts.map(d => [d.dept].concat(d.target, d.done))));
  put('보호구 지급', [['지급일', '부서', '이름', '지급물품', '서명']].concat(r.ppe.map(x => [x.date, x.dept, x.name, x.items, x.sig])));
  put('화학물질 보고서', [['제출일', '문서번호', '구분', '부서', '물질명', '사용 · 중단일', '처리']].concat(r.chem.map(x => [x.date, x.docNo, x.kind, x.dept, x.name, x.useDate, x.status])));
  try { ss.deleteSheet(first); } catch (_) {}
  SpreadsheetApp.flush();
  try {
    const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('엑셀 변환 실패 (HTTP ' + res.getResponseCode() + ')');
    migGuard_();
    const dir = backupSub_(backupSub_(backupRoot_(), '월 보고서'), String(r.year));
    const blob = res.getBlob().setName(name + '.xlsx');
    const it = dir.getFilesByName(blob.getName()); while (it.hasNext()) it.next().setTrashed(true);
    const f = dir.createFile(blob);
    return { xlsxUrl: f.getUrl(), folderUrl: dir.getUrl() };
  } finally {
    try { DriveApp.getFileById(ss.getId()).setTrashed(true); } catch (_) {}
  }
}

function eduExclude_(req, s) {
  const name = String(req.name || '').trim(), dept = String(req.dept || '').trim(), no = String(req.no || '').trim();
  if (!name || !dept) return { success: false, error: '직원을 고르세요' };
  if (s.role === 'dept' && !sameDept_(dept, s.dept)) return { success: false, status: 403, error: '다른 부서 직원입니다' };
  const emp0 = (readEmployees_() || []).map(e => Object.assign({}, e, { dept: deptAlias_(e.dept) }));
  const emp = findEmpByName_(emp0, name, e => sameDept_(e.dept, dept) && (!no || !e.empNo || e.empNo === no));
  if (!emp) return { success: false, error: '직원목록에서 찾지 못했습니다' };
  const sh = eduSheet_(EXCL_SHEET, EXCL_HEADER);
  const today = todayKst_();
  const by = s.role === 'admin' ? '보건관리자' : (deptHead_(s.dept) || s.dept + ' 부서장');
  const route = s.role === 'admin' ? '관리자' : (req.fromMail ? '부서장(메일)' : '부서장(프로그램)');
  const key = eduKey_(emp.empNo, emp.name, emp.dept), nkey = 'nm:' + emp.name + '|' + normDept_(emp.dept);
  const close = o => { if (o && o.row) sh.getRange(o.row, 8).setValue(today + ' ' + by); return !!(o && o.row); };
  // v21.106 업무 변경 뒤 취급 업무 복귀 (복귀일부터 다시 대상 · 새 교육 필요)
  if (req.back) {
    const back = realYmd_(req.back);
    if (!back) return { success: false, error: '복귀일을 확인하세요' };
    const o = exclMap_()[key] || exclMap_()[nkey];
    if (!o || !o.row || !o.job) return { success: false, error: '이 직원의 업무 변경 기록이 없습니다' };
    if (o.from && back < o.from) return { success: false, error: '복귀일이 업무 변경 적용일(' + o.from + ')보다 빠릅니다' };
    sh.getRange(o.row, 8).setValue(back + ' 복귀 · ' + by + ' ' + today);
    if (o.mode !== 'msds') nhSyncHandling_(emp, null, by);
    return { success: true, back: back };
  }
  if (req.job) {   // v21.106 업무 변경: 적용일부터 제외 또는 특별교육 → MSDS 교육 (이전 교육 기록은 보존)
    const from = req.from ? realYmd_(req.from) : today;
    if (!from) return { success: false, error: '적용일을 확인하세요' };
    const why = String(req.reason || '').trim();
    if (!why) return { success: false, error: '업무 변경 내용을 적어 주세요 (예: 검체 처리 → 접수 · 행정 업무)' };
    const msds = req.mode === 'msds';
    exclHead_(sh);
    close(exclMap_()[key] || exclMap_()[nkey]);
    close(inclMap_()[key] || inclMap_()[nkey]);
    sh.appendRow([emp.empNo || '', emp.name, emp.dept, why, by, today, '업무 변경(' + route + ')', '', from, msds ? 'MSDS 교육으로 변경' : '제외'].map(safeCell_));
    if (!msds && from <= today) nhSyncHandling_(emp, false, by);
    return { success: true, job: true, from: from, mode: msds ? 'msds' : 'exclude' };
  }
  if (req.undo) {   // 제외 해제 또는 개별 포함 해제 (그 사람의 열린 줄)
    const a = close(exclMap_()[key] || exclMap_()[nkey]), b = close(inclMap_()[key] || inclMap_()[nkey]);
    if (!a && !b) return { success: false, error: '이 직원의 개별 제외 · 포함 기록이 없습니다. 규칙이나 신규입사 회신으로 제외된 사람은 [대상으로 포함]을 누르세요.' };
    nhSyncHandling_(emp, null, by);
    return { success: true, undone: true };
  }
  const reason = String(req.reason || '').trim();
  if (req.include) {   // 규칙 · 신규입사 회신 제외보다 우선
    close(exclMap_()[key] || exclMap_()[nkey]);
    close(inclMap_()[key] || inclMap_()[nkey]);
    sh.appendRow([emp.empNo || '', emp.name, emp.dept, reason || '개별 확인: 취급함', by, today, '대상 포함(' + route + ')', ''].map(safeCell_));
    nhSyncHandling_(emp, true, by);
    return { success: true, included: true };
  }
  if (!reason) return { success: false, error: '제외 사유를 적어 주세요 (예: 행정 업무만 · 물질 취급 안 함)' };
  close(inclMap_()[key] || inclMap_()[nkey]);
  sh.appendRow([emp.empNo || '', emp.name, emp.dept, reason, by, today, route, ''].map(safeCell_));
  nhSyncHandling_(emp, false, by);
  return { success: true };
}

/* v21.107 한 직원의 교육 대상 변경 이력 (교육제외 시트: 제외 · 포함 · 업무 변경 · 복귀 · 해제) — 줄을 지우지 않으므로 전부 보임
   사번이 둘 다 있으면 사번으로, 아니면 이름 + 부서로 맞춤 · 부서장은 자기 부서만 */
function eduHistory_(req, s) {
  const name = String(req.name || '').trim(), dept = String(req.dept || '').trim(), no = String(req.no || '').trim();
  if (!name || !dept) return { success: false, error: '직원을 고르세요' };
  if (s.role === 'dept' && !sameDept_(dept, s.dept)) return { success: false, status: 403, error: '다른 부서 직원입니다' };
  const vno = v => /^\d{6,}$/.test(String(v || '').trim());
  const rows = [];
  const sh = SS.getSheetByName(EXCL_SHEET);
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, EXCL_HEADER.length).getDisplayValues().forEach(r => {
      const rno = String(r[0]).trim();
      const same = vno(no) && vno(rno) ? rno === no : (String(r[1]).trim() === name && sameDept_(deptAlias_(String(r[2]).trim()), dept));
      if (!same) return;
      const route = String(r[6] || ''), end = String(r[7] || '').trim(), bk = end.match(/^(\d{4}-\d{2}-\d{2}) 복귀/);
      const kind = /^업무 변경/.test(route) ? (/MSDS/i.test(String(r[9])) ? '업무 변경 · 특별 → MSDS' : '업무 변경 · 제외') : (/^대상 포함/.test(route) ? '대상 포함' : '제외');
      rows.push({ date: String(r[5] || '').slice(0, 10), kind: kind, reason: r[3], by: r[4], route: route, from: ymdOnly_(r[8]) || '',
                  back: bk ? bk[1] : '', closed: bk ? '' : end, open: !end || !!(bk && bk[1] > todayKst_()) });
    });
  }
  rows.sort((a, b) => String(b.date).localeCompare(String(a.date)));
  return { success: true, rows: rows };
}

// v20.3 교육 현황에서 제외 · 포함하면 신규입사 알림 상태도 같이 (부서 확인 창 · 재알림 · 대시보드가 같은 값을 봄)
//   handles: true(취급) · false(미취급) · null(해제 → 관리자 결정으로 바꾼 줄만 회신대기로 되돌림)
function nhSyncHandling_(emp, handles, by) {
  if (!SS.getSheetByName(NH_SHEET)) return;
  nhRows_().forEach(o => {
    const same = (/^\d{6,}$/.test(String(o['사번'] || '')) && o['사번'] === emp.empNo) || (o['이름'] === emp.name && sameDept_(deptAlias_(o['부서']), emp.dept));
    if (!same || o['상태'] === NH_DELETED) return;
    if (handles === null) {
      if (!/^교육 현황에서/.test(o['회신메모'] || '')) return;
      o['취급여부'] = ''; o['회신일시'] = ''; o['회신메모'] = '';
      o['상태'] = o['부서장이메일'] ? '회신대기' : '이메일없음';
    } else {
      o['회신일시'] = nowKst_();
      o['취급여부'] = handles ? '예' : '아니오';
      o['회신메모'] = '교육 현황에서 ' + (handles ? '대상 포함' : '제외') + ' (' + by + ')';
      o['상태'] = handles ? (o['교육일지제출일'] ? '취급-교육완료' : '취급-교육대기') : '미취급';
    }
    nhWrite_(o);
  });
}

/* v20.3 수기(종이) 교육일지 → 교육이력대장에 이수 등록 (관리자)
   rows: [{ no, name, dept, type, ds, de, hours, chem, note }] · dry: 미리보기(직원 찾기 · 중복 확인만) */
function eduManual_(req) {
  const today = todayKst_();
  const emps = (readEmployees_() || []).filter(e => !isResigned_(e) && e.name).map(e => Object.assign({}, e, { dept: deptAlias_(e.dept) }));
  const valid = no => /^\d{6,}$/.test(String(no || '').trim());
  const ymd = v => {
    const m = String(v || '').trim().match(/^(\d{4})[.\-\/년\s]*(\d{1,2})[.\-\/월\s]*(\d{1,2})/);
    return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
  };
  const recs = ledgerRows_();
  const own = ledgerOwners_(recs, emps);
  const map = handlingDepts_(), units = unitMap_();
  const out = (req.rows || []).slice(0, 2000).map((x, i) => {
    const name = String(x.name || '').trim(), dept = String(x.dept || '').trim(), no = String(x.no || '').trim();
    const r = { i: i, name: name, dept: dept, no: no };
    if (!name) return Object.assign(r, { ok: false, reason: '이름 없음' });
    let cand = valid(no) ? emps.filter(e => e.empNo === no && e.name === name) : [];
    if (!cand.length && dept) cand = emps.filter(e => e.name === name && baseDept_(e.dept) === baseDept_(dept));
    if (!cand.length && !dept) cand = emps.filter(e => e.name === name);
    // v21.100 구분 글자 없이 적은 이름 (박서영 → 박서영A)
    const bn = baseName_(name);
    if (!cand.length && valid(no)) cand = emps.filter(e => e.empNo === no && baseName_(e.name) === bn);
    if (!cand.length && dept) cand = emps.filter(e => baseName_(e.name) === bn && baseDept_(e.dept) === baseDept_(dept));
    if (!cand.length && !dept) cand = emps.filter(e => baseName_(e.name) === bn);
    if (cand.length !== 1) return Object.assign(r, { ok: false, reason: cand.length ? '동명이인 ' + cand.length + '명 — 사번 · 부서를 적으세요' : '재직 직원에서 못 찾음' });
    const e = cand[0];
    const type = /특별/.test(x.type) ? '특별안전보건교육' : 'MSDS교육';
    const ds = ymd(x.ds), de = ymd(x.de) || ds;
    if (!ds) return Object.assign(r, { ok: false, reason: '교육일 형식 (예: 2025-03-04)' });
    if (ds > today) return Object.assign(r, { ok: false, reason: '교육일이 오늘 이후' });
    // 일괄 처리: 기준일이 입사 전이면 입사일로 (입사 전 교육은 말이 안 됨)
    let ds2 = ds;
    if (req.clampJoin && /^\d{4}-\d{2}-\d{2}$/.test(e.joinDate || '') && e.joinDate > ds) ds2 = e.joinDate > today ? today : e.joinDate;
    const hours = Number(String(x.hours || '').replace(/[^\d.]/g, '')) || (type === 'MSDS교육' ? 1 : 0);
    if (!hours) return Object.assign(r, { ok: false, reason: '특별교육은 교육 시간을 적으세요' });
    const dup = (own.get(e) || []).some(q => q.special === (type !== 'MSDS교육') && q.ds === ds2);
    const un = unitOf_(units, e);
    const chem = String(x.chem || '').trim() || ((un && chemsForDept_(map, un.unit)) || chemsForDept_(map, e.dept) || []).join(', ');
    return Object.assign(r, { ok: !dup, dup: dup, reason: dup ? '같은 날 같은 교육이 이미 있음' : '', emp: { no: e.empNo, name: e.name, dept: e.dept, joinDate: e.joinDate },
      type: type, ds: ds2, de: (de < ds2 || ds2 !== ds) ? ds2 : de, hours: hours, chem: chem, note: String(x.note || '').trim() });
  });
  const okRows = out.filter(r => r.ok);
  if (req.dry || !okRows.length) return { success: true, dry: !!req.dry, rows: out, added: 0 };
  const sh = SS.getSheetByName('교육이력대장');
  if (!sh) return { success: false, error: '교육이력대장 시트가 없습니다' };
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => String(h).trim());
  const c = k => head.indexOf(k);
  let seq = 0;
  if (sh.getLastRow() >= 2 && c('순번') >= 0) sh.getRange(2, c('순번') + 1, sh.getLastRow() - 1, 1).getValues().forEach(v => { seq = Math.max(seq, Number(v[0]) || 0); });
  const now = new Date().toISOString();
  const lines = okRows.map(r => {
    const a = new Array(head.length).fill('');
    const set = (k, v) => { if (c(k) >= 0) a[c(k)] = v; };
    const days = Math.round((new Date(r.de) - new Date(r.ds)) / 864e5) + 1;
    set('순번', ++seq); set('제출일시', now + ' 수기'); set('교육구분', r.type); set('교육부서', r.emp.dept); set('취급물질', r.chem);
    set('교육시작일', r.ds); set('교육종료일', r.de); set('교육일수', String(days)); set('총교육시간', r.hours + '시간');
    set('사번', r.emp.no); set('성명', r.emp.name); set('입사일', r.emp.joinDate); set('서명여부', '수기(종이) 일지' + (r.note ? ' · ' + r.note : ''));
    return a.map(v => typeof v === 'string' ? safeCell_(v) : v);
  });
  const start = sh.getLastRow() + 1;
  // 날짜 · 사번 칸이 숫자/날짜로 바뀌지 않게 먼저 글자 형식
  ['교육시작일', '교육종료일', '사번', '입사일'].forEach(k => { if (c(k) >= 0) sh.getRange(start, c(k) + 1, lines.length, 1).setNumberFormat('@'); });
  sh.getRange(start, 1, lines.length, head.length).setValues(lines);
  const byDept = {};
  okRows.forEach(r => { (byDept[r.emp.dept] = byDept[r.emp.dept] || []).push(r.emp.name); });
  Object.keys(byDept).forEach(d => { try { nhMarkEducated_(d, byDept[d]); } catch (_) {} });
  eduCacheClear_();
  return { success: true, rows: out, added: lines.length };
}

function eduAskMail_(req) {
  const st = eduStatus_({ role: 'admin' });
  const cfg = sysCfg_();
  const emails = deptEmails_();
  try {   // '부서장' 시트의 이메일도 사용
    const hs = SS.getSheetByName('부서장');
    if (hs && hs.getLastRow() >= 2) {
      const h = hs.getRange(1, 1, 1, hs.getLastColumn()).getValues()[0].map(x => String(x).trim());
      const ei = h.indexOf('이메일');
      if (ei >= 0) hs.getRange(2, 1, hs.getLastRow() - 1, hs.getLastColumn()).getDisplayValues().forEach(r => { if (String(r[ei]).trim()) emails[String(r[0]).trim()] = String(r[ei]).trim(); });
    }
  } catch (_) {}
  const esc = v => String(v || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const want = (req.depts || []).map(String);
  let sent = 0;
  const noMail = [];
  st.depts.forEach(d => {
    if (want.length && want.indexOf(d.dept) < 0) return;
    const todo = st.people.filter(p => p.dept === d.dept && p.status !== '제외' && (p.status !== '이수' || p.newChemPending));
    if (!todo.length) return;
    const to = Object.keys(emails).filter(k => sameDept_(k, d.dept)).map(k => emails[k]).find(Boolean);
    if (!to) { noMail.push(d.dept); return; }
    const link = cfg.appUrl ? cfg.appUrl + (cfg.appUrl.indexOf('?') >= 0 ? '&' : '?') + 'dv=edu' : '';
    const rows = todo.map(p => '<tr><td>' + esc(p.name) + '</td><td>' + esc(p.need === '특별' ? '특별안전보건교육' : 'MSDS 교육') + '</td><td>' +
      esc(p.status === '진행중' ? '진행중 (남은 ' + p.remain + '시간, 기한 ' + p.deadline + ')' : (p.status === '이수' ? '새 물질 교육 필요' : '미이수' + (p.deadline ? ' (기한 ' + p.deadline + ')' : ''))) + '</td></tr>').join('');
    const html = '<div style="font-family:sans-serif;font-size:14px;line-height:1.6"><p>' + esc(d.dept) + ' 부서장님, 유해화학물질 교육 대상자 확인을 부탁드립니다.</p>' +
      '<table style="border-collapse:collapse" cellpadding="6" border="1"><tr><th>이름</th><th>교육</th><th>상태</th></tr>' + rows + '</table>' +
      '<p>위 직원 중 <b>화학물질을 취급하지 않는 직원</b>은 앱에서 [제외]로 확인해 주세요. 확인하지 않으면 교육 대상으로 봅니다.</p>' +
      (link ? '<p><a href="' + esc(link) + '" style="display:inline-block;background:#2D581B;color:#fff;padding:10px 18px;border-radius:6px;text-decoration:none">확인하기</a></p>' : '') +
      '<p style="color:#64748b;font-size:12px">부민병원 보건관리실</p></div>';
    const opts = { to: to, subject: '[보건관리] 화학물질 교육 대상자 확인 요청 - ' + d.dept, htmlBody: html, name: '부민병원 보건관리' };
    if (cfg.adminEmail) opts.replyTo = cfg.adminEmail;
    MailApp.sendEmail(opts);
    sent++;
  });
  return { success: true, sent: sent, noMail: noMail };
}

function eduCacheKey_(s) { return 'edu:' + (s.role === 'admin' ? 'admin' : sha256Hex_(normDept_(s.dept)).slice(0, 16)); }
function eduCacheClear_() { try { CacheService.getScriptCache().put('edu:ver', String(Date.now()), 21600); } catch (_) {} }
/* v21.26 대시보드 · 신규입사 알림이 느리던 원인 ①: 직원 550여 명이면 결과가 약 200KB라
   예전 캐시(한 칸 95KB 까지)에 들어가지 못해 요청마다 직원목록 · 교육이력대장 · 물질 시트를 처음부터 다시 계산했음
   → 90KB씩 나눠 5분 저장. 교육 기록 · 제외 · 근무지 · 부서이동 확인 · 직원 동기화 때는 eduCacheClear_로 바로 새로 계산 */
const EDU_CACHE_SEC = 300;
function eduStatusCached_(s, peek) {   // peek: 캐시에 있을 때만 (없으면 null · 새로 계산 안 함)
  const c = CacheService.getScriptCache();
  const ver = c.get('edu:ver') || '0';
  const k = eduCacheKey_(s) + ':' + ver;
  try {
    const n = parseInt(c.get(k + ':n') || '0', 10);
    if (n) {
      const parts = c.getAll(Array.from({ length: n }, (_, i) => k + ':' + i));
      let t = '';
      for (let i = 0; i < n; i++) { const x = parts[k + ':' + i]; if (x == null) { t = ''; break; } t += x; }
      if (t) return JSON.parse(t);
    }
  } catch (_) {}
  if (peek) return null;
  const r = eduStatus_(s);
  try {
    const txt = JSON.stringify(r), size = 90000, n = Math.ceil(txt.length / size);
    if (n <= 40) {
      const put = {};
      for (let i = 0; i < n; i++) put[k + ':' + i] = txt.substr(i * size, size);
      c.putAll(put, EDU_CACHE_SEC);
      c.put(k + ':n', String(n), EDU_CACHE_SEC);
    }
  } catch (_) {}
  return r;
}
function eduOp_(req, s) {
  // v21.104 fresh(관리자 [시트 다시 읽기]): 저장해 둔 계산(5분)을 비우고 시트를 바로 다시 읽음 — 시트를 직접 고친 뒤 바로 보이게
  if (req.op === 'edu.status') { const d = requireLogin_(s); if (d) return d; if (req.fresh && s.role === 'admin') { eduCacheClear_(); DEPT_ALIAS_CACHE = null; } return req.fresh ? eduStatus_(s) : eduStatusCached_(s); }
  if (req.op === 'edu.history') { const d = requireLogin_(s); if (d) return d; return eduHistory_(req, s); }
  if (req.op === 'edu.exclude') { const d = requireLogin_(s); if (d) return d; const r = eduExclude_(req, s); if (r.success) eduCacheClear_(); return r; }
  if (req.op === 'edu.moveOk') { const d = requireLogin_(s); if (d) return d; const r = eduMoveOk_(req, s); if (r.success) eduCacheClear_(); return r; }
  const deny = requireAdmin_(s);
  if (deny) return deny;
  if (req.op === 'edu.askMail') return eduAskMail_(req);
  if (req.op === 'edu.newChemTarget') { const r = newChemTarget_(req); if (r.success) eduCacheClear_(); return r; }
  if (req.op === 'edu.fixNo') { const r = eduFixNo_(req); if (r.success) eduCacheClear_(); return r; }
  if (req.op === 'edu.newChem') {
    if (req.allFrom && !ymdOnly_(req.allFrom)) return { success: false, error: '전체 사용 시작일 형식 (예: 2027-05-01)' };
    if (req.allFrom && !(req.who || []).length) return { success: false, error: '지금 쓰는 직원을 1명 이상 고르세요 (전체가 지금 쓰면 시작일을 비우세요)' };
    const n = newChemAdd_(String(req.chem || '').trim(), req.depts || [], '관리자 등록', String(req.note || ''), req.who || [], req.allFrom || '');
    if (n) eduCacheClear_();
    return n ? { success: true, added: n } : { success: false, error: '물질명과 부서를 확인하세요 (같은 날 같은 등록은 한 번만)' };
  }
  if (req.op === 'edu.dupes') return Object.assign({ success: true }, eduDupes_());
  if (req.op === 'edu.rules') return eduRulesInfo_();
  if (req.op === 'edu.manual') return eduManual_(req);
  if (req.op === 'edu.manualDelete') { const r = eduManualDelete_(req, s); if (r.success && r.deleted) eduCacheClear_(); return r; }
  if (req.op === 'edu.unit') { const r = eduUnit_(req, s); eduCacheClear_(); return r; }
  if (req.op === 'edu.saveRules') {
    const list = (req.rules || []).map(r => [r.use === false || r.use === 'N' ? 'N' : 'Y', String(r.dept || '').trim(), String(r.job || '').trim(),
      String(r.decision) === '제외' ? '제외' : '대상', /특별/.test(r.kind) ? '특별' : (/MSDS/i.test(r.kind) ? 'MSDS' : ''), String(r.chem || '').trim(), String(r.note || '').trim()].map(safeCell_))
      .filter(r => r[1] || r[2]);
    const sh = eduRulesSheet_();
    if (sh.getLastRow() >= 2) sh.deleteRows(2, sh.getLastRow() - 1);
    if (list.length) sh.getRange(2, 1, list.length, RULE_HEADER.length).setValues(list);
    eduCacheClear_();
    return { success: true, saved: list.length };
  }
  if (req.op === 'dept.saveMap') {
    const sh = deptMapSheet_();
    const rows = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues() : [];
    let changed = 0;
    (req.rows || []).forEach(x => {
      const raw = String(x.raw || '').trim(), app = String(x.app || '').trim();
      if (!raw) return;
      const i = rows.findIndex(r => normDept_(r[0]) === normDept_(raw));
      if (i >= 0) { if (rows[i][1] !== app) { sh.getRange(i + 2, 2).setValue(safeCell_(app)); changed++; } }
      else { sh.appendRow([safeCell_(raw), safeCell_(app), '관리자 화면에서 추가']); rows.push([raw, app]); changed++; }
    });
    DEPT_ALIAS_CACHE = null;
    eduCacheClear_();
    return { success: true, changed: changed };
  }
  if (req.op === 'edu.dedupe') {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
    try {
      // 지금 다시 계산한 '지울 줄' 중에서 관리자가 고른 것만 (그 사이 시트가 바뀌어도 안전)
      const allowed = {};
      eduDupes_().groups.forEach(gp => gp.remove.forEach(r => { allowed[r.row] = r.sub + '|' + r.name; }));
      const want = (req.rows || []).filter(x => allowed[x.row] && allowed[x.row] === x.sub + '|' + x.name).map(x => x.row);
      const sh = SS.getSheetByName('교육이력대장');
      const uniq = [...new Set(want)].sort((a, b) => b - a);   // 아래 줄부터 지워야 행 번호가 안 밀림
      uniq.forEach(r => sh.deleteRow(r));
      if (uniq.length) eduCacheClear_();
      return { success: true, deleted: uniq.length, skipped: (req.rows || []).length - uniq.length };
    } finally {
      lock.releaseLock();
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

function chemOp_(req, s) {
  const deny = requireAdmin_(s);
  if (deny) return deny;
  switch (req.op) {
    case 'chem.audit': return chemAudit_();
    case 'chem.seedLaw': return chemSeedLaw_();
    case 'chem.apply': return chemApply_(req);
    case 'chem.lawImport': return chemLawImport_(req);
    case 'chem.specialFix': return chemSpecialFix_(req);     // v21.67 법령대조표 특별관리 바로잡기
    case 'chem.specialCheck': return chemSpecialCheck_(req); // v21.67 chemicals 시트 특별관리 체크 점검
    case 'chem.lawFetch': return chemLawFetch_(req);
    case 'chem.lawCycle': return chemLawCycle_(req);
    case 'law.status': return { success: true, hasOc: !!PROPS.getProperty('LAW_OC'), oc: lawOcMask_() };
    case 'law.setOc': {
      // v20.7: 저장할 때 OC마다 바로 시험해 결과를 보여 줌 · 되는 OC를 앞에 두고 안 되는 것도 지우지 않음 (말없이 바뀌지 않게)
      const list = String(req.oc || '').split(/[,\s]+/).map(x => x.trim()).filter(x => /^[A-Za-z0-9_.@-]{2,60}$/.test(x));
      const tests = list.map(oc => Object.assign({ mask: oc.slice(0, 3) + '*'.repeat(Math.max(1, oc.length - 3)) }, lawTestOc_(oc)));
      const ordered = list.filter((oc, i) => tests[i].ok).concat(list.filter((oc, i) => !tests[i].ok));
      if (ordered.length) PROPS.setProperty('LAW_OC', ordered.join(',')); else PROPS.deleteProperty('LAW_OC');
      return { success: true, hasOc: ordered.length > 0, oc: lawOcMask_(), tests: tests.map(t => ({ oc: t.mask, ok: t.ok, msg: t.msg })) };
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

// ════════════════════════════════════════════════════════════════
// v21.0 AI 위험성평가 (근로자 참여형 수시 위험성평가)
//  근로자: 현장 사진 → AI가 유해·위험요인 파악 · 가능성×중대성 추정 → 근로자가 체감에 맞게 조정 → 감소대책 선택 → 관리자에게 제출
//  관리자: 접수 목록 · 상태(접수/검토중/개선중/개선완료/해당없음) · 담당자 · 완료예정일 · 의견 → 부서 화면에 처리 결과 표시
//  · 절차: 「사업장 위험성평가에 관한 지침」(유해·위험요인 파악 → 위험성 결정 → 감소대책 수립 · 실행), 빈도·강도법(5×4)
//  · 점수 · 등급은 서버가 다시 계산 (AI 계산을 그대로 믿지 않음)
//  · 관련 법령은 국가법령정보 API로 받은 「산업안전보건기준에 관한 규칙」 조문 목록 안에서만 고르게 하고 번호를 대조 (없는 조문은 버림)
//  · AI에는 사진 · 장소 · 작업 설명만 보냄 (이름 · 부서 등 개인정보는 보내지 않음). 사진은 앱에서 줄이며 위치정보(EXIF)가 지워짐
// ════════════════════════════════════════════════════════════════
const RA_SHEET = '위험성평가';
const RA_HEADER = ['평가ID', '제출일시', '부서', '작성자', '장소', '작업·상황', '사진', '분석방식', '위험요인 요약', '최고점수', '최고등급',
                   '즉시조치', '상세(JSON)', '상태', '담당자', '완료예정일', '관리자의견', '처리일시', '처리자', '삭제일시'];
const RA_STATUS = ['접수', '검토중', '개선중', '개선완료', '해당없음'];
const RA_CATS = ['기계적', '전기적', '화학적', '생물학적', '작업특성(근골격계)', '작업환경', '화재·폭발', '심리사회적'];
const RA_FREQ = ['', '거의 없음 (연 1회 미만)', '가끔 (연 수회)', '종종 (월 수회)', '자주 (주 수회)', '매우 자주 (매일)'];
const RA_SEV = ['', '경미 (치료 불필요)', '보통 (치료 필요한 부상 · 질병)', '중대 (휴업이 필요한 부상 · 직업병)', '치명 (사망 · 영구장해)'];
const RA_DAILY_LIMIT = 40;   // 부서별 하루 AI 분석 횟수 (무료 한도 보호)
const RA_ANON_LIMIT = 200;   // v21.8 로그인 없이 쓰는 AI 분석 — 병원 전체 하루 합계
const RA_ANON_SUBMIT = 300;  // v21.8 로그인 없이 제출 — 병원 전체 하루 합계 (시트 · 메일 · 사진 저장 도배 방지)
const RA_MAX_BYTES = 6 * 1024 * 1024;

function raGrade_(score) {
  return score >= 15 ? '매우높음' : score >= 8 ? '높음' : score >= 4 ? '보통' : '낮음';
}
function raInt_(v, lo, hi) { const n = parseInt(v, 10); return isNaN(n) ? lo : Math.max(lo, Math.min(hi, n)); }
function raSheet_() {
  let sh = SS.getSheetByName(RA_SHEET);
  if (!sh) { sh = SS.insertSheet(RA_SHEET); sh.appendRow(RA_HEADER); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < RA_HEADER.length) sh.getRange(1, 1, 1, RA_HEADER.length).setValues([RA_HEADER]);   // v21.8 열 추가
  return sh;
}
// v21.8 로그인 없이 작성: 고를 수 있는 부서 = 부서인증 시트(PIN 없는 부서 포함) + 직원목록 부서 (부서 이름만, 개인정보 없음)
function raDepts_() {
  const seen = {}, out = [];
  const add = d => { d = String(d || '').trim(); const k = normDept_(d); if (k && !seen[k]) { seen[k] = 1; out.push(d); } };
  try { readAuthRows_().filter(r => r.active).forEach(r => add(r.dept)); } catch (_) {}
  try { (readEmployees_() || []).filter(e => !isResigned_(e)).forEach(e => add(e.dept)); } catch (_) {}
  return out.filter(d => d !== '관리자').sort((a, b) => a.localeCompare(b, 'ko'));
}
// 로그인 = 그 부서, 로그인 없음 = 화면에서 고른 부서 (목록에 있어야 함)
function raDept_(req, s) {
  if (s) return s.role === 'admin' ? String(req.dept || '').trim() || '관리자' : s.dept;
  const d = String(req.dept || '').trim();
  return raDepts_().find(x => normDept_(x) === normDept_(d)) || '';
}
function raRows_() {
  const sh = raSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, RA_HEADER.length).getDisplayValues().map((r, i) => {
    const o = { _row: i + 2 };
    RA_HEADER.forEach((h, j) => { o[h] = r[j]; });
    return o;
  });
}

// 「산업안전보건기준에 관한 규칙」 조문 목록 (번호 → 제목). 드라이브에 30일 보관, 법령 API로 갱신
function raLawArticles_() {
  const path = 'law/기준규칙_조문.json';
  const f = getFile_(path);
  let cur = null;
  if (f) { try { cur = JSON.parse(f.getBlob().getDataAsString('UTF-8')); } catch (_) {} }
  if (cur && cur.items && (Date.now() - new Date(cur.date).getTime()) < 30 * 86400000) return cur.items;
  const ocs = String(PROPS.getProperty('LAW_OC') || '').split(',').filter(Boolean);
  for (const oc of ocs) {
    try {
      const base = 'https://www.law.go.kr/DRF/';
      const q = lawGetJson_(base + 'lawSearch.do?OC=' + encodeURIComponent(oc) + '&target=law&type=JSON&display=20&query=' + encodeURIComponent('산업안전보건기준에 관한 규칙'));
      const items = [].concat(((q.json || {}).LawSearch || {}).law || []);
      const hit = items.find(x => String(x['법령명한글'] || '').replace(/\s/g, '') === '산업안전보건기준에관한규칙') || items[0];
      if (!hit) continue;
      const b = lawGetJson_(base + 'lawService.do?OC=' + encodeURIComponent(oc) + '&target=law&type=JSON&MST=' + encodeURIComponent(hit['법령일련번호'] || ''));
      const out = {};
      (function walk(n) {
        if (!n || typeof n !== 'object') return;
        if (Array.isArray(n)) { n.forEach(walk); return; }
        if (n['조문번호'] !== undefined && n['조문제목'] && String(n['조문여부'] || '조문') === '조문') {
          const no = '제' + parseInt(n['조문번호'], 10) + '조' + (n['조문가지번호'] ? '의' + parseInt(n['조문가지번호'], 10) : '');
          out[no] = String(n['조문제목']).trim();
        }
        Object.keys(n).forEach(k => { if (typeof n[k] === 'object') walk(n[k]); });
      })(b.json);
      if (Object.keys(out).length > 50) {
        writeFile_(path, Utilities.newBlob(JSON.stringify({ date: new Date().toISOString(), enforce: hit['시행일자'] || '', items: out })).getBytes(), 'application/json', '');
        return out;
      }
    } catch (_) {}
  }
  return cur && cur.items ? cur.items : null;   // API가 안 되면 예전 목록(있으면)
}

function raPrompt_(place, task, laws, refs) {
  const lawList = laws ? Object.keys(laws).map(k => k + ' ' + laws[k]).join('\n') : '';
  return [
    '너는 병원(의료기관) 산업안전보건 위험성평가 전문가다. 근로자가 찍은 현장 사진과 설명을 보고',
    '「사업장 위험성평가에 관한 지침」(고용노동부 고시)의 절차(유해·위험요인 파악 → 위험성 결정 → 위험성 감소대책)에 따라 평가해 JSON으로만 답하라.',
    '',
    '[규칙]',
    '- 사진에 실제로 보이는 것과 근로자 설명에 근거해 판단하라. 보이지 않는 것은 추측하지 말고 evidence에 "확인 필요"라고 적어라.',
    '- 사람의 신원(얼굴 · 이름표 · 환자 정보)은 언급하거나 추정하지 마라. 개인정보가 보이면 privacy에 무엇이 보이는지만 적어라.',
    '- category는 다음 중 하나: ' + RA_CATS.join(', '),
    '- 병원에서 흔한 위험 예: 주사침 · 날카로운 기구 자상, 혈액 · 체액 노출, 감염성 폐기물, 환자 이송 · 체위변경 시 요통(근골격계), 바닥 물기 · 전선 · 적재물로 미끄러짐 · 넘어짐,',
    '  의료가스 용기 고정 미흡, 문어발 콘센트 · 손상 전선, 소독제 · 포르말린 · 항암제 등 화학물질 노출, 방사선, 고온 멸균기 화상, 폭언 · 폭행, 소화기 · 비상구 차단, 높은 곳 물건 낙하.',
    '- 가능성(freq) 1~5: ' + RA_FREQ.slice(1).map((x, i) => (i + 1) + ' ' + x).join(', '),
    '- 중대성(sev) 1~4: ' + RA_SEV.slice(1).map((x, i) => (i + 1) + ' ' + x).join(', '),
    '- 감소대책은 제거 → 대체 → 공학적 → 관리적(교육 · 절차 · 표지) → 보호구 순서로 효과가 큰 것부터. 근로자가 지금 바로 할 수 있는 것은 who="근로자 즉시", 시설 · 구매 · 규정이 필요한 것은 who="관리자".',
    '- 대책을 시행한 뒤 예상 가능성(afterFreq) · 중대성(afterSev)도 적어라.',
    '- laws에는 아래 「산업안전보건기준에 관한 규칙」 조문 목록에 있는 번호만 적어라(관련 있는 것 0~3개). 목록이 비어 있으면 빈 배열.',
    '- 위험요인은 최대 5개, 위험한 순서로. 위험이 없어 보이면 hazards는 빈 배열, goodPractice에 잘 된 점.',
    '',
    '[근로자 입력] 장소: ' + (place || '(미입력)') + ' / 작업 · 상황: ' + (task || '(미입력)'),
    '',
    '[응답 형식]',
    '{"scene":"사진 설명 한 줄","privacy":"개인정보 노출 의심 내용(없으면 빈 문자열)","quality":"사진 품질 문제(없으면 빈 문자열)",',
    '"hazards":[{"category":"","hazard":"유해·위험요인","situation":"위험 발생 상황 및 결과","evidence":"사진에서 본 근거","freq":3,"sev":2,',
    '"controls":[{"type":"제거|대체|공학적|관리적|보호구","text":"대책","who":"근로자 즉시|관리자"}],"afterFreq":1,"afterSev":2,"laws":["제3조"]}],',
    '"goodPractice":"잘 되어 있는 점(없으면 빈 문자열)"}',
    '',
    '[참고: 우리 병원에서 처리된 비슷한 평가 · 안전보건공단 재해사례 — 판단에 참고만 하고 사진에 보이는 것을 우선하라]',
    refs || '(없음)',
    '',
    '[산업안전보건기준에 관한 규칙 조문 목록]',
    lawList || '(없음)'
  ].join('\n');
}

// AI 응답 정리: 범위 맞춤 · 점수/등급 재계산 · 법령 번호 대조
function raNormalize_(d, laws) {
  const types = ['제거', '대체', '공학적', '관리적', '보호구'];
  const hz = (d.hazards || []).slice(0, 8).map(h => {
    const freq = raInt_(h.freq, 1, 5), sev = raInt_(h.sev, 1, 4);
    const af = raInt_(h.afterFreq || freq, 1, 5), as = raInt_(h.afterSev || sev, 1, 4);
    const lawOut = [];
    (h.laws || []).forEach(x => {
      const no = String(x || '').replace(/\s/g, '').match(/제\d+조(의\d+)?/);
      if (no && laws && laws[no[0]] && !lawOut.some(l => l.no === no[0])) lawOut.push({ no: no[0], title: laws[no[0]] });
    });
    return {
      category: RA_CATS.indexOf(String(h.category || '').trim()) >= 0 ? String(h.category).trim() : (RA_CATS.find(c => String(h.category || '').indexOf(c.slice(0, 2)) >= 0) || '작업환경'),
      hazard: String(h.hazard || '').trim().slice(0, 200), situation: String(h.situation || '').trim().slice(0, 300),
      evidence: String(h.evidence || '').trim().slice(0, 200),
      freq: freq, sev: sev, score: freq * sev, grade: raGrade_(freq * sev),
      aiFreq: freq, aiSev: sev,
      controls: (h.controls || []).slice(0, 8).map(c => ({
        type: types.indexOf(String(c.type || '').trim()) >= 0 ? String(c.type).trim() : '관리적',
        text: String(c.text || '').trim().slice(0, 200), who: /근로자/.test(String(c.who || '')) ? '근로자 즉시' : '관리자'
      })).filter(c => c.text),
      afterFreq: af, afterSev: as, afterScore: af * as, afterGrade: raGrade_(af * as),
      laws: lawOut
    };
  }).filter(h => h.hazard);
  hz.sort((a, b) => b.score - a.score);
  return { scene: String(d.scene || '').slice(0, 200), privacy: String(d.privacy || '').slice(0, 200), quality: String(d.quality || '').slice(0, 200),
           goodPractice: String(d.goodPractice || '').slice(0, 300), hazards: hz };
}

function raAnalyze_(req, s) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 키가 없어 자동 분석을 할 수 없습니다. 아래 [직접 입력]으로 위험요인을 적어 제출할 수 있습니다.' };
  const b64 = String(req.image || '').replace(/^data:image\/\w+;base64,/, '');
  if (!b64) return { success: false, error: '사진이 없습니다' };
  if (b64.length * 0.75 > RA_MAX_BYTES) return { success: false, error: '사진이 너무 큽니다' };
  const isAdmin = s && s.role === 'admin', dept = raDept_(req, s);
  if (!isAdmin && !dept) return { success: false, error: '부서를 고르세요' };
  const ck = 'ra_n_' + todayKst_() + '_' + sha256Hex_(isAdmin ? 'admin' : normDept_(dept)).slice(0, 12);
  const ak = 'ra_n_' + todayKst_() + '_anon';
  const cache = CacheService.getScriptCache();
  const n = parseInt(cache.get(ck) || '0', 10), na = parseInt(cache.get(ak) || '0', 10);
  if (!isAdmin && n >= RA_DAILY_LIMIT) return { success: false, error: '오늘 이 부서의 AI 분석 횟수(' + RA_DAILY_LIMIT + '회)를 다 썼습니다. [직접 입력]으로 제출하거나 내일 다시 시도하세요.' };
  if (!s && na >= RA_ANON_LIMIT) return { success: false, error: '오늘 병원 전체 AI 분석 횟수를 다 썼습니다. [직접 입력]으로 제출하거나 내일 다시 시도하세요.' };
  cache.put(ck, String(n + 1), 86400);
  if (!s) cache.put(ak, String(na + 1), 86400);
  let laws = null;
  try { laws = raLawArticles_(); } catch (_) {}
  const mime = /^image\/(png|webp)$/.test(String(req.mime || '')) ? String(req.mime) : 'image/jpeg';
  const body = { contents: [{ parts: [{ inline_data: { mime_type: mime, data: b64 } },
                                      { text: raPrompt_(String(req.place || '').slice(0, 100), String(req.task || '').slice(0, 300), laws, raRefs_(String(req.place || ''), String(req.task || ''))) }] }],
                 generationConfig: { temperature: 0.2, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) return { success: false, error: geminiErr_(r, ' [직접 입력]으로도 제출할 수 있습니다.') };
  const text = aiText_(j);
  let d;
  try { d = aiJson_(text); }
  catch (_) { return { success: false, error: 'AI 응답을 읽지 못했습니다' + aiWhy_(r) + ' — 다시 시도하거나 [직접 입력]으로 제출하세요' }; }
  return Object.assign({ success: true, model: r.model, lawChecked: !!laws }, raNormalize_(d, laws));
}

function raSubmit_(req, s) {
  const dept = raDept_(req, s);
  if (!dept) return { success: false, error: '부서를 고르세요' };
  const author = String(req.author || '').trim().slice(0, 30);
  if (!author) return { success: false, error: '작성자 이름을 적어 주세요' };
  const place = String(req.place || '').trim().slice(0, 100);
  if (!place) return { success: false, error: '장소를 적어 주세요' };
  const hz = raNormalize_({ hazards: (req.hazards || []).map(h => Object.assign({}, h, { laws: (h.laws || []).map(l => l.no || l) })) }, raLawSafe_()).hazards
    .map((h, i) => {   // 근로자가 고른 대책 · AI 원래 값 유지
      const src = (req.hazards || []).find(x => String(x.hazard || '').trim().slice(0, 200) === h.hazard) || {};
      h.aiFreq = src.aiFreq ? raInt_(src.aiFreq, 1, 5) : ''; h.aiSev = src.aiSev ? raInt_(src.aiSev, 1, 4) : '';
      h.picked = (src.picked || []).map(Number).filter(k => k >= 0 && k < h.controls.length);
      h.extra = String(src.extra || '').trim().slice(0, 300);
      return h;
    });
  if (!hz.length) return { success: false, error: '위험요인을 하나 이상 적어 주세요' };
  if (!s) {
    const sk = 'ra_sub_' + todayKst_(), cache = CacheService.getScriptCache(), ns = parseInt(cache.get(sk) || '0', 10);
    if (ns >= RA_ANON_SUBMIT) return { success: false, error: '오늘 제출이 너무 많습니다. 보건관리실(내선 3293 · 3034)에 연락해 주세요.' };
    cache.put(sk, String(ns + 1), 86400);
  }
  const id = 'RA' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + Math.random().toString(36).slice(2, 7).toUpperCase();
  let photo = '';
  const b64 = String(req.image || '').replace(/^data:image\/\w+;base64,/, '');
  if (b64) {
    if (b64.length * 0.75 > RA_MAX_BYTES) return { success: false, error: '사진이 너무 큽니다' };
    photo = 'records/ra/' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM') + '/' + id + '.jpg';
    writeFile_(photo, Utilities.base64Decode(b64), 'image/jpeg', dept === '관리자' ? '' : dept);
  }
  const max = hz.reduce((m, h) => Math.max(m, h.score), 0);
  const summary = hz.map((h, i) => (i + 1) + ') [' + h.category + '] ' + h.hazard + ' — ' + h.freq + '×' + h.sev + '=' + h.score + ' ' + h.grade +
    (h.picked.length ? ' / 대책: ' + h.picked.map(k => h.controls[k].text).join(', ') : '') + (h.extra ? ' / 제안: ' + h.extra : '')).join('\n');
  const detail = { scene: String(req.scene || '').slice(0, 200), method: req.ai ? 'AI' : '직접', hazards: hz };
  const row = [id, nowKst_().replace('T', ' '), dept, author, place, String(req.task || '').trim().slice(0, 300), photo, req.ai ? 'AI(' + aiModel_() + ')' : '직접 입력',
               summary, max, raGrade_(max), String(req.immediate || '').trim().slice(0, 300), JSON.stringify(detail), '접수', '', '', '', '', '', ''];
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  try { raSheet_().appendRow(row.map(safeCell_)); } finally { lock.releaseLock(); }
  let mailed = false;
  try { mailed = raMail_(row, hz, photo); } catch (_) {}
  return { success: true, id: id, dept: dept, author: author, place: place, maxScore: max, maxGrade: raGrade_(max), mailed: mailed };
}
function raLawSafe_() { try { return raLawArticles_(); } catch (_) { return null; } }

function raMail_(row, hz, photo) {
  const c = getAdminCfg().data || {};
  const to = c['위험성평가알림이메일'] || c['보건관리자이메일'] || '';
  if (!to) return false;
  const esc = v => String(v || '').replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
  const o = {}; RA_HEADER.forEach((h, i) => { o[h] = row[i]; });
  const html = '<div style="font-family:sans-serif;font-size:14px;line-height:1.6">' +
    '<p><b>' + esc(o['부서']) + '</b> ' + esc(o['작성자']) + '님이 수시 위험성평가(AI)를 제출했습니다.</p>' +
    '<table style="border-collapse:collapse" cellpadding="6" border="1">' +
    '<tr><th align="left">장소</th><td>' + esc(o['장소']) + '</td></tr><tr><th align="left">작업 · 상황</th><td>' + esc(o['작업·상황']) + '</td></tr>' +
    '<tr><th align="left">최고 위험</th><td><b>' + esc(o['최고점수']) + '점 ' + esc(o['최고등급']) + '</b></td></tr>' +
    '<tr><th align="left">즉시 조치</th><td>' + esc(o['즉시조치'] || '-') + '</td></tr></table>' +
    '<ol>' + hz.map(h => '<li>[' + esc(h.category) + '] ' + esc(h.hazard) + ' — 가능성 ' + h.freq + ' × 중대성 ' + h.sev + ' = <b>' + h.score + ' ' + esc(h.grade) + '</b>' +
      (h.picked.length ? '<br>대책: ' + esc(h.picked.map(k => h.controls[k].text).join(', ')) : '') + (h.extra ? '<br>근로자 제안: ' + esc(h.extra) : '') + '</li>').join('') + '</ol>' +
    '<p>앱 → 관리자 모드 → 위험성평가에서 처리 상태를 입력해 주세요. (평가ID ' + esc(o['평가ID']) + ')</p></div>';
  const opts = { to: to, subject: '[위험성평가] ' + o['최고등급'] + ' · ' + o['부서'] + ' · ' + o['장소'], htmlBody: html, name: '부민병원 보건관리' };
  if (photo) { const f = getFile_(photo); if (f) opts.attachments = [f.getBlob().setName(o['평가ID'] + '.jpg')]; }
  MailApp.sendEmail(opts);
  return true;
}

function raView_(o, full) {
  let d = {};
  try { d = JSON.parse(o['상세(JSON)'] || '{}'); } catch (_) {}
  const v = { id: o['평가ID'], date: o['제출일시'], dept: o['부서'], author: o['작성자'], place: o['장소'], task: o['작업·상황'], hasPhoto: !!o['사진'],
              method: o['분석방식'], maxScore: Number(o['최고점수']) || 0, maxGrade: o['최고등급'], immediate: o['즉시조치'],
              status: o['상태'] || '접수', owner: o['담당자'], due: o['완료예정일'], comment: o['관리자의견'], doneAt: o['처리일시'], summary: o['위험요인 요약'] };
  if (full) { v.hazards = d.hazards || []; v.scene = d.scene || ''; }
  return v;
}

function raOp_(req, s) {
  // v21.8 작성 · 제출은 로그인 · PIN 없이 (부서 · 작성자 직접 선택), 조회 · 처리는 관리자만
  const isAdmin = !!s && s.role === 'admin';
  switch (req.op) {
    case 'ra.meta':
      return { success: true, hasKey: !!PROPS.getProperty('GEMINI_API_KEY'), cats: RA_CATS, freq: RA_FREQ, sev: RA_SEV, status: RA_STATUS,
               depts: raDepts_(), limit: RA_DAILY_LIMIT };
    case 'ra.analyze': return raAnalyze_(req, s);
    case 'ra.submit': return raSubmit_(req, s);
  }
  const deny = requireLogin_(s);
  if (deny) return deny;
  if (!isAdmin) return { success: false, status: 403, error: '관리자 권한 필요' };
  switch (req.op) {
    case 'ra.mine': case 'ra.list': {
      const rows = raRows_().filter(o => !o['삭제일시']).reverse();
      // 작성자 이름이 직원목록(재직 · 휴직)에 없으면 '확인 필요'
      let names = null;
      try { const emps = readEmployees_(); if (emps && emps.length) names = new Set(emps.filter(e => !isResigned_(e)).map(e => String(e.name).replace(/\s/g, ''))); } catch (_) {}
      return { success: true, total: rows.length, data: rows.slice(0, 300).map(o => {
        const v = raView_(o, true);
        if (names) v.authorCheck = !names.has(String(o['작성자']).replace(/\s/g, ''));
        return v;
      }) };
    }
    case 'ra.photo': {
      const o = raRows_().find(x => x['평가ID'] === req.id);
      const f = o && o['사진'] ? getFile_(o['사진']) : null;
      if (!f) return { success: false, error: '사진 없음' };
      return { success: true, image: 'data:image/jpeg;base64,' + Utilities.base64Encode(f.getBlob().getBytes()) };
    }
    case 'ra.delete': {   // 시트 줄은 남기고 삭제일시만 적음 (목록 · 집계에서 빠짐)
      const ids = new Set((req.ids || []).map(String));
      if (!ids.size) return { success: false, error: '삭제할 평가를 고르세요' };
      const sh = raSheet_(), col = RA_HEADER.indexOf('삭제일시') + 1, now = nowKst_().replace('T', ' ');
      let n = 0;
      raRows_().forEach(o => { if (ids.has(o['평가ID']) && !o['삭제일시']) { sh.getRange(o._row, col).setValue(now); n++; } });
      return { success: true, deleted: n };
    }
    case 'ra.update': {
      const o = raRows_().find(x => x['평가ID'] === req.id);
      if (!o) return { success: false, error: '평가를 찾지 못했습니다' };
      const st = String(req.status || o['상태']);
      if (RA_STATUS.indexOf(st) < 0) return { success: false, error: '상태 값이 올바르지 않습니다' };
      const sh = raSheet_(), col = h => RA_HEADER.indexOf(h) + 1;
      const set = (h, v) => sh.getRange(o._row, col(h)).setValue(safeCell_(v));
      set('상태', st);
      if (req.owner !== undefined) set('담당자', String(req.owner).slice(0, 50));
      if (req.due !== undefined) { set('완료예정일', String(req.due).slice(0, 10)); sh.getRange(o._row, col('완료예정일')).setNumberFormat('@'); }
      if (req.comment !== undefined) set('관리자의견', String(req.comment).slice(0, 500));
      set('처리일시', nowKst_().replace('T', ' '));
      set('처리자', '보건관리자');
      return { success: true };
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

// ════════════════════════════════════════════════════════════════
// v21.8 화학물질 작업공정별 관리요령 (MSDS 상세 → [관리요령 출력], A4 1장 · 부서 전체 요약형 · 보호구 일람표)
//  · 자료: 시트 '관리요령' (물질마다 한 줄, 내용은 JSON). 관리자가 MSDS PDF에서 AI로 뽑고 → 고쳐서 [확인]한 것만 화면에 출력
//  · 뽑는 항목: 신호어 · 그림문자(GHS 번호 · 분류) · 유해위험 문구 · 예방조치 문구(예방/대응/저장/폐기) · 8번 보호구 ·
//              4번 응급조치 · 6번 누출 대처 · 1번 공급자 · 16번 개정일 · 11번 건강영향(유해위험 문구가 적을 때 보충)
//  · 보호구는 8번 문구의 단어로 정하고(호흡기 · 눈 · 손 · 신체), 8번에 없는 부위는 2번 P280으로 채움 → 관리자 화면에 '확인 필요' 표시
//  · AI에는 MSDS 문서만 보냄 (개인정보 없음)
// ════════════════════════════════════════════════════════════════
const GUIDE_SHEET = '관리요령';
const GUIDE_HEADER = ['물질명', '신호어', '확인', '수정일시', '출처', '데이터(JSON)', '그림문자', '보호구', '응급-눈', '응급-피부', '응급-흡입', '응급-섭취'];   // v21.81 G~L: 사람이 읽고 고치는 칸
const GHS_NAMES = { GHS01: '폭발성', GHS02: '인화성', GHS03: '산화성', GHS04: '고압가스', GHS05: '부식성', GHS06: '급성독성', GHS07: '경고', GHS08: '건강 유해성', GHS09: '수생환경 유해성' };
const GUIDE_PROMPT = [
  '너는 산업보건 전문가다. 첨부한 한국어 물질안전보건자료(MSDS) PDF에서 작업장 게시용 「화학물질 작업공정별 관리요령」에 쓸 항목만 JSON으로 뽑아라.',
  '문서에 없는 값은 빈 문자열 · 빈 배열로 두고 추측하지 마라. 문장은 문서 표현을 그대로 쓰되 H · P 코드 번호는 빼라. 문장 끝의 괄호(예: (적어도 15~20분간) · (15분 이상))는 그 문장의 끝이므로 앞 문장에 붙여 한 줄(한 항목)로 쓰고, 괄호 다음부터 새 문장으로 나눠라.',
  '{"name":"제품명","signal":"2번 신호어(위험 또는 경고)",',
  '"pictos":[{"code":"GHS01~GHS09 중 하나","desc":"그 그림문자에 해당하는 2번 유해성 분류와 구분 (짧게, 예: 인화성 액체 구분 2)"}],',
  '"h":["2번 유해·위험 문구 (문서 순서)"],',
  '"p":{"prevent":["2번 예방조치 문구 - 예방"],"respond":["대응"],"store":["저장"],"dispose":["폐기"]},',
  '"p280":"2번 P280 문구 원문 (없으면 빈 문자열)",',
  '"sec8":{"resp":"8번 호흡기 보호 문구","eye":"눈 보호","hand":"손 보호","body":"신체 보호"},',
  '"aid":{"eye":"4번 눈에 들어갔을 때","skin":"피부에 접촉했을 때","inhal":"흡입했을 때","ingest":"먹었을 때"},',
  '"spill":["6번 누출 사고 시 대처 핵심 문장 3개 (인체 보호 · 흡수 · 회수 · 환경 유출 방지)"],',
  '"extra":["11번 독성 정보 또는 4번에서 건강 영향을 짧은 문장으로 (최대 4개)"],',
  '"supplier":{"name":"1번 공급자 또는 제조사","addr":"주소","tel":"긴급전화번호"},',
  '"rev":"16번 최종 개정일자 (YYYY-MM-DD)",',
  '"comps":[{"name":"3번 구성성분명","cas":"CAS 번호","amount":"함유량"}],',
  '"warnings":["읽기 불확실한 부분"]}'
].join('\n');

function guideSheet_() {
  let sh = SS.getSheetByName(GUIDE_SHEET);
  if (!sh) { sh = SS.insertSheet(GUIDE_SHEET); sh.appendRow(GUIDE_HEADER); sh.setFrozenRows(1); }
  else if (String(sh.getRange(1, 7, 1, 1).getValues()[0][0]).trim() !== GUIDE_HEADER[6]) sh.getRange(1, 1, 1, GUIDE_HEADER.length).setValues([GUIDE_HEADER]);   // v21.81 고치는 칸 제목
  return sh;
}
function guideRows_() {
  const sh = SS.getSheetByName(GUIDE_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, GUIDE_HEADER.length).getDisplayValues().map((r, i) => {
    let d = null;
    try { d = JSON.parse(r[5] || 'null'); } catch (_) {}
    return { _row: i + 2, name: String(r[0]).trim(), ok: /^(Y|예|확인|O)$/i.test(String(r[2]).trim()), at: r[3], src: r[4], data: d, sig: r[1], cols: r.slice(6, 12) };
  }).filter(o => o.name && o.data);
}
// 그림문자 이름 → GHS 번호 (AI가 이름으로 답하거나 시트 아이콘 이름에서 고를 때)
function ghsCode_(v) {
  const t = String(v || '').replace(/\s/g, '');
  const m = t.match(/^GHS0?([1-9])$/i);
  if (m) return 'GHS0' + m[1];
  const map = [[/폭발/, 'GHS01'], [/인화|가연/, 'GHS02'], [/산화/, 'GHS03'], [/고압|가스/, 'GHS04'], [/부식/, 'GHS05'], [/급성독|해골|독성/, 'GHS06'],
               [/감탄|경고|자극/, 'GHS07'], [/건강|호흡기과민|발암|생식|변이|표적/, 'GHS08'], [/수생|환경/, 'GHS09']];
  for (const x of map) if (x[0].test(t)) return x[1];
  return '';
}
const guideStr_ = (v, n) => String(v == null ? '' : v).replace(/\b[HP]\d{3}(\s*\+\s*[HP]\d{3})*\s*[:：]?\s*/g, '').replace(/\s+/g, ' ').trim().slice(0, n || 300);
const guideList_ = (a, max, n) => (Array.isArray(a) ? a : String(a || '').split('\n')).map(x => guideStr_(x, n)).filter(Boolean)
  .reduce((o, x) => { if (o.length && /^[(（][^()（）]{1,40}[)）][.,]?$/.test(x)) o[o.length - 1] += ' ' + x.replace(/[.,]$/, ''); else o.push(x); return o; }, [])   // v21.82 '(15분 이상)'처럼 괄호만 있는 줄은 앞 줄 끝에 붙임
  .slice(0, max || 20);

/* v21.73 MSDS 8번 개인보호구 문구의 착용 조건 읽기 — 관리요령 · AI MSDS 검토 · 위험성평가 · MSDS 화면 공통 규칙
   ''      = 항상 착용 (조건 없음 · '취급 시' · '작업 시' · 예방조치문구 P280)
   '노출시' = '직접적인 (접촉 또는) 노출 (또는 노출 가능성)이 있는 경우' · '노출되거나 노출이 우려되면' · '노출될 수 있는 경우'
   '필요시' = '필요 시 · 필요한 경우 · 필요하다면' · '노출평가 결과에 따라(토대로)'
   애매(ambig)는 기본값을 넣고 따로 알려 줌 → 보건관리자가 규칙을 정함 (관리자설정 '보호구조건규칙')
   · '노출되는 물질의 특성에 맞는 …' 처럼 '노출되는'이 물질을 꾸미는 말이면 조건 아님(항상) — 애매로 알림 */
// v21.74 보건관리자 결정(2026-12-03): ① '노출되는 물질의 …' = 조건 아님 ② 환기 불충분 = (환기불충분) ③ 사용빈도 · 노출이 심한 경우 = (사용빈도·노출이 심한 경우)
//        ④ 긴급 상황용 송기마스크가 함께 적힌 문구 = 기본 문구대로 ⑤ 8번 칸에 보호구 이름 없음 = (확인필요)  → decided: 애매로 알리지 않음
const PPE_COND_AMBIG = [
  { re: /환기가?\s*(불충분|불량|잘\s*(되지|안)\s*|부족)/, pick: '환기불충분', why: '환기가 불충분한 경우', decided: true },
  { re: /사용\s*빈도가?\s*높|노출이?\s*심한|고농도|농도가?\s*높|노출\s*기준을?\s*초과|허용\s*농도/, pick: '사용빈도·노출이 심한 경우', why: '사용빈도가 높거나 노출이 심한 경우', decided: true },
  { re: /긴급한?\s*위험|미지\s*농도|산소\s*결핍|밀폐\s*공간|화재\s*시/, pick: '', why: '비상 · 긴급 상황에만 쓰는 보호구(송기마스크 등)가 함께 적힘', decided: true },
  { re: /노출되는\s*(기체|액체|물질|화학)/, pick: '', why: "'노출되는 물질의 특성에 맞는' — 조건인지 물질 설명인지", decided: true }
];
function ppeCondRules_() {
  try { const t = String((getAdminCfg().data || {})['보호구조건규칙'] || '').trim(); return t ? JSON.parse(t) : []; } catch (_) { return []; }
}
function ppeCond_(text, rules) {
  const t = String(text || '').replace(/\s+/g, ' ').trim();
  if (!t) return { cond: '', ambig: '' };
  for (const r of (rules || [])) {   // 보건관리자가 정한 규칙이 먼저 ({ "has": "문구 일부", "cond": "노출시|필요시|" })
    if (r && r.has && t.indexOf(String(r.has)) >= 0) return { cond: String(r.cond || '').replace(/[()]/g, '').trim().slice(0, 20), ambig: '', rule: r.has };
  }
  const exp = /직접적인\s*(접촉|노출)|노출\s*(또는|및|이나)\s*(노출\s*)?(가능성|우려)|노출(될|되는|된|되거나|이)?\s*(가능성|우려|경우|시\b|시에|때)|노출되면|노출될\s*수|접촉\s*(또는|및)\s*노출/.test(t.replace(/노출되는\s*(기체|액체|물질|화학)[^,.]*/g, '').replace(/노출\s*평가/g, ''));
  const need = /필요\s*(시|한\s*경우|할\s*경우|하면|하다면|할\s*수|에\s*따라)|필요할\s*경우|노출\s*평가|평가\s*결과/.test(t);
  const amb = PPE_COND_AMBIG.filter(a => a.re.test(t));
  let cond = exp ? '노출시' : need ? '필요시' : '';
  let ambig = '';
  if (exp && need) ambig = '노출 조건과 필요 조건이 함께 적힘';
  else if (amb.length && !exp && !need) { cond = amb[0].pick; ambig = amb[0].decided ? '' : amb[0].why; }
  else { const und = amb.filter(a => !a.decided); if (und.length) ambig = und.map(a => a.why).join(' · '); }
  return { cond: cond, ambig: ambig };
}

// 8번 단어로 보호구 고르기 → 없으면 P280 (확인 필요) · v21.73 착용 조건(cond) · 애매한 문구(ambig)
function guidePpe_(sec8, p280, pAll) {
  sec8 = sec8 || {};
  const none = t => !t || /해당\s*없|필요\s*(하지\s*)?않|자료\s*없|^-$/.test(t);
  const p = String(p280 || '') + ' ' + (pAll || []).join(' ');
  const out = { resp: '', eye: false, hand: false, body: false, check: [] };
  const r = String(sec8.resp || '');
  if (!none(r)) {
    if (/방독|유기|정화통|가스|증기|송기|공기호흡기|산성/.test(r)) out.resp = 'gas';
    else if (/방진|분진|입자|미스트|흄|먼지/.test(r)) out.resp = 'dust';
    else { out.resp = 'gas'; out.check.push('호흡기: 8번 문구가 분명하지 않아 방독마스크로 넣음'); }
  } else if (/호흡\s*보호구/.test(p)) { out.resp = 'gas'; out.check.push('호흡기: 8번에 없어 2번 예방조치 문구로 넣음'); }
  out.noName = [];
  const part = (k, re, label, re8) => {
    const t = String(sec8[k] || '');
    if (!none(t) && re8.test(t)) { out[k] = true; return; }
    if (!none(t)) out.noName.push({ part: label, text: t.slice(0, 200) });   // v21.73 8번 칸에 보호구 이름이 없음 (예: 세안설비만 · 다른 칸 내용)
    if (re.test(p)) { out[k] = true; out.check.push(label + ': 8번에 ' + (none(t) ? '없어' : '보호구 이름이 없어') + ' P280으로 넣음'); }
  };
  part('eye', /보안경|안면|눈\s*보호/, '눈', /보안경|고글|안면|눈\s*보호|안경|보안면|goggle/i);
  part('hand', /장갑/, '손', /장갑|글러브|glove/i);
  part('body', /보호의|보호복|앞치마|작업복/, '신체', /보호의|보호복|앞치마|작업복|커버\s*올|보호\s*커버|신체\s*보호/);
  // v21.73 착용 조건: 8번 문구에서 읽은 것만 (P280으로 넣은 것은 항상)
  const rules = ppeCondRules_(), lab = { resp: '호흡기', eye: '눈', hand: '손', body: '신체' };
  out.cond = { resp: '', eye: '', hand: '', body: '' }; out.ambig = [];
  ['resp', 'eye', 'hand', 'body'].forEach(k => {
    const t = String(sec8[k] || '');
    if (out.noName.some(x => x.part === lab[k])) { if (out[k]) out.cond[k] = '확인필요'; return; }   // v21.74 ⑤ 8번 칸에 보호구 이름 없음 → (확인필요)
    if (!out[k] || none(t)) return;   // P280으로 넣은 것은 항상
    const c = ppeCond_(t, rules);
    out.cond[k] = c.cond;
    if (c.ambig) out.ambig.push({ part: lab[k], text: t.slice(0, 200), picked: c.cond || '항상', why: c.ambig });
  });
  return out;
}

function guideCond_(c) {   // v21.80 관리자가 고른 착용 조건 (부위별 짧은 글자)
  const out = {};
  ['resp', 'eye', 'hand', 'body'].forEach(k => { const v = guideStr_(c[k], 30).replace(/[()]/g, '').trim(); if (v) out[k] = v; });
  return out;
}

function guideNormalize_(d) {
  d = d || {};
  const p = d.p || {};
  const pictos = [];
  (Array.isArray(d.pictos) ? d.pictos : []).forEach(x => {
    const code = ghsCode_(typeof x === 'string' ? x : (x.code || x.name));
    if (code && !pictos.some(y => y.code === code)) pictos.push({ code: code, desc: guideStr_(x.desc, 80) });
  });
  pictos.sort((a, b) => a.code.localeCompare(b.code));
  const pp = { prevent: guideList_(p.prevent, 12), respond: guideList_(p.respond, 12), store: guideList_(p.store, 8), dispose: guideList_(p.dispose, 6) };
  const sec8 = d.sec8 || {};
  const s8 = { resp: guideStr_(sec8.resp, 300), eye: guideStr_(sec8.eye, 300), hand: guideStr_(sec8.hand, 300), body: guideStr_(sec8.body, 300) };
  const aid = d.aid || {};
  const sup = d.supplier || {};
  const sig = String(d.signal || '').indexOf('위험') >= 0 ? '위험' : String(d.signal || '').indexOf('경고') >= 0 ? '경고' : '';
  const out = {
    name: guideStr_(d.name, 80), signal: sig, pictos: pictos.slice(0, 9),   // v21.17 5개 이상도 모두 (출력에서 그림 크기로 맞춤)
    h: guideList_(d.h, 20, 120), p: pp, p280: guideStr_(d.p280, 300), sec8: s8,
    aid: { eye: guideStr_(aid.eye, 400), skin: guideStr_(aid.skin, 400), inhal: guideStr_(aid.inhal, 400), ingest: guideStr_(aid.ingest, 400) },
    spill: guideList_(d.spill, 3, 200), extra: guideList_(d.extra, 4, 120),
    supplier: { name: guideStr_(sup.name, 80), addr: guideStr_(sup.addr, 120), tel: guideStr_(sup.tel, 40) },
    rev: guideStr_(d.rev, 20),
    comps: (Array.isArray(d.comps) ? d.comps : []).map(c => ({ name: guideStr_(c.name, 60), cas: guideStr_(c.cas, 30), amount: guideStr_(c.amount, 20) })).filter(c => c.name).slice(0, 8),
    warnings: guideList_(d.warnings, 6, 200)
  };
  const auto = guidePpe_(s8, out.p280, pp.prevent);
  out.ppe = d.ppe && typeof d.ppe === 'object' && d.ppeManual
    ? { resp: ['gas', 'dust'].indexOf(d.ppe.resp) >= 0 ? d.ppe.resp : '', eye: !!d.ppe.eye, hand: !!d.ppe.hand, body: !!d.ppe.body, check: [],
        cond: (d.ppe.cond && typeof d.ppe.cond === 'object') ? guideCond_(d.ppe.cond) : auto.cond, ambig: (d.ppe.cond && typeof d.ppe.cond === 'object') ? [] : auto.ambig }   // v21.73 관리자가 고른 보호구 · 착용 조건 · v21.80 관리자가 조건을 고르면 애매 표시 없음
    : auto;
  out.ppeManual = !!d.ppeManual;
  out.pdfId = String(d.pdfId || '').replace(/[^-\w]/g, '').slice(0, 80);
  return out;
}

function guidePdfBytes_(req) {
  if (req.content) return { bytes: Utilities.base64Decode(String(req.content)) };
  const sh = findChemSheet_();
  const b = sh ? chemBlock_(sh, String(req.name || '').trim()) : null;
  if (!b) return { error: 'MSDS 목록에서 물질을 찾지 못했습니다' };
  const m = String(b.product.pdfUrl || '').match(/[-\w]{25,}/);
  if (!m) return { error: '이 물질은 MSDS PDF 링크가 없습니다 — PDF를 직접 올려 주세요', block: b };
  try { return { bytes: DriveApp.getFileById(m[0]).getBlob().getBytes(), block: b }; }
  catch (e) { return { error: 'MSDS PDF를 열지 못했습니다 (드라이브 권한 확인): ' + e.message, block: b }; }
}

// MSDS PDF를 Gemini로 읽어 관리요령 자료로 정리 (관리자 · 자동 공통)
function guideRead_(bytes, key) {
  if (bytes.length > AI_MAX_BYTES) return { error: 'MSDS PDF가 너무 큽니다 (15MB 이하)' };
  const body = { contents: [{ parts: [{ inline_data: { mime_type: 'application/pdf', data: Utilities.base64Encode(bytes) } }, { text: GUIDE_PROMPT }] }],
                 generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) return { error: geminiErr_(r, '') };
  const text = aiText_(j);
  let d;
  try { d = aiJson_(text); }
  catch (_) { return { error: 'AI가 MSDS를 읽었지만 내용을 정리하지 못했습니다 — 잠시 뒤 다시 눌러 주세요' }; }
  return { g: guideNormalize_(d), model: r.model };
}
function guidePdfId_(url) { const m = String(url || '').match(/[-\w]{25,}/); return m ? m[0] : ''; }

// 관리자: 다시 읽기 · PDF 올려서 읽기
function guideExtract_(req) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 키가 없습니다 — 관리자 화면 설정에서 Gemini 키를 저장하세요. (직접 입력해 저장할 수도 있습니다)' };
  const b = guidePdfBytes_(req);
  if (b.error) return { success: false, error: b.error };
  const r = guideRead_(b.bytes, key);
  if (r.error) return { success: false, error: r.error };
  const g = r.g, name = String(req.name || '').trim() || g.name;
  if (b.block) g.pdfId = guidePdfId_(b.block.product.pdfUrl);
  if (!g.pictos.length && b.block && b.block.product.iconUrl) g.warnings.push('그림문자를 MSDS에서 읽지 못했습니다 — 시트 아이콘을 확인하세요');
  guidePut_(name, g, false, 'AI(' + r.model + ')');
  return { success: true, name: name, model: r.model, data: g, ok: false };
}

// v21.18 부서: [관리요령 출력]을 누르면 MSDS PDF를 자동으로 읽어 저장 → 바로 출력 (로그인 없이)
//  · 이미 읽은 것(같은 PDF)은 다시 읽지 않음 → 두 번째부터 바로 · PDF 링크가 바뀌면 다시 읽음
//  · 같은 물질을 여러 명이 동시에 누르면 한 번만 읽음(나머지는 잠시 뒤 다시 확인) · 하루 자동 읽기 한도
const GUIDE_AUTO_LIMIT = 80;   // 기본값 — 스크립트 속성 GUIDE_AUTO_LIMIT 에 숫자를 넣으면 그 값
function guideFromSheet_(blk) {
  const pr = blk.product || {}, e = emParse_(pr.emergency);
  const aid = {}; GUIDE_AID_K.forEach(k => { aid[k] = e[k] || ''; });
  if (!GUIDE_AID_K.some(k => aid[k]) && e._rest) aid.skin = e._rest;
  return guideNormalize_({
    name: pr.name, signal: pr.signalWord || '', pictos: iconCodesAll_(pr.iconUrl).map(c => ({ code: c, desc: '' })),
    h: [], extra: [], p: {}, sec8: {}, aid: aid, spill: [],
    supplier: { name: pr.manufacturer || '' }, rev: '',
    comps: (blk.components || []).map(c => ({ name: c.name, cas: c.cas, amount: c.amount })),
    warnings: ['MSDS PDF가 없어 MSDS 목록 시트 자료(그림문자 · 신호어 · 응급처치 · 성분)로 만들었습니다 — 유해위험 · 예방조치 문구 · 보호구는 MSDS PDF를 등록하거나 관리자 [내용 고치기]로 넣어 주세요']
  });
}

function guideAuto_(req) {
  const name = String(req.name || '').trim();
  if (!name) return { success: false, error: '물질명이 없습니다' };
  const sh = findChemSheet_();
  const blk = sh ? chemBlock_(sh, name) : null;
  if (!blk) return { success: false, error: 'MSDS 목록에서 물질을 찾지 못했습니다 — 보건관리실(내선 3293 · 3034)에 알려 주세요' };
  const pdfId = guidePdfId_(blk.product.pdfUrl);
  const cur = guideRows_().find(o => o.name === name);
  const fromSheet = cur && /^시트 자료/.test(String(cur.src || ''));   // v21.84 PDF가 없어 시트로 만든 것 → PDF가 등록되면 다시 읽음
  if (cur && cur.data && (cur.ok || !pdfId || (!cur.data.pdfId && !fromSheet) || cur.data.pdfId === pdfId)) return { success: true, name: name, data: Object.assign({ ok: cur.ok, at: cur.at, src: cur.src }, cur.data), cached: true };
  // v21.84 MSDS PDF가 없으면: MSDS 목록 시트 자료(그림문자 · 신호어 · 응급처치 · 성분 · 공급자)로 관리요령을 만들어 출력되게
  if (!pdfId) {
    const g = guideFromSheet_(blk);
    guidePut_(name, g, false, '시트 자료(PDF 없음)');
    delete g._sync;
    return { success: true, name: name, data: Object.assign({ ok: false, at: nowKst_().replace('T', ' '), src: '시트 자료(PDF 없음)' }, g), fromSheet: true };
  }
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 설정이 아직 안 되어 자동으로 읽을 수 없습니다 — 보건관리실(내선 3293 · 3034)에 알려 주세요' };
  const cache = CacheService.getScriptCache(), busyKey = 'guide_busy_' + sha256Hex_(name).slice(0, 16), dayKey = 'guide_auto_' + todayKst_();
  if (cache.get(busyKey)) return { success: false, busy: true, error: '다른 사람이 지금 이 MSDS를 읽는 중입니다 — 잠시 뒤 자동으로 다시 확인합니다' };
  const n = parseInt(cache.get(dayKey) || '0', 10);
  const lim = parseInt(PROPS.getProperty('GUIDE_AUTO_LIMIT') || '', 10) || GUIDE_AUTO_LIMIT;   // v21.19 스크립트 속성으로 바꿀 수 있음
  if (n >= lim) return { success: false, error: '오늘 자동 읽기 횟수를 다 썼습니다 — 내일 다시 눌러 주세요' };
  cache.put(busyKey, '1', 180); cache.put(dayKey, String(n + 1), 86400);
  try {
    let bytes;
    try { bytes = DriveApp.getFileById(pdfId).getBlob().getBytes(); }
    catch (e) { return { success: false, error: 'MSDS PDF를 열지 못했습니다 (드라이브 권한) — 보건관리실(내선 3293 · 3034)에 알려 주세요' }; }
    const r = guideRead_(bytes, key);
    if (r.error) return { success: false, error: r.error };
    const g = r.g; g.pdfId = pdfId;
    guidePut_(name, g, false, 'AI 자동(' + r.model + ')');
    return { success: true, name: name, data: Object.assign({ ok: false, src: 'AI 자동', at: nowKst_().replace('T', ' ') }, g) };
  } finally { cache.remove(busyKey); }
}

/* v21.79 관리요령 미리 읽기 (관리자) — 관리요령을 출력하지 않아도 MSDS 화면에 보호구 · 응급처치가 보이게
   · PDF가 있는데 아직 안 읽었거나 PDF가 바뀐 물질만 · 한 번에 4분 안에서 몇 개씩 (화면이 남은 것을 이어서 부름)
   · dry: 남은 개수만 */
function guideBatch_(req) {
  const sh = findChemSheet_();
  if (!sh) return { success: false, error: 'chemicals 시트가 없습니다' };
  const { C } = chemCols_(sh);
  const v = sh.getDataRange().getValues(), have = {};
  guideRows_().forEach(o => { have[o.name] = o; });
  const todo = [];
  for (let i = 1; i < v.length; i++) {
    const nm = C.name >= 0 ? String(v[i][C.name] || '').trim() : ''; if (!nm) continue;
    const pdfId = guidePdfId_(C.pdf >= 0 ? v[i][C.pdf] : ''); if (!pdfId) continue;
    const cur = have[nm];
    if (cur && cur.data && (cur.ok || !cur.data.pdfId || cur.data.pdfId === pdfId)) continue;
    if (todo.some(x => x.name === nm)) continue;
    todo.push({ name: nm, pdfId: pdfId });
  }
  if (req.dry) return { success: true, left: todo.length, names: todo.slice(0, 50).map(x => x.name) };
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 키가 없습니다 — 관리자 화면 설정에서 Gemini 키를 저장하세요' };
  const t0 = Date.now(), done = [], fail = [];
  for (const x of todo) {
    if (Date.now() - t0 > 240000 || done.length + fail.length >= (Number(req.max) || 8)) break;
    try {
      const bytes = DriveApp.getFileById(x.pdfId).getBlob().getBytes();
      const r = guideRead_(bytes, key);
      if (r.error) { fail.push({ name: x.name, error: r.error }); continue; }
      r.g.pdfId = x.pdfId;
      guidePut_(x.name, r.g, false, 'AI 미리 읽기(' + r.model + ')');
      done.push(x.name);
    } catch (e) { fail.push({ name: x.name, error: String(e.message || e).slice(0, 120) }); }
  }
  return { success: true, done: done, fail: fail, left: Math.max(0, todo.length - done.length - fail.length) };
}

// v21.81 push: 관리자가 저장 → 바꾼 항목(그림문자 · 신호어 · 응급처치)만 MSDS 목록(chemicals) 시트에도 고침
function guidePut_(name, data, ok, src, push) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('서버가 바쁩니다');
  try {
    const sh = guideSheet_();
    const cur = guideRows_().find(o => o.name === name);
    const top = chemTop_();
    let pushed = [];
    if (push) pushed = guidePushMsds_(top, name, data, guideDiff_(cur && cur.data, data));
    guideWrite_(sh, cur ? cur._row : 0, name, data, ok, src, '', top);
    return pushed;
  } finally { lock.releaseLock(); }
}

/* ═══ v21.81 관리요령 ↔ 관리요령 시트 ↔ MSDS 목록(chemicals) 시트 양방향 연동 ═══
   · 관리요령 시트 B(신호어) · G~L(그림문자 · 보호구 · 응급-눈/피부/흡입/섭취)는 사람이 읽고 고칠 수 있는 글자
   · 저장할 때 두 시트의 값을 데이터(JSON)._sync에 기억 → 나중에 읽을 때 다르면 '사람이 시트에서 고쳤다'고 보고 그 값을 씀 (트리거 없이)
   · 관리요령 시트에서 고친 그림문자 · 신호어 · 응급처치는 MSDS 목록 시트에도 · MSDS 목록 시트에서 고친 것은 관리요령에도
   · 같은 항목을 두 시트에서 모두 고쳤으면 관리요령 시트를 따름
   · MSDS 목록 시트는 바뀐 항목의 칸만 고침 (그림문자는 남아 있는 그림의 주소 · 이름 그대로, 응급처치는 바뀐 [항목] 줄만) */
const GUIDE_AID_K = ['eye', 'skin', 'inhal', 'ingest'];
function guidePpeText_(ppe) {
  const q = ppe || {}, c = q.cond || {}, out = [], pf = k => c[k] ? '(' + c[k] + ') ' : '';
  if (q.resp) out.push(pf('resp') + (q.resp === 'dust' ? '방진마스크' : '방독마스크'));
  if (q.eye) out.push(pf('eye') + '보안경');
  if (q.hand) out.push(pf('hand') + '보호장갑');
  if (q.body) out.push(pf('body') + '보호의');
  return out.join(', ');
}
function guidePpeParse_(t) {   // "(노출시) 방독마스크, 보안경, (필요시) 보호장갑"
  const q = { resp: '', eye: false, hand: false, body: false, cond: {} };
  String(t || '').split(/[,·\n]/).forEach(x => {
    const m = x.trim().match(/^(?:[(（]([^)）]*)[)）])?\s*(.*)$/); if (!m || !m[2]) return;
    const n = m[2].replace(/\s/g, ''), cd = String(m[1] || '').trim();
    let k = '';
    if (/방진/.test(n)) { q.resp = 'dust'; k = 'resp'; }
    else if (/방독|마스크|호흡/.test(n)) { q.resp = 'gas'; k = 'resp'; }
    else if (/보안경|고글|안경|안면/.test(n)) { q.eye = true; k = 'eye'; }
    else if (/장갑/.test(n)) { q.hand = true; k = 'hand'; }
    else if (/보호의|보호복|앞치마|가운|의복/.test(n)) { q.body = true; k = 'body'; }
    if (k && cd) q.cond[k] = cd;
  });
  return q;
}
function guideCols_(d) {
  const a = d.aid || {};
  return { sig: d.signal || '', pic: (d.pictos || []).map(x => GHS_NAMES[x.code] || x.code).join(', '), ppe: guidePpeText_(d.ppe),
           eye: a.eye || '', skin: a.skin || '', inhal: a.inhal || '', ingest: a.ingest || '' };
}
function emParse_(t) {   // "[피부,눈] … \n[흡입] … \n[먹었을때] …"
  const out = {}, str = String(t || '');
  const i0 = str.indexOf('['), rest = (i0 < 0 ? str : str.slice(0, i0)).trim();
  if (rest) out._rest = rest;
  const re = /\[([^\]]+)\]\s*([^\[]*)/g; let m;
  while ((m = re.exec(str))) {
    const tag = m[1].replace(/\s/g, ''), v = m[2].trim();
    if (/피부/.test(tag) && /눈/.test(tag)) { out.skin = v; out.eye = v; }
    else if (/눈/.test(tag)) out.eye = v;
    else if (/피부/.test(tag)) out.skin = v;
    else if (/흡입/.test(tag)) out.inhal = v;
    else if (/먹|섭취|삼키|삼켰/.test(tag)) out.ingest = v;
  }
  return out;
}
function emText_(a) {
  const L = a._rest ? [a._rest] : [];
  if (a.eye && a.skin && a.eye === a.skin) L.push('[피부,눈] ' + a.eye);
  else { if (a.skin) L.push('[피부] ' + a.skin); if (a.eye) L.push('[눈] ' + a.eye); }
  if (a.inhal) L.push('[흡입] ' + a.inhal);
  if (a.ingest) L.push('[먹었을때] ' + a.ingest);
  return L.join('\n');
}
function iconPartCodes_(part) {   // "주소|이름" 한 개 → GHS 번호들 (그림 주소의 표준 그림 → 주소의 GHS0n → 이름)
  const pts = String(part || '').split('|'), u = (pts[0] || '').trim(), l = (pts[1] || '').trim();
  const g = GHS_STD.find(x => x.id && u.indexOf(x.id) >= 0); if (g) return [g.code];
  const m = u.match(/GHS0?([1-9])/i); if (m) return ['GHS0' + m[1]];
  const out = []; l.split(/[&+\/]/).forEach(x => { const c = ghsCode_(x); if (c && out.indexOf(c) < 0) out.push(c); });
  return out;
}
function iconCodesAll_(str) {
  const out = []; String(str || '').split(',').forEach(p => iconPartCodes_(p).forEach(c => { if (out.indexOf(c) < 0) out.push(c); }));
  return out;
}
function iconMerge_(str, codes) {   // 남아 있는 그림은 시트의 주소 · 이름 그대로, 새 그림만 표준 그림으로 추가
  const parts = String(str || '').split(',').map(x => x.trim()).filter(Boolean).map(x => ({ s: x, c: iconPartCodes_(x) }));
  const keep = parts.filter(p => p.c.some(c => codes.indexOf(c) >= 0)), have = {};
  keep.forEach(p => p.c.forEach(c => { have[c] = 1; }));
  const add = codes.filter(c => !have[c]).map(c => { const g = GHS_STD.find(x => x.code === c); return g ? ghsIcons_([g.name]) : ''; }).filter(Boolean);
  return keep.map(p => p.s).concat(add).join(',');
}
function chemTop_() {   // 물질명 → MSDS 목록 시트 제품 첫 줄의 그림문자 · 신호어 · 응급처치 (칸이 없으면 null)
  const sh = findChemSheet_();
  if (!sh || sh.getLastRow() < 2) return { sh: null, C: {}, map: {} };
  const C = chemCols_(sh).C, v = sh.getDataRange().getDisplayValues(), map = {}, cnt = {};
  for (let r = 1; r < v.length; r++) {
    const n = C.name >= 0 ? String(v[r][C.name] || '').trim() : '';
    if (!n) continue;
    cnt[n] = (cnt[n] || 0) + 1;   // v21.84 같은 이름 두 번째부터는 화면 이름('이름 · 제조사')으로
    const key = cnt[n] === 1 ? n : n + ' · ' + ((C.mf >= 0 ? String(v[r][C.mf] || '').trim() : '') || ('#' + cnt[n]));
    if (!map[key]) map[key] = { row: r + 1, icon: C.icon >= 0 ? String(v[r][C.icon] || '') : null, sig: C.sw >= 0 ? String(v[r][C.sw] || '') : null, em: C.em >= 0 ? String(v[r][C.em] || '') : null };
  }
  return { sh: sh, C: C, map: map };
}
function guideDiff_(a, b) {   // 바뀐 항목: 그림문자 · 신호어 · 응급처치(눈 · 피부 · 흡입 · 섭취)
  a = a || {}; b = b || {};
  const pc = d => (d.pictos || []).map(x => x.code).sort().join(',');
  return { pic: pc(a) !== pc(b), sig: String(a.signal || '') !== String(b.signal || ''),
           aid: GUIDE_AID_K.filter(k => String((a.aid || {})[k] || '') !== String((b.aid || {})[k] || '')) };
}
function guidePushMsds_(top, name, d, f) {
  const m = top.sh && top.map[name]; if (!m) return [];
  const done = [];
  const set = (k, col, val) => { if (col < 0 || m[k] === null || String(val) === m[k]) return; top.sh.getRange(m.row, col + 1).setValue(safeCell_(val)); m[k] = String(val); done.push(k); };
  if (f.pic) set('icon', top.C.icon, iconMerge_(m.icon, (d.pictos || []).map(x => x.code)));
  if (f.sig && d.signal) set('sig', top.C.sw, d.signal);   // 신호어 '없음'(빈칸)은 MSDS 목록 값을 쓰라는 뜻 → 시트는 그대로
  if (f.aid && f.aid.length) { const cur = emParse_(m.em); f.aid.forEach(k => { cur[k] = (d.aid || {})[k] || ''; }); set('em', top.C.em, emText_(cur)); }
  return done;
}
function guideWrite_(sh, rowNo, name, data, ok, src, at, top) {
  const cols = guideCols_(data), m = top && top.map[name];
  data._sync = { gs: cols, ms: m ? { icon: m.icon, sig: m.sig, em: m.em } : null };
  const json = JSON.stringify(data);
  if (json.length > 45000) throw new Error('내용이 너무 깁니다');
  const row = [name, cols.sig, ok ? 'Y' : '', at || nowKst_().replace('T', ' '), src || '', json, cols.pic, cols.ppe, cols.eye, cols.skin, cols.inhal, cols.ingest].map(safeCell_);
  if (rowNo) sh.getRange(rowNo, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
}
// 두 시트에서 사람이 고친 것을 찾아 맞춤 (30초에 한 번 · 관리요령 · MSDS 화면 · MSDS 목록을 열 때)
function guideSync_(force) {
  const cache = CacheService.getScriptCache();
  if (!force && cache.get('guideSync81')) return { n: 0, skip: true };
  cache.put('guideSync81', '1', 30);
  const sh0 = SS.getSheetByName(GUIDE_SHEET);
  if (!sh0 || sh0.getLastRow() < 2) return { n: 0 };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { n: 0, busy: true };
  const N = x => String(x == null ? '' : x).replace(/\r/g, '').trim();
  const log = [];
  try {
    const sh = guideSheet_(), rows = guideRows_(), top = chemTop_();
    rows.forEach(o => {
      const d = o.data, sy = d._sync, m = top.map[o.name];
      if (!sy || (m && !sy.ms)) { guideWrite_(sh, o._row, o.name, d, o.ok, o.src, o.at, top); return; }   // 처음: 고치는 칸 채우고 기준만 저장
      const now = { sig: o.sig, pic: o.cols[0], ppe: o.cols[1], eye: o.cols[2], skin: o.cols[3], inhal: o.cols[4], ingest: o.cols[5] };
      const gs = Object.keys(now).filter(k => N(now[k]) !== N((sy.gs || {})[k]));
      const ms = m && sy.ms ? ['icon', 'sig', 'em'].filter(k => m[k] !== null && N(m[k]) !== N(sy.ms[k])) : [];
      if (!gs.length && !ms.length) return;
      const nd = JSON.parse(JSON.stringify(d)); nd.aid = nd.aid || {};
      const push = { pic: false, sig: false, aid: [] }, why = [];
      const desc = {}; (d.pictos || []).forEach(x => { desc[x.code] = x.desc || ''; });
      // MSDS 목록 시트에서 고친 것 → 관리요령
      if (ms.indexOf('icon') >= 0 && gs.indexOf('pic') < 0) { nd.pictos = iconCodesAll_(m.icon).map(c => ({ code: c, desc: desc[c] || '' })); why.push('MSDS목록:그림문자'); }
      if (ms.indexOf('sig') >= 0 && gs.indexOf('sig') < 0) { nd.signal = m.sig; why.push('MSDS목록:신호어'); }
      if (ms.indexOf('em') >= 0) { const e = emParse_(m.em); GUIDE_AID_K.forEach(k => { if (k in e && gs.indexOf(k) < 0) nd.aid[k] = e[k]; }); why.push('MSDS목록:응급처치'); }
      // 관리요령 시트에서 고친 것 → 관리요령 + MSDS 목록 시트
      if (gs.indexOf('pic') >= 0) {
        const codes = []; String(now.pic || '').split(/[,·\n]/).forEach(x => { const c = ghsCode_(x); if (c && codes.indexOf(c) < 0) codes.push(c); });
        nd.pictos = codes.map(c => ({ code: c, desc: desc[c] || '' })); push.pic = true; why.push('관리요령:그림문자');
      }
      if (gs.indexOf('sig') >= 0) { nd.signal = now.sig; push.sig = true; why.push('관리요령:신호어'); }
      if (gs.indexOf('ppe') >= 0) { nd.ppe = guidePpeParse_(now.ppe); nd.ppeManual = true; why.push('관리요령:보호구'); }
      GUIDE_AID_K.forEach(k => { if (gs.indexOf(k) >= 0) { nd.aid[k] = N(now[k]); push.aid.push(k); } });
      if (push.aid.length) why.push('관리요령:응급처치');
      const g = guideNormalize_(nd);
      guidePushMsds_(top, o.name, g, push);
      guideWrite_(sh, o._row, o.name, g, o.ok, '시트 수정', '', top);
      log.push(o.name + ' (' + why.join(', ') + ')');
    });
  } finally { lock.releaseLock(); }
  if (log.length) try { console.log('[관리요령 시트 연동] ' + log.join(' / ')); } catch (_) {}
  return { n: log.length, log: log };
}

function guideOp_(req, s) {
  const isAdmin = !!s && s.role === 'admin';
  switch (req.op) {
    case 'guide.auto': return guideAuto_(req);
    case 'guide.lite': {   // v21.78 로그인 없이: 모든 물질의 보호구(착용 조건) · 응급처치만 가볍게 → MSDS 화면이 그림문자와 같이 바로 그림
      try { guideSync_(); } catch (e) { console.warn('guideSync', e); }   // v21.81 시트에서 고친 것 먼저 맞춤
      const out = {};
      guideRows_().forEach(o => { try { const g = guideNormalize_(o.data); out[o.name] = { ppe: g.ppe, aid: g.aid, ok: o.ok, signal: g.signal, pictos: g.pictos.map(x => ({ code: x.code })) }; } catch (_) {} });   // v21.80 관리자 확인한 그림문자 · 신호어도
      return { success: true, data: out, at: nowKst_() };
    }
    case 'guide.get': {   // 로그인 없이
      const want = Array.isArray(req.names) ? new Set(req.names.map(String)) : null;
      try { guideSync_(); } catch (e) { console.warn('guideSync', e); }   // v21.81
      const out = {};
      guideRows_().forEach(o => { if (!want || want.has(o.name)) { out[o.name] = Object.assign({ ok: o.ok, at: o.at, src: o.src }, o.data, { ppe: guideNormalize_(o.data).ppe }); delete out[o.name]._sync; } });   // v21.18 자동으로 읽은 것도 바로 출력 · v21.73 착용 조건은 지금 규칙으로
      return { success: true, data: out, ghs: GHS_NAMES };
    }
  }
  const deny = requireAdmin_(s);
  if (deny) return deny;
  switch (req.op) {
    case 'guide.extract': return guideExtract_(req);
    case 'guide.batch': return guideBatch_(req);   // v21.79 관리자: 아직 안 읽은 MSDS를 몇 개씩 미리 읽기
    case 'guide.save': {
      const name = String(req.name || '').trim();
      if (!name) return { success: false, error: '물질명이 없습니다' };
      try { guideSync_(true); } catch (e) { console.warn('guideSync', e); }   // v21.81 시트에서 먼저 고친 것이 있으면 맞춘 뒤 저장
      const g = guideNormalize_(req.data || {});
      const pushed = guidePut_(name, g, !!req.ok, '관리자 확인', true);
      delete g._sync;
      return { success: true, name: name, data: g, ok: !!req.ok, msds: pushed };   // msds: MSDS 목록 시트에서 고친 칸 (icon · sig · em)
    }
    case 'guide.delete': {
      const cur = guideRows_().find(o => o.name === String(req.name || '').trim());
      if (cur) guideSheet_().deleteRow(cur._row);
      return { success: true, deleted: cur ? 1 : 0 };
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

// ════════════════════════════════════════════════════════════════
// v21.11 유해화학물질 신규사용 · 중단 대장
//  · 처음 한 번 종이 대장(부서 · 물질명 · 사용일 · 중단일, 업체는 없어도 됨)을 올림 → 시트 '신규사용중단대장'
//  · 그 뒤 부서가 낸 화학물질 보고서(records/chem_records.json)는 '반영 대기' → 관리자 [승인]하면 대장에 적용, [반려]하면 대장은 그대로 · 부서에 사유 표시
//  · 같은 물질 = 부서 + 물질명 + 업체 (띄어쓰기 · 대소문자 · ㈜ · 괄호 안 표기 무시)
//    신규사용: 대장에 없으면 줄 추가 / 같은 업체 줄이 있으면 신규사용일 갱신 / 업체 미기재(종이 대장) · 다른 업체 줄과 겹치면 승인 때 고름(같은 제품 · 업체 변경 · 다른 물질)
//    사용중단: 줄을 지우지 않고 사용중단일 기록 (같은 이름 줄이 여러 개면 승인 때 고름)
//  · 줄마다 이력(JSON) — 종이 대장 · 보고서 번호 · 관리자 수정
//  · 보고서 처리 결과는 시트 '대장반영' (보고서 기록 JSON은 바꾸지 않음)
// ════════════════════════════════════════════════════════════════
const LEDGER_SHEET = '신규사용중단대장';
const LEDGER_HEADER = ['대장ID', '부서', '물질명', '업체', '신규사용일', '사용중단일', '상태', '출처', '최근변경', '이력(JSON)'];
const LEDGER_DEC_SHEET = '대장반영';
const LEDGER_DEC_HEADER = ['보고서ID', '문서번호', '제출일시', '부서', '구분', '물질명', '처리', '처리일시', '처리자', '사유', '결과'];

function clLedgerSheet_(name, header) {
  let sh = SS.getSheetByName(name);
  if (!sh) { sh = SS.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); sh.getRange('A:Z').setNumberFormat('@'); }
  return sh;
}
function clLedgerRead_(name, header) {
  const sh = SS.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, header.length).getDisplayValues().map((r, i) => {
    const o = { _row: i + 2 };
    header.forEach((h, j) => { o[h] = String(r[j] || '').trim(); });
    return o;
  });
}
function clLedgerRows_() {
  return clLedgerRead_(LEDGER_SHEET, LEDGER_HEADER).filter(o => o['대장ID']).map(o => {
    let hist = [];
    try { hist = JSON.parse(o['이력(JSON)'] || '[]'); } catch (_) {}
    return { _row: o._row, id: o['대장ID'], dept: o['부서'], name: o['물질명'], sup: o['업체'], start: o['신규사용일'], stop: o['사용중단일'],
             status: o['상태'], src: o['출처'], at: o['최근변경'], hist: Array.isArray(hist) ? hist : [] };
  });
}
function clLedgerWrite_(sh, o) {
  o.status = o.status === '삭제' ? '삭제' : (o.stop ? '중단' : '사용 중');
  const row = [o.id, o.dept, o.name, o.sup || '', o.start || '', o.stop || '', o.status, o.src || '', o.at || nowKst_().replace('T', ' '),
               JSON.stringify((o.hist || []).slice(-60))];
  if (o._row) sh.getRange(o._row, 1, 1, row.length).setValues([row.map(safeCell_)]);
  else { sh.appendRow(row.map(safeCell_)); o._row = sh.getLastRow(); }
}
function clLedgerNewId_() { return 'L' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') + '-' + Math.random().toString(36).slice(2, 7).toUpperCase(); }
// v21.18 출처: 시스템으로 제출된 화학물질 보고서 → '화학물질 보고서 · 번호 · 부서 제출 날짜'
function clLedgerRepSrc_(r, dept) {
  const d = String(r.submitted || '').slice(0, 10);
  return '화학물질 보고서 · ' + (r.docNo || r.recordId || '') + ' · ' + (dept || r.dept || '') + (d ? ' 제출 ' + d : '');
}
function clLedgerHist_(o, act, detail, ref, by) {
  o.hist = o.hist || [];
  o.hist.push({ at: nowKst_().replace('T', ' '), act: act, detail: detail || '', ref: ref || '', by: by || '보건관리자' });
  o.at = nowKst_().replace('T', ' ');
}
// 이름 맞추기: 띄어쓰기 · 대소문자 · 괄호 안 표기 무시 / 업체: ㈜ · (주) · 주식회사 무시
function clLedgerNormName_(v) { return String(v || '').replace(/\([^)]*\)|\[[^\]]*\]/g, '').replace(/[\s·.,_\-]/g, '').toLowerCase(); }
function clLedgerNormSup_(v) { return String(v || '').replace(/㈜|\(주\)|주식회사|\(유\)|유한회사|co\.?,?\s*ltd\.?|inc\.?/gi, '').replace(/[\s·.,_\-()]/g, '').toLowerCase(); }
// 보고서 공급업체 칸 'A사(051-…), B사' → 첫 업체 이름
function clLedgerSupOf_(v) {
  const first = String(v || '').split(/,\s*/)[0] || '';
  return first.replace(/\([^)]*\d[^)]*\)\s*$/, '').trim();
}
// 날짜: 2019.3.4 · 19-03-04 · 2019년 3월 4일 · 2019/3/4 → 2019-03-04 (모르면 '')
function clLedgerDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const t = String(v || '').trim();
  if (!t) return '';
  const m = t.match(/^(\d{2,4})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})/);
  if (!m) return '';
  let y = +m[1]; if (y < 100) y += 2000;
  const mo = +m[2], d = +m[3];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}
function clLedgerPrevDay_(d) {
  const t = new Date(d + 'T00:00:00+09:00');
  if (isNaN(t)) return d;
  return Utilities.formatDate(new Date(t.getTime() - 86400000), TZ, 'yyyy-MM-dd');
}

// 부서가 낸 화학물질 보고서 (서버 저장소의 records/chem_records.json)
function clLedgerReports_() {
  const f = getFile_('records/chem_records.json');
  if (!f) return [];
  let d;
  try { d = JSON.parse(f.getBlob().getDataAsString('UTF-8')); } catch (_) { return []; }
  const list = Array.isArray(d) ? d : (d && Array.isArray(d.records) ? d.records : []);
  return list.filter(r => r && r.recordId && !r._deleted && !r.deleted);
}
function clLedgerSides_(r) {
  const out = [];
  if (r.isStop && (r.stopProduct || r.product)) out.push({ side: 'stop', dept: r.stopDept || r.dept || '', name: r.stopProduct || r.product || '', date: clLedgerDate_(r.stopDate || r.date || ''), sup: clLedgerSupOf_(r.stopSups) });
  if (r.isNew && (r.newProduct || r.product)) out.push({ side: 'new', dept: r.newDept || r.dept || '', name: r.newProduct || r.product || '', date: clLedgerDate_(r.newDate || r.date || ''), sup: clLedgerSupOf_(r.newSups) });
  return out;
}

// 보고서 하나를 대장에 어떻게 반영할지 (사용중단 먼저 → 신규사용)
//  반환 sides: [{side, dept, name, date, sup, act, rowId, ask, cands, def}]
//   act: stop | update | add | addStopped | ask
function clLedgerPlan_(r, rows) {
  const live = rows.filter(o => o.status !== '삭제');
  const same = x => o => sameDept_(o.dept, x.dept) && clLedgerNormName_(o.name) === clLedgerNormName_(x.name);
  const stopped = {};
  return clLedgerSides_(r).map(x => {
    const cand = live.filter(same(x)).filter(o => !o.stop && !stopped[o.id]);
    const brief = o => ({ id: o.id, sup: o.sup, start: o.start });
    if (x.side === 'stop') {
      let c = cand;
      if (x.sup && c.length > 1) { const m = c.filter(o => !o.sup || clLedgerNormSup_(o.sup) === clLedgerNormSup_(x.sup)); if (m.length) c = m; }
      if (c.length === 1) { stopped[c[0].id] = 1; return Object.assign(x, { act: 'stop', rowId: c[0].id, start: c[0].start || '' }); }   // v21.68 반영 대기 줄에 신규사용일도
      if (!c.length) return Object.assign(x, { act: 'addStopped' });
      return Object.assign(x, { act: 'ask', ask: 'pickStop', cands: c.map(brief), def: c[0].id });
    }
    const exact = x.sup ? cand.filter(o => o.sup && clLedgerNormSup_(o.sup) === clLedgerNormSup_(x.sup)) : [];
    if (exact.length) return Object.assign(x, { act: 'update', rowId: exact[0].id });
    if (!cand.length) return Object.assign(x, { act: 'add' });
    if (!x.sup && cand.length === 1) return Object.assign(x, { act: 'update', rowId: cand[0].id });
    // 업체 미기재(종이 대장) · 다른 업체 줄과 이름이 겹침 → 승인 때 고름
    const c0 = cand.find(o => !o.sup) || cand[0];
    return Object.assign(x, { act: 'ask', ask: 'sameOrChanged', cands: cand.map(brief), def: c0.id, defMode: c0.sup ? 'changed' : 'same', defStop: x.date ? clLedgerPrevDay_(x.date) : '' });
  });
}

/* v21.70 반영 대기(승인 전) 보고서를 대장 표에서 바로 고침 → 보고서 기록(records/chem_records.json)에 저장
   · 보고서 보기 · PDF · 출력물은 기록으로 다시 그리므로 고친 값으로 나옴 · 승인 때 고친 값으로 대장에 반영
   · side stop: 부서 · 물질명 · 사용중단일 · 신규사용일(대장 신규사용일과 다르면 승인 때 대장 줄도 고침) / side new: 부서 · 물질명 · 신규사용일
   · adminEdited: 부서 PC에 남은 예전 사본이 다시 올라와도 덮어쓰지 않음 · editLog에 누가 · 언제 · 무엇을 */
function clLedgerEditReport_(req, by) {
  const path = 'records/chem_records.json';
  const side = req.side === 'new' ? 'new' : 'stop';
  if (clLedgerDecisions_()[req.recordId]) return { success: false, error: '이미 처리한 보고서는 고칠 수 없습니다 — 대장 줄을 고치세요' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  try {
    const f = getFile_(path);
    if (!f) return { success: false, error: '보고서 기록 파일이 없습니다' };
    const data = JSON.parse(f.getBlob().getDataAsString('UTF-8') || '[]'), list = recordList_(data, RECORD_FILES[path]);
    const r = list.find(x => x && x.recordId === req.recordId);
    if (!r) return { success: false, error: '보고서를 찾지 못했습니다' };
    const t = (v, n) => String(v == null ? '' : v).trim().slice(0, n || 120);
    const P = side === 'new' ? 'new' : 'stop';
    const before = { dept: r[P + 'Dept'] || r.dept || '', name: r[P + 'Product'] || r.product || '', date: r[P + 'Date'] || '', start: r.newDate || '' };
    const next = { dept: req.dept != null ? t(req.dept, 40) : before.dept, name: req.name != null ? t(req.name) : before.name,
                   date: req.date != null ? clLedgerDate_(req.date) : before.date, start: side === 'stop' && req.start != null ? clLedgerDate_(req.start) : before.start };
    if (!next.dept || !next.name) return { success: false, error: '부서와 물질명을 적어 주세요' };
    const label = { dept: '부서', name: '물질명', date: side === 'new' ? '신규사용일' : '사용중단일', start: '신규사용일' };
    const keys = side === 'stop' ? ['dept', 'name', 'date', 'start'] : ['dept', 'name', 'date'];
    const diff = keys.filter(k => (before[k] || '') !== (next[k] || '')).map(k => label[k] + ' ' + (before[k] || '—') + ' → ' + (next[k] || '—'));
    if (!diff.length) return { success: true, same: true };
    r[P + 'Dept'] = next.dept; r[P + 'Product'] = next.name; r[P + 'Date'] = next.date;
    if (side === 'stop') { r.newDate = next.start; r.newDateSet = true; if (!r.newProduct) r.newProduct = next.name; r.newDept = next.dept; }
    if (!(r.isNew && r.isStop) || side === 'new') { r.dept = next.dept; r.product = next.name; r.date = next.date; }
    r.adminEdited = true;
    r.editLog = (Array.isArray(r.editLog) ? r.editLog : []).concat([{ at: nowKst_(), by: by, what: diff.join(' · ') }]).slice(-30);
    writeFile_(path, Utilities.newBlob(JSON.stringify(recordShape_(data, list, RECORD_FILES[path]))).getBytes(), 'application/json', '');
    return { success: true, diff: diff };
  } finally { lock.releaseLock(); }
}

function clLedgerDecisions_() {
  const out = {};
  clLedgerRead_(LEDGER_DEC_SHEET, LEDGER_DEC_HEADER).forEach(o => { if (o['보고서ID']) out[o['보고서ID']] = o; });
  return out;
}
function clLedgerFrom_() { return PROPS.getProperty('LEDGER_FROM') || ''; }
// 반영 대기: 대장 시작일 뒤에 제출됐고 아직 처리(승인 · 반려 · 제외) 안 된 보고서
function clLedgerPending_(rows, dec) {
  const from = clLedgerFrom_();
  if (!from) return [];
  return clLedgerReports_().filter(r => !dec[r.recordId] && String(r.submitted || '') >= from)
    .sort((a, b) => String(a.submitted).localeCompare(String(b.submitted)))
    .map(r => ({ recordId: r.recordId, docNo: r.docNo || '', submitted: r.submitted || '', tag: r.tag || '', writer: r.name || r.newWriter || r.stopWriter || '',
                 sides: clLedgerPlan_(r, rows).map(x => x.side === 'stop' && r.newDateSet ? Object.assign(x, { start: r.newDate || '', startSet: true }) : x), edited: !!r.adminEdited }));   // v21.70
}

function clLedgerApprove_(req, by) {
  const r = clLedgerReports_().find(x => x.recordId === req.recordId);
  if (!r) return { success: false, error: '보고서를 찾지 못했습니다 (삭제됐을 수 있음)' };
  if (clLedgerDecisions_()[r.recordId]) return { success: false, error: '이미 처리한 보고서입니다' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  try {
    const sh = clLedgerSheet_(LEDGER_SHEET, LEDGER_HEADER);
    const rows = clLedgerRows_();
    const byId = {}; rows.forEach(o => { byId[o.id] = o; });
    const ref = (r.docNo || r.recordId) + (r.tag ? ' · ' + r.tag : '');
    const ch = req.choices || {};
    const done = [];
    const addRow = (x, start, stop, why) => {
      const o = { id: clLedgerNewId_(), dept: x.dept, name: x.name, sup: x.sup, start: start || '', stop: stop || '', src: clLedgerRepSrc_(r, x.dept), hist: [] };
      clLedgerHist_(o, why, (start ? '신규사용일 ' + start : '') + (stop ? (start ? ' · ' : '') + '사용중단일 ' + stop : ''), ref, by);
      clLedgerWrite_(sh, o); rows.push(o); byId[o.id] = o;
      return o;
    };
    const plan = clLedgerPlan_(r, rows);
    plan.forEach(x => {
      let act = x.act, rowId = x.rowId, mode = '';
      if (act === 'ask') {
        const c = ch[x.side] || {};
        rowId = x.cands.some(k => k.id === c.rowId) ? c.rowId : x.def;
        if (x.ask === 'pickStop') act = 'stop';
        else { mode = ['same', 'changed', 'different'].indexOf(c.mode) >= 0 ? c.mode : x.defMode; act = mode === 'same' ? 'update' : mode === 'changed' ? 'changed' : 'add'; }
      }
      const o = byId[rowId];
      if (act === 'stop' && o) {
        const d = x.date || todayKst_();
        clLedgerHist_(o, '사용중단일 기록', '사용중단일 ' + (o.stop || '—') + ' → ' + d, ref, by);
        o.stop = d;
        const ns = r.newDateSet ? clLedgerDate_(r.newDate) : '';   // v21.70 관리자가 보고서에서 고친 신규사용일
        if (ns && ns !== o.start) { clLedgerHist_(o, '신규사용일 고침', '신규사용일 ' + (o.start || '—') + ' → ' + ns + ' (보고서에서 고침)', ref, by); o.start = ns; }
        clLedgerWrite_(sh, o); done.push(x.name + ' 중단일 ' + d);
      } else if (act === 'update' && o) {
        const fill = !o.sup && x.sup;
        clLedgerHist_(o, fill ? '같은 제품 · 업체 채움' : '신규사용일 갱신', (fill ? '업체 ' + x.sup + ' · ' : '') + '신규사용일 ' + (o.start || '—') + ' → ' + (x.date || o.start), ref, by);
        if (fill) o.sup = x.sup;
        if (x.date) o.start = x.date;
        clLedgerWrite_(sh, o); done.push(x.name + ' 사용일 ' + o.start);   // v21.18 출처(처음 들어온 곳)는 그대로 — 바뀐 내용은 이력에
      } else if (act === 'changed' && o) {
        const sd = clLedgerDate_((ch[x.side] || {}).stopDate) || x.defStop || x.date || todayKst_();
        clLedgerHist_(o, '업체 변경으로 중단', (o.sup || '업체 미기재') + ' → ' + (x.sup || '새 업체') + ' · 사용중단일 ' + sd, ref, by);
        o.stop = sd; clLedgerWrite_(sh, o);
        const n = addRow(Object.assign({}, x, { name: o.name }), x.date, '', '업체 변경으로 추가');   // 물질명은 대장 줄과 같게
        n.hist[n.hist.length - 1].detail += ' · 이전 줄 ' + o.id; clLedgerWrite_(sh, n);
        done.push(x.name + ' 업체 변경');
      } else if (act === 'addStopped') {
        addRow(x, r.newDateSet ? clLedgerDate_(r.newDate) : '', x.date || todayKst_(), '대장에 없던 물질 · 중단으로 추가'); done.push(x.name + ' 중단(새 줄)');
      } else {
        addRow(x, x.date, '', mode === 'different' ? '다른 물질로 추가' : '새 물질 추가'); done.push(x.name + ' 추가');
      }
    });
    plan.forEach(x => { try { const m = clChemDept_(x.name, x.dept, x.side === 'new'); if (m) done.push(m); } catch (e) { done.push('MSDS 목록 부서 칸 반영 실패: ' + e.message); } });   // v21.19
    clLedgerSheet_(LEDGER_DEC_SHEET, LEDGER_DEC_HEADER).appendRow([r.recordId, r.docNo || '', r.submitted || '', r.dept || '', r.tag || '', r.product || '',
      '승인', nowKst_().replace('T', ' '), by, '', done.join(' / ')].map(safeCell_));
    return { success: true, done: done };
  } finally { lock.releaseLock(); }
}

// v21.18 종이 대장 PDF · 사진(스캔 포함)을 AI로 읽어 표로 (미리보기에서 확인한 뒤 넣음)
const LEDGER_READ_PROMPT = [
  '첨부한 문서는 병원의 「유해화학물질 신규사용 · 사용중단 대장」(종이 대장을 스캔하거나 출력한 것)이다.',
  '표의 줄마다 부서, 물질명(제품명), 업체(제조사 · 공급업체가 적혀 있으면), 사용일(신규사용일), 중단일(사용중단일)을 읽어 JSON으로만 답하라.',
  '부서가 표 위 제목 · 머리말에만 적혀 있으면(부서별 한 장) 그 부서를 모든 줄에 채워라. 여러 쪽이면 모든 쪽을 읽어라.',
  '읽을 수 없는 칸은 빈 문자열. 날짜는 적힌 그대로 옮기되 가능하면 YYYY-MM-DD. 제목 줄 · 합계 · 서명란은 빼라. 추측하지 마라.',
  '{"rows":[{"dept":"부서","name":"물질명","sup":"업체","start":"사용일","stop":"중단일"}],"warnings":["읽기 어려웠던 부분"]}'
].join('\n');
function clLedgerReadFile_(req) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, error: 'AI 키가 없어 PDF · 사진을 읽을 수 없습니다 — 엑셀로 옮기거나 표를 붙여넣어 주세요' };
  const b64 = String(req.content || '').replace(/^data:[^,]*,/, '');
  if (!b64) return { success: false, error: '파일이 없습니다' };
  if (b64.length * 0.75 > AI_MAX_BYTES) return { success: false, error: '파일이 너무 큽니다 (15MB 이하)' };
  const mime = /^image\/(png|jpeg|webp)$/.test(String(req.mime || '')) ? String(req.mime) : 'application/pdf';
  const body = { contents: [{ parts: [{ inline_data: { mime_type: mime, data: b64 } }, { text: LEDGER_READ_PROMPT }] }],
                 generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) return { success: false, error: geminiErr_(r, '') };
  const text = aiText_(j);
  let d;
  try { d = aiJson_(text); }
  catch (_) { return { success: false, error: 'AI가 대장을 읽었지만 표로 정리하지 못했습니다 — 다시 시도하거나 엑셀로 올려 주세요' }; }
  const t = v => String(v == null ? '' : v).trim().slice(0, 120);
  const rows = (Array.isArray(d.rows) ? d.rows : []).slice(0, 3000).map(x => ({ dept: t(x.dept), name: t(x.name), sup: t(x.sup), start: t(x.start), stop: t(x.stop) }))
    .filter(x => x.dept || x.name);
  return { success: true, rows: rows, model: r.model, warnings: (Array.isArray(d.warnings) ? d.warnings : []).map(t).slice(0, 10) };
}

// ════════════════════════════════════════════════════════════════
// v21.19 화학물질 보고서(신규사용): 부서가 업체 MSDS(PDF · 사진)를 올리면 AI로 읽어 보고서 칸을 미리 채움
//  · 제품명(상표명 그대로) · 공급업체 · 연락처 · 권고 용도 · 구성성분(한글 이름 + 원어 · CAS · 함유량)
//  · 외국어 MSDS는 한글로 번역 (lang 으로 알려 줌 → 화면에서 '한글 MSDS도 요청' 안내)
//  · 부서 로그인 필요 · 병원 전체 하루 CHEM_READ_LIMIT 회 · AI에는 MSDS 파일만 보냄
// ════════════════════════════════════════════════════════════════
const CHEM_READ_LIMIT = 50;   // 기본값 — 스크립트 속성 CHEM_READ_LIMIT 에 숫자를 넣으면 그 값
const CHEM_READ_PROMPT = [
  '첨부한 문서는 화학제품의 물질안전보건자료(MSDS, SDS)다. 한국어가 아닐 수 있다(영어 · 일본어 · 중국어 등).',
  '병원 「화학물질 신규사용 보고서」 칸에 넣을 값만 JSON으로 답하라. 문서에 없는 값은 빈 문자열, 추측하지 마라.',
  '- lang: 문서 언어(한국어/영어/일본어/중국어/기타)',
  '- product: 1번 제품명. 상표명이므로 번역하지 말고 문서 그대로.',
  '- supplier: 1번 공급자(국내 공급자가 있으면 그것, 없으면 제조사) 이름 · 긴급전화번호(없으면 대표 전화)',
  '- usage: 1번 권고 용도를 한국어로(외국어면 번역), 짧게',
  '- comps: 3번 구성성분. nameKo는 한국어 물질명(외국어면 흔히 쓰는 한국어 화학물질명으로 번역), nameOrig는 문서에 적힌 원래 이름(한국어 문서면 빈 문자열), cas는 그대로(영업비밀이면 "영업비밀"), amount는 함유량 표기 그대로',
  '{"lang":"","product":"","supplier":{"name":"","tel":""},"usage":"","comps":[{"nameKo":"","nameOrig":"","cas":"","amount":""}],"warnings":["읽기 어려웠던 부분"]}'
].join('\n');
function chemReadMsds_(req, s) {
  const deny = requireLogin_(s);
  if (deny) return deny;
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, error: 'AI 설정이 아직 안 되어 자동으로 채울 수 없습니다 — 직접 입력해 주세요' };
  const b64 = String(req.content || '').replace(/^data:[^,]*,/, '');
  if (!b64) return { success: false, error: '파일이 없습니다' };
  if (b64.length * 0.75 > AI_MAX_BYTES) return { success: false, error: '파일이 너무 큽니다 (15MB 이하)' };
  const mime = /^image\/(png|jpeg|webp)$/.test(String(req.mime || '')) ? String(req.mime) : 'application/pdf';
  const cache = CacheService.getScriptCache(), dayKey = 'chem_read_' + todayKst_();
  const n = parseInt(cache.get(dayKey) || '0', 10);
  const limit = parseInt(PROPS.getProperty('CHEM_READ_LIMIT') || '', 10) || CHEM_READ_LIMIT;
  if (n >= limit) return { success: false, limit: true, error: '오늘 자동 채우기 횟수를 다 썼습니다 — 직접 입력해 주세요 (보고서 제출은 그대로 됩니다)' };
  cache.put(dayKey, String(n + 1), 86400);
  const body = { contents: [{ parts: [{ inline_data: { mime_type: mime, data: b64 } }, { text: CHEM_READ_PROMPT }] }],
                 generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) return { success: false, error: geminiErr_(r, '') };
  const text = aiText_(j);
  let d;
  try { d = aiJson_(text); }
  catch (_) { return { success: false, error: 'MSDS를 읽었지만 칸으로 정리하지 못했습니다 — 직접 입력해 주세요' }; }
  const t = (v, k) => String(v == null ? '' : v).trim().slice(0, k || 120);
  const sup = d.supplier || {};
  const data = { lang: t(d.lang, 20), product: t(d.product), supplier: { name: t(sup.name), tel: t(sup.tel, 40) }, usage: t(d.usage, 200),
    comps: (Array.isArray(d.comps) ? d.comps : []).map(c => ({ nameKo: t(c && c.nameKo), nameOrig: t(c && c.nameOrig), cas: t(c && c.cas, 30), amount: t(c && c.amount, 30) }))
      .filter(c => c.nameKo || c.nameOrig || c.cas).slice(0, 15),
    warnings: (Array.isArray(d.warnings) ? d.warnings : []).map(x => t(x, 200)).filter(Boolean).slice(0, 6) };
  return { success: true, data: data, model: r.model, left: Math.max(0, limit - n - 1) };
}

// v21.19 대장 승인 때 MSDS 목록(chemicals) '부서' 칸도 맞춤 → MSDS 관리 · 교육일지 물질 목록 · 관리요령 요약형이 따라 바뀜
//  · 중단: 그 부서만 뺌 (마지막 부서까지 빠지면 줄은 지우지 않고 메모에 '[사용중단 날짜]')
//  · 신규: MSDS 목록에 이미 있는 물질이면 그 부서를 더함 (처음 보는 물질은 AI MSDS 검토에서 관리자가 추가)
//  · 이름은 그대로 같은 줄 우선, 없으면 띄어쓰기 · 괄호를 뺀 이름이 하나만 같을 때만 (같은 이름 여러 줄이면 손대지 않음)
function clChemDept_(name, dept, add) {
  const sh = findChemSheet_();
  if (!sh || !name || !dept) return '';
  const { C } = chemCols_(sh);
  if (C.name < 0 || C.dept < 0) return '';
  const last = sh.getLastRow(); if (last < 2) return '';
  const v = sh.getRange(1, 1, last, sh.getLastColumn()).getValues();
  const nm = r => String(v[r][C.name] || '').trim();
  let rows = [];
  for (let r = 1; r < v.length; r++) if (nm(r) && nm(r) === String(name).trim()) rows.push(r);
  if (!rows.length) { const k = clLedgerNormName_(name); for (let r = 1; r < v.length; r++) if (nm(r) && clLedgerNormName_(nm(r)) === k) rows.push(r); }
  if (!rows.length) return add ? 'MSDS 목록에 없는 물질 — AI MSDS 검토에서 추가해 주세요' : '';
  if (rows.length > 1) return 'MSDS 목록에 비슷한 이름 ' + rows.length + '줄 — 부서 칸은 직접 고쳐 주세요';
  const r = rows[0], name0 = nm(r);
  const cur = String(v[r][C.dept] || '').split(/\s*[,·ㆍ]\s*/).map(x => x.trim()).filter(Boolean);
  const has = cur.some(d => sameDept_(d, dept));
  const memo = C.memo >= 0 ? String(v[r][C.memo] || '') : '';
  const STOPM = /\s*\[사용중단[^\]]*\]/g;
  if (add) {
    if (has) return '';
    sh.getRange(r + 1, C.dept + 1).setValue(safeCell_(cur.concat([dept]).join(',')));
    if (C.memo >= 0 && STOPM.test(memo)) sh.getRange(r + 1, C.memo + 1).setValue(safeCell_(memo.replace(STOPM, '').trim()));
    return 'MSDS 목록 ' + name0 + ' 부서 칸에 ' + dept + ' 더함';
  }
  if (!has) return '';
  const nx = cur.filter(d => !sameDept_(d, dept));
  sh.getRange(r + 1, C.dept + 1).setValue(safeCell_(nx.join(',')));
  if (!nx.length && C.memo >= 0) sh.getRange(r + 1, C.memo + 1).setValue(safeCell_((memo.replace(STOPM, '') + ' [사용중단 ' + todayKst_() + ']').trim()));
  return 'MSDS 목록 ' + name0 + ' 부서 칸에서 ' + dept + ' 뺌' + (nx.length ? '' : ' (쓰는 부서 없음 — 메모에 사용중단)');
}

function clLedgerOp_(req, s) {
  if (req.op === 'ledger.info') {   // v21.68 부서: 사용중단 보고서에 채울 신규사용일 · 업체 (대장에서 우리 부서 · 그 물질 줄, 쓰는 중인 줄 먼저)
    const deny = requireLogin_(s);
    if (deny) return deny;
    const dept = s.role === 'admin' ? String(req.dept || '') : s.dept, k = clLedgerNormName_(req.name);
    if (!k || !dept) return { success: true, start: '', sup: '' };
    const rows = clLedgerRows_().filter(o => o.status !== '삭제' && sameDept_(o.dept, dept) && clLedgerNormName_(o.name) === k)
      .sort((a, b) => (a.stop ? 1 : 0) - (b.stop ? 1 : 0) || String(b.start || '').localeCompare(String(a.start || '')));
    return { success: true, start: rows[0] ? rows[0].start || '' : '', sup: rows[0] ? rows[0].sup || '' : '' };
  }
  if (req.op === 'ledger.mine') {   // 부서: 우리 부서 보고서의 대장 반영 상태 (반려 사유)
    const deny = requireLogin_(s);
    if (deny) return deny;
    const dec = clLedgerDecisions_(), from = clLedgerFrom_(), out = {};
    clLedgerReports_().forEach(r => {
      if (s.role !== 'admin' && !sameDept_(r.dept || r.newDept || r.stopDept, s.dept)) return;
      const d = dec[r.recordId];
      if (d) out[r.recordId] = { status: d['처리'] === '승인' ? '대장 반영' : d['처리'], reason: d['사유'], at: d['처리일시'] };
      else if (from && String(r.submitted || '') >= from) out[r.recordId] = { status: '반영 대기' };
    });
    return { success: true, data: out };
  }
  const deny = requireAdmin_(s);
  if (deny) return deny;
  const by = '보건관리자';
  switch (req.op) {
    case 'ledger.list': {
      const rows = clLedgerRows_(), dec = clLedgerDecisions_();
      return { success: true, from: clLedgerFrom_(), rows: rows.filter(o => o.status !== '삭제').map(o => { const c = Object.assign({}, o); delete c._row; return c; }),
               pending: clLedgerPending_(rows, dec) };
    }
    case 'ledger.start': {   // 이 날짜(제출일시) 뒤에 낸 보고서부터 반영 대기
      const d = clLedgerDate_(req.from) || todayKst_();
      PROPS.setProperty('LEDGER_FROM', d);
      return { success: true, from: d };
    }
    case 'ledger.import': {
      const list = (Array.isArray(req.rows) ? req.rows : []).slice(0, 3000);
      if (!list.length) return { success: false, error: '넣을 줄이 없습니다' };
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
      try {
        const sh = clLedgerSheet_(LEDGER_SHEET, LEDGER_HEADER);
        const rows = clLedgerRows_().filter(o => o.status !== '삭제');
        const key = o => normDept_(o.dept) + '|' + clLedgerNormName_(o.name) + '|' + clLedgerNormSup_(o.sup) + '|' + (o.start || '');
        const seen = {}; rows.forEach(o => { seen[key(o)] = 1; });
        let added = 0, skipped = 0, bad = 0;
        const out = [];
        list.forEach(x => {
          const o = { dept: String(x.dept || '').trim().slice(0, 40), name: String(x.name || '').trim().slice(0, 120), sup: String(x.sup || '').trim().slice(0, 80),
                      start: clLedgerDate_(x.start), stop: clLedgerDate_(x.stop) };
          if (!o.dept || !o.name) { bad++; return; }
          if (seen[key(o)]) { skipped++; return; }
          seen[key(o)] = 1;
          o.id = clLedgerNewId_(); o.src = '종이 대장' + (req.file ? ' · ' + String(req.file).slice(0, 80) : ''); o.hist = [];
          clLedgerHist_(o, '종이 대장에서 올림', (req.file ? String(req.file).slice(0, 80) + ' · ' : '') + '사용일 ' + (o.start || '—') + (o.stop ? ' · 중단일 ' + o.stop : ''), '', by);
          o.status = o.stop ? '중단' : '사용 중'; o.at = nowKst_().replace('T', ' ');
          out.push([o.id, o.dept, o.name, o.sup, o.start, o.stop, o.status, o.src, o.at, JSON.stringify(o.hist)].map(safeCell_));
          added++;
        });
        if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, LEDGER_HEADER.length).setValues(out);
        if (!clLedgerFrom_()) PROPS.setProperty('LEDGER_FROM', clLedgerDate_(req.from) || todayKst_());
        return { success: true, added: added, skipped: skipped, bad: bad, from: clLedgerFrom_() };
      } finally { lock.releaseLock(); }
    }
    case 'ledger.readFile': return clLedgerReadFile_(req);
    case 'ledger.approve': return clLedgerApprove_(req, by);
    case 'ledger.reject': case 'ledger.skip': {
      const reason = String(req.reason || '').trim().slice(0, 300);
      if (req.op === 'ledger.reject' && !reason) return { success: false, error: '반려 사유를 적어 주세요' };
      const r = clLedgerReports_().find(x => x.recordId === req.recordId);
      if (!r) return { success: false, error: '보고서를 찾지 못했습니다' };
      if (clLedgerDecisions_()[r.recordId]) return { success: false, error: '이미 처리한 보고서입니다' };
      clLedgerSheet_(LEDGER_DEC_SHEET, LEDGER_DEC_HEADER).appendRow([r.recordId, r.docNo || '', r.submitted || '', r.dept || '', r.tag || '', r.product || '',
        req.op === 'ledger.reject' ? '반려' : '제외', nowKst_().replace('T', ' '), by, reason, '대장 변경 없음'].map(safeCell_));
      return { success: true };
    }
    case 'ledger.editReport': return clLedgerEditReport_(req, by);   // v21.70 반영 대기 보고서를 표에서 바로 고침
    case 'ledger.report': { const r = clLedgerReports_().find(x => x.recordId === req.recordId); return r ? { success: true, data: r } : { success: false, error: '보고서를 찾지 못했습니다' }; }   // v21.70 보고서 보기용 최신 기록
    case 'ledger.add': case 'ledger.edit': case 'ledger.delete': {
      const sh = clLedgerSheet_(LEDGER_SHEET, LEDGER_HEADER);
      const rows = clLedgerRows_();
      let o = req.op === 'ledger.add' ? { id: clLedgerNewId_(), src: '관리자 추가', hist: [] } : rows.find(x => x.id === req.id);
      if (!o) return { success: false, error: '대장 줄을 찾지 못했습니다' };
      if (req.op === 'ledger.delete') {
        clLedgerHist_(o, '관리자 삭제', String(req.reason || '').slice(0, 200), '', by);
        o.status = '삭제'; clLedgerWrite_(sh, o);
        return { success: true };
      }
      const v = { dept: String(req.dept != null ? req.dept : o.dept || '').trim().slice(0, 40), name: String(req.name != null ? req.name : o.name || '').trim().slice(0, 120),
                  sup: String(req.sup != null ? req.sup : o.sup || '').trim().slice(0, 80),
                  start: req.start != null ? clLedgerDate_(req.start) : o.start, stop: req.stop != null ? clLedgerDate_(req.stop) : o.stop };
      if (!v.dept || !v.name) return { success: false, error: '부서와 물질명을 적어 주세요' };
      const diff = ['dept', 'name', 'sup', 'start', 'stop'].filter(k => (o[k] || '') !== (v[k] || ''))
        .map(k => ({ dept: '부서', name: '물질명', sup: '업체', start: '신규사용일', stop: '사용중단일' }[k]) + ' ' + (o[k] || '—') + ' → ' + (v[k] || '—'));
      if (req.op === 'ledger.edit' && !diff.length) return { success: true, same: true };
      Object.assign(o, v);
      clLedgerHist_(o, req.op === 'ledger.add' ? '관리자 추가' : '관리자 수정', req.op === 'ledger.add' ? '신규사용일 ' + (v.start || '—') + (v.stop ? ' · 사용중단일 ' + v.stop : '') : diff.join(' · '), '', by);
      clLedgerWrite_(sh, o);
      return { success: true, id: o.id };
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

// ════════════════════════════════════════════════════════════════
// v21.1 AI 도우미 (묻고 답하기) · 안전보건공단 OPEN API · 법령 본문 검색
//  · 신규입사자 · 부서 · 관리자가 앱 사용법 · 교육내용 · MSDS · 법령을 바로 물어봄
//  · 답의 근거: ① 질문 · 답 (시트 'AI도우미_FAQ' — 관리자 화면 설정에서 고침, 처음엔 HELP_GUIDE 기본값) ② 화면이 보낸 MSDS 요약 ③ 법령 조문 본문(국가법령정보 OPEN API)
//              ④ 안전보건공단 자료 · 재해사례(공공데이터포털 OPEN API) — 출처를 함께 돌려줌
//  · 개인정보: 질문의 전화번호 · 주민번호 모양은 가려서 보냄 · 사람 이름 · 환자 정보는 적지 않도록 화면에서 안내
//  · 공단 API 키: 스크립트 속성 KOSHA_KEY (관리자 화면 설정 또는 시트 메뉴 ⑦) — 화면에는 저장하지 않음
//  · API 기록: 스크립트 속성 DATA_APIS (신청한 API 이름 · End Point · 변수 · 활용기간 · 메모, 관리자 화면 설정 → API 기록에서 추가 · [시험 조회])
// ════════════════════════════════════════════════════════════════
const HELP_ANON_LIMIT = 150;   // 로그인 없이 하루 전체 질문 수
const HELP_DEPT_LIMIT = 60;    // 부서별 하루 질문 수
// 공공데이터포털 API 기록 (스크립트 속성 DATA_APIS): 신청한 API를 줄마다 기록 · 켜진 것만 AI 도우미 · 위험성평가에 씀
//  kind: 자료 | 재해사례 | 법령 | 기타 — 인증키는 포털 계정 하나에 하나(KOSHA_KEY)라 모든 줄이 같이 씀
const DATA_API_KINDS = ['자료', '재해사례', '법령', '기타'];
const DATA_API_DEFAULTS = [
  { id: 'media', name: '한국산업안전보건공단_안전보건자료 링크서비스', url: 'https://apis.data.go.kr/B552468/selectMediaList01', kw: 'keyword', extra: '',
    kind: '자료', use: true, from: '2026-10-23', to: '2028-10-23', memo: '참고문서: 13. 안전보건자료 링크서비스_오픈API활용가이드.docx' },
  { id: 'disaster', name: '한국산업안전보건공단_국내재해사례 게시판 정보 조회서비스', url: '', kw: 'keyword', extra: 'callApiId=',
    kind: '재해사례', use: false, from: '', to: '', memo: '활용신청 후 요청주소 · callApiId 넣기' }
];
// 기본 질문 · 답 (시트 'AI도우미_FAQ'가 비어 있을 때 처음 한 번 채워 넣음 → 그 뒤로는 관리자 화면에서 고침)
//  [질문, 답, 빠른질문(화면 단추로 보여 줄지)]
const HELP_GUIDE = [
  ['로그인은 어떻게 하나요? 부서 PIN을 모르면?', '오른쪽 위 [부서 / 관리자 로그인]을 누르고 [부서]에서 부서를 고른 뒤 부서 PIN을 넣습니다. 로그인은 12시간 유지되고 5회 틀리면 15분 잠깁니다. PIN을 모르면 보건관리실 내선 3293 · 3034로 문의합니다. 보건관리자는 같은 창에서 [관리자]를 눌러 비밀번호로 들어갑니다.', true],
  ['MSDS(물질안전보건자료)는 어디서 보나요?', 'MSDS 관리는 로그인 없이 볼 수 있습니다. 왼쪽에서 부서를 고르거나 물질명 · 제조사 · CAS 번호로 찾고, 물질을 누르면 경고표지 그림문자, 관리대상 여부, 구성성분, 응급처치 요령, PDF 원본을 볼 수 있습니다.', false],
  ['교육일지는 어떻게 작성하나요?', '부서 로그인 후 [교육일지]를 누르면 부서 물질에 맞게 특별안전보건교육일지(관리대상 · 특별관리 물질이 있을 때) 또는 MSDS 교육일지가 자동으로 골라집니다. 순서: ① 대상자 검색(이름을 넣고 고르면 부서 · 입사일 자동) → ② 취급물질 · 일정 → ③ 교육내용 → ④ 근로자 서명 → ⑤ 확인 · PDF 저장. 결재는 보건관리자가 관리자 화면에서 합니다.', true],
  ['신규입사자는 언제까지 어떤 교육을 받아야 하나요?', '신규입사자는 사내 규정에 따라 입사일로부터 ' + EDU_PERIOD_DAYS + '일 안에, 부서에서 취급하는 화학물질에 대한 MSDS 교육(관리대상 · 특별관리 물질을 취급하면 특별안전보건교육)을 받아야 합니다. 입사가 확인되면 부서장에게 확인 요청 메일이 가고, 부서장이 교육일지를 작성해 제출합니다.', true],
  ['새 화학물질을 쓰게 되면 교육은 언제까지 하나요?', '새 화학물질은 사내 규정에 따라 그 물질을 취급하기 전에 교육을 받아야 합니다. 부서에서 [화학물질 보고서]로 신규사용을 보고하고 보건관리실이 승인하면, 취급할 직원이 사용 전에 MSDS 교육(관리대상 · 특별관리 물질이면 특별안전보건교육)을 받고 부서장이 교육일지를 작성합니다.', false],
  ['특별안전보건교육은 몇 시간이고 어떻게 이수하나요?', '특별안전보건교육은 ' + SPECIAL_HOURS + '시간입니다. 현장 교육 시간과 공통 온라인 교육 ' + SPECIAL_ONLINE + '시간을 합해 ' + SPECIAL_HOURS + '시간이 되면 이수이고, 남은 시간은 첫 교육일부터 ' + SPECIAL_MONTHS + '개월 안에 채웁니다.', true],
  ['MSDS 교육 내용은 무엇인가요?', '취급물질의 명칭 · 물리화학적 특성, 인체 및 환경에 미치는 영향, 취급상 주의사항, 착용할 보호구와 착용방법, 위급상황 시 대처방법과 응급조치 요령, 물질안전보건자료(MSDS)와 경고표지를 이해하는 방법을 교육합니다.', true],
  ['보호구 지급 기록은 어떻게 하나요?', '부서 로그인 후 [보호구 지급]에서 이름을 검색해 수령자를 추가하고, 지급물품을 고른 뒤 수령자가 본인 서명란에 서명합니다. 수령자 전원이 한 장의 지급수령증에 기록되어 PDF로 저장됩니다 (산업안전보건법 제38조).', false],
  ['새 화학물질을 쓰거나 그만 쓸 때는 어떻게 하나요?', '[화학물질 보고서]에서 신규사용 · 사용중단을 고르고 제품명 · 부서 · 용량 · 보관장소 · 공급업체 · MSDS 파일을 넣어 제출합니다. 보건관리실이 검토해 관리대상 여부를 판정하고, 승인되면 MSDS 목록에 반영됩니다.', false],
  ['AI 위험성평가는 어떻게 하나요?', '[AI 위험성평가]에서 현장 사진을 찍고 장소를 적은 뒤 [AI로 위험 분석]을 누르면 AI가 유해 · 위험요인, 가능성 × 중대성 점수, 개선 대책, 관련 법령을 제안합니다. 내 판단에 맞게 고친 뒤 [보건관리실에 제출]합니다. 사진에 얼굴 · 이름표 · 환자 정보가 나오지 않게 찍어 주세요. 위험성 = 가능성(1~5) × 중대성(1~4), 낮음 1~3 · 보통 4~6 · 높음 8~12 · 매우높음 15~20.', true],
  ['교육일지 작성 후 결재 상태는 어디서 확인하나요?', '부서 로그인 후 [부서현황]에서 우리 부서가 제출한 교육일지 · 보호구 · 보고서와 결재 · 반려 상태, PDF를 볼 수 있습니다. 반려되면 사유를 보고 다시 작성합니다.', false],
  ['문의는 어디로 하나요?', '보건관리실 내선 3293 · 3034. 화면 오류, PIN 분실, 교육 대상 여부는 보건관리실로 문의합니다.', false]
];

function helpMask_(t) {
  return String(t || '')
    .replace(/\d{6}\s*-\s*[1-4]\d{6}/g, '[주민번호 가림]')
    .replace(/01[016789][-\s.]?\d{3,4}[-\s.]?\d{4}/g, '[전화번호 가림]');
}
// 질문에서 찾을 말 (두 글자 이상, 흔한 말 빼고)
function helpTokens_(q) {
  const stop = /^(어떻게|무엇|뭐야|뭐예요|뭔가요|있나요|하나요|되나요|인가요|합니까|입니까|알려|주세요|해줘|해주세요|그리고|그런데|어디|언제|누가|이거|저거|그거|하는|되는|있는|없는|대해|관련|방법|경우)$/;
  const words = String(q || '').replace(/[^0-9A-Za-z가-힣\-\s]/g, ' ').split(/\s+/).map(w => w.replace(/(은|는|이|가|을|를|에|의|로|으로|와|과|도|만|에서|에게|까지|부터|이나|나|요)$/, '')).filter(w => w.length >= 2 && !stop.test(w));
  return words.filter((w, i) => words.indexOf(w) === i).slice(0, 8);
}
function helpScore_(text, toks) {
  const t = String(text || '');
  return toks.reduce((n, w) => n + (t.indexOf(w) >= 0 ? 1 : 0), 0);
}

// 법령 조문 본문 (산업안전보건법 · 산업안전보건기준에 관한 규칙) — 드라이브에 30일 보관
const LAW_BODY_LAWS = ['산업안전보건법', '산업안전보건기준에 관한 규칙'];
function lawBodies_() {
  const path = 'law/조문본문.json';
  const f = getFile_(path);
  let cur = null;
  if (f) { try { cur = JSON.parse(f.getBlob().getDataAsString('UTF-8')); } catch (_) {} }
  if (cur && cur.items && cur.items.length && (Date.now() - new Date(cur.date).getTime()) < 30 * 86400000) return cur.items;
  const ocs = String(PROPS.getProperty('LAW_OC') || '').split(',').filter(Boolean);
  const base = 'https://www.law.go.kr/DRF/';
  for (const oc of ocs) {
    try {
      const out = [];
      LAW_BODY_LAWS.forEach(name => {
        const q = lawGetJson_(base + 'lawSearch.do?OC=' + encodeURIComponent(oc) + '&target=law&type=JSON&display=20&query=' + encodeURIComponent(name));
        const items = [].concat(((q.json || {}).LawSearch || {}).law || []);
        const hit = items.find(x => String(x['법령명한글'] || '').replace(/\s/g, '') === name.replace(/\s/g, ''));
        if (!hit) return;
        const b = lawGetJson_(base + 'lawService.do?OC=' + encodeURIComponent(oc) + '&target=law&type=JSON&MST=' + encodeURIComponent(hit['법령일련번호'] || ''));
        (function walk(n) {
          if (!n || typeof n !== 'object') return;
          if (Array.isArray(n)) { n.forEach(walk); return; }
          if (n['조문번호'] !== undefined && String(n['조문여부'] || '조문') === '조문' && n['조문내용']) {
            const no = '제' + parseInt(n['조문번호'], 10) + '조' + (n['조문가지번호'] ? '의' + parseInt(n['조문가지번호'], 10) : '');
            const body = [lawFlat_(n['조문내용']), lawFlat_(n['항'] || '')].join('\n').replace(/<[^>]+>/g, '').replace(/\n{2,}/g, '\n').trim();
            out.push({ law: name, no: no, title: String(n['조문제목'] || '').trim(), text: body.slice(0, 1500) });
            return;
          }
          Object.keys(n).forEach(k => { if (typeof n[k] === 'object') walk(n[k]); });
        })(b.json);
      });
      if (out.length > 50) {
        writeFile_(path, Utilities.newBlob(JSON.stringify({ date: new Date().toISOString(), items: out })).getBytes(), 'application/json', '');
        return out;
      }
    } catch (_) {}
  }
  return cur && cur.items ? cur.items : [];
}
function lawSearch_(toks, n) {
  let items = [];
  try { items = lawBodies_(); } catch (_) {}
  return items.map(a => ({ a: a, s: helpScore_(a.title, toks) * 3 + helpScore_(a.text, toks) }))
    .filter(x => x.s >= 2).sort((x, y) => y.s - x.s).slice(0, n || 4).map(x => x.a);
}

// ── 안전보건공단 OPEN API (공공데이터포털) ──
function dataApis_() {
  let a = null;
  try { a = JSON.parse(PROPS.getProperty('DATA_APIS') || 'null'); } catch (_) {}
  return (Array.isArray(a) ? a : DATA_API_DEFAULTS).map(x => Object.assign({ kw: '', extra: '', kind: '기타', use: false, from: '', to: '', memo: '' }, x));
}
function dataApiClean_(x, i) {
  const u = String(x.url || '').trim();
  if (u && !/^https:\/\/apis\.data\.go\.kr\/[\w\/.-]+$/.test(u)) throw new Error((x.name || (i + 1) + '번째 줄') + ': 요청주소는 https://apis.data.go.kr/ 로 시작해야 합니다');
  const d = v => { v = String(v || ''); const t = new Date(v + 'T00:00:00Z'); return /^\d{4}-\d{2}-\d{2}$/.test(v) && !isNaN(t) && t.toISOString().slice(0, 10) === v ? v : ''; };
  return { id: String(x.id || '').replace(/[^\w-]/g, '').slice(0, 30) || ('api' + Date.now().toString(36) + i),
           name: String(x.name || '').trim().slice(0, 80) || '이름 없는 API', url: u,
           kw: String(x.kw || '').trim().replace(/[^\w]/g, '').slice(0, 40), extra: String(x.extra || '').trim().slice(0, 300),
           kind: DATA_API_KINDS.indexOf(x.kind) >= 0 ? x.kind : '기타', use: !!x.use && !!u,
           from: d(x.from), to: d(x.to), memo: String(x.memo || '').trim().slice(0, 300) };
}
// 응답 JSON 어디에 있든 '목록(배열 속 묶음)'을 찾음 — 응답 구조가 서비스마다 달라도 동작하도록
function koshaItems_(node) {
  let best = [];
  (function walk(n) {
    if (!n || typeof n !== 'object') return;
    if (Array.isArray(n)) {
      if (n.length && n.every(x => x && typeof x === 'object' && !Array.isArray(x)) && n.length > best.length) best = n;
      n.forEach(walk); return;
    }
    if (n.item && typeof n.item === 'object' && !Array.isArray(n.item) && !best.length) best = [n.item];
    Object.keys(n).forEach(k => walk(n[k]));
  })(node);
  return best;
}
function koshaPick_(o, re) {
  const k = Object.keys(o).find(k => re.test(k) && o[k] != null && String(o[k]).trim());
  return k ? String(o[k]).replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim() : '';
}
// 링크: url · link · path 이름의 칸 중 http로 시작하는 값, 없으면 아무 칸에서나 http 값
function koshaUrl_(o) {
  const ks = Object.keys(o);
  const ok = v => /^https?:\/\//i.test(String(v || '').trim());
  const k = ks.find(k => /url|link|href|path/i.test(k) && ok(o[k])) || ks.find(k => ok(o[k]));
  return k ? String(o[k]).trim() : '';
}
function koshaCall_(c, keyword, rows) {
  if (!c) return { success: false, error: 'API를 찾지 못했습니다' };
  if (!/^https:\/\/apis\.data\.go\.kr\//.test(c.url || '')) return { success: false, error: c.name + ': 요청주소가 없습니다 (관리자 화면 설정 → API 기록에서 넣기)' };
  const r = koshaCall1_(c, c.url, keyword, rows);
  const seg = c.url.replace(/^https:\/\/apis\.data\.go\.kr\//, '').split('/').filter(Boolean);
  if (!r.success && !r.noKey && seg.length === 2) {   // 포털의 End Point가 서비스 이름까지만일 때: …/selectMediaList01/getselectMediaList01
    const r2 = koshaCall1_(c, c.url.replace(/\/$/, '') + '/get' + seg[1], keyword, rows);
    if (r2.success) { r2.urlUsed = c.url.replace(/\/$/, '') + '/get' + seg[1]; return r2; }
  }
  return r;
}
function koshaCall1_(c, base, keyword, rows) {
  const key = PROPS.getProperty('KOSHA_KEY');
  if (!key) return { success: false, noKey: true, error: '공공데이터포털 인증키가 없습니다' };
  let url = base + (base.indexOf('?') >= 0 ? '&' : '?') + 'serviceKey=' + encodeURIComponent(key) + '&pageNo=1&numOfRows=' + (rows || 5);
  if (keyword && c.kw) url += '&' + encodeURIComponent(c.kw) + '=' + encodeURIComponent(keyword);
  String(c.extra || '').split('&').map(x => x.trim()).filter(x => /^[A-Za-z_][\w]*=/.test(x)).forEach(x => {
    const i = x.indexOf('='); const v = x.slice(i + 1);
    if (v !== '') url += '&' + encodeURIComponent(x.slice(0, i)) + '=' + encodeURIComponent(v);
  });
  if (!/[?&](type|_type|resultType|returnType|dataType)=/i.test(url)) url += '&type=json';
  const ck = 'ks_' + sha256Hex_(url).slice(0, 24);
  const cache = CacheService.getScriptCache();
  const hit = cache.get(ck);
  if (hit) { try { return JSON.parse(hit); } catch (_) {} }
  let res;
  try { res = UrlFetchApp.fetch(url, { muteHttpExceptions: true }); }
  catch (e) { return { success: false, error: '공단 API 연결 실패: ' + e.message }; }
  const code = res.getResponseCode(), text = res.getContentText() || '';
  let j = null;
  try { j = JSON.parse(text); } catch (_) {}
  if (code !== 200 || !j) {
    const msg = (text.match(/<returnAuthMsg>([^<]+)/) || text.match(/<errMsg>([^<]+)/) || text.match(/<resultMsg>([^<]+)/) || [])[1] || text.slice(0, 160);
    return { success: false, error: c.name + ' 오류 (' + code + '): ' + msg };
  }
  const raw = koshaItems_(j);
  const items = raw.slice(0, rows || 5).map(o => ({
    title: koshaPick_(o, /title|subject|제목|nm$|name/i) || koshaPick_(o, /keyword|kwrd/i),
    url: koshaUrl_(o),
    text: koshaPick_(o, /content|contents|cn$|cntnt|내용|summary|smry|desc/i).slice(0, 600),
    date: koshaPick_(o, /date|dt$|regdt|일자/i)
  })).filter(x => x.title || x.text);
  const out = { success: true, id: c.id, kind: c.kind, name: c.name, items: items, keys: raw[0] ? Object.keys(raw[0]).slice(0, 30) : [] };
  try { cache.put(ck, JSON.stringify(out), 6 * 3600); } catch (_) {}
  return out;
}
function koshaMask_() {
  const v = PROPS.getProperty('KOSHA_KEY') || '';
  return v ? v.slice(0, 4) + '…' + v.slice(-3) : '';
}

// FAQ 시트 (보건관리실이 질문 · 답을 줄마다 추가): A 질문, B 답
const HELP_FAQ_SHEET = 'AI도우미_FAQ';
const HELP_FAQ_HEADER = ['질문', '답', '빠른질문', '메모'];
function helpFaqSheet_() {
  let sh = SS.getSheetByName(HELP_FAQ_SHEET);
  if (!sh) { sh = SS.insertSheet(HELP_FAQ_SHEET); sh.appendRow(HELP_FAQ_HEADER); sh.setFrozenRows(1); }
  if (sh.getLastRow() < 2) {   // 처음: 기본 질문 · 답을 채워 넣음 (그 뒤로는 관리자가 고친 값이 기준)
    HELP_GUIDE.forEach(g => sh.appendRow([g[0], g[1], g[2] ? 'Y' : '', '기본값'].map(safeCell_)));
  }
  return sh;
}
// [{q, a, quick, memo}]
function helpFaq_() {
  const sh = helpFaqSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 4).getDisplayValues().filter(r => String(r[0]).trim() && String(r[1]).trim())
    .map(r => ({ q: String(r[0]).trim(), a: String(r[1]).trim(), quick: /^(y|yes|o|예|ㅇ|true|1)$/i.test(String(r[2]).trim()), memo: String(r[3] || '').trim() }));
}
function helpFaqSave_(rows) {
  const list = (Array.isArray(rows) ? rows : []).slice(0, 300)
    .map(r => ({ q: String(r.q || '').trim().slice(0, 300), a: String(r.a || '').trim().slice(0, 3000), quick: !!r.quick, memo: String(r.memo || '').trim().slice(0, 300) }))
    .filter(r => r.q && r.a);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { success: false, error: '서버가 바쁩니다' };
  try {
    const sh = helpFaqSheet_();
    const last = sh.getLastRow();
    if (last >= 2) sh.getRange(2, 1, last - 1, Math.max(4, sh.getLastColumn())).clearContent();
    if (list.length) sh.getRange(2, 1, list.length, 4).setValues(list.map(r => [r.q, r.a, r.quick ? 'Y' : '', r.memo].map(safeCell_)));
    else sh.getRange(2, 1, 1, 4).setValues([['(비어 있음)', '', '', '']]);
  } finally { lock.releaseLock(); }
  return { success: true, count: list.length };
}

function helpPrompt_(q, history, src) {
  return [
    '너는 부산부민병원 보건관리실의 "안전보건 AI 도우미"다. 신규입사자 · 부서 직원 · 관리자가 MSDS 통합관리 시스템 사용법, 안전보건교육 내용, 화학물질(MSDS), 산업안전보건 법령, 위험성평가를 물어본다.',
    '',
    '[규칙]',
    '- 아래 [자료]에 있는 내용만 근거로, 쉬운 우리말로 짧게(5~8문장 또는 단계 목록) 답하라. 자료에 없는 것은 지어내지 말고 "자료에서 찾지 못했습니다 — 보건관리실(내선 3293 · 3034)에 문의하세요"라고 하라.',
    '- 근거로 쓴 자료 번호를 used 배열에 적어라. 법령을 말할 때는 법령 이름과 조문 번호를 함께 적어라.',
    '- 응급상황(눈 · 피부 노출, 흡입, 섭취)은 응급조치를 먼저 짧게 말하고, 증상이 있으면 바로 진료를 받으라고 안내하라.',
    '- 사람 이름 · 환자 정보 · 개인정보를 묻거나 추정하지 마라. 법적 판단이 필요한 것은 "참고용이며 최종 판단은 보건관리실"이라고 덧붙여라.',
    '- 이어서 물어볼 만한 짧은 질문 2~3개를 followups에 적어라.',
    '',
    '[이전 대화]',
    (history || []).map(h => (h.role === 'user' ? '질문: ' : '답: ') + h.text).join('\n') || '(없음)',
    '',
    '[자료]',
    src.map((x, i) => '[' + (i + 1) + '] (' + x.kind + ') ' + x.title + '\n' + x.text).join('\n\n') || '(없음)',
    '',
    '[질문] ' + q,
    '',
    '[응답 형식] {"answer":"답","used":[1,2],"followups":["",""]}'
  ].join('\n');
}

function helpAsk_(req, s) {
  const key = PROPS.getProperty('GEMINI_API_KEY');
  if (!key) return { success: false, noKey: true, error: 'AI 키가 아직 없습니다. 보건관리실(내선 3293 · 3034)에 문의하세요.' };
  const q = helpMask_(String(req.q || '').trim()).slice(0, 500);
  if (q.length < 2) return { success: false, error: '질문을 적어 주세요' };
  // 하루 사용 횟수 (로그인 없이 = 전체 합산, 부서 = 부서별, 관리자 = 제한 없음)
  const ck = 'help_n_' + todayKst_() + '_' + (s ? sha256Hex_(s.dept || 'admin').slice(0, 12) : 'anon');
  const cache = CacheService.getScriptCache();
  const n = parseInt(cache.get(ck) || '0', 10);
  const lim = !s ? HELP_ANON_LIMIT : (s.role === 'admin' ? 1e9 : HELP_DEPT_LIMIT);
  if (n >= lim) return { success: false, error: '오늘 AI 도우미 질문 횟수를 다 썼습니다. 내일 다시 이용하거나 보건관리실(내선 3293 · 3034)에 문의하세요.' };
  cache.put(ck, String(n + 1), 86400);

  const history = (Array.isArray(req.history) ? req.history : []).slice(-6)
    .map(h => ({ role: h.role === 'user' ? 'user' : 'ai', text: helpMask_(String(h.text || '')).slice(0, 400) }));
  const toks = helpTokens_(q + ' ' + history.filter(h => h.role === 'user').map(h => h.text).slice(-1).join(' '));
  const src = [];
  // ① 앱 사용 안내 + FAQ 시트
  let faq = null;
  try { faq = helpFaq_(); } catch (_) {}
  if (!faq) faq = HELP_GUIDE.map(g => ({ q: g[0], a: g[1] }));   // 시트를 못 읽으면 기본값
  faq.map(g => ({ g: g, s: helpScore_(g.q, toks) * 3 + helpScore_(g.a, toks) }))
    .sort((a, b) => b.s - a.s).slice(0, 5).filter((x, i) => x.s > 0 || i < 2)
    .forEach(x => src.push({ kind: '사용 안내', title: x.g.q, text: x.g.a }));
  // ② 화면이 보낸 MSDS 요약 (공개 정보)
  (Array.isArray(req.msds) ? req.msds : []).slice(0, 3).forEach(m => {
    src.push({ kind: 'MSDS', title: String(m.name || '').slice(0, 100), text: String(m.text || '').slice(0, 1200) });
  });
  // ③ 법령 본문
  lawSearch_(toks, 4).forEach(a => src.push({ kind: '법령', title: a.law + ' ' + a.no + (a.title ? '(' + a.title + ')' : ''), text: a.text.slice(0, 900),
                                             url: 'https://www.law.go.kr/법령/' + encodeURIComponent(a.law) + '/' + encodeURIComponent(a.no) }));
  // ④ 안전보건공단 자료 · 재해사례 (키가 있을 때)
  const kw = toks.slice(0, 2).join(' ');
  if (kw && PROPS.getProperty('KOSHA_KEY')) {
    dataApis_().filter(a => a.use && a.url).slice(0, 4).forEach(a => {
      const r = koshaCall_(a, toks[0], 3);
      if (r.success) r.items.forEach(it => src.push({ kind: a.kind === '재해사례' ? '공단 재해사례' : (a.kind === '자료' ? '공단 자료' : a.kind), title: it.title, text: it.text || it.title, url: it.url }));
    });
  }

  const body = { contents: [{ parts: [{ text: helpPrompt_(q, history, src) }] }], generationConfig: { temperature: 0.2, responseMimeType: 'application/json' } };
  const r = geminiCall_(body, key), j = r.j;
  if (r.code !== 200 || !j) {
    cache.put(ck, String(n), 86400);   // 답을 못 받은 질문은 하루 횟수에서 빼 줌
    return { success: false, busy: AI_RETRY_CODES.indexOf(r.code) >= 0, error: geminiErr_(r, ' 급하면 보건관리실(내선 3293 · 3034)로 문의하세요.') };
  }
  const text = aiText_(j);
  let d;
  try { d = aiJson_(text); } catch (_) { d = { answer: text.slice(0, 1500), used: [] }; }
  const used = (d.used || []).map(Number).filter(i => i >= 1 && i <= src.length);
  const sources = used.map(i => src[i - 1]).filter((x, i, a) => a.indexOf(x) === i)
    .map(x => ({ kind: x.kind, title: x.title, url: x.url || '' }));
  return { success: true, answer: String(d.answer || '').slice(0, 2500), sources: sources,
           followups: (d.followups || []).map(String).filter(Boolean).slice(0, 3).map(x => x.slice(0, 60)), model: r.model };
}

function helpOp_(req, s) {
  switch (req.op) {
    case 'help.ask': return helpAsk_(req, s);
    case 'help.meta': {
      let quick = [];
      try { quick = helpFaq_().filter(r => r.quick).map(r => r.q).slice(0, 8); } catch (_) {}
      return { success: true, hasKey: !!PROPS.getProperty('GEMINI_API_KEY'), kosha: !!PROPS.getProperty('KOSHA_KEY'), apis: dataApis_().filter(a => a.use).length, quick: quick };
    }
  }
  const deny = requireAdmin_(s);
  if (deny) return deny;
  switch (req.op) {
    case 'help.faqList': return { success: true, rows: helpFaq_(), defaults: HELP_GUIDE.map(g => ({ q: g[0], a: g[1], quick: !!g[2], memo: '기본값' })) };
    case 'help.faqSave': return helpFaqSave_(req.rows);
    case 'kosha.status': return { success: true, hasKey: !!PROPS.getProperty('KOSHA_KEY'), key: koshaMask_(), apis: dataApis_(), kinds: DATA_API_KINDS, today: todayKst_() };
    case 'kosha.setKey': {
      const k = String(req.key || '').trim();
      if (k && !/^[A-Za-z0-9%+\/=]{20,200}$/.test(k)) return { success: false, error: '인증키 모양이 아닙니다 (공공데이터포털 마이페이지 → 활용신청 상세의 일반 인증키를 붙여넣기)' };
      if (k) PROPS.setProperty('KOSHA_KEY', decodeURIComponent(k)); else PROPS.deleteProperty('KOSHA_KEY');
      return { success: true, hasKey: !!k, key: koshaMask_() };
    }
    case 'kosha.saveApis': {
      const list = (Array.isArray(req.apis) ? req.apis : []).slice(0, 20).map(dataApiClean_);
      const ids = {};
      list.forEach(a => { while (ids[a.id]) a.id += 'x'; ids[a.id] = 1; });
      PROPS.setProperty('DATA_APIS', JSON.stringify(list));
      return { success: true, apis: dataApis_() };
    }
    case 'kosha.test': {
      const a = req.api ? dataApiClean_(req.api, 0) : dataApis_().find(x => x.id === req.id);
      return koshaCall_(a, String(req.keyword || '화학물질').slice(0, 40), 5);
    }
    case 'help.lawRefresh': {
      const f = getFile_('law/조문본문.json');
      if (f) f.setTrashed(true);
      const n = lawBodies_().length;
      return { success: n > 0, count: n, error: n ? '' : '법령 본문을 받지 못했습니다 (국가법령정보 OC 확인)' };
    }
  }
  return { success: false, error: 'unknown op: ' + req.op };
}

// 시트 메뉴 ⑦: 안전보건공단 API 인증키
function saveKoshaKey() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('안전보건공단 API 인증키 저장', '공공데이터포털 마이페이지 → 데이터활용 → Open API → 활용신청 현황에서\n일반 인증키(Decoding)를 붙여넣으세요. 비워 두고 확인하면 지웁니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const k = r.getResponseText().trim();
  if (k) PROPS.setProperty('KOSHA_KEY', decodeURIComponent(k)); else PROPS.deleteProperty('KOSHA_KEY');
  ui.alert(k ? '저장했습니다. 관리자 화면 → 설정에서 [시험 조회]로 확인하세요.' : '지웠습니다.');
}

// 위험성평가 참고자료: 우리 병원에서 처리된 비슷한 평가 + 공단 재해사례 (AI 프롬프트에 덧붙임)
function raRefs_(place, task) {
  const toks = helpTokens_(place + ' ' + task);
  const out = [];
  try {
    raRows_().filter(o => ['검토중', '개선중', '개선완료'].indexOf(o['상태']) >= 0)
      .map(o => ({ o: o, s: helpScore_(o['장소'] + ' ' + o['작업·상황'] + ' ' + o['위험요인 요약'], toks) }))
      .filter(x => x.s > 0).sort((a, b) => b.s - a.s).slice(0, 3)
      .forEach(x => out.push('· 우리 병원 평가 (' + x.o['장소'] + ', 상태 ' + x.o['상태'] + '): ' + String(x.o['위험요인 요약']).replace(/\n/g, ' / ').slice(0, 400) +
                             (x.o['관리자의견'] ? ' / 보건관리실 의견: ' + String(x.o['관리자의견']).slice(0, 200) : '')));
  } catch (_) {}
  if (toks.length && PROPS.getProperty('KOSHA_KEY')) {
    try {
      dataApis_().filter(a => a.use && a.url && a.kind === '재해사례').slice(0, 2).forEach(a => {
        const r = koshaCall_(a, toks[0], 3);
        if (r.success) r.items.forEach(it => out.push('· 공단 재해사례: ' + it.title + (it.text ? ' — ' + it.text.slice(0, 300) : '')));
      });
    } catch (_) {}
  }
  return out.join('\n');
}

// ════════════════════════════════════════════════════════════════
// v21.4 PDF 용량 줄이기 — 큰 PDF 목록 (관리자 화면이 받아서 그림만 JPEG로 바꿔 다시 저장)
//  예전 PDF는 페이지 그림이 압축 없이(원본 RGB) 들어 있어 한 장에 8~10MB. 바꿔 저장하면 이전 판은 드라이브 휴지통(30일)에 남음
// ════════════════════════════════════════════════════════════════
function pdfBig_(req) {
  const min = Math.max(300 * 1024, Number(req.min) || 1536 * 1024);
  const out = [];
  let total = 0, count = 0;
  const walk = (folder, path, depth) => {
    const it = folder.getFiles();
    while (it.hasNext()) {
      const f = it.next();
      if (!/\.pdf$/i.test(f.getName())) continue;
      count++;
      const size = f.getSize();
      total += size;
      if (size >= min && out.length < 300) out.push({ path: path + '/' + f.getName(), size: size, sha: fileMeta_(f).sha });
    }
    if (depth > 3) return;
    const fs = folder.getFolders();
    while (fs.hasNext()) { const sub = fs.next(); walk(sub, path + '/' + sub.getName(), depth + 1); }
  };
  ['교육일지', '보호구', '화학물질'].forEach(top => getFolders_([top]).forEach(f => walk(f, top, 1)));
  out.sort((a, b) => b.size - a.size);
  return { success: true, data: out, count: count, totalBytes: total, bigBytes: out.reduce((a, x) => a + x.size, 0) };
}


// ════════════════════════════════════════════════════════════════
// v21.13 월별 백업 — 시스템이 모두 멈춰도 교육 근거가 남도록
//  · 매월 1일 새벽(자동) 또는 [지금 백업]: 드라이브 '부민보건관리_월별백업 (비공개)' 폴더에
//    ① 엑셀 교육현황_YYYY-MM-DD.xlsx (요약 · 부서별 직원 명단 · 교육이력대장 · 부서이동기록) — 매달 새 파일, 지우지 않음
//    ② 교육일지 · 보호구 PDF 원본 — 새로 생긴 파일만 더함 (원본에서 지워져도 백업에는 남음)
//       v21.14: 같은 이름인데 크기가 달라진 파일(결재본으로 바뀜 · 용량 줄이기)은 백업도 새 것으로 (예전 사본은 휴지통 30일)
//  · PC: '구글 드라이브 데스크톱' 앱이 이 폴더를 PC로 내려받음 (미러링) → 인터넷 · 서버가 멈춰도 PC에 남음
//  · 끝나면 보건관리자에게 메일 (엑셀 첨부 = 두 번째 보관처)
//  · Apps Script 한 번 실행 6분 제한: PDF가 많으면 4분 30초마다 끊고 2분 뒤 이어서 (예약 1회짜리)
// ════════════════════════════════════════════════════════════════
const BACKUP_ROOT_NAME = '부민보건관리_월별백업 (비공개)';
const BACKUP_SLICE_MS = 270000;
function backupRoot_() {
  const id = PROPS.getProperty('BACKUP_ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (_) {} }
  if (id && !PROPS.getProperty('BACKUP_ROOT_OLD_ID')) PROPS.setProperty('BACKUP_ROOT_OLD_ID', id);   // v21.104 못 연 옛 백업 폴더 (계정 이전 때 공유받으면 옮김)
  const f = DriveApp.createFolder(BACKUP_ROOT_NAME);
  PROPS.setProperty('BACKUP_ROOT_ID', f.getId());
  return f;
}
function backupSub_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
// 엑셀 시트 이름: 31자 · [ ] : * ? / \\ 금지 · 겹치면 (2)
function xlsxSheetName_(name, used) {
  let base = String(name || '부서없음').replace(/[\[\]:*?\/\\]/g, ' ').trim().slice(0, 28) || '부서없음', n = base, i = 2;
  while (used[n]) n = base + '(' + (i++) + ')';
  used[n] = 1;
  return n;
}
function backupExcel_(today) {
  const st = eduStatus_({ role: 'admin' });
  const ss = SpreadsheetApp.create('교육현황_' + today);
  const first = ss.getSheets()[0];
  const used = {};
  const put = (name, rows) => {
    const sh = ss.insertSheet(xlsxSheetName_(name, used));
    if (rows.length && rows[0].length) sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows.map(r => r.map(v => v == null ? '' : v)));
    sh.setFrozenRows(1);
    return sh;
  };
  const sum = [['부서', '교육', '직원(휴직 포함)', '대상', '이수', '진행중', '미이수', '기한 초과', '제외', '백업일']];
  (st.depts || []).forEach(d => sum.push([d.dept, d.need === '특별' ? '특별안전보건' : 'MSDS', d.staff != null ? d.staff : '', d.total || 0, d.done || 0, d.progress || 0, d.missing || 0, d.overdue || 0, d.excluded || 0, today]));
  put('요약', sum);
  const head = ['사번', '이름', '직종', '입사일', '재직', '교육', '상태', '최근 교육일', '기한', '비고'];
  const byDept = {};
  (st.people || []).forEach(p => (byDept[p.dept] = byDept[p.dept] || []).push(p));
  Object.keys(byDept).sort((a, b) => a.localeCompare(b, 'ko')).forEach(dept => {
    const rows = [head].concat(byDept[dept].sort((a, b) => String(a.name).localeCompare(String(b.name), 'ko')).map(p => [
      "'" + (p.no || ''), p.name || '', p.job || '', p.joinDate || '', p.onLeave ? '휴직' : '재직', p.need === '특별' ? '특별안전보건' : 'MSDS',
      p.status || '', p.lastEdu || '', p.deadline || '',
      [p.excluded ? '제외: ' + (p.excluded.reason || '') : '', p.moved ? '이전 부서 기록: ' + p.moved : '', (p.manualRows || []).length ? '수기 기록 ' + p.manualRows.length + '건' : ''].filter(Boolean).join(' · ')]));
    put(dept, rows);
  });
  ['교육이력대장', '보호구이력대장', '부서이동기록'].forEach(n => {
    const src = SS.getSheetByName(n);
    if (!src || src.getLastRow() < 1) return;
    put(n, src.getDataRange().getDisplayValues());
  });
  try { ss.deleteSheet(first); } catch (_) {}
  SpreadsheetApp.flush();
  const res = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) { try { DriveApp.getFileById(ss.getId()).setTrashed(true); } catch (_) {} throw new Error('엑셀 변환 실패 (HTTP ' + res.getResponseCode() + ')'); }
  const blob = res.getBlob().setName('교육현황_' + today + '.xlsx');
  const file = backupSub_(backupRoot_(), '엑셀 (매월)').createFile(blob);
  try { DriveApp.getFileById(ss.getId()).setTrashed(true); } catch (_) {}
  return { file: file, blob: blob, depts: (st.depts || []).length, people: (st.people || []).length };
}
// v21.105 PDF 원본 사본은 더 만들지 않음 (같은 드라이브 안 사본은 용량만 두 배 · 계정이 막히면 사본도 같이 막힘)
//  · 원본은 데이터 폴더에 그대로, 재발급으로 바뀐 예전 PDF는 「바뀐 PDF 예전판」에 보관 (fsTrash_)
//  · PC 보관은 구글 드라이브 데스크톱 앱으로 데이터 폴더를 내려받음
function backupPdfs_(deadline) { return { copied: 0, kept: 0, updated: 0, done: true, off: true }; }
function backupMail_(r) {
  const to = sysCfg_().adminEmail; if (!to) return false;
  const body = '<p>' + r.at + ' 월별 백업을 마쳤습니다.</p><ul>' +
    '<li>엑셀: ' + (r.excel || '-') + ' (부서 ' + (r.depts || 0) + '곳 · 직원 ' + (r.people || 0) + '명) — 이 메일에 첨부</li>' +
    '<li>PDF: 원본은 데이터 폴더에 그대로 (용량을 아끼려고 사본은 만들지 않음 · 재발급으로 바뀐 예전 PDF는 「' + KEEP_DIR + '」에 보관)</li>' +
    (r.clean ? '<li>정리: 오래된 월별 엑셀 ' + (r.clean.xlsx || 0) + '개 휴지통</li>' : '') +
    (r.storage && r.storage.pct != null ? '<li>드라이브 사용량: ' + r.storage.pct + '% (' + gb_(r.storage.used) + ' / ' + gb_(r.storage.limit) + ')</li>' : '') + '</ul>' +
    '<p>드라이브 폴더 「' + BACKUP_ROOT_NAME + '」에 쌓입니다. PC에도 두려면 구글 드라이브 데스크톱 앱으로 이 폴더와 데이터 폴더를 내려받으세요.</p>';
  const o = { to: to, subject: '[보건관리] 월별 백업 완료 ' + r.at.slice(0, 10), htmlBody: body };
  if (r.blob) o.attachments = [r.blob];
  MailApp.sendEmail(o);
  return true;
}
function backupSave_(o) { setAdminCfg({ key: 'backup_last', value: JSON.stringify(o) }); }
function backupResumeTrigger_(on) {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'monthlyBackupResume').forEach(t => ScriptApp.deleteTrigger(t));
  if (on) ScriptApp.newTrigger('monthlyBackupResume').timeBased().after(2 * 60 * 1000).create();
}
// 매월 1일 자동 실행 · 시트 메뉴 ⑧ · 관리자 [지금 백업]
function monthlyBackup() {
  if (notOwnerRun_()) return { error: '시트 주인이 아닌 계정의 예약이라 멈췄습니다 — 새 주인 계정에서 월별 백업을 다시 켜세요' };
  if (migLocked_()) return { error: '데이터 이전 중이라 백업을 건너뜁니다 — 이전이 끝난 뒤 다시 실행하세요' };
  const t0 = Date.now(), at = nowKst_();
  const r = { at: at, excel: '', depts: 0, people: 0, copied: 0, done: false, error: '' };
  try {
    const x = backupExcel_(at.slice(0, 10));
    Object.assign(r, { excel: x.file.getName(), depts: x.depts, people: x.people });
    r.blob = x.blob;
    const pd = backupPdfs_(t0 + BACKUP_SLICE_MS);
    r.copied = pd.copied; r.updated = pd.updated; r.done = pd.done;
    try { r.clean = { xlsx: xlsxRetention_(x.file) }; } catch (e) { r.clean = { error: String(e.message || e) }; }   // v21.105 월별 엑셀 보관 정리
    try { r.storage = storageCheck_(); } catch (_) {}
    if (pd.done) { try { backupMail_(r); } catch (_) {} }
    backupResumeTrigger_(!pd.done);
  } catch (e) { r.error = String(e.message || e); }
  delete r.blob;
  backupSave_(r);
  return r;
}
// PDF가 많아 6분 안에 못 끝난 경우 이어서 (엑셀은 다시 만들지 않음)
function monthlyBackupResume() {
  if (notOwnerRun_() || migLocked_()) return;
  const last = backupLast_();
  const pd = backupPdfs_(Date.now() + BACKUP_SLICE_MS);
  last.copied = (last.copied || 0) + pd.copied; last.updated = (last.updated || 0) + pd.updated; last.done = pd.done;
  backupResumeTrigger_(!pd.done);
  if (pd.done) {
    try {
      const it = backupSub_(backupRoot_(), '엑셀 (매월)').getFilesByName(last.excel || '');
      if (it.hasNext()) last.blob = it.next().getBlob();
      backupMail_(last);
    } catch (_) {}
  }
  delete last.blob;
  backupSave_(last);
  return last;
}
function backupLast_() { try { return JSON.parse((getAdminCfg().data || {}).backup_last || '{}'); } catch (_) { return {}; } }
function backupOp_(req) {
  const monthlyOn = () => ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'monthlyBackup');
  if (req.op === 'backup.schedule') {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'monthlyBackup').forEach(t => ScriptApp.deleteTrigger(t));
    if (req.on) ScriptApp.newTrigger('monthlyBackup').timeBased().onMonthDay(1).atHour(5).inTimezone(TZ).create();
    return { success: true, on: monthlyOn() };
  }
  if (req.op === 'backup.run') {
    const r = monthlyBackup();
    return r.error ? { success: false, error: r.error, last: r } : { success: true, last: r };
  }
  let url = '';
  try { url = backupRoot_().getUrl(); } catch (_) {}
  return { success: true, on: monthlyOn(), last: backupLast_(), folderUrl: url, folderName: BACKUP_ROOT_NAME,
           pending: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'monthlyBackupResume') };
}

// ════════════════════════════════════════════════════════════════
// v21.104 계정 이전 (예: 옛 주인 계정 → 새 주인 계정)
//  · 구글 드라이브 용량은 "파일 주인" 계정에서 빠짐 → 옛 계정 파일을 새 계정 소유로 복사해야 용량이 옮겨짐
//  · 순서: 옛 계정에서 시트 소유권 이전 → 데이터 · 백업 폴더를 새 계정과 편집자로 공유
//          → 새 계정으로 웹 앱 배포 → 시트 메뉴 ⑨ 또는 관리자 [데이터 이전 시작]
//  · 폴더 구조 그대로 새 계정 드라이브에 복사 (원본은 지우지 않음 — 확인 뒤 옛 계정에서 직접 삭제)
//  · 시트 · 기록 파일(JSON) 안의 드라이브 링크를 새 파일 주소로 바꿈. 데이터 폴더 밖의 링크 파일(MSDS PDF 등)도 복사
//  · 4분 30초마다 끊고 1분 뒤 이어서 (예약 1회짜리). 이전 중에는 파일 저장을 잠시 막음 (시트 기록은 그대로)
// ════════════════════════════════════════════════════════════════
const MIG_SHEET = '_데이터이전기록';
const MIG_SLICE_MS = 270000;
const MIG_SKIP_DIRS = { '_tmp': 1, '교육일지 · 보호구 원본': 1 };   // 임시 조각 · 백업 안의 PDF 사본(다음 월별 백업 때 새로 만들어짐)
const DRIVE_ID_RE = /[-\w]{25,}/g;
// 실행 계정: 내 드라이브 최상위 폴더의 주인 (드라이브 권한만 씀 — appsscript.json에 userinfo.email 권한이 없어도 됨)
function meEmail_() {
  try { const o = DriveApp.getRootFolder().getOwner(); const e = o && o.getEmail(); if (e) return String(e).toLowerCase(); } catch (_) {}
  try { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (_) { return ''; }
}
function ownerOf_(x) { try { const o = x.getOwner(); return o ? String(o.getEmail() || '').toLowerCase() : ''; } catch (_) { return ''; } }
function ssOwnerEmail_() { try { return ownerOf_(DriveApp.getFileById(SS.getId())); } catch (_) { return ''; } }
function migState_() { try { return JSON.parse(PROPS.getProperty('MIG_STATE') || '{}'); } catch (_) { return {}; } }
function migSave_(o) { PROPS.setProperty('MIG_STATE', JSON.stringify(o)); }
function migLocked_() { return PROPS.getProperty('MIGRATING') === '1'; }
function migGuard_() { if (migLocked_()) throw new Error('데이터 이전 중이라 파일 저장을 잠시 막았습니다 — 끝나면(보통 30분~1시간) 다시 저장해 주세요'); }
// 예약 작업이 시트 주인이 아닌 계정(옛 주인)으로 돌면: 그 계정의 예약을 모두 지우고 멈춤 (새 주인 계정에서 다시 켬)
function notOwnerRun_() {
  const me = meEmail_(), owner = ssOwnerEmail_();
  if (!me || !owner || me === owner) return false;
  try { ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t)); } catch (_) {}
  return true;
}
function migSheet_() {
  let sh = SS.getSheetByName(MIG_SHEET);
  if (!sh) {
    sh = SS.insertSheet(MIG_SHEET);
    sh.appendRow(['종류', '원본ID', '새ID', '경로', '상태', '시각']);
    try { sh.setFrozenRows(1); sh.hideSheet(); } catch (_) {}
  }
  return sh;
}
function migRows_() {
  const sh = migSheet_(), n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, 6).getValues().map((r, i) => ({ row: i + 2, kind: String(r[0]), src: String(r[1]), dst: String(r[2]), path: String(r[3]), st: String(r[4]) }));
}
function migResumeTrigger_(on) {
  try {
    ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'migrateResume').forEach(t => ScriptApp.deleteTrigger(t));
    if (on) ScriptApp.newTrigger('migrateResume').timeBased().after(60 * 1000).create();
  } catch (_) {}
}
// 옛 폴더 열기 (공유가 안 돼 있으면 안내)
function migOpenOld_(id, label) {
  if (!id) return null;
  try { return DriveApp.getFolderById(id); }
  catch (e) { throw new Error(label + ' 폴더를 열 수 없습니다 — 옛 주인 계정에서 「' + label + '」 폴더를 ' + (meEmail_() || '새 주인 계정') + '와 편집자로 공유한 뒤 다시 누르세요'); }
}
function migStatus_() {
  const st = migState_(), me = meEmail_(), owner = ssOwnerEmail_();
  let dataOwner = '', backupOwner = '';
  try { dataOwner = ownerOf_(rootFolder_()); } catch (_) {}
  try { const b = PROPS.getProperty('BACKUP_ROOT_ID'); if (b) backupOwner = ownerOf_(DriveApp.getFolderById(b)); } catch (_) {}
  let pending = false;
  try { pending = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'migrateResume'); } catch (_) {}
  const need = !!(me && dataOwner && dataOwner !== me);
  return { success: true, runAs: me, sheetOwner: owner, dataOwner: dataOwner, backupOwner: backupOwner,
           runAsOk: !me || !owner || me === owner, need: need, locked: migLocked_(), pending: pending, state: st,
           rescueNeed: st.phase === 'done' && !st.rescued && !!PROPS.getProperty('OLD_BACKUP_ROOT_ID') };   // v21.105 v21.104로 마친 이전: 지운 PDF 가져오기 남음
}
function migStart_() {
  const me = meEmail_(), owner = ssOwnerEmail_();
  if (me && owner && me !== owner) return { success: false, error: '웹 앱이 ' + me + ' 계정으로 실행 중입니다 — 시트 주인(' + owner + ') 계정으로 웹 앱을 배포한 뒤 다시 누르세요' };
  const st = migState_();
  if (migLocked_() && st.phase && st.phase !== 'done') { migrateResume(); return migStatus_(); }
  const oldData = migOpenOld_(PROPS.getProperty('DATA_ROOT_ID'), '부민보건관리_데이터 (비공개)');
  const oldBackupId = PROPS.getProperty('BACKUP_ROOT_OLD_ID') || PROPS.getProperty('BACKUP_ROOT_ID');
  let oldBackup = null;
  try { oldBackup = oldBackupId ? DriveApp.getFolderById(oldBackupId) : null; } catch (_) { oldBackup = null; }
  const roots = [];
  if (ownerOf_(oldData) !== me) roots.push({ key: 'DATA_ROOT_ID', src: oldData });
  if (oldBackup && ownerOf_(oldBackup) !== me) roots.push({ key: 'BACKUP_ROOT_ID', src: oldBackup });
  if (!roots.length) {
    // v21.105 v21.104로 이미 이전을 마친 경우: 옛 백업의 PDF 사본 중 데이터에 없는 것(지운 PDF)만 가져오기
    if (st.phase === 'done' && !st.rescued && PROPS.getProperty('OLD_BACKUP_ROOT_ID')) { st.phase = 'rescue'; migSave_(st); migrateResume(); return migStatus_(); }
    return { success: false, error: '이미 모든 데이터 폴더의 주인이 ' + me + ' 입니다 — 옮길 것이 없습니다' };
  }
  const sh = migSheet_();
  const have = {}; migRows_().forEach(r => { if (r.kind === 'D') have[r.src] = r; });
  const out = { phase: 'copy', startedAt: nowKst_(), from: ownerOf_(oldData), to: me, roots: [], copied: 0, folders: 0, external: 0, relinkedCells: 0, relinkedFiles: 0, errors: [] };
  roots.forEach(x => {
    let dst;
    if (have[x.src.getId()]) dst = DriveApp.getFolderById(have[x.src.getId()].dst);
    else { dst = DriveApp.createFolder(x.src.getName()); sh.appendRow(['D', x.src.getId(), dst.getId(), x.src.getName(), '대기', nowKst_()]); }
    out.roots.push({ key: x.key, src: x.src.getId(), dst: dst.getId(), name: x.src.getName() });
  });
  migSave_(out);
  PROPS.setProperty('MIGRATING', '1');
  migrateResume();
  return migStatus_();
}
// 4분 30초씩 나눠 실행 (예약 1회짜리 · 시트 메뉴 ⑨ 다시 눌러도 이어서)
function migrateResume() {
  const st = migState_();
  if (!st.phase || st.phase === 'done') { migResumeTrigger_(false); return st; }
  const deadline = Date.now() + MIG_SLICE_MS;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) { migResumeTrigger_(true); return st; }
  try {
    if (st.phase === 'copy' && migCopy_(st, deadline)) st.phase = 'external';
    if (st.phase === 'external' && Date.now() < deadline && migExternal_(st, deadline)) st.phase = 'relink';
    if (st.phase === 'relink' && Date.now() < deadline && migRelink_(st, deadline)) st.phase = 'rescue';
    if (st.phase === 'rescue' && Date.now() < deadline && migRescue_(st, deadline)) migFinish_(st);
  } catch (e) {
    st.errors = (st.errors || []).concat(String(e.message || e)).slice(-20);
  } finally {
    migSave_(st);
    lock.releaseLock();
  }
  migResumeTrigger_(st.phase !== 'done');
  return st;
}
function migCopy_(st, deadline) {
  const sh = migSheet_();
  const rows = migRows_();
  const fileDone = {}, dirRow = {};
  rows.forEach(r => { if (r.kind === 'F') fileDone[r.src] = 1; if (r.kind === 'D') dirRow[r.src] = r; });
  const buf = [];
  const flush = () => { if (buf.length) { sh.getRange(sh.getLastRow() + 1, 1, buf.length, 6).setValues(buf.splice(0)); } };
  try {
    for (let i = 0; i < rows.length; i++) {   // 새로 찾은 하위 폴더도 이어서 (rows 뒤에 붙음)
      const d = rows[i];
      if (d.kind !== 'D' || d.st === '완료') continue;
      if (Date.now() > deadline) return false;
      const src = DriveApp.getFolderById(d.src), dst = DriveApp.getFolderById(d.dst);
      const si = src.getFolders();
      while (si.hasNext()) {
        const sub = si.next();
        if (MIG_SKIP_DIRS[sub.getName()] || dirRow[sub.getId()]) continue;
        const ex = dst.getFoldersByName(sub.getName());
        const nd = ex.hasNext() ? ex.next() : dst.createFolder(sub.getName());
        const r = { kind: 'D', src: sub.getId(), dst: nd.getId(), path: d.path + '/' + sub.getName(), st: '대기' };
        dirRow[sub.getId()] = r; rows.push(r);
        buf.push(['D', r.src, r.dst, r.path, '대기', nowKst_()]);
        st.folders = (st.folders || 0) + 1;
      }
      let cut = false;
      const list = [], fi = src.getFiles();
      while (fi.hasNext()) list.push(fi.next());
      const me = meEmail_();
      for (const f of list) {
        if (fileDone[f.getId()]) continue;
        if (Date.now() > deadline) { cut = true; break; }
        if (/\.옛본$/.test(f.getName())) { fileDone[f.getId()] = 1; buf.push(['F', f.getId(), '', d.path + '/' + f.getName(), '건너뜀', nowKst_()]); continue; }
        try {
          if (me && ownerOf_(f) === me) {   // 이미 새 주인 것(이전 전에 새 계정으로 저장된 파일): 복사 대신 옮김 (용량 두 배 방지 · 주소 그대로)
            f.moveTo(dst);
            fileDone[f.getId()] = 1;
            buf.push(['F', f.getId(), f.getId(), d.path + '/' + f.getName(), '옮김', nowKst_()]);
            st.copied = (st.copied || 0) + 1;
            if (buf.length >= 40) flush();
            continue;
          }
          const nf = f.makeCopy(f.getName(), dst);
          try { nf.setDescription(f.getDescription() || ''); } catch (_) {}
          try { if (String(f.getSharingAccess()) === String(DriveApp.Access.ANYONE_WITH_LINK)) nf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (_) {}
          fileDone[f.getId()] = 1;
          buf.push(['F', f.getId(), nf.getId(), d.path + '/' + f.getName(), '복사', nowKst_()]);
          st.copied = (st.copied || 0) + 1;
        } catch (e) {
          st.errors = (st.errors || []).concat(d.path + '/' + f.getName() + ': ' + (e.message || e)).slice(-20);
          fileDone[f.getId()] = 1;
          buf.push(['F', f.getId(), '', d.path + '/' + f.getName(), '실패', nowKst_()]);
        }
        if (buf.length >= 40) flush();
      }
      if (cut) return false;
      flush();
      if (d.row) sh.getRange(d.row, 5).setValue('완료');
      else { const all = migRows_(); const me = all.find(x => x.kind === 'D' && x.src === d.src); if (me) sh.getRange(me.row, 5).setValue('완료'); }
      d.st = '완료';
    }
    return true;
  } finally { flush(); }
}
// 시트 칸 · 기록 파일에 적힌 드라이브 파일 중 데이터 폴더 밖에 있고 새 주인 것이 아닌 것 (예: MSDS PDF 링크) → 새 데이터 폴더의 「이전_외부파일」로 복사
function migIdsInText_(text, set) { const s = String(text || ''); if (s.indexOf('google.com') < 0) return; (s.match(/(?:\/d\/|[?&]id=)[-\w]{25,}/g) || []).forEach(m => { set[m.replace(/^(?:\/d\/|[?&]id=)/, '')] = 1; }); }
function migExternal_(st, deadline) {
  const map = {}; migRows_().forEach(r => { if (r.kind === 'F') map[r.src] = r.dst || '-'; });
  const ids = {};
  SS.getSheets().forEach(sh => {
    if (sh.getName() === MIG_SHEET || sh.getLastRow() < 1) return;
    const rg = sh.getDataRange();
    rg.getValues().forEach(r => r.forEach(v => migIdsInText_(v, ids)));
    try { rg.getFormulas().forEach(r => r.forEach(v => migIdsInText_(v, ids))); } catch (_) {}
  });
  migRows_().forEach(r => {
    if (r.kind !== 'F' || !r.dst || !/\.json$/i.test(r.path)) return;
    try { migIdsInText_(DriveApp.getFileById(r.dst).getBlob().getDataAsString('UTF-8'), ids); } catch (_) {}
  });
  const me = meEmail_(), sh = migSheet_();
  const dataRoot = st.roots.find(x => x.key === 'DATA_ROOT_ID');
  if (!dataRoot) return true;
  let dir = null;
  for (const id of Object.keys(ids)) {
    if (map[id]) continue;
    if (Date.now() > deadline) return false;
    let f;
    try { f = DriveApp.getFileById(id); } catch (_) { map[id] = '-'; continue; }   // 폴더 · 지워진 파일 · 권한 없음
    if (ownerOf_(f) === me) { map[id] = id; continue; }
    try {
      dir = dir || backupSub_(DriveApp.getFolderById(dataRoot.dst), '이전_외부파일');
      const nf = f.makeCopy(f.getName(), dir);
      try { nf.setDescription(f.getDescription() || ''); } catch (_) {}
      try { nf.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (_) {}
      sh.appendRow(['F', id, nf.getId(), '이전_외부파일/' + f.getName(), '외부', nowKst_()]);
      map[id] = nf.getId();
      st.external = (st.external || 0) + 1;
    } catch (e) { st.errors = (st.errors || []).concat('외부 파일 ' + id + ': ' + (e.message || e)).slice(-20); map[id] = '-'; }
  }
  return true;
}
function migMap_() { const m = {}; migRows_().forEach(r => { if (r.dst && r.src !== r.dst) m[r.src] = r.dst; }); return m; }
function migSwap_(text, map) { return String(text).replace(DRIVE_ID_RE, x => map[x] || x); }
// 시트 칸 · 새 폴더의 기록 파일(JSON) 안 옛 파일 ID → 새 ID
function migRelink_(st, deadline) {
  const map = migMap_();
  if (!st.cellsDone) {
    SS.getSheets().forEach(sh => {
      if (sh.getName() === MIG_SHEET || sh.getLastRow() < 1) return;
      const rg = sh.getDataRange(), vals = rg.getValues();
      let fs = null; try { fs = rg.getFormulas(); } catch (_) {}
      vals.forEach((r, i) => r.forEach((v, j) => {
        const fm = fs && fs[i] && fs[i][j];
        if (fm) { const n = migSwap_(fm, map); if (n !== fm) { sh.getRange(i + 1, j + 1).setFormula(n); st.relinkedCells++; } return; }
        if (typeof v !== 'string' || v.indexOf('google.com') < 0) return;
        const n = migSwap_(v, map);
        if (n !== v) { sh.getRange(i + 1, j + 1).setValue(n); st.relinkedCells++; }
      }));
    });
    st.cellsDone = 1;
  }
  const msh = migSheet_();
  for (const r of migRows_()) {
    if (r.kind !== 'F' || !r.dst || r.st === '링크확인' || !/\.json$/i.test(r.path)) continue;
    if (Date.now() > deadline) return false;
    msh.getRange(r.row, 5).setValue('링크확인');
    try {
      const f = DriveApp.getFileById(r.dst), text = f.getBlob().getDataAsString('UTF-8');
      if (text.indexOf('google.com') < 0 && !Object.keys(map).some(k => text.indexOf(k) >= 0)) continue;
      const n = migSwap_(text, map);
      if (n !== text) {
        try { f.setContent(n); }
        catch (e) {   // 10MB 넘는 파일: 같은 폴더에 새로 만들고 예전 것은 휴지통 (내 파일)
          const par = f.getParents().next(), nf = par.createFile(Utilities.newBlob(n, 'application/json', f.getName()));
          try { nf.setDescription(f.getDescription() || ''); } catch (_) {}
          f.setTrashed(true);
        }
        st.relinkedFiles++;
      }
    } catch (e) { st.errors = (st.errors || []).concat(r.path + ': ' + (e.message || e)).slice(-20); }
  }
  return true;
}
function migFinish_(st) {
  st.roots.forEach(x => {
    PROPS.setProperty(x.key === 'DATA_ROOT_ID' ? 'OLD_DATA_ROOT_ID' : 'OLD_BACKUP_ROOT_ID', x.src);
    PROPS.setProperty(x.key, x.dst);
    // 옛 폴더 이름에 표시 (새 폴더와 이름이 같아 헷갈리지 않게) — 권한이 없으면 건너뜀
    try { const f = DriveApp.getFolderById(x.src); if (f.getName().indexOf('이전 완료') < 0) f.setName('(이전 완료 · 삭제 가능) ' + f.getName()); } catch (_) {}
  });
  PROPS.deleteProperty('BACKUP_ROOT_OLD_ID');
  PROPS.deleteProperty('MIGRATING');
  eduCacheClear_();
  st.phase = 'done'; st.doneAt = nowKst_();
  // 새 주인 계정으로 예약 다시 켜기 (매일 확인 · 월별 백업은 쓰던 것만)
  try {
    const ts = ScriptApp.getProjectTriggers();
    if (!ts.some(t => t.getHandlerFunction() === 'dailyCheck')) ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
    ensurePmCheck_();
    if (backupLast_().at && !ts.some(t => t.getHandlerFunction() === 'monthlyBackup')) ScriptApp.newTrigger('monthlyBackup').timeBased().onMonthDay(1).atHour(5).inTimezone(TZ).create();
    st.triggers = 1;
  } catch (_) {}
  try {
    const to = sysCfg_().adminEmail;
    if (to) MailApp.sendEmail({ to: to, subject: '[보건관리] 데이터 이전 완료 ' + st.doneAt.slice(0, 10),
      htmlBody: '<p>' + (st.from || '옛 계정') + ' → ' + st.to + ' 데이터 이전을 마쳤습니다.</p><ul><li>복사한 파일 ' + st.copied + '개 · 폴더 ' + st.folders + '개</li>' +
        '<li>데이터 폴더 밖 링크 파일 ' + st.external + '개</li>' + (st.rescuedFiles ? '<li>옛 백업 사본 중 데이터에 없던 PDF(지웠거나 재발급 전) ' + st.rescuedFiles + '개 → 새 백업 「교육일지 · 보호구 원본」</li>' : '') + '<li>링크를 바꾼 시트 칸 ' + st.relinkedCells + '개 · 기록 파일 ' + st.relinkedFiles + '개</li>' +
        (st.errors && st.errors.length ? '<li>문제 ' + st.errors.length + '건 — 관리자 화면 [데이터 이전]에서 확인</li>' : '') + '</ul>' +
        '<p>옛 계정 드라이브의 「(이전 완료 · 삭제 가능)」 폴더는 며칠 사용해 보고 이상이 없으면 옛 계정에서 삭제한 뒤 휴지통을 비우세요.</p>' });
  } catch (_) {}
}
// 시트 메뉴 ⑨
function migrateData() {
  const ui = SpreadsheetApp.getUi();
  const r = migStart_();
  if (!r.success) { ui.alert('데이터 이전', r.error, ui.ButtonSet.OK); return; }
  const s = r.state || {};
  ui.alert('데이터 이전', s.phase === 'done' ? '이전을 마쳤습니다. 복사 ' + s.copied + '개 · 링크 바꿈 ' + (s.relinkedCells + s.relinkedFiles) + '곳'
    : '이전을 시작했습니다 (지금까지 ' + (s.copied || 0) + '개 복사). 1분 뒤부터 자동으로 이어서 하고, 끝나면 메일을 보냅니다.\n그동안 파일 저장(교육일지 PDF 등)은 잠시 막힙니다.', ui.ButtonSet.OK);
}
function migOp_(req) {
  if (req.op === 'mig.start') return migStart_();
  if (req.op === 'mig.resume') { migrateResume(); return migStatus_(); }
  return migStatus_();
}

// ════════════════════════════════════════════════════════════════
// v21.105 드라이브 용량 경고 · 자동 정리 · 바뀐 PDF 예전판 보관
//  · 사용량(실행 계정 = 시트 주인)이 80 · 90 · 95%를 넘을 때 단계마다 한 번 보건관리자 메일 (5% 넘게 내려가면 다시 알림 가능)
//  · 구글 사용량에는 Gmail · 구글 포토도 들어감 / 한도가 없는 계정(조직)은 비율 없음
//  · 정리: 하루 지난 업로드 조각(_tmp) · 1년 지난 월별 엑셀(해마다 마지막 1개는 남김) → 휴지통 (30일 뒤 영구 삭제)
//  · 옛 주인 계정 파일 · 데이터 이전 중에는 건드리지 않음
// ════════════════════════════════════════════════════════════════
const STORAGE_LEVELS = [80, 90, 95];
const STORAGE_FULL_RE = /storage quota|storage limit|out of storage|저장용량|저장 용량|저장공간이|저장 공간이/i;
const KEEP_DIR = '바뀐 PDF 예전판';
const TMP_KEEP_MS = 24 * 3600 * 1000;
function gb_(b) { return (Number(b || 0) / 1073741824).toFixed(1) + 'GB'; }
function storageInfo_() {
  let used, limit;
  try { used = Number(DriveApp.getStorageUsed()); limit = Number(DriveApp.getStorageLimit()); }
  catch (e) { return { ok: false, error: '사용량을 읽지 못했습니다: ' + (e.message || e) }; }
  const pct = limit > 0 && isFinite(used) ? Math.round(used * 1000 / limit) / 10 : null;
  return { ok: true, used: used, limit: limit, pct: pct, alerted: Number(PROPS.getProperty('STORAGE_ALERT') || 0) };
}
function storageCheck_() {
  if (migLocked_()) return { skipped: 'migrating' };   // 이전 중에는 복사본 때문에 잠깐 늘어남 → 경고하지 않음
  const st = storageInfo_();
  if (!st.ok || st.pct == null) return st;
  const last = st.alerted;
  const lvl = STORAGE_LEVELS.filter(l => st.pct >= l).pop() || 0;
  if (lvl > last) {
    const to = sysCfg_().adminEmail;
    let sent = false;
    if (to) {
      try {
        MailApp.sendEmail({ to: to, name: '부민병원 보건관리', subject: '[보건관리] 구글 드라이브 저장공간 ' + st.pct + '% 사용',
          htmlBody: '<div style="font-family:sans-serif;font-size:14px;line-height:1.6"><p>보건관리 시스템 서버 계정의 구글 저장공간을 <b>' + st.pct + '%</b> 쓰고 있습니다 (' + gb_(st.used) + ' / ' + gb_(st.limit) + ').</p>' +
            '<ul><li>사용량에는 드라이브 · Gmail(보낸 메일 첨부 포함) · 구글 포토가 함께 들어갑니다.</li>' +
            '<li>먼저 드라이브 <b>휴지통 비우기</b> → drive.google.com/drive/quota 에서 큰 파일 확인</li>' +
            '<li>가득 차면 교육일지 PDF · 기록 저장이 실패합니다 — 필요하면 Google One 용량 추가</li></ul></div>' });
        sent = true;
      } catch (_) {}
    }
    if (sent || !to) PROPS.setProperty('STORAGE_ALERT', String(lvl));
    st.mailed = sent; st.alerted = lvl;
  } else if (lvl < last && st.pct < last - 5) {
    PROPS.setProperty('STORAGE_ALERT', String(lvl)); st.alerted = lvl;   // 정리해서 충분히 내려가면 다음에 다시 알림
  }
  return st;
}
function storageStatus_() {
  const st = storageInfo_();
  let clean = {}; try { clean = JSON.parse(PROPS.getProperty('CLEAN_LAST') || '{}'); } catch (_) {}
  return Object.assign({ success: !!st.ok, levels: STORAGE_LEVELS, clean: clean, migrating: migLocked_() }, st);
}
function cleanLog_(k, n) {
  let c = {}; try { c = JSON.parse(PROPS.getProperty('CLEAN_LAST') || '{}'); } catch (_) {}
  c[k] = { at: nowKst_(), n: n }; PROPS.setProperty('CLEAN_LAST', JSON.stringify(c));
}
// 내 파일만 휴지통으로 (옛 주인 파일은 건드리지 않음)
function trashMine_(f, me) { if (!me || ownerOf_(f) !== me) return false; try { f.setTrashed(true); return true; } catch (_) { return false; } }
function tmpCleanup_() {
  if (migLocked_()) return 0;
  const tmp = getFolder_(['_tmp'], false); if (!tmp) return 0;
  const me = meEmail_(), cut = Date.now() - TMP_KEEP_MS;
  let n = 0;
  const it = tmp.getFiles(), list = [];
  while (it.hasNext()) list.push(it.next());
  list.forEach(f => { if (f.getLastUpdated().getTime() < cut && trashMine_(f, me)) n++; });   // 올리는 중인 조각(하루 안)은 그대로
  cleanLog_('tmp', n);
  return n;
}
// 월별 엑셀: 1년 안은 모두 · 그 전은 해마다 마지막 1개만 (이름의 날짜로 판단, 날짜를 못 읽으면 남김)
function xlsxRetention_(justMade) {
  if (migLocked_()) return 0;
  const dir = backupSub_(backupRoot_(), '엑셀 (매월)');
  const me = meEmail_(), today = todayKst_(), cut = addDays_(today, -366);
  const it = dir.getFiles(), rows = [];
  while (it.hasNext()) {
    const f = it.next(), m = /^교육현황_(\d{4})-(\d{2})-(\d{2})\.xlsx$/.exec(f.getName());
    if (!m || (justMade && f.getId() === justMade.getId())) continue;
    rows.push({ f: f, d: m[1] + '-' + m[2] + '-' + m[3], y: m[1] });
  }
  const lastOfYear = {};
  rows.forEach(r => { const k = lastOfYear[r.y]; if (!k || r.d > k.d || (r.d === k.d && r.f.getLastUpdated() > k.f.getLastUpdated())) lastOfYear[r.y] = r; });
  let n = 0;
  rows.forEach(r => { if (r.d >= cut || lastOfYear[r.y] === r) return; if (trashMine_(r.f, me)) n++; });
  cleanLog_('xlsx', n);
  return n;
}
// 재발급으로 바뀐 예전 PDF → 백업 폴더 「바뀐 PDF 예전판/교육일지/2026-12/이름 (예전판 2026-12-21 0930).pdf」
function keepOldPdf_(f, path) {
  try {
    const segs = path.split('/');
    let dir = backupSub_(backupRoot_(), KEEP_DIR);
    segs.slice(0, -1).forEach(sg => { dir = backupSub_(dir, sg); });
    const stamp = nowKst_().replace('T', ' ').slice(0, 16).replace(':', '');
    const base = segs[segs.length - 1].replace(/\.pdf$/i, '');
    let name = base + ' (예전판 ' + stamp + ').pdf', k = 2;
    while (dir.getFilesByName(name).hasNext()) name = base + ' (예전판 ' + stamp + ' ' + (k++) + ').pdf';
    f.moveTo(dir);
    try { f.setName(name); } catch (_) {}
    return true;
  } catch (_) { return false; }
}

// v21.105 옛 백업 「교육일지 · 보호구 원본」(PDF 사본) 중 데이터 폴더에 없는 것 = 지워졌거나 재발급 전 PDF → 새 백업 같은 경로로 복사
//  · 데이터에 있는 것과 같은 이름은 건너뜀 (사본만 두 배로 늘지 않게). 끊겨도 이어서 (_데이터이전기록 'R' 줄)
function migRescue_(st, deadline) {
  const pick = (k, prop) => { const r = (st.roots || []).find(x => x.key === k); return r ? r[prop] : ''; };
  const oldBk = pick('BACKUP_ROOT_ID', 'src') || PROPS.getProperty('OLD_BACKUP_ROOT_ID');
  const newBk = pick('BACKUP_ROOT_ID', 'dst') || PROPS.getProperty('BACKUP_ROOT_ID');
  const newData = pick('DATA_ROOT_ID', 'dst') || PROPS.getProperty('DATA_ROOT_ID');
  if (!oldBk || !newBk || !newData || oldBk === newBk) { st.rescued = 1; return true; }
  let mirror;
  try { const it = DriveApp.getFolderById(oldBk).getFoldersByName('교육일지 · 보호구 원본'); mirror = it.hasNext() ? it.next() : null; } catch (_) { mirror = null; }
  if (!mirror) { st.rescued = 1; return true; }
  const sh = migSheet_(), done = {};
  migRows_().forEach(r => { if (r.kind === 'R') done[r.src] = 1; });
  const dataRoot = DriveApp.getFolderById(newData), bkRoot = DriveApp.getFolderById(newBk);
  const inData = (segs, name) => {
    let f = dataRoot;
    for (const sg of segs) { const it = f.getFoldersByName(sg); if (!it.hasNext()) return false; f = it.next(); }
    return f.getFilesByName(name).hasNext();
  };
  const dstDir = segs => { let f = backupSub_(bkRoot, '교육일지 · 보호구 원본'); segs.forEach(sg => { f = backupSub_(f, sg); }); return f; };
  let cut = false;
  const walk = (dir, segs) => {
    const fl = [], fi = dir.getFiles(); while (fi.hasNext()) fl.push(fi.next());
    for (const f of fl) {
      if (done[f.getId()]) continue;
      if (Date.now() > deadline) { cut = true; return; }
      let st8 = '있음';
      if (!inData(segs, f.getName())) {
        try { const d = dstDir(segs); if (!d.getFilesByName(f.getName()).hasNext()) f.makeCopy(f.getName(), d); st8 = '구조'; st.rescuedFiles = (st.rescuedFiles || 0) + 1; }
        catch (e) { st8 = '실패'; st.errors = (st.errors || []).concat('지운 PDF ' + f.getName() + ': ' + (e.message || e)).slice(-20); }
      }
      done[f.getId()] = 1;
      sh.appendRow(['R', f.getId(), '', segs.concat(f.getName()).join('/'), st8, nowKst_()]);
    }
    const si = dir.getFolders();
    while (si.hasNext() && !cut) { const sub = si.next(); walk(sub, segs.concat(sub.getName())); }
  };
  walk(mirror, []);
  if (cut) return false;
  st.rescued = 1;
  return true;
}
