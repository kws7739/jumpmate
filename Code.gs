/**
 * 점프메이트 · 구글 시트 연결 (Apps Script)
 * - 제자리 멀리뛰기 · 서전트 점프 앱에서 보낸 학생 기록을 시트에 한 줄씩 모아요.
 *   (「제자리 멀리뛰기 기록」「서전트 점프 기록」 탭이 저절로 생겨요)
 *
 * 사용 방법
 * 1) 구글 시트를 새로 만들고 [확장 프로그램 → Apps Script]를 열어요.
 * 2) 이 코드를 모두 붙여 넣고, 아래 SCHOOL_CODE를 원하는 학교 코드로 바꿔요 (앱에도 같은 코드를 넣어요).
 * 3) [배포 → 새 배포 → 유형: 웹 앱] · 다음 사용자로 실행: 나 · 액세스 권한: 모든 사용자 → 배포
 * 4) 나오는 "웹 앱 URL"(https://script.google.com/macros/s/…/exec)을 앱의 설정 탭 → 구글 시트 웹 앱 주소에 붙여 넣어요.
 * 코드를 고친 뒤에는 [배포 → 배포 관리 → 수정(연필) → 버전: 새 버전 → 배포]를 해야 반영돼요.
 * Made by 곰팅이73
 */
const SCHOOL_CODE = "1234";            // 앱에 넣는 '학교 코드'와 같아야 기록이 저장돼요. 비워 두면 확인하지 않아요.

function doGet(e){
  const p = (e && e.parameter) || {};
  if(!checkKey_(p.key)) return out_({ ok:false, error:"학교 코드가 맞지 않아요" });
  return out_({ ok:true, app:"jumpmate", sheet: SpreadsheetApp.getActiveSpreadsheet().getName() });
}

function doPost(e){
  let d = {};
  try{ d = JSON.parse(e.postData.contents); }catch(err){ return out_({ ok:false, error:"잘못된 요청이에요" }); }
  if(!checkKey_(d.key)) return out_({ ok:false, error:"학교 코드가 맞지 않아요" });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    if(d.action === "record") return out_(record_(String(d.sheet || "기록"), d.row || {}));
    if(d.action === "ping") return out_({ ok:true });
    return out_({ ok:false, error:"알 수 없는 요청이에요" });
  } finally { lock.releaseLock(); }
}

function checkKey_(k){ return !SCHOOL_CODE || String(k || "") === SCHOOL_CODE; }
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// 학생 기록: 보낸 항목 이름이 그대로 열 제목이 돼요 (새 항목이 오면 열을 자동으로 늘려요)
function record_(name, row){
  const keys = Object.keys(row); if(!keys.length) return { ok:false, error:"내용이 없어요" };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if(!sh){ sh = ss.insertSheet(name); sh.appendRow(keys); sh.setFrozenRows(1); sh.getRange(1, 1, 1, keys.length).setFontWeight("bold").setBackground("#e3f7ec"); }
  let head = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
  const add = keys.filter(k => head.indexOf(k) < 0);
  if(add.length){ sh.getRange(1, head.length + 1, 1, add.length).setValues([add]).setFontWeight("bold").setBackground("#e3f7ec"); head = head.concat(add); }
  sh.appendRow(head.map(h => row[h] === undefined || row[h] === null ? "" : row[h]));
  return { ok:true };
}
