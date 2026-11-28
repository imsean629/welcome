/**
 * 회식 투표 저장용 Apps Script
 * 1) 새 구글 시트 생성 → 확장 프로그램 > Apps Script → 이 코드 붙여넣기
 * 2) 배포 > 새 배포 > 유형: 웹 앱
 *    - 실행 사용자: 나
 *    - 액세스 권한: 모든 사용자
 * 3) 발급된 웹앱 URL을 index.html 의 CONFIG.API_URL 에 붙여넣기
 * 시트에 id / attend / choice / ts 열이 자동 생성되고, 같은 기기(id)는 덮어씁니다(재투표 가능).
 */
const SHEET_NAME = "votes";
const MAX_ROWS = 50; // 장난 방지용 상한

function spreadsheet_() {
  // 시트에서 연 스크립트면 그 시트를, 아니면 "회식 투표" 시트를 자동으로 만들어 계속 사용
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("SHEET_ID");
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create("회식 투표");
  props.setProperty("SHEET_ID", ss.getId());
  return ss;
}

function sheet_() {
  const ss = spreadsheet_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["id", "attend", "choice", "ts"]);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const votes = rows
    .filter(r => r[0])
    .map(r => ({ id: String(r[0]), attend: String(r[1]), choice: String(r[2]), ts: String(r[3]) }));
  return json_({ ok: true, votes });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const v = JSON.parse(e.postData.contents || "{}");
    const id = String(v.id || "").slice(0, 40);
    if (!id) return json_({ ok: false, error: "id required" });
    const attend = v.attend === "YES" ? "YES" : "NO";
    const choice = String(v.choice || "").slice(0, 20);
    const sh = sheet_();
    const data = sh.getDataRange().getValues();
    const now = new Date().toISOString();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === id) {
        sh.getRange(i + 1, 1, 1, 4).setValues([[id, attend, choice, now]]);
        return json_({ ok: true, updated: true });
      }
    }
    if (data.length - 1 >= MAX_ROWS) return json_({ ok: false, error: "full" });
    sh.appendRow([id, attend, choice, now]);
    return json_({ ok: true, created: true });
  } finally {
    lock.releaseLock();
  }
}
