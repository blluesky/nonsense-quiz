/**
 * 넌센스 퀴즈 50 — 구글 시트 실시간 점수 연동
 * 구글 시트 > 확장 프로그램 > Apps Script 에 이 코드를 통째로 붙여넣고
 * 배포 > 새 배포 > 웹 앱 (실행: 나 / 액세스: 모든 사용자) 로 배포하세요.
 */
const SHEET_NAME = '점수';
// 점수를 기록할 구글 시트 ID (시트 주소 /d/ 와 /edit 사이)
const SPREADSHEET_ID = '1eP5o6SeeEQvnqR8EE6_PgNJJvJFbX1sga4RaZYy9_Kk';
const HEADERS = ['ID', '이름', '점수', '정답 수', '푼 문제', '전체', '상태', '최종 업데이트'];

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#9b5de5').setFontColor('#ffffff');
    sh.hideColumns(1); // ID 열 숨김
  }
  return sh;
}

// 수식 주입 방지 (=, +, -, @ 로 시작하는 이름)
function safe_(v) {
  v = String(v == null ? '' : v).slice(0, 20);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

// 퀴즈 → 시트 : 점수 저장 (같은 ID면 덮어쓰기)
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = getSheet_();
    const row = [
      safe_(d.id), safe_(d.name), Number(d.score) || 0, Number(d.correct) || 0,
      Number(d.answered) || 0, Number(d.total) || 50, safe_(d.state), new Date()
    ];
    const last = sh.getLastRow();
    let target = -1;
    if (last > 1) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === String(d.id)) { target = i + 2; break; }
      }
    }
    if (target > 0) sh.getRange(target, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 시트 → 퀴즈 : 실시간 랭킹 조회
function doGet() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  const rows = last > 1
    ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues().map(r => ({
        id: String(r[0]), name: String(r[1]).replace(/^'/, ''), score: r[2], correct: r[3],
        answered: r[4], total: r[5], state: r[6]
      }))
    : [];
  rows.sort((a, b) => b.score - a.score || b.correct - a.correct);
  return json_({ ok: true, rows: rows });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// (선택) 새 게임 전에 점수판 초기화 — Apps Script 편집기에서 직접 실행
function resetScores() {
  const sh = getSheet_();
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
}
