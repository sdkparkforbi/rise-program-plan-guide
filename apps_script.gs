/**
 * 프로그램 시행계획(안) 작성 가이드 — 실시간 응답 수집용 Google Apps Script
 *
 * [설치 방법]
 * 1) 구글 드라이브에서 새 구글 스프레드시트 생성
 * 2) 상단 메뉴 [확장 프로그램] → [Apps Script] 클릭
 * 3) 기본 코드(Code.gs) 내용을 모두 지우고 이 파일 내용을 붙여넣기 → 저장(💾)
 * 4) 우측 상단 [배포] → [새 배포] → 유형 [웹 앱] 선택
 *      - 설명: 아무거나
 *      - 다음 사용자 인증 정보로 실행: "나(본인)"
 *      - 액세스 권한이 있는 사용자: "모든 사용자"
 *    → [배포] → 권한 검토/허용
 * 5) 표시되는 "웹 앱 URL"(https://script.google.com/macros/s/..../exec)을 복사
 * 6) 그 URL을 담당자에게 전달 → index.html의 GAS_URL 값에 넣으면 끝
 *
 * 이후 누군가 가이드 페이지에서 입력하면, 입력 즉시 이 스프레드시트의
 * "응답" 시트에 한 사람당 한 행으로 실시간 저장/갱신됩니다.
 */

var SHEET_NAME = '응답';
var HEADERS = ['세션ID','최종저장', '과제(프로그램)명','작성자',
  '1. 단위과제/과제명','2. 과제명','3. 목적','4. 수요·적용 대상','5. 수행 방식',
  '6. 수행 장소','7. 수행 기간','8. 추진 배경','9. 과업·연구 내용',
  '10. 기대효과','11. 예산(연구개발비)','12. 첨부 자료'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var d = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) { sh = ss.insertSheet(SHEET_NAME); }
    if (sh.getLastRow() === 0) { sh.appendRow(HEADERS); }

    var row = [
      d.sid || '', new Date(), d.prog || '', d.author || '',
      d.a1||'', d.a2||'', d.a3||'', d.a4||'', d.a5||'', d.a6||'',
      d.a7||'', d.a8||'', d.a9||'', d.a10||'', d.a11||'', d.a12||''
    ];

    // 세션ID로 기존 행을 찾아 갱신(없으면 새 행 추가) → 실시간 덮어쓰기
    var found = -1;
    var n = sh.getLastRow() - 1;
    if (n > 0) {
      var ids = sh.getRange(2, 1, n, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (ids[i][0] === d.sid) { found = i + 2; break; }
      }
    }
    if (found > 0) { sh.getRange(found, 1, 1, row.length).setValues([row]); }
    else { sh.appendRow(row); }

    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('RISE 시행계획 가이드 수집 엔드포인트 (정상 작동)');
}
