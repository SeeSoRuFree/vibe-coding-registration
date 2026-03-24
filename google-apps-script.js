// Google Apps Script - 스프레드시트에 붙여넣기
// 사용법:
// 1. Google 스프레드시트 생성
// 2. 확장 프로그램 > Apps Script 클릭
// 3. 아래 코드 붙여넣기
// 4. 배포 > 새 배포 > 웹 앱 선택
//    - 실행 주체: 나
//    - 액세스 권한: 모든 사용자
// 5. 배포 후 받은 URL을 index.html의 GOOGLE_SCRIPT_URL에 붙여넣기

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = JSON.parse(e.postData.contents);

    // 헤더가 없으면 추가
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['접수일시', '이름', '이메일', '전화번호', '소속', '코딩 경험', '참가 동기']);
    }

    sheet.appendRow([
      new Date().toLocaleString('ko-KR', { timeZone: 'Asia/Seoul' }),
      data.name,
      data.email,
      data.phone,
      data.organization,
      data.experience,
      data.motivation
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ result: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: 'error', message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
