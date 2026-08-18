function createAutomatedEmailDrafts() {
  /**
 * 포워더들 메일리스트 스프리드시트등 가져오는 부분
 */
  const folderId = '1VLv23Hg5sl5Nd8kztGPnAfNj7a1J1C5R'; 
  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFilesByType(MimeType.PDF); 
  const spreadsheetId = '1aVIPExd-26cILrlRW6lxemxWColFbBHgGkE6UeqbS4k';
  const ss = SpreadsheetApp.openById(spreadsheetId);
const sheets = ss.getSheets(); 
  /**
 * latestFile/latestDate 변수 초기화
 */
  let latestFile = null;
  let latestDate = 0;
    /**
 * 첨부할 뉴스레터(PDF파일) 검색해보고 있으면 const latestFile 안에 해당 경로 넣고, 없을 경우, 첨부파일 없다는 방어코드 작성-> 첨부파일 없을 시 실행 중지
 */
  while (files.hasNext()) {
    const file = files.next();
    const createdDate = file.getDateCreated().getTime();
    if (createdDate > latestDate) {
      latestDate = createdDate;
      latestFile = file;
    }
  }
  if (!latestFile) {
    Logger.log("폴더에 첨부할 PDF 파일이 없습니다! 중단합니다.");
    return;
  }

  const pdfBlob = latestFile.getBlob(); 
  const pdfName = latestFile.getName();
  /**
 * 오늘 날짜 구함
 */
  const now = new Date();
  const year = now.getFullYear(); 
  const month = now.getMonth() + 1;
  const date = now.getDate();
  const weekOfMonth = Math.ceil(date / 7); 
  /**
 * 발신자 메일
 */
  const senderEmail = 'no-reply@fatesinc.com';
  /**
 * 발신지 메일
 */
  const toEmail = 'no-reply@fatesinc.com';
  /**
 * 메일제목
 */
  const mailSubject = `<<일본 파테스 / FATES JAPAN>>${year}년 ${month}월 ${weekOfMonth}주차 FATES 물류레터`;
  let signature = '';
  try{
      signature = GmailSignatureAPI.Users.Settings.SendAs.get('me', senderEmail).signature;
  }catch(error){
    Logger.log(error);
  }
   /**
 * 메일본문HTML
 */
  const htmlBody = `
    <p>안녕하세요.</p>
    <p>일본 FATES입니다.</p>
    <p>저희 파테스는 2012년 도쿄 설립 이래 14년간 다져온 포워딩 전문성과 탄탄한 네트워크를 바탕으로,</p>
    <p>한일 양국은 물론 전 세계를 연결하는 맞춤형 물류 솔루션을 제공하고 있습니다.</p>
    <p>귀사의 성공적인 비즈니스를 지원하기 위해,</p>
    <p>현재 일본 물류 상황에 대한 뉴스레터를 첨부하여 보내드립니다.</p>
    <p>업무에 유용한 참고 자료가 되기를 바랍니다.</p>
    <p>그 밖에 필요한 내용이 있으시면 언제든지 편하게 연락 주시기 바랍니다.</p>
    <p>감사합니다.</p>
    <p>파테스 임직원 드림</p>
    ${signature}
  `;
  
  const processedEmails = new Set();
  
  const myEmail = `no_reply@fatesinc.com`;
  /**
 * bcc로 지정할 수 있는 양이 최대 50개 이기 때문에 bcc_SIZE를 50으로 지정
 */
  const bcc_SIZE = 50;

  Logger.log(`이번 주 첨부될 최신 PDF: ${pdfName}`);
  /**
 * 실제 메일 전송부분
 */
  sheets.forEach((sheet) => {
    const sheetName = sheet.getName();
    const data = sheet.getDataRange().getValues();
    if (data.length === 0) return;
    
    const numCols = data[0].length;
    for (let c = 0; c < numCols; c++) {
      const bccList = []; 
      
      for (let r = 0; r < data.length; r++) {
        const cellValue = String(data[r][c]).trim();
        const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
        if (emailRegex.test(cellValue)) {
          const email = cellValue;
          if (processedEmails.has(email)) continue; 
          processedEmails.add(email);
          bccList.push(email);
        }
      }
      if (bccList.length > 0) {
        for (let i = 0; i < bccList.length; i += bcc_SIZE) {
          const bccChunk = bccList.slice(i, i + bcc_SIZE);
          const bccString = bccChunk.join(",");
          try {
            GmailApp.createDraft(myEmail, mailSubject, "", {
              to:toEmail,
              from: senderEmail, 
              bcc: bccString, 
              htmlBody: htmlBody,
              attachments: [pdfBlob],
            });
            Logger.log(`[성공] ${sheetName} 시트, ${c + 1}번째 열 - ${bccChunk.length}명치 드래프트 생성`);
          } catch (error) {
            Logger.log(`[실패] ${sheetName} 시트, ${c + 1}번째 열 - 에러: ${error.message}`);
          }
        }
      }
    }
  });
  Logger.log(`완료!`);
}
/**
 * 메이크에서 앱스스크립트 데이터 받기 위한 메서드
 */
function doPost(e) {
  try {
    createAutomatedEmailDrafts();
    return ContentService.createTextOutput("Success: 작업이 완료되었습니다!");
  } catch (error) {
    return ContentService.createTextOutput("Error: " + error.message);
  }
}