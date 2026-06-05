// =========================================================================
// 1. 기본 환경 설정
// =========================================================================
// ★ 주의: 실제 시트의 ID와 현재 데이터가 있는 시트(탭) 이름을 맞춰주세요.
const SPREADSHEET_ID = '1_BVWAFhiT9msasJZeLjOYlgZYoq_Cf9-OJlEVvbFMZo'; 
const SHEET_NAME = '통합_심사시트'; 

// 심사위원 명단
const JUDGES = ["피치", "포포", "구름이"];

// =========================================================================
// 2. 웹 앱 접속 시 화면(Index.html) 렌더링
// =========================================================================
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('비버롹스 심사 시스템')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// =========================================================================
// 3. 구글 시트 데이터 읽어오기 (프론트엔드에서 호출)
// =========================================================================
function getGamesData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  
  if (!sheet) throw new Error(`'${SHEET_NAME}' 시트를 찾을 수 없습니다.`);

  const data = sheet.getDataRange().getValues();
  const headers = data.shift(); // 1행(헤더) 분리. 스크립트는 2행부터 데이터로 취급합니다.
  
  const processedGames = [];
  // A열(넘버)이 비어있지 않은 유효한 데이터만 추려냅니다.
  const validData = data.filter(row => row[0] !== ""); 
  const totalGames = validData.length;
  const chunkSize = Math.ceil(totalGames / 3);

  // 시트 각 행을 돌면서 프론트엔드용 JSON 객체로 변환
  validData.forEach((row, index) => {
    const gameId = row[0]; // A열 (0)
    
    // 자동 배정 로직 (전체 개수를 3등분하여 2명씩 배분)
    let assignedJudges = [];
    if (index < chunkSize) assignedJudges = [JUDGES[0], JUDGES[1]]; // 피치, 포포
    else if (index < chunkSize * 2) assignedJudges = [JUDGES[1], JUDGES[2]]; // 포포, 구름이
    else assignedJudges = [JUDGES[2], JUDGES[0]]; // 구름이, 피치

    // 심사 상태 및 데이터 파싱 로직 (저장된 값이 있으면 가져오고 없으면 pending)
    const parseJudgeData = (statusCol, scoreCol, detailCol) => {
      const status = row[statusCol] || "pending";
      const score = row[scoreCol] || 0;
      let answers = null;
      try { if (row[detailCol]) answers = JSON.parse(row[detailCol]); } catch(e) {}
      return { status: status, score: score, answers: answers };
    };

    // Y열(24)까지가 폼 데이터, Z열(25)부터 배정 심사위원
    // 엑셀의 AB열(27)부터 심사 기록 매핑 (Z:25, AA:26, AB:27)
    const judgeData = {
      "피치": parseJudgeData(27, 28, 29),   // AB, AC, AD
      "포포": parseJudgeData(30, 31, 32),   // AE, AF, AG
      "구름이": parseJudgeData(33, 34, 35), // AH, AI, AJ
    };

    // 통합 심사(최종 합불) 데이터 파싱 (AK열(36))
    const finalDecision = {
      status: row[36] || "pending",
      comment: "" // 코멘트란 제외
    };

    // 프론트엔드 포맷으로 객체 조립 (열 인덱스 매핑 완료)
    processedGames.push({
      id: gameId,
      country: row[1] || "-",             // B열: 국가
      location: row[2] || "-",            // C열: 소재지
      teamName: row[7] || "미입력",       // H열: 팀명
      gameName: row[16] || "미입력",      // Q열: 게임명
      genre: row[17] || "미입력",         // R열: 장르
      platform: row[18] || "PC",          // S열: 플랫폼
      targetUser: row[21] || "-",         // V열: 타겟유저
      oneLineIntro: row[19] || "-",       // T열: 한 줄 소개
      detailIntro: row[20] || "-",        // U열: 상세 소개
      teamIntro: row[13] || "-",          // N열: 팀(개발사) 소개
      prevExhibition: row[15] || "신규",  // P열: 이전 전시
      videoUrl: row[23] || "#",           // X열: 영상 링크
      assignedJudges: assignedJudges,
      judgeData: judgeData,
      finalDecision: finalDecision
    });
  });

  return processedGames;
}

// =========================================================================
// 4. 심사 결과 단일 엑셀에 기록하기 (개별 심사창에서 호출)
// =========================================================================
function saveEvaluationToSheet(gameId, role, status, score, answersObj) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] == gameId) {
      rowIndex = i + 1; 
      break;
    }
  }
  
  if (rowIndex === -1) throw new Error("해당 게임을 찾을 수 없습니다.");

  if (role === "final_judge") {
    sheet.getRange(rowIndex, 37).setValue(status);
  } else {
    let startCol = 0;
    if (role === "피치") startCol = 28;       
    else if (role === "포포") startCol = 31;  
    else if (role === "구름이") startCol = 34; 
    
    if (startCol > 0) {
      sheet.getRange(rowIndex, startCol).setValue(status);
      sheet.getRange(rowIndex, startCol + 1).setValue(score);
      sheet.getRange(rowIndex, startCol + 2).setValue(JSON.stringify(answersObj));
    }
  }
  return true;
}

// =========================================================================
// 5. 심사 결과 일괄 엑셀 기록하기 (드래그 큐에서 묶음으로 호출)
// =========================================================================
function batchSaveEvaluations(batchData) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  // 속도 최적화를 위해 게임ID를 key로 하는 행 번호(rowIndex) 딕셔너리 생성
  const rowIndexMap = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] !== "") {
      rowIndexMap[data[i][0]] = i + 1;
    }
  }

  // 묶음으로 들어온 데이터를 한 번에 시트에 뿌리기
  batchData.forEach(item => {
    const { gameId, role, status, score, answers } = item;
    const rowIndex = rowIndexMap[gameId];
    if (!rowIndex) return;

    if (role === "final_judge") {
      sheet.getRange(rowIndex, 37).setValue(status);
    } else {
      let startCol = 0;
      if (role === "피치") startCol = 28;
      else if (role === "포포") startCol = 31;
      else if (role === "구름이") startCol = 34;
      
      if (startCol > 0) {
        sheet.getRange(rowIndex, startCol).setValue(status);
        sheet.getRange(rowIndex, startCol + 1).setValue(score);
        sheet.getRange(rowIndex, startCol + 2).setValue(JSON.stringify(answers));
      }
    }
  });

  return true;
}
