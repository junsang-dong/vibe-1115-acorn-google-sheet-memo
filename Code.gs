/**
 * Google Sheet 메모장 웹앱
 * 메모 데이터를 Google Sheet에 저장하고 관리하는 Apps Script
 */

// 웹앱 HTML 페이지 제공
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Google Sheet 메모장')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 시트 초기화 및 대시보드 설정
function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // memo 시트 생성 또는 가져오기
  let memoSheet = ss.getSheetByName('memo');
  if (!memoSheet) {
    memoSheet = ss.insertSheet('memo');
    memoSheet.appendRow(['날짜', '시간', '메모 내용', '작성일시']);
    
    // 헤더 스타일링
    const headerRange = memoSheet.getRange(1, 1, 1, 4);
    headerRange.setBackground('#4285f4');
    headerRange.setFontColor('#ffffff');
    headerRange.setFontWeight('bold');
    headerRange.setHorizontalAlignment('center');
  }
  
  // dashboard 시트 생성 또는 가져오기
  let dashboardSheet = ss.getSheetByName('dashboard');
  if (!dashboardSheet) {
    dashboardSheet = ss.insertSheet('dashboard');
    setupDashboard(dashboardSheet);
  }
  
  return '시트 초기화 완료';
}

// 대시보드 설정
function setupDashboard(dashboardSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 제목
  dashboardSheet.getRange('A1').setValue('📊 메모 대시보드');
  dashboardSheet.getRange('A1').setFontSize(20).setFontWeight('bold');
  
  // 전체 메모 개수
  dashboardSheet.getRange('A3').setValue('전체 메모 개수:');
  dashboardSheet.getRange('B3').setFormula('=COUNTA(memo!A:A)-1');
  dashboardSheet.getRange('B3').setFontWeight('bold').setFontSize(14);
  
  // 오늘 작성한 메모
  dashboardSheet.getRange('A4').setValue('오늘 작성한 메모:');
  dashboardSheet.getRange('B4').setFormula('=COUNTIF(memo!A:A, TEXT(TODAY(), "yyyy-MM-dd"))');
  dashboardSheet.getRange('B4').setFontWeight('bold').setFontSize(14);
  
  // 이번 주 메모
  dashboardSheet.getRange('A5').setValue('이번 주 메모:');
  dashboardSheet.getRange('B5').setFormula('=SUMPRODUCT((memo!A2:A<>"")*(memo!A2:A>=TEXT(TODAY()-WEEKDAY(TODAY())+1,"yyyy-MM-dd"))*(memo!A2:A<=TEXT(TODAY(),"yyyy-MM-dd")))');
  dashboardSheet.getRange('B5').setFontWeight('bold').setFontSize(14);
  
  // 최근 메모 작성일
  dashboardSheet.getRange('A6').setValue('최근 메모 작성일:');
  dashboardSheet.getRange('B6').setFormula('=IF(COUNTA(memo!A:A)>1, MAX(memo!D2:D), "없음")');
  dashboardSheet.getRange('B6').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  
  // 일별 메모 통계 테이블
  dashboardSheet.getRange('A8').setValue('📅 일별 메모 작성 통계');
  dashboardSheet.getRange('A8').setFontWeight('bold').setFontSize(14);
  
  dashboardSheet.getRange('A9').setValue('날짜');
  dashboardSheet.getRange('B9').setValue('메모 개수');
  dashboardSheet.getRange('A9:B9').setBackground('#e8f0fe').setFontWeight('bold');
  
  // 일별 통계 데이터 (최근 30일)
  dashboardSheet.getRange('A10').setFormula('=UNIQUE(FILTER(memo!A2:A, memo!A2:A<>"", memo!A2:A>=TEXT(TODAY()-30, "yyyy-MM-dd")))');
  dashboardSheet.getRange('B10').setFormula('=IF(A10<>"", COUNTIF(memo!A:A, A10), "")');
  
  // 차트 생성 - 일별 메모 개수
  const chartRange = dashboardSheet.getRange('A9:B40');
  const chart = dashboardSheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(chartRange)
    .setPosition(9, 4, 0, 0)
    .setOption('title', '일별 메모 작성 추이')
    .setOption('width', 600)
    .setOption('height', 400)
    .setOption('legend', {position: 'bottom'})
    .setOption('hAxis', {title: '날짜', slantedText: true, slantedTextAngle: 45})
    .setOption('vAxis', {title: '메모 개수', minValue: 0})
    .setOption('colors', ['#4285f4'])
    .build();
  
  dashboardSheet.insertChart(chart);
  
  // 열 너비 조정
  dashboardSheet.setColumnWidth(1, 200);
  dashboardSheet.setColumnWidth(2, 150);
}

// 메모 저장
function saveMemo(memoText) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let memoSheet = ss.getSheetByName('memo');
    
    // 시트가 없으면 초기화
    if (!memoSheet) {
      initializeSheets();
      memoSheet = ss.getSheetByName('memo');
    }
    
    const now = new Date();
    const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const timeStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm:ss');
    const timestamp = now;
    
    // 새 행 추가
    memoSheet.appendRow([dateStr, timeStr, memoText, timestamp]);
    
    // 날짜순 정렬 (내림차순 - 최신이 위로)
    const lastRow = memoSheet.getLastRow();
    if (lastRow > 2) {
      const range = memoSheet.getRange(2, 1, lastRow - 1, 4);
      range.sort([{column: 4, ascending: false}]);
    }
    
    // 대시보드 업데이트 트리거
    updateDashboard();
    
    return {
      success: true,
      message: '메모가 저장되었습니다!',
      date: dateStr,
      time: timeStr
    };
  } catch (error) {
    return {
      success: false,
      message: '오류 발생: ' + error.toString()
    };
  }
}

// 모든 메모 가져오기
function getMemos(limit = 50) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const memoSheet = ss.getSheetByName('memo');
    
    if (!memoSheet) {
      return [];
    }
    
    const lastRow = memoSheet.getLastRow();
    if (lastRow <= 1) {
      return [];
    }
    
    const numRows = Math.min(limit, lastRow - 1);
    const dataRange = memoSheet.getRange(2, 1, numRows, 4);
    const values = dataRange.getValues();
    
    return values.map(row => ({
      date: row[0],
      time: row[1],
      memo: row[2],
      timestamp: row[3]
    }));
  } catch (error) {
    Logger.log('Error in getMemos: ' + error);
    return [];
  }
}

// 메모 삭제
function deleteMemo(rowIndex) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const memoSheet = ss.getSheetByName('memo');
    
    if (!memoSheet || rowIndex < 2) {
      return {success: false, message: '삭제할 수 없습니다.'};
    }
    
    memoSheet.deleteRow(rowIndex);
    updateDashboard();
    
    return {success: true, message: '메모가 삭제되었습니다.'};
  } catch (error) {
    return {success: false, message: '오류 발생: ' + error.toString()};
  }
}

// 대시보드 업데이트
function updateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dashboardSheet = ss.getSheetByName('dashboard');
  
  if (!dashboardSheet) {
    dashboardSheet = ss.insertSheet('dashboard');
    setupDashboard(dashboardSheet);
  }
  
  // 수식이 자동으로 업데이트되므로 별도 작업 불필요
  SpreadsheetApp.flush();
}

// 통계 정보 가져오기
function getStats() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const memoSheet = ss.getSheetByName('memo');
    
    if (!memoSheet) {
      return {
        total: 0,
        today: 0,
        thisWeek: 0
      };
    }
    
    const lastRow = memoSheet.getLastRow();
    const total = lastRow > 1 ? lastRow - 1 : 0;
    
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const dates = memoSheet.getRange(2, 1, Math.max(1, total), 1).getValues();
    
    let todayCount = 0;
    let weekCount = 0;
    const weekAgo = new Date();
    weekAgo.setDate(weekAgo.getDate() - 7);
    const weekAgoStr = Utilities.formatDate(weekAgo, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    dates.forEach(row => {
      const dateStr = row[0];
      if (dateStr === today) todayCount++;
      if (dateStr >= weekAgoStr) weekCount++;
    });
    
    return {
      total: total,
      today: todayCount,
      thisWeek: weekCount
    };
  } catch (error) {
    Logger.log('Error in getStats: ' + error);
    return {total: 0, today: 0, thisWeek: 0};
  }
}

