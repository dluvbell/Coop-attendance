/**
 * TDSB Co-op Attendance System - Backend Logic (Updated: PIN Verification Removed)
 * * 기능:
 * 1. 웹앱 서빙 (doGet)
 * 2. 출결 데이터 처리 (processAttendance) - PIN 제거됨
 * 3. 미출근 알림 발송 (checkMissingAttendance)
 * 4. 초기 데이터베이스 세팅 (setupDatabase)
 * 5. Daily Summary 자동 계산 (updateDailySummary)
 * 6. 실시간 일일 대시보드 생성 (createDailyDashboard)
 */

// 1. 웹앱 접속 시 HTML 페이지 로드
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('index');
  
  // QR코드에 담긴 'p'(Placement ID) 파라미터를 HTML로 전달
  var placementId = e.parameter.p; 
  template.placementId = placementId ? placementId : ""; 
  
  return template.evaluate()
      .setTitle('TDSB Co-op Attendance')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 2. 출결 처리 메인 함수 (프론트엔드에서 호출)
function processAttendance(formObject) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName("Attendance_Logs");
  var placeSheet = ss.getSheetByName("Placements");
  var studentSheet = ss.getSheetByName("Students");
  
  var studentId = formObject.studentId;
  var placementId = formObject.placementId;
  // var pin = formObject.supervisorPin; // PIN 입력 제거됨
  var type = formObject.type; // "IN" or "OUT"
  var timestamp = new Date();
  
  // A. 유효성 검사: 실습지 ID 확인 (PIN 확인 로직 삭제)
  var placeData = placeSheet.getDataRange().getValues();
  var placeRow = -1;
  
  for (var i = 1; i < placeData.length; i++) {
    if (placeData[i][0] == placementId) { // ID 일치 확인
      placeRow = i;
      break;
    }
  }
  
  if (placeRow == -1) {
    return { success: false, message: "Error: Invalid Placement ID." };
  }
  
  // B. 학생 유효성 검사
  var studentData = studentSheet.getDataRange().getValues();
  var studentName = "Unknown";
  var validStudent = false;
  
  for (var i = 1; i < studentData.length; i++) {
    if (String(studentData[i][0]) == String(studentId)) {
      studentName = studentData[i][1];
      validStudent = true;
      break;
    }
  }
  
  if (!validStudent) {
    return { success: false, message: "Error: Student ID not found." };
  }
  
  // C. 로그 기록 (Time, StudentID, Name, PlacementID, Type, Status)
  // PIN 검증이 없으므로 "Self-Reported"로 기록
  logSheet.appendRow([
    timestamp,
    studentId,
    studentName,
    placementId,
    type,
    "Self-Reported"
  ]);

  // D. 퇴근(OUT)일 경우 Daily Summary 자동 업데이트 호출
  if (type == "OUT") {
    updateDailySummary(studentId, timestamp);
  }
  
  return { 
    success: true, 
    message: "Success! " + type + " recorded for " + studentName + " at " + Utilities.formatDate(timestamp, "EST", "HH:mm") 
  };
}

// 3. 미출근 알림 시스템 (트리거로 매일 오전 설정)
function checkMissingAttendance() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName("Attendance_Logs");
  var studentSheet = ss.getSheetByName("Students");
  var configSheet = ss.getSheetByName("Config");
  
  var today = new Date();
  var dateString = Utilities.formatDate(today, "EST", "yyyy-MM-dd");
  
  var logs = logSheet.getDataRange().getValues();
  var checkedInStudents = [];
  
  for (var i = 1; i < logs.length; i++) {
    var logDate = Utilities.formatDate(new Date(logs[i][0]), "EST", "yyyy-MM-dd");
    var logType = logs[i][4];
    if (logDate == dateString && logType == "IN") {
      checkedInStudents.push(String(logs[i][1]));
    }
  }
  
  var students = studentSheet.getDataRange().getValues();
  var missingList = [];
  var teacherEmail = configSheet.getRange("B2").getValue();
  
  for (var i = 1; i < students.length; i++) {
    var sId = String(students[i][0]);
    var sName = students[i][1];
    var sStatus = students[i][3];
    
    if (sStatus == "Active" && checkedInStudents.indexOf(sId) == -1) {
      missingList.push(sName + " (" + sId + ")");
    }
  }
  
  if (missingList.length > 0 && teacherEmail) {
    var subject = "[Alert] Co-op Missing Attendance: " + dateString;
    var body = "The following students have NOT checked in yet today:\n\n" + missingList.join("\n") + "\n\nPlease check on them.";
    MailApp.sendEmail(teacherEmail, subject, body);
  }
}

// 4. 초기 데이터베이스(시트) 자동 생성 도구
function setupDatabase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Students Sheet
  var sSheet = ss.getSheetByName("Students");
  if (!sSheet) { sSheet = ss.insertSheet("Students"); }
  sSheet.getRange("A1:D1").setValues([["Student ID", "Name", "Email", "Status"]]);
  
  // 2. Placements Sheet (PIN 컬럼 제거됨)
  var pSheet = ss.getSheetByName("Placements");
  if (!pSheet) { pSheet = ss.insertSheet("Placements"); }
  // 기존: Placement ID, Company Name, Supervisor PIN...
  // 변경: Placement ID, Company Name, Supervisor Email, QR Code Formula
  pSheet.getRange("A1:D1").setValues([["Placement ID", "Company Name", "Supervisor Email", "QR Code Formula"]]);
  
  // 3. Attendance_Logs Sheet
  var lSheet = ss.getSheetByName("Attendance_Logs");
  if (!lSheet) { lSheet = ss.insertSheet("Attendance_Logs"); }
  lSheet.getRange("A1:F1").setValues([["Timestamp", "Student ID", "Student Name", "Placement ID", "Type", "Verification"]]);
  
  // 4. Config Sheet
  var cSheet = ss.getSheetByName("Config");
  if (!cSheet) { cSheet = ss.insertSheet("Config"); }
  cSheet.getRange("A1:B2").setValues([["Setting Item", "Value"], ["Teacher Email", "teacher@tdsb.on.ca"]]);
  
  // 5. Daily_Summary (자동 계산용)
  var sumSheet = ss.getSheetByName("Daily_Summary");
  if (!sumSheet) { sumSheet = ss.insertSheet("Daily_Summary"); }
  sumSheet.getRange("A1:E1").setValues([["Date", "Student ID", "Start Time", "End Time", "Duration (Hours)"]]);
}

// 5. Daily Summary 자동 계산 및 기록 함수
function updateDailySummary(studentId, endTime) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName("Attendance_Logs");
  var sumSheet = ss.getSheetByName("Daily_Summary");

  var data = logSheet.getDataRange().getValues();
  var todayStr = Utilities.formatDate(endTime, "EST", "yyyy-MM-dd");
  var startTime = null;

  for (var i = data.length - 1; i >= 1; i--) {
    var rowDate = new Date(data[i][0]);
    var rowDateStr = Utilities.formatDate(rowDate, "EST", "yyyy-MM-dd");
    var rowStudentId = data[i][1];
    var rowType = data[i][4];

    if (rowStudentId == studentId && rowDateStr == todayStr && rowType == "IN") {
      startTime = rowDate;
      break;
    }
  }

  if (startTime) {
    var durationMs = endTime.getTime() - startTime.getTime();
    var durationHrs = (durationMs / (1000 * 60 * 60)).toFixed(2);
    sumSheet.appendRow([
      todayStr,
      studentId,
      Utilities.formatDate(startTime, "EST", "HH:mm"),
      Utilities.formatDate(endTime, "EST", "HH:mm"),
      durationHrs
    ]);
  }
}

// 6. 실시간 일일 대시보드 (Daily Dashboard) 생성 함수
function createDailyDashboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "Daily_Dashboard";
  var sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
  }
  
  // 1. 헤더 및 날짜 설정
  sheet.getRange("A1").setValue("Date Select:").setFontWeight("bold").setHorizontalAlignment("right");
  sheet.getRange("B1").setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build());
  sheet.getRange("B1").setValue(new Date()).setFontWeight("bold").setBackground("#fff2cc"); 
  
  sheet.getRange("C1").setValue("← Change date here to view past records").setFontColor("#888");

  // 2. 테이블 헤더
  var headers = [["Student ID", "Name", "Status (Real-time)", "IN Time", "OUT Time"]];
  sheet.getRange("A3:E3").setValues(headers);
  sheet.getRange("A3:E3").setBackground("#4a86e8").setFontColor("white").setFontWeight("bold").setHorizontalAlignment("center");
  
  // 3. 학생 명단 불러오기
  sheet.getRange("A4").setFormula("=Students!A2:A");
  sheet.getRange("B4").setFormula("=Students!B2:B");
  
  // 4. 상태 및 시간 자동 표시 수식
  var statusFormula = '=MAP($A$4:$A, LAMBDA(id, IF(id="", "", IF(COUNTIFS(Attendance_Logs!$B:$B, id, Attendance_Logs!$E:$E, "IN", Attendance_Logs!$A:$A, ">="&$B$1, Attendance_Logs!$A:$A, "<"&$B$1+1) > 0, "✅ Present", "❌ Absent"))))';
  sheet.getRange("C4").setFormula(statusFormula);
  
  var inTimeFormula = '=MAP($A$4:$A, LAMBDA(id, IF(id="", "", IFERROR(TEXT(QUERY(Attendance_Logs!$A:$F, "SELECT Col1 WHERE Col2 = "&id&" AND Col5 = \'IN\' AND Col1 >= datetime \'"&TEXT($B$1, "yyyy-mm-dd")&" 00:00:00\' AND Col1 <= datetime \'"&TEXT($B$1, "yyyy-mm-dd")&" 23:59:59\' LIMIT 1", 0), "HH:mm"), "-"))))';
  sheet.getRange("D4").setFormula(inTimeFormula);

  var outTimeFormula = '=MAP($A$4:$A, LAMBDA(id, IF(id="", "", IFERROR(TEXT(QUERY(Attendance_Logs!$A:$F, "SELECT Col1 WHERE Col2 = "&id&" AND Col5 = \'OUT\' AND Col1 >= datetime \'"&TEXT($B$1, "yyyy-mm-dd")&" 00:00:00\' AND Col1 <= datetime \'"&TEXT($B$1, "yyyy-mm-dd")&" 23:59:59\' LIMIT 1", 0), "HH:mm"), "-"))))';
  sheet.getRange("E4").setFormula(outTimeFormula);

  // 5. 조건부 서식
  var range = sheet.getRange("C4:C100");
  var rulePresent = SpreadsheetApp.newConditionalFormatRule()
    .whenTextContains("Present")
    .setBackground("#d9ead3")
    .setFontColor("#274e13")
    .setRanges([range])
    .build();
  var ruleAbsent = SpreadsheetApp.newConditionalFormatRule()
    .whenTextContains("Absent")
    .setBackground("#f4cccc")
    .setFontColor("#cc0000")
    .setRanges([range])
    .build();
    
  var rules = sheet.getConditionalFormatRules();
  rules.push(rulePresent);
  rules.push(ruleAbsent);
  sheet.setConditionalFormatRules(rules);
  
  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 100);
  sheet.setColumnWidth(4, 80);
  sheet.setColumnWidth(5, 80);
}