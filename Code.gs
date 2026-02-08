/* Code.gs - 리포트 집계 오류 수정 및 날짜 처리 로직 강화 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('예약 시스템')
    .addItem('전체 리포트 수동 생성', 'manualGenerateReports')
    .addSeparator()
    .addItem('삼방스테이 데이터 가져오기', 'importSambangStay')
    .addToUi();
}

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('삼방사 주간 입소 신청')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getAffiliationList() {
  return [
    "경수봉사단", "경전편찬부", "공양부", "관리부", "교육부", "기획조정실", "디자인부", 
    "무여포교당", "무작사", "상해사찰", "약초연구부", "영상법문부", "유마정사", 
    "자료관리부", "재난음식연구부", "재무부", "총괄부", "총무원", "합창단", 
    "행정부", "혜림정사", "혜명사", "호법부", "기타", "회원자녀", "비회원성인"
  ];
}

/* =========================================
   [날짜 유틸리티]
   ========================================= */

// DB 날짜값 정제 (따옴표 제거)
function cleanDateStr(val) {
  if (!val) return "";
  return String(val).replace(/'/g, "").trim();
}

// 날짜 객체를 YYYYMMDD 숫자값으로 변환
function getDateId(d) {
  if (!d || isNaN(new Date(d).getTime())) return 0;
  var date = new Date(d);
  var y = date.getFullYear();
  var m = (date.getMonth() + 1).toString().padStart(2, '0');
  var day = date.getDate().toString().padStart(2, '0');
  return parseInt(y + m + day);
}

// 특정 날짜가 포함된 주의 '월요일' 반환 (시간 영향 제거)
function getMondayDate(d) {
  var date = new Date(d);
  if (isNaN(date.getTime())) date = new Date();
  date.setHours(12, 0, 0, 0); 
  
  var day = date.getDay(); // 0:일 ~ 6:토
  // 월(1) ~ 일(7) 시스템 적용
  var diff = date.getDate() - day + (day == 0 ? -6 : 1);
  return new Date(date.setDate(diff));
}

// 화면 및 DB 저장용 날짜 배열 생성 (월~일)
function getWeekDatesLogic(baseDate) {
  try {
    var monday = getMondayDate(baseDate ? baseDate : new Date());
    var daysLabel = ["월", "화", "수", "목", "금", "토", "일"];
    var dates = [];
    
    for (var i = 0; i < 7; i++) {
      var d = new Date(monday);
      d.setDate(monday.getDate() + i);
      
      // "02.10" 포맷 생성 (MM.DD)
      var dateString = (d.getMonth() + 1).toString().padStart(2, '0') + '.' + d.getDate().toString().padStart(2, '0');
      dates.push({
        label: daysLabel[i],
        dateStr: dateString,
        fullDate: d
      });
    }
    return dates;
  } catch (e) {
    return []; 
  }
}

// WeekID 생성 (월요일 기준 YYYYMMDD)
function getWeekIdFromDate(targetDate) {
  var monday = getMondayDate(targetDate);
  var y = monday.getFullYear();
  var m = (monday.getMonth() + 1).toString().padStart(2, '0');
  var d = monday.getDate().toString().padStart(2, '0');
  return y + m + d;
}

function getCurrentWeekLabel() {
  var dates = getWeekDatesLogic();
  if (dates && dates.length > 0) return dates[0].dateStr + " ~ " + dates[6].dateStr;
  return "날짜 로딩 중";
}

/* =========================================
   2. 데이터 조회
   ========================================= */

function searchUserData(name, affiliation) {
  var response = {};
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DB');
    var data = [];
    if (sheet && sheet.getLastRow() > 1) {
      data = sheet.getDataRange().getValues();
    }

    var weekDates = getWeekDatesLogic(); 
    var mondayDate = weekDates[0].fullDate;
    var weekId = getWeekIdFromDate(mondayDate);

    var safeName = name ? String(name).trim() : "";
    var safeAffil = affiliation ? String(affiliation).trim() : "";
    var baseKey = (safeName + "_" + safeAffil).replace(/\s+/g, "");
    var key = baseKey + "_" + weekId;
    
    var clientDates = weekDates.map(function(d) {
      return { label: d.label, dateStr: d.dateStr };
    });

    response = {
      success: true,
      found: false,
      key: key,
      name: safeName,
      affiliation: safeAffil,
      reservations: [],
      dates: clientDates
    };

    var savedDataRow = null;
    if (data.length > 1) {
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] && String(data[i][0]) == key) {
          savedDataRow = data[i];
          response.found = true;
          break;
        }
      }
    }

    for (var j = 0; j < 7; j++) {
      if (response.found && savedDataRow) {
        var colIndex = 5 + (j * 2); 
        var cellValue = (savedDataRow.length > colIndex) ? savedDataRow[colIndex] : "";
        response.reservations.push(cellValue ? String(cellValue).split(',') : []);
      } else {
        response.reservations.push([]); 
      }
    }
  } catch (e) {
    response = { success: false, message: "Server Error: " + e.toString() };
  }
  return JSON.stringify(response);
}

function saveReservation(formData) {
  var weekDates = getWeekDatesLogic();
  var mondayDate = weekDates[0].fullDate;
  var weekId = getWeekIdFromDate(mondayDate);

  var safeName = formData.name ? String(formData.name).trim() : "";
  var safeAffil = formData.affiliation ? String(formData.affiliation).trim() : "";
  var key = (safeName + "_" + safeAffil).replace(/\s+/g, "") + "_" + weekId;
  
  return processSave(key, safeName, safeAffil, formData, weekDates);
}

function processSave(key, name, affiliation, formData, weekDates) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DB');
  if (!sheet) {
    sheet = SpreadsheetApp.getActiveSpreadsheet().insertSheet('DB');
    sheet.appendRow(['KEY', '이름', '소속', '수정일시', '월_날짜', '월_예약', '화_날짜', '화_예약', '수_날짜', '수_예약', '목_날짜', '목_예약', '금_날짜', '금_예약', '토_날짜', '토_예약', '일_날짜', '일_예약']);
  }

  var data = sheet.getDataRange().getValues();
  var rowIndex = -1;

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) == key) {
      rowIndex = i + 1;
      break;
    }
  }

  var rowData = [ key, name, affiliation, new Date() ];

  for(var j=0; j<7; j++) {
    var dayKey = "day_" + j;
    var selections = formData[dayKey]; 
    if(!selections) selections = [];
    if(!Array.isArray(selections)) selections = [selections];

    // [강제 포맷] 저장 시 '를 붙여서 2.10 유지
    var dStr = (weekDates[j] && weekDates[j].dateStr) ? "'" + weekDates[j].dateStr : "'00.00";
    rowData.push(dStr); 
    rowData.push(selections.join(',')); 
  }

  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }

  return "예약이 저장되었습니다.";
}

/* =========================================
   3. 삼방스테이 데이터 Import
   ========================================= */
function importSambangStay() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sourceSheet = ss.getSheetByName('삼방스테이');
  var dbSheet = ss.getSheetByName('DB');

  if (!sourceSheet) { SpreadsheetApp.getUi().alert("삼방스테이 시트가 없습니다."); return; }
  if (!dbSheet) { 
    dbSheet = ss.insertSheet('DB'); 
    dbSheet.appendRow(['KEY', '이름', '소속', '수정일시', '월_날짜', '월_예약', '화_날짜', '화_예약', '수_날짜', '수_예약', '목_날짜', '목_예약', '금_날짜', '금_예약', '토_날짜', '토_예약', '일_날짜', '일_예약']);
  }

  var sourceData = sourceSheet.getDataRange().getValues();
  var dbData = dbSheet.getDataRange().getValues();
  var dbMap = {}; 
  for (var i = 1; i < dbData.length; i++) { dbMap[String(dbData[i][0])] = i; }

  // [필터링 기준] 이번 주 월요일 ID
  var currentWeekId = parseInt(getWeekIdFromDate(new Date()));

  var updateCount = 0;
  var isModified = false;

  for (var i = 0; i < sourceData.length; i++) {
    var row = sourceData[i];
    var name = row[2];
    var affiliation = row[3];
    var targetDateStr = row[4]; 
    var duration = row[5];
    var status = row[6];

    if (!name || !affiliation || !targetDateStr) continue;

    var itemToHandle = "";
    if (duration === '1박2일') itemToHandle = "숙박";
    else if (duration === '주간만') itemToHandle = "점심공양";
    else continue;

    var targetDate = new Date(targetDateStr);
    
    // [필터링] 과거 주간 제외
    var targetWeekIdStr = getWeekIdFromDate(targetDate);
    if (parseInt(targetWeekIdStr) < currentWeekId) {
      continue;
    }
    
    // [KEY 생성]
    var safeName = String(name).trim();
    var safeAffil = String(affiliation).trim();
    var baseKey = (safeName + "_" + safeAffil).replace(/\s+/g, "");
    var key = baseKey + "_" + targetWeekIdStr;

    // 해당 주간 정보
    var entryMonday = getMondayDate(targetDate);
    var entryWeekInfo = getWeekDatesLogic(entryMonday);

    // 요일 위치 찾기
    var dayIndex = -1;
    var targetId = getDateId(targetDate);
    for(var k=0; k<7; k++) {
      if (getDateId(entryWeekInfo[k].fullDate) === targetId) {
        dayIndex = k;
        break;
      }
    }
    if (dayIndex === -1) continue;

    // [DB 병합 준비]
    var dbRowIndex = dbMap[key];
    var rowData;

    if (dbRowIndex !== undefined) {
      rowData = dbData[dbRowIndex];
    } else {
      rowData = new Array(18).fill("");
      rowData[0] = key; rowData[1] = safeName; rowData[2] = safeAffil; rowData[3] = new Date();
      // [강제 포맷] 날짜 앞에 ' 붙이기
      for(var k=0; k<7; k++) { 
        rowData[4 + (k*2)] = "'" + entryWeekInfo[k].dateStr; 
      }
      dbData.push(rowData);
      dbRowIndex = dbData.length - 1;
      dbMap[key] = dbRowIndex;
    }

    var colIdx = 5 + (dayIndex * 2);
    var currentVal = rowData[colIdx] ? String(rowData[colIdx]) : "";
    var currentItems = currentVal ? currentVal.split(',') : [];
    currentItems = currentItems.filter(function(s) { return s && s.trim() !== ""; });

    var hasItem = currentItems.indexOf(itemToHandle) !== -1;
    var changed = false;

    if (status === '예약중') {
      // 추가 로직
      if (!hasItem) { 
        currentItems.push(itemToHandle); 
        changed = true; 
      }
    } else if (status === '취소됨') {
      // 삭제 로직
      if (hasItem) { 
        currentItems = currentItems.filter(function(item) { return item !== itemToHandle; }); 
        changed = true; 
      }
    }

    if (changed) {
      rowData[colIdx] = currentItems.join(',');
      rowData[3] = new Date(); 
      isModified = true;
      updateCount++;
    }
  }

  if (isModified) {
    dbSheet.getRange(1, 1, dbData.length, dbData[0].length).setValues(dbData);
    generateAllReports(true);
    SpreadsheetApp.getUi().alert("처리 완료: " + updateCount + "건 변경됨");
  } else {
    SpreadsheetApp.getUi().alert("변경할 데이터가 없습니다.");
  }
}

/* =========================================
   4. 리포트 생성 (날짜 비교 오류 수정)
   ========================================= */
function manualGenerateReports() { generateAllReports(false); }

function generateAllReports(isSilent) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var statSheet = ss.getSheetByName('통계');
  var dbSheet = ss.getSheetByName('DB');
  if (!statSheet || !dbSheet) return;

  var inputDate = statSheet.getRange('A2').getValue();
  if (!inputDate || !(inputDate instanceof Date)) return;

  var targetMonDate = getMondayDate(inputDate);
  var dbData = dbSheet.getDataRange().getValues();

  try {
    updateStatsTable(statSheet, dbData, targetMonDate);
    createWeeklyDetailSheets(ss, dbData, targetMonDate);
    createAccommodationSheetLogic(ss, dbData, targetMonDate);
    if (!isSilent) SpreadsheetApp.getUi().alert("리포트 갱신 완료");
  } catch (e) {
    if (!isSilent) SpreadsheetApp.getUi().alert("오류: " + e.toString());
  }
}

function getColorByAffiliation(affName) {
  var affiliations = ["경수봉사단","경전편찬부","공양부","관리부","교육부","기획조정실","디자인부","무여포교당","무작사","상해사찰","약초연구부","영상법문부","유마정사","자료관리부","재난음식연구부","재무부","총괄부","총무원","합창단","행정부","혜림정사","혜명사","호법부","기타","회원자녀","비회원성인"];
  var colors = ["#F4CCCC","#CFE2F3","#FFF2CC","#D9EAD3","#D9D2E9","#FCE5CD","#D0E0E3","#E6B8AF","#9FC5E8","#FFE599","#B6D7A8","#B4A7D6","#F9CB9C","#A2C4C9","#EA9999","#A4C2F4","#FFF8E1","#93C47D","#D5A6BD","#FCE4EC","#E0F7FA","#F3E5F5","#D9D9D9","#FFD966","#6D9EEB","#EAD1DC"];
  var index = affiliations.indexOf(affName);
  if (index !== -1 && index < colors.length) return colors[index];
  return "#FFFFFF"; 
}

// [통계 시트 업데이트]
function updateStatsTable(sheet, dbData, mondayDate) {
  sheet.getRange('A2').setValue(new Date()); 
  sheet.getRange('B2').setFormula('=TEXT(A2, "ddd")');
  var statsData = [];
  var dateStrings = [];
  var mon = getMondayDate(mondayDate);

  for (var i = 0; i < 7; i++) {
    var d = new Date(mon); d.setDate(mon.getDate() + i);
    var dateStr = (d.getMonth() + 1).toString().padStart(2, '0') + '.' + d.getDate().toString().padStart(2, '0');
    dateStrings.push(dateStr);
    statsData.push({ fullDate: d, b: 0, l: 0, d: 0, s: 0, e: 0 });
  }

  for (var r = 1; r < dbData.length; r++) {
    var row = dbData[r];
    // [핵심] DB 날짜 값 정제 후 비교 (따옴표 제거)
    var dbDateVal = cleanDateStr(row[4]); 
    if (dbDateVal !== dateStrings[0]) continue; 

    for (var i = 0; i < 7; i++) {
      var colIdx = 5 + (i * 2);
      var content = row[colIdx] ? String(row[colIdx]) : "";
      if (content.indexOf("아침공양") !== -1) statsData[i].b++;
      if (content.indexOf("점심공양") !== -1) statsData[i].l++;
      if (content.indexOf("저녁공양") !== -1) statsData[i].d++;
      if (content.indexOf("숙박") !== -1) statsData[i].s++;
      
      var hasActivity = (content != "");
      var prevDayStay = false;
      if (i > 0) {
        var prevContent = row[colIdx - 2] ? String(row[colIdx - 2]) : "";
        if (prevContent.indexOf("숙박") !== -1) prevDayStay = true;
      }
      if (hasActivity || prevDayStay) statsData[i].e++;
    }
  }
  renderStatsTableFormat(sheet, statsData);
}

function renderStatsTableFormat(sheet, data) {
  var lastRow = sheet.getLastRow();
  if (lastRow >= 4) sheet.getRange(4, 1, lastRow - 3, 9).clear();
  sheet.getRange('C4:E4').merge().setValue('공양').setBackground('#EAD1DC').setHorizontalAlignment('center').setFontWeight('bold').setBorder(true, true, true, true, true, true);
  sheet.getRange('A4:A5').merge().setValue('날짜').setBackground('#FFFFFF').setHorizontalAlignment('center').setVerticalAlignment('middle').setFontWeight('bold').setBorder(true, true, true, true, null, null);
  sheet.getRange('B4:B5').merge().setValue('요일').setBackground('#FFFFFF').setHorizontalAlignment('center').setVerticalAlignment('middle').setFontWeight('bold').setBorder(true, true, true, true, null, null);
  sheet.getRange('C5').setValue('아침').setBackground('#FFFFFF').setHorizontalAlignment('center').setBorder(true, true, true, true, null, null);
  sheet.getRange('D5').setValue('점심').setBackground('#FFFFFF').setHorizontalAlignment('center').setBorder(true, true, true, true, null, null);
  sheet.getRange('E5').setValue('저녁').setBackground('#FFFFFF').setHorizontalAlignment('center').setBorder(true, true, true, true, null, null);
  sheet.getRange('F4:F5').merge().setValue('숙박').setBackground('#A9D08E').setHorizontalAlignment('center').setVerticalAlignment('middle').setFontWeight('bold').setBorder(true, true, true, true, null, null);
  sheet.getRange('G4:G5').merge().setValue('입소인원').setBackground('#FFF2CC').setHorizontalAlignment('center').setVerticalAlignment('middle').setFontWeight('bold').setBorder(true, true, true, true, null, null);

  var output = [];
  var daysLabel = ["월", "화", "수", "목", "금", "토", "일"];
  for (var i = 0; i < 7; i++) {
    var d = data[i].fullDate;
    var ds = d.getFullYear() + ". " + (d.getMonth() + 1) + ". " + d.getDate();
    output.push([ds, daysLabel[i], data[i].b, data[i].l, data[i].d, data[i].s, data[i].e]);
  }
  sheet.getRange(6, 1, 7, 7).setValues(output);
  sheet.getRange('B11').setFontColor('blue');
  sheet.getRange('B12').setFontColor('red');
  sheet.getRange(6, 1, 7, 7).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(11).setBorder(true, true, true, true, true, true);
}

// [요일별 상세 시트 생성]
function createWeeklyDetailSheets(ss, dbData, mondayDate) {
  var dayNames = ["월", "화", "수", "목", "금", "토", "일"];
  var mon = getMondayDate(mondayDate);
  for (var i = 0; i < 7; i++) {
    var currDate = new Date(mon); currDate.setDate(mon.getDate() + i);
    var sheetName = dayNames[i];
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) { sheet = ss.insertSheet(sheetName); } else { sheet.clear(); }
    processDaySheet(sheet, currDate, i, dbData, dayNames[i]);
  }
}

function processDaySheet(sheet, dateObj, dayIndex, dbData, dayName) {
  var dateStr = dateObj.getFullYear() + ". " + (dateObj.getMonth() + 1) + ". " + dateObj.getDate();
  sheet.getRange('A1').setValue("요일").setBackground('#EFEFEF').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange('A2').setValue(dayName).setFontWeight('bold').setHorizontalAlignment('center').setFontSize(12);
  if (dayName === "일") sheet.getRange('A2').setFontColor('red');
  if (dayName === "토") sheet.getRange('A2').setFontColor('blue');
  sheet.getRange('B1').setValue("날짜").setBackground('#EFEFEF').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange('B2').setValue(dateStr).setFontWeight('bold').setHorizontalAlignment('center').setFontSize(12);

  var targetColIdx = 5 + (dayIndex * 2);
  var dbDateTargetStr = (dateObj.getMonth() + 1).toString().padStart(2, '0') + '.' + dateObj.getDate().toString().padStart(2, '0');
  var outputList = [];
  
  for (var r = 1; r < dbData.length; r++) {
    var row = dbData[r];
    // [핵심] DB 날짜 값 정제 후 비교
    var dbDateVal = cleanDateStr(row[targetColIdx - 1]);
    if (dbDateVal !== dbDateTargetStr) continue;

    var content = row[targetColIdx] ? String(row[targetColIdx]) : "";
    var name = row[1];
    var affiliation = row[2];

    var isB = content.indexOf("아침공양") !== -1 ? "O" : "";
    var isL = content.indexOf("점심공양") !== -1 ? "O" : "";
    var isD = content.indexOf("저녁공양") !== -1 ? "O" : "";
    var isS = content.indexOf("숙박") !== -1 ? "O" : "";
    var isN = content.indexOf("공양안함") !== -1 ? "O" : "";

    var hasActivity = (content != "");
    var prevDayStay = false;
    if (dayIndex > 0) {
      var prevContent = row[targetColIdx - 2] ? String(row[targetColIdx - 2]) : "";
      if (prevContent.indexOf("숙박") !== -1) prevDayStay = true;
    }
    if (hasActivity || prevDayStay) {
      outputList.push({ aff: affiliation, name: name, b: isB, l: isL, d: isD, s: isS, n: isN, e: 1 });
    }
  }

  outputList.sort(function(a, b) {
    if (a.aff < b.aff) return -1;
    if (a.aff > b.aff) return 1;
    if (a.name < b.name) return -1;
    if (a.name > b.name) return 1;
    return 0;
  });

  var sums = [0, 0, 0, 0, 0, 0];
  var outputValues = [];
  for (var k = 0; k < outputList.length; k++) {
    var d = outputList[k];
    if (d.b) sums[0]++; if (d.l) sums[1]++; if (d.d) sums[2]++; if (d.s) sums[3]++; if (d.n) sums[4]++; sums[5] += d.e;
    outputValues.push([d.aff, d.name, d.b, d.l, d.d, d.s, d.n, d.e]);
  }

  sheet.getRange("D3").setValue("합계").setFontWeight('bold').setHorizontalAlignment('center').setBackground('#E0E0E0');
  sheet.getRange("E3").setValue("-");
  var sumRange = sheet.getRange("F3:K3");
  sumRange.setValues([[sums[0], sums[1], sums[2], sums[3], sums[4], sums[5]]]);
  sumRange.setFontWeight('bold').setHorizontalAlignment('center').setBackground('#FFF2CC').setBorder(true, true, true, true, true, true);
  sheet.getRange("K3").setFontColor("blue");

  var headers = ["소속", "이름", "아침공양", "점심공양", "저녁공양", "숙박", "공양안함", "입소인원"];
  var hRange = sheet.getRange("D4:K4");
  hRange.setValues([headers]);
  hRange.setBackground('#4472C4').setFontColor('white').setFontWeight('bold').setHorizontalAlignment('center').setBorder(true, true, true, true, true, true);

  if (outputValues.length > 0) {
    var dataRange = sheet.getRange(5, 4, outputValues.length, 8);
    dataRange.setValues(outputValues);
    dataRange.setHorizontalAlignment('center').setVerticalAlignment('middle').setBorder(true, true, true, true, true, true);

    for (var m = 0; m < outputValues.length; m++) {
      var bgColor = getColorByAffiliation(outputValues[m][0]);
      sheet.getRange(5 + m, 4, 1, 2).setBackground(bgColor);
    }
  } else {
    sheet.getRange("D5").setValue("데이터 없음");
  }

  sheet.setColumnWidth(4, 100); sheet.setColumnWidth(5, 80);
  for(var c=6; c<=11; c++) sheet.setColumnWidth(c, 60);
  sheet.setColumnWidth(10, 80); sheet.setColumnWidth(11, 80);
}

// [숙박 시트 생성]
function createAccommodationSheetLogic(ss, dbData, mondayDate) {
  var sheetName = '숙박';
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) { sheet = ss.insertSheet(sheetName); } else { sheet.clear(); }

  var mon = getMondayDate(mondayDate);
  var endDate = new Date(mon); endDate.setDate(mon.getDate() + 6);
  var periodStr = (mon.getMonth()+1) + "." + mon.getDate() + " ~ " + (endDate.getMonth()+1) + "." + endDate.getDate();

  sheet.getRange('A1').setValue("숙박 명부").setFontSize(14).setFontWeight('bold').setHorizontalAlignment('center');
  sheet.getRange('A2').setValue("기간: " + periodStr).setHorizontalAlignment('center');
  sheet.getRange('A1:K1').merge();
  sheet.getRange('A2:K2').merge();

  var headerDates = []; 
  var dateStr0 = (mon.getMonth() + 1).toString().padStart(2, '0') + '.' + mon.getDate().toString().padStart(2, '0');
  for(var i=0; i<7; i++) {
    var d = new Date(mon); d.setDate(mon.getDate() + i); 
    headerDates.push(d);
  }

  var outputList = [];
  for (var r = 1; r < dbData.length; r++) {
    var row = dbData[r];
    // [핵심] DB 날짜 값 정제 후 비교
    var dbDateVal = cleanDateStr(row[4]);
    if (dbDateVal !== dateStr0) continue; 

    var stays = []; 
    var stayCount = 0;
    for(var i=0; i<7; i++) {
      var content = row[5 + (i * 2)] ? String(row[5 + (i * 2)]) : "";
      if (content.indexOf("숙박") !== -1) { stays.push("O"); stayCount++; } else { stays.push(""); }
    }
    if (stayCount > 0) {
      outputList.push({ aff: row[2], name: row[1], days: stays, total: stayCount });
    }
  }

  outputList.sort(function(a, b) {
    if (a.aff < b.aff) return -1; if (a.aff > b.aff) return 1;
    if (a.name < b.name) return -1; if (a.name > b.name) return 1;
    return 0;
  });

  var outputValues = [];
  var dailySums = [0, 0, 0, 0, 0, 0, 0];
  var totalSum = 0;

  for (var k = 0; k < outputList.length; k++) {
    var item = outputList[k];
    for(var d=0; d<7; d++) { if(item.days[d] === "O") dailySums[d]++; }
    totalSum += item.total;
    outputValues.push([k + 1, item.aff, item.name, item.days[0], item.days[1], item.days[2], item.days[3], item.days[4], item.days[5], item.days[6], item.total]);
  }

  sheet.getRange("C3").setValue("일별 합계").setFontWeight('bold').setHorizontalAlignment('center').setBackground('#E0E0E0');
  var sumArr = dailySums.concat([totalSum]);
  var sumRange = sheet.getRange(3, 4, 1, 8);
  sumRange.setValues([sumArr]);
  sumRange.setFontWeight('bold').setHorizontalAlignment('center').setBackground('#FFF2CC').setBorder(true, true, true, true, true, true);
  
  var headerLabels = ["No", "소속", "이름"];
  var dayNames = ["월", "화", "수", "목", "금", "토", "일"];
  for(var i=0; i<7; i++) {
    var ds = (headerDates[i].getMonth()+1) + "." + headerDates[i].getDate();
    headerLabels.push(dayNames[i] + "(" + ds + ")");
  }
  headerLabels.push("계");
  var hRange = sheet.getRange(4, 1, 1, 11);
  hRange.setValues([headerLabels]);
  hRange.setBackground('#4472C4').setFontColor('white').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setBorder(true, true, true, true, true, true);
  
  if (outputValues.length > 0) {
    var dataRange = sheet.getRange(5, 1, outputValues.length, 11);
    dataRange.setValues(outputValues);
    dataRange.setHorizontalAlignment('center').setVerticalAlignment('middle').setBorder(true, true, true, true, true, true);

    for (var m = 0; m < outputValues.length; m++) {
      var bgColor = getColorByAffiliation(outputValues[m][1]);
      sheet.getRange(5 + m, 1, 1, 3).setBackground(bgColor);
    }
  } else {
    sheet.getRange("A5").setValue("해당 주간 숙박 예약이 없습니다.");
  }

  sheet.setColumnWidth(1, 40); sheet.setColumnWidth(2, 100); sheet.setColumnWidth(3, 80);
  for(var c=4; c<=10; c++) sheet.setColumnWidth(c, 70);
  sheet.setColumnWidth(11, 50);
}
