/**
 * sheet-promotion-scheduler - Code.gs
 * 프로모션 일정 관리 + 자동 알림
 * 
 * MIT License
 */

// ─── 초기화 ──────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🎯 프로모션 관리')
    .addItem('📋 시트 초기화', 'initAllSheets')
    .addSeparator()
    .addItem('🔄 상태/D-day 업데이트', 'updateStatusAndDday')
    .addItem('📊 대시보드 갱신', 'refreshDashboard')
    .addItem('🔍 중복 체크', 'checkDuplicates')
    .addSeparator()
    .addItem('📅 캘린더 일괄 등록', 'registerAllToCalendar')
    .addItem('📧 알림 발송 (수동)', 'sendAlerts')
    .addItem('⏰ 자동 트리거 설정', 'setupTriggers')
    .addToUi();
}

function initAllSheets() {
  initSheet_(CONFIG.SHEET.PROMOTIONS, CONFIG.HEADERS.PROMOTIONS);
  initSheet_(CONFIG.SHEET.PERFORMANCE, CONFIG.HEADERS.PERFORMANCE);
  initSheet_(CONFIG.SHEET.DASHBOARD, CONFIG.HEADERS.DASHBOARD);
  setupDataValidation_();
  updateStatusAndDday();
  refreshDashboard();
  SpreadsheetApp.getActive().toast('모든 시트가 초기화되었습니다.', '완료', 3);
}

function initSheet_(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, headers.length, 120);
  return sheet;
}

function setupDataValidation_() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET.PROMOTIONS);
  if (!sheet) return;
  
  const lastRow = 500;
  
  // 채널 드롭다운 (C열)
  const channelRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.CHANNELS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 3, lastRow, 1).setDataValidation(channelRule);
  
  // 상태 드롭다운 (H열)
  const statusValues = Object.values(CONFIG.STATUS);
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(statusValues, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 8, lastRow, 1).setDataValidation(statusRule);
  
  // 날짜 형식 (D, E열)
  sheet.getRange(2, 4, lastRow, 2).setNumberFormat('yyyy-mm-dd');
  
  // 할인율 형식 (F열)
  sheet.getRange(2, 6, lastRow, 1).setNumberFormat('0.0');
}

// ─── 상태 & D-day 업데이트 ──────────────────────────

function updateStatusAndDday() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET.PROMOTIONS);
  if (!sheet || sheet.getLastRow() < 2) return;
  
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, CONFIG.HEADERS.PROMOTIONS.length).getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  
  const updates = data.map((row, i) => {
    const startDate = row[3] ? new Date(row[3]) : null;
    const endDate = row[4] ? new Date(row[4]) : null;
    const currentStatus = row[7];
    
    if (!startDate || !endDate || currentStatus === CONFIG.STATUS.CANCELLED) {
      return { status: currentStatus, dday: '' };
    }
    
    startDate.setHours(0, 0, 0, 0);
    endDate.setHours(0, 0, 0, 0);
    
    let status, dday;
    
    if (today < startDate) {
      status = CONFIG.STATUS.SCHEDULED;
      const diff = Math.ceil((startDate - today) / 86400000);
      dday = 'D-' + diff;
    } else if (today <= endDate) {
      status = CONFIG.STATUS.ACTIVE;
      const diff = Math.ceil((endDate - today) / 86400000);
      dday = diff === 0 ? 'D-day' : 'D-' + diff;
    } else {
      status = CONFIG.STATUS.ENDED;
      dday = '종료';
    }
    
    return { status, dday };
  });
  
  // 일괄 업데이트
  const statusCol = [];
  const ddayCol = [];
  updates.forEach(u => {
    statusCol.push([u.status]);
    ddayCol.push([u.dday]);
  });
  
  if (statusCol.length > 0) {
    sheet.getRange(2, 8, statusCol.length, 1).setValues(statusCol);
    sheet.getRange(2, 9, ddayCol.length, 1).setValues(ddayCol);
  }
  
  // 조건부 배경색
  applyRowColors_(sheet, data.length);
}

function applyRowColors_(sheet, rowCount) {
  for (let i = 0; i < rowCount; i++) {
    const status = sheet.getRange(i + 2, 8).getValue();
    const range = sheet.getRange(i + 2, 1, 1, CONFIG.HEADERS.PROMOTIONS.length);
    
    switch (status) {
      case CONFIG.STATUS.ACTIVE:
        range.setBackground(CONFIG.COLORS.ACTIVE); break;
      case CONFIG.STATUS.SCHEDULED:
        range.setBackground(CONFIG.COLORS.SCHEDULED); break;
      case CONFIG.STATUS.ENDED:
        range.setBackground(CONFIG.COLORS.ENDED); break;
      case CONFIG.STATUS.CANCELLED:
        range.setBackground(CONFIG.COLORS.CANCELLED); break;
    }
  }
}

// ─── 중복 체크 ──────────────────────────────────────

function checkDuplicates() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET.PROMOTIONS);
  if (!sheet || sheet.getLastRow() < 2) {
    SpreadsheetApp.getActive().toast('데이터가 없습니다.', '알림', 3);
    return [];
  }
  
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, CONFIG.HEADERS.PROMOTIONS.length).getValues();
  const duplicates = [];
  
  for (let i = 0; i < data.length; i++) {
    if (data[i][7] === CONFIG.STATUS.CANCELLED || data[i][7] === CONFIG.STATUS.ENDED) continue;
    
    const ch1 = data[i][2];
    const s1 = new Date(data[i][3]);
    const e1 = new Date(data[i][4]);
    
    for (let j = i + 1; j < data.length; j++) {
      if (data[j][7] === CONFIG.STATUS.CANCELLED || data[j][7] === CONFIG.STATUS.ENDED) continue;
      
      const ch2 = data[j][2];
      if (ch1 !== ch2) continue;
      
      const s2 = new Date(data[j][3]);
      const e2 = new Date(data[j][4]);
      
      if (s1 <= e2 && s2 <= e1) {
        duplicates.push({
          channel: ch1,
          promo1: data[i][1] + ' (' + data[i][0] + ')',
          promo2: data[j][1] + ' (' + data[j][0] + ')'
        });
        // 경고 색상
        sheet.getRange(i + 2, 1, 1, CONFIG.HEADERS.PROMOTIONS.length).setBackground(CONFIG.COLORS.WARNING);
        sheet.getRange(j + 2, 1, 1, CONFIG.HEADERS.PROMOTIONS.length).setBackground(CONFIG.COLORS.WARNING);
      }
    }
  }
  
  if (duplicates.length > 0) {
    const msg = duplicates.map(d =>
      '⚠️ [' + d.channel + '] ' + d.promo1 + ' ↔ ' + d.promo2
    ).join('\n');
    SpreadsheetApp.getUi().alert('프로모션 기간 중복 발견!\n\n' + msg);
  } else {
    SpreadsheetApp.getActive().toast('중복 없음 ✅', '결과', 3);
  }
  
  return duplicates;
}

// ─── 알림 발송 ──────────────────────────────────────

function sendAlerts() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET.PROMOTIONS);
  if (!sheet || sheet.getLastRow() < 2) return;
  
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, CONFIG.HEADERS.PROMOTIONS.length).getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const alerts = [];
  
  data.forEach(row => {
    if (row[7] === CONFIG.STATUS.CANCELLED || row[7] === CONFIG.STATUS.ENDED) return;
    
    const name = row[1];
    const channel = row[2];
    const startDate = row[3] ? new Date(row[3]) : null;
    const endDate = row[4] ? new Date(row[4]) : null;
    
    if (startDate) {
      startDate.setHours(0, 0, 0, 0);
      const daysToStart = Math.ceil((startDate - today) / 86400000);
      if (daysToStart === CONFIG.ALERT.DAYS_BEFORE_START) {
        alerts.push('🚀 [' + channel + '] "' + name + '" 시작 ' + daysToStart + '일 전');
      }
    }
    
    if (endDate) {
      endDate.setHours(0, 0, 0, 0);
      const daysToEnd = Math.ceil((endDate - today) / 86400000);
      if (daysToEnd === CONFIG.ALERT.DAYS_BEFORE_END) {
        alerts.push('⏰ [' + channel + '] "' + name + '" 종료 ' + daysToEnd + '일 전');
      }
    }
  });
  
  if (alerts.length > 0) {
    const subject = '📢 프로모션 알림 (' + Utilities.formatDate(today, 'Asia/Seoul', 'yyyy-MM-dd') + ')';
    const body = '안녕하세요,\n\n오늘의 프로모션 알림입니다:\n\n' +
      alerts.join('\n') +
      '\n\n---\nsheet-promotion-scheduler 자동 발송';
    
    MailApp.sendEmail(CONFIG.ALERT.EMAIL, subject, body);
    SpreadsheetApp.getActive().toast(alerts.length + '건 알림 발송 완료', '📧 알림', 3);
  } else {
    SpreadsheetApp.getActive().toast('오늘 발송할 알림이 없습니다.', '알림', 3);
  }
}

// ─── 캘린더 등록 ────────────────────────────────────

function registerAllToCalendar() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(CONFIG.SHEET.PROMOTIONS);
  if (!sheet || sheet.getLastRow() < 2) return;
  
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, CONFIG.HEADERS.PROMOTIONS.length).getValues();
  const calendar = CalendarApp.getDefaultCalendar();
  let count = 0;
  
  data.forEach((row, i) => {
    if (row[11] === 'Y') return; // 이미 등록됨
    if (!row[3] || !row[4]) return;
    if (row[7] === CONFIG.STATUS.CANCELLED) return;
    
    const title = '🎯 [' + row[2] + '] ' + row[1] + ' (' + row[5] + '%)';
    const startDate = new Date(row[3]);
    const endDate = new Date(row[4]);
    endDate.setDate(endDate.getDate() + 1); // 종일 이벤트는 다음날까지
    
    calendar.createAllDayEvent(title, startDate, endDate, {
      description: '프로모션: ' + row[1] + '\n채널: ' + row[2] + '\n할인율: ' + row[5] + '%\n담당자: ' + row[9]
    });
    
    // 등록 표시
    sheet.getRange(i + 2, 12).setValue('Y');
    count++;
  });
  
  SpreadsheetApp.getActive().toast(count + '건 캘린더 등록 완료', '📅 캘린더', 3);
}

// ─── 대시보드 ───────────────────────────────────────

function refreshDashboard() {
  const ss = SpreadsheetApp.getActive();
  const promoSheet = ss.getSheetByName(CONFIG.SHEET.PROMOTIONS);
  let dashSheet = ss.getSheetByName(CONFIG.SHEET.DASHBOARD);
  
  if (!dashSheet) {
    dashSheet = initSheet_(CONFIG.SHEET.DASHBOARD, CONFIG.HEADERS.DASHBOARD);
  }
  
  // 기존 데이터 클리어
  if (dashSheet.getLastRow() > 1) {
    dashSheet.getRange(2, 1, dashSheet.getLastRow() - 1, 3).clearContent();
  }
  
  if (!promoSheet || promoSheet.getLastRow() < 2) return;
  
  const data = promoSheet.getRange(2, 8, promoSheet.getLastRow() - 1, 1).getValues().flat();
  const total = data.filter(s => s !== '').length;
  
  if (total === 0) return;
  
  const counts = {};
  Object.values(CONFIG.STATUS).forEach(s => counts[s] = 0);
  data.forEach(s => { if (counts.hasOwnProperty(s)) counts[s]++; });
  
  const rows = Object.entries(counts).map(([status, cnt]) => [
    status, cnt, total > 0 ? Math.round(cnt / total * 100) : 0
  ]);
  rows.push(['합계', total, 100]);
  
  dashSheet.getRange(2, 1, rows.length, 3).setValues(rows);
  
  // 채널별 현황 추가
  const promoData = promoSheet.getRange(2, 1, promoSheet.getLastRow() - 1, CONFIG.HEADERS.PROMOTIONS.length).getValues();
  const channelStats = {};
  promoData.forEach(row => {
    const ch = row[2];
    if (!ch) return;
    if (!channelStats[ch]) channelStats[ch] = { active: 0, scheduled: 0, total: 0 };
    channelStats[ch].total++;
    if (row[7] === CONFIG.STATUS.ACTIVE) channelStats[ch].active++;
    if (row[7] === CONFIG.STATUS.SCHEDULED) channelStats[ch].scheduled++;
  });
  
  const startRow = rows.length + 3;
  dashSheet.getRange(startRow, 1, 1, 3)
    .setValues([['채널', '진행중', '예정']])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  
  const channelRows = Object.entries(channelStats).map(([ch, s]) => [ch, s.active, s.scheduled]);
  if (channelRows.length > 0) {
    dashSheet.getRange(startRow + 1, 1, channelRows.length, 3).setValues(channelRows);
  }
  
  SpreadsheetApp.getActive().toast('대시보드가 갱신되었습니다.', '📊 대시보드', 3);
}

// ─── 성과 기록 ──────────────────────────────────────

function recordPerformance(promoId, revenue, orders, discountAmount, memo) {
  const ss = SpreadsheetApp.getActive();
  const promoSheet = ss.getSheetByName(CONFIG.SHEET.PROMOTIONS);
  let perfSheet = ss.getSheetByName(CONFIG.SHEET.PERFORMANCE);
  
  if (!perfSheet) {
    perfSheet = initSheet_(CONFIG.SHEET.PERFORMANCE, CONFIG.HEADERS.PERFORMANCE);
  }
  
  // 프로모션 찾기
  const promoData = promoSheet.getRange(2, 1, promoSheet.getLastRow() - 1, CONFIG.HEADERS.PROMOTIONS.length).getValues();
  const promo = promoData.find(r => String(r[0]) === String(promoId));
  
  if (!promo) {
    SpreadsheetApp.getActive().toast('프로모션 ID를 찾을 수 없습니다: ' + promoId, '오류', 5);
    return;
  }
  
  const roas = discountAmount > 0 ? Math.round(revenue / discountAmount * 100) : 0;
  const period = Utilities.formatDate(new Date(promo[3]), 'Asia/Seoul', 'yyyy-MM-dd') + ' ~ ' +
    Utilities.formatDate(new Date(promo[4]), 'Asia/Seoul', 'yyyy-MM-dd');
  
  const nextRow = perfSheet.getLastRow() + 1;
  const id = 'P' + String(nextRow - 1).padStart(3, '0');
  
  perfSheet.getRange(nextRow, 1, 1, CONFIG.HEADERS.PERFORMANCE.length).setValues([[
    id, promoId, promo[1], promo[2], period,
    revenue, orders, discountAmount, roas, memo || ''
  ]]);
  
  SpreadsheetApp.getActive().toast('성과 기록 완료: ' + promo[1], '📈 성과', 3);
}

// ─── 자동 트리거 ────────────────────────────────────

function setupTriggers() {
  // 기존 트리거 제거
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['dailyUpdate', 'sendAlerts'].includes(t.getHandlerFunction())) {
      ScriptApp.deleteTrigger(t);
    }
  });
  
  // 매일 오전 9시 상태 업데이트 + 알림
  ScriptApp.newTrigger('dailyUpdate')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();
  
  SpreadsheetApp.getActive().toast('매일 오전 9시 자동 업데이트 트리거 설정 완료', '⏰ 트리거', 3);
}

function dailyUpdate() {
  updateStatusAndDday();
  sendAlerts();
  refreshDashboard();
}
