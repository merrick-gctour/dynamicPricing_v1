// ============================================================
// Google Apps Script - 항공 요금 모니터링 액션 관리
// ============================================================

const CONFIG = {
  ALERT_EMAILS: [
    '42008@gctour.co.kr',
  ],
  ALERT_HOUR_START: 8,
  ALERT_HOUR_END:   19,
  PROJECT_ID:   'spheric-tea-479208-v5',
  DATASET:      'flight_monitoring_staging',
  VIEW_PAGE2:   'v_report_page2_action_queue',
  VIEW_PAGE1:   'v_report_page1_summary',

  SHEET_QUEUE:   'action_queue',
  SHEET_HISTORY: 'action_history',
  SHEET_SUMMARY: 'summary',

  STATUS_OPTIONS: ['대기', '처리완료', '재확인필요', '보류'],
  ASSIGNEE_OPTIONS: ['메릭'],
};

// ----------------------------------------------------------------
// 컬럼 정의 - action_queue 시트
// ※ fareType 추가: index 19 (T열), code는 index 20 (U열)로 이동
// ----------------------------------------------------------------
const QUEUE_COLUMNS = [
  'collected_date',           // A
  'collected_hour',           // B
  'route',                    // C
  'schedule',                 // D
  'dep_flight',               // E
  'ret_flight',               // F
  'creditcard_name',          // G
  'our_rank',                 // H
  'targetRank',               // I
  'our_price',                // J
  'target_rank_final_price',  // K
  'diff_to_target_rank',      // L
  'current_dr',               // M
  'target_dr',                // N
  'additional_dr_needed',     // O
  'action_priority',          // P
  'gap_bucket',               // Q
  'rank1_ota_name',           // R
  'target_rank_ota_name',     // S
  'fareType',                 // T ← 추가
  'code',                     // U (기존 T에서 이동)

  // ops 팀 입력 컬럼
  'action_status',            // V
  'action_memo',              // W
  'adj_target_rank',          // X
  'action_by',                // Y
  'action_at',                // Z
  'synced_at',                // AA
];

const OPS_COL_START = 22; // V열 (1-indexed) - ops 입력 컬럼 시작 (기존 21에서 변경)


// ================================================================
// MAIN: BigQuery → Sheet 동기화
// ================================================================
function syncActionQueue() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const queueSheet = getOrCreateSheet(ss, CONFIG.SHEET_QUEUE);

  const table = CONFIG.PROJECT_ID + '.' + CONFIG.DATASET + '.' + CONFIG.VIEW_PAGE2;

  const bqRows = queryBigQuery(
    'SELECT ' +
    '  collected_date, collected_hour, route, schedule, ' +
    '  dep_flight, ret_flight, creditcard_name, ' +
    '  our_rank, targetRank, our_price, target_rank_final_price, ' +
    '  diff_to_target_rank, ' +
    '  current_dr, target_dr, additional_dr_needed, ' +
    '  action_priority, gap_bucket, ' +
    '  rank1_ota_name, target_rank_ota_name, ' +
    '  fareType, ' +
    '  code ' +
    'FROM `' + table + '` ' +
    'ORDER BY ' +
    '  CASE action_priority WHEN \'HIGH\' THEN 1 WHEN \'MID\' THEN 2 ELSE 3 END, ' +
    '  diff_to_target_rank DESC'
  );

  if (!bqRows || bqRows.length === 0) {
    Logger.log('BQ 결과 없음 - 동기화 스킵');
    return;
  }

  const existingData = getExistingQueueData(queueSheet);
  const historySheet = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  const historyData  = getHistoricalActionData(historySheet);
  setQueueHeader(queueSheet);

  const now = new Date();
  const writeRows = [];

  bqRows.forEach(bqRow => {
    const code = bqRow[20];
    const existing = existingData[code] || historyData[code] || {};

    const prevStatus = existing.action_status || '';
    let actionStatus;
    if (prevStatus === '처리완료') {
      actionStatus = '재확인필요';
    } else if (prevStatus === '보류') {
      actionStatus = '대기';
    } else {
      actionStatus = prevStatus || '대기';
    }

    writeRows.push([
      bqRow[0], bqRow[1], bqRow[2], bqRow[3],
      bqRow[4], bqRow[5], bqRow[6],
      bqRow[7], bqRow[8], bqRow[9], bqRow[10],
      bqRow[11],
      parseFloat(bqRow[12] || 0).toFixed(1),
      parseFloat(bqRow[13] || 0).toFixed(1),
      parseFloat(bqRow[14] || 0).toFixed(1),
      bqRow[15], bqRow[16], bqRow[17], bqRow[18],
      bqRow[19],
      code,
      actionStatus,
      existing.action_memo      || '',
      existing.adj_target_rank  || '',
      existing.action_by        || '',
      existing.action_at        || '',
      Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
    ]);
  });

  moveCompletedToHistory(ss, queueSheet);

  const lastRow = queueSheet.getLastRow();
  if (lastRow > 1) {
    queueSheet.getRange(2, 1, lastRow - 1, QUEUE_COLUMNS.length).clearContent();
  }

  if (writeRows.length > 0) {
    queueSheet.getRange(2, 1, writeRows.length, QUEUE_COLUMNS.length)
      .setValues(writeRows);
  }

  applyOpsColumnSettings(queueSheet, writeRows.length);
  applyPriorityFormatting(queueSheet, writeRows.length);

  Logger.log('동기화 완료: ' + writeRows.length + '건 / ' + Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'));

  sendAlertEmail(queueSheet, writeRows.length);
}


// ================================================================
// 완료/보류 항목 → action_history 시트로 이동
// ================================================================
function moveCompletedToHistory(ss, queueSheet) {
  const historySheet = getOrCreateSheet(ss, CONFIG.SHEET_HISTORY);

  if (historySheet.getLastRow() === 0) {
    const historyHeaders = [
      '수집일', '수집시각', '노선', '일정', '출발편명', '귀국편명',
      '카드프로모션', '자사순위', '목표순위', '자사요금', '목표순위요금',
      '차액(net)', '현재DR', '목표DR', '추가필요DR', '우선순위', '차액구간',
      '1위경쟁사', '목표순위경쟁사',
      'fareType',
      '모니터링코드',
      '처리상태', '처리메모', '조정목표순위', '처리담당자', '처리일시', '동기화시각',
    ];
    historySheet.getRange(1, 1, 1, historyHeaders.length)
      .setValues([historyHeaders])
      .setFontWeight('bold')
      .setBackground('#f3f3f3');
  }

  const lastRow = queueSheet.getLastRow();
  if (lastRow < 2) return;

  const data = queueSheet.getRange(2, 1, lastRow - 1, QUEUE_COLUMNS.length).getValues();
  const statusColIdx = QUEUE_COLUMNS.indexOf('action_status');

  const toMove = [];
  const toKeep = [];

  data.forEach(row => {
    const status = row[statusColIdx];
    if (status === '처리완료' || status === '보류') {
      toMove.push(row);
    } else {
      toKeep.push(row);
    }
  });

  if (toMove.length > 0) {
    const histLastRow = historySheet.getLastRow();
    historySheet.getRange(histLastRow + 1, 1, toMove.length, QUEUE_COLUMNS.length)
      .setValues(toMove);
  }

  queueSheet.getRange(2, 1, lastRow - 1, QUEUE_COLUMNS.length).clearContent();
  if (toKeep.length > 0) {
    queueSheet.getRange(2, 1, toKeep.length, QUEUE_COLUMNS.length)
      .setValues(toKeep);
  }
}


// ================================================================
// BigQuery 쿼리 실행
// ================================================================
function queryBigQuery(sql) {
  try {
    const job = BigQuery.Jobs.insert({
      configuration: {
        query: {
          query: sql,
          useLegacySql: false,
          location: 'asia-northeast3',
        }
      }
    }, CONFIG.PROJECT_ID);

    const jobId    = job.jobReference.jobId;
    const location = 'asia-northeast3';

    let status = job.status.state;
    let attempt = 0;
    while (status !== 'DONE' && attempt < 30) {
      Utilities.sleep(2000);
      const poll = BigQuery.Jobs.get(CONFIG.PROJECT_ID, jobId, { location: location });
      status = poll.status.state;
      attempt++;
    }

    const finalJob = BigQuery.Jobs.get(CONFIG.PROJECT_ID, jobId, { location: location });
    if (finalJob.status.errorResult) {
      Logger.log('BQ Job 오류: ' + JSON.stringify(finalJob.status.errorResult));
      return [];
    }

    const result = BigQuery.Jobs.getQueryResults(CONFIG.PROJECT_ID, jobId, {
      location: location,
      timeoutMs: 30000,
    });

    if (!result.rows) return [];

    return result.rows.map(row =>
      row.f.map(cell => (cell.v === null ? '' : cell.v))
    );

  } catch (e) {
    Logger.log('BQ 쿼리 오류: ' + e.toString());
    return [];
  }
}


// ================================================================
// 헤더 설정
// ================================================================
function setQueueHeader(sheet) {
  const headerLabels = [
    '수집일', '수집시각', '노선', '일정', '출발편명', '귀국편명',
    '카드프로모션', '자사순위', '목표순위', '자사요금', '목표순위요금',
    '차액(net)', '현재DR', '목표DR', '추가필요DR', '우선순위', '차액구간',
    '1위경쟁사', '목표순위경쟁사', 'fareType', '모니터링코드',
    '처리상태', '처리메모', '조정목표순위', '처리담당자', '처리일시', '동기화시각',
  ];

  if (sheet.getLastRow() === 0 ||
      sheet.getRange(1, 1).getValue() !== '수집일') {
    sheet.getRange(1, 1, 1, headerLabels.length)
      .setValues([headerLabels])
      .setFontWeight('bold')
      .setBackground('#4a86e8')
      .setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }

  sheet.getRange(1, OPS_COL_START, 1, 6)
    .setBackground('#fce8b2');
}


// ================================================================
// 드롭다운 및 서식 적용
// ================================================================
function applyOpsColumnSettings(sheet, dataRowCount) {
  if (dataRowCount === 0) return;

  const startRow = 2;
  sheet.getDataRange().clearDataValidations();

  const S_COL = OPS_COL_START;     // 처리상태 (V열=22)
  const T_COL = OPS_COL_START + 1; // 처리메모 (W열=23)
  const W_COL = OPS_COL_START + 2; // 조정목표순위 (X열=24)
  const U_COL = OPS_COL_START + 3; // 처리담당자 (Y열=25)
  const V_COL = OPS_COL_START + 4; // 처리일시 (Z열=26)

  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.STATUS_OPTIONS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(startRow, S_COL, dataRowCount, 1)
    .setDataValidation(statusRule);

  const assigneeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CONFIG.ASSIGNEE_OPTIONS, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(startRow, U_COL, dataRowCount, 1)
    .setDataValidation(assigneeRule);

  sheet.getRange(startRow, T_COL, dataRowCount, 1)
    .setBackground('#fffde7');

  sheet.getRange(startRow, V_COL, dataRowCount, 1)
    .setBackground('#f3f3f3')
    .setFontColor('#999999');

  sheet.getRange(startRow, W_COL, dataRowCount, 1)
    .setBackground('#fff8f0')
    .setHorizontalAlignment('center');
}


// ================================================================
// 기존 queue 데이터 읽기 (code 기준 ops 입력값 보존)
// ================================================================
function getExistingQueueData(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const data = sheet.getRange(2, 1, lastRow - 1, QUEUE_COLUMNS.length).getValues();
  const codeIdx    = QUEUE_COLUMNS.indexOf('code');
  const statusIdx  = QUEUE_COLUMNS.indexOf('action_status');
  const memoIdx    = QUEUE_COLUMNS.indexOf('action_memo');
  const adjRankIdx = QUEUE_COLUMNS.indexOf('adj_target_rank');
  const byIdx      = QUEUE_COLUMNS.indexOf('action_by');
  const atIdx      = QUEUE_COLUMNS.indexOf('action_at');

  const result = {};
  data.forEach(row => {
    const code = row[codeIdx];
    if (code) {
      result[code] = {
        action_status:   row[statusIdx],
        action_memo:     row[memoIdx],
        adj_target_rank: adjRankIdx >= 0 ? row[adjRankIdx] : '',
        action_by:       row[byIdx],
        action_at:       row[atIdx],
      };
    }
  });
  return result;
}

// ================================================================
// history 시트에서 code별 최신 처리 이력 읽기
// ================================================================
function getHistoricalActionData(historySheet) {
  if (!historySheet) return {};
  const lastRow = historySheet.getLastRow();
  if (lastRow < 2) return {};

  const data = historySheet.getRange(2, 1, lastRow - 1, QUEUE_COLUMNS.length).getValues();
  const codeIdx    = QUEUE_COLUMNS.indexOf('code');
  const statusIdx  = QUEUE_COLUMNS.indexOf('action_status');
  const memoIdx    = QUEUE_COLUMNS.indexOf('action_memo');
  const adjRankIdx = QUEUE_COLUMNS.indexOf('adj_target_rank');
  const byIdx      = QUEUE_COLUMNS.indexOf('action_by');
  const atIdx      = QUEUE_COLUMNS.indexOf('action_at');

  const result = {};
  data.forEach(row => {
    const code = row[codeIdx];
    if (!code) return;
    const at = String(row[atIdx] || '');
    const prev = result[code];
    if (!prev || String(prev.action_at) < at) {
      result[code] = {
        action_status:   row[statusIdx],
        action_memo:     row[memoIdx],
        adj_target_rank: adjRankIdx >= 0 ? row[adjRankIdx] : '',
        action_by:       row[byIdx],
        action_at:       at,
      };
    }
  });
  return result;
}

// ================================================================
// 조건부 서식 - 우선순위 색상
// ================================================================
function applyPriorityFormatting(sheet, dataRowCount) {
  if (dataRowCount === 0) return;

  const range = sheet.getRange(2, 1, dataRowCount, QUEUE_COLUMNS.length);
  sheet.clearConditionalFormatRules();

  const newRules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$P2="HIGH"`)
      .setBackground('#fce8e6')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$P2="MID"`)
      .setBackground('#fef9e3')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$V2="처리완료"`)
      .setBackground('#f3f3f3')
      .setFontColor('#999999')
      .setRanges([range])
      .build(),
  ];

  sheet.setConditionalFormatRules(newRules);
}


// ================================================================
// 유틸: 시트 가져오거나 없으면 생성
// ================================================================
function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}


// ================================================================
// 수동 실행용
// ================================================================
function initialSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getOrCreateSheet(ss, CONFIG.SHEET_QUEUE);
  getOrCreateSheet(ss, CONFIG.SHEET_HISTORY);
  getOrCreateSheet(ss, CONFIG.SHEET_SUMMARY);
  setQueueHeader(ss.getSheetByName(CONFIG.SHEET_QUEUE));
  syncActionQueue();
  Logger.log('초기 설정 완료');
}


function resetSheetValidation() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const queueSheet = ss.getSheetByName(CONFIG.SHEET_QUEUE);
  if (!queueSheet) {
    Logger.log('action_queue 시트 없음');
    return;
  }

  queueSheet.clearConditionalFormatRules();
  const fullRange = queueSheet.getDataRange();
  fullRange.clearDataValidations();

  const lastRow = queueSheet.getLastRow();
  if (lastRow > 1) {
    queueSheet.getRange(2, 1, lastRow - 1, QUEUE_COLUMNS.length).clearContent();
  }

  Logger.log('시트 초기화 완료 - syncActionQueue를 실행하세요');
}


// ================================================================
// updateMonitoringListDR - 4-case 정확 분기 ★ 수정됨 ★
// ================================================================
// 처리완료 변경 시 4가지 케이스:
//
// | # | 처리메모 | 조정순위 | dr 동작        | targetRank 동작 |
// | 1 |   X     |    X    | = 목표DR        | (변경 안함)     |
// | 2 |   O     |    X    | = 메모값        | (변경 안함)     |
// | 3 |   X     |    O    | (변경 안함)     | = 조정순위      |
// | 4 |   O     |    O    | = 메모값        | = 조정순위      |
//
// [수집중지] 메모는 onEdit/completeActionRow에서 사전 차단됨.
// ================================================================
function updateMonitoringListDR(queueSheet, row) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mlSheet = ss.getSheetByName('monitoring_list');
    if (!mlSheet) {
      Logger.log('[DR업데이트] 실패: monitoring_list 시트 없음');
      return { updated: 0, reason: 'no_ml_sheet' };
    }

    // action_queue 컬럼 위치 (1-indexed)
    const COL_CODE      = 21;  // U열 (모니터링코드)
    const COL_TARGET_DR = 14;  // N열 (목표DR)
    const COL_MEMO      = 23;  // W열 (처리메모)
    const COL_ADJ_RANK  = 24;  // X열 (조정목표순위)

    const rowData      = queueSheet.getRange(row, 1, 1, QUEUE_COLUMNS.length).getValues()[0];
    const code         = String(rowData[COL_CODE - 1]      || '').trim();
    const memo         = String(rowData[COL_MEMO - 1]      || '').trim();
    const targetDrRaw  = rowData[COL_TARGET_DR - 1];
    const adjRankRaw   = rowData[COL_ADJ_RANK - 1];

    Logger.log(`[DR업데이트] code=${code} | memo="${memo}" | targetDr=${targetDrRaw} | adjRank=${adjRankRaw}`);

    if (!code) {
      Logger.log('[DR업데이트] 스킵: 모니터링코드 없음');
      return { updated: 0, reason: 'no_code' };
    }

    // ─── 입력 정규화 ───
    // 처리메모에서 숫자 추출 시도 (있으면 hasMemo)
    let memoNumeric = null;
    if (memo) {
      const m = memo.match(/(\d+\.?\d*)/);
      if (m) memoNumeric = parseFloat(m[1]);
    }
    const hasMemo = (memoNumeric !== null && !isNaN(memoNumeric));

    // 조정순위 정규화 (있으면 hasAdj)
    const adjRankNum = (adjRankRaw !== '' && adjRankRaw !== null && adjRankRaw !== undefined)
      ? parseInt(adjRankRaw, 10) : NaN;
    const hasAdj = (!isNaN(adjRankNum) && adjRankNum > 0);

    // ─── 4-case 분기 ───
    let newDr = null;       // null 이면 dr 미변경
    let newRank = null;     // null 이면 targetRank 미변경

    if (hasMemo && hasAdj) {
      // [케이스 4] 메모O + 순위O → dr=메모, targetRank=순위
      newDr = memoNumeric;
      newRank = adjRankNum;
      Logger.log(`[DR업데이트] CASE 4: dr=${newDr}, targetRank=${newRank}`);
    } else if (hasMemo && !hasAdj) {
      // [케이스 2] 메모O + 순위X → dr=메모만
      newDr = memoNumeric;
      Logger.log(`[DR업데이트] CASE 2: dr=${newDr}`);
    } else if (!hasMemo && hasAdj) {
      // [케이스 3] 메모X + 순위O → targetRank만 (dr 미변경)
      newRank = adjRankNum;
      Logger.log(`[DR업데이트] CASE 3: targetRank=${newRank} (dr 변경없음)`);
    } else {
      // [케이스 1] 메모X + 순위X → dr=목표DR
      const tDr = parseFloat(targetDrRaw);
      if (!isNaN(tDr)) {
        newDr = tDr;
        Logger.log(`[DR업데이트] CASE 1: dr=목표DR(${newDr})`);
      } else {
        Logger.log('[DR업데이트] CASE 1 스킵: 목표DR 값 없음');
        return { updated: 0, reason: 'no_target_dr' };
      }
    }

    // ─── monitoring_list 업데이트 ───
    const mlData     = mlSheet.getDataRange().getValues();
    const mlHeaders  = mlData[0];
    const codeColIdx = mlHeaders.indexOf('Code');
    const useYnIdx   = mlHeaders.indexOf('use_yn');
    const drColIdx   = mlHeaders.indexOf('dr');
    const rankColIdx = mlHeaders.indexOf('targetRank');

    if (codeColIdx === -1) {
      Logger.log('[DR업데이트] 스킵: Code 컬럼 없음');
      return { updated: 0, reason: 'no_code_col' };
    }

    let updatedCount = 0;
    for (let i = 1; i < mlData.length; i++) {
      if (String(mlData[i][codeColIdx]).trim() !== code) continue;

      const useYn = useYnIdx !== -1 ? String(mlData[i][useYnIdx]).trim().toLowerCase() : 'y';
      if (useYn !== 'y') {
        Logger.log(`[DR업데이트] 행 ${i+1} 스킵: use_yn='${useYn}'`);
        continue;
      }

      // dr 업데이트 (newDr 가 null 이 아니면)
      if (newDr !== null && drColIdx !== -1) {
        mlSheet.getRange(i + 1, drColIdx + 1).setValue(newDr);
        Logger.log(`[DR업데이트] 행 ${i+1} dr: ${code} → ${newDr}%`);
      }

      // targetRank 업데이트 (newRank 가 null 이 아니면)
      if (newRank !== null && rankColIdx !== -1) {
        mlSheet.getRange(i + 1, rankColIdx + 1).setValue(newRank);
        Logger.log(`[DR업데이트] 행 ${i+1} targetRank: ${code} → ${newRank}위`);
      }

      updatedCount++;
    }

    if (updatedCount === 0) {
      Logger.log(`[DR업데이트] use_yn=y 인 코드 미발견 → ${code}`);
    } else {
      Logger.log(`[DR업데이트] 완료: ${updatedCount}행 업데이트`);
    }
    return { updated: updatedCount, dr: newDr, rank: newRank };

  } catch (e) {
    Logger.log('[DR업데이트] 오류: ' + e.message);
    return { updated: 0, reason: 'error', error: e.message };
  }
}


// ================================================================
// 알람 메일 발송
// ================================================================
function sendAlertEmail(queueSheet, syncCount) {
  try {
    const now  = new Date();
    const hour = parseInt(Utilities.formatDate(now, 'Asia/Seoul', 'HH'));

    if (hour < CONFIG.ALERT_HOUR_START || hour > CONFIG.ALERT_HOUR_END) {
      Logger.log('알람 시간 외 - 메일 스킵');
      return;
    }

    const recipients = (CONFIG.ALERT_EMAILS || [])
      .filter(e => e && e !== 'your@email.com' && e.includes('@'));

    if (recipients.length === 0) {
      Logger.log('이메일 주소 미설정 - 메일 스킵');
      return;
    }

    const lastRow = queueSheet.getLastRow();
    let highCount = 0, midCount = 0, lowCount = 0, recheckCount = 0;

    if (lastRow >= 2) {
      const data = queueSheet.getRange(2, 1, lastRow - 1, QUEUE_COLUMNS.length).getValues();
      const priorityIdx = QUEUE_COLUMNS.indexOf('action_priority');
      const statusIdx   = QUEUE_COLUMNS.indexOf('action_status');

      data.forEach(row => {
        if (!row[0]) return;
        const priority = row[priorityIdx];
        const status   = row[statusIdx];
        if (priority === 'HIGH') highCount++;
        else if (priority === 'MID') midCount++;
        else lowCount++;
        if (status === '재확인필요') recheckCount++;
      });
    }

    const dateStr = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    const subject = `[항공 모니터링] ${dateStr} 동기화 결과 - 즉시조정 ${syncCount}건`;
    const body = `
안녕하세요,

${dateStr} 기준 항공 요금 모니터링 동기화 결과입니다.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
📊 Action Queue 현황
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
전체 즉시 조정 건수 : ${syncCount}건
  ├ HIGH 우선       : ${highCount}건
  ├ MID 우선        : ${midCount}건
  └ LOW 우선        : ${lowCount}건

⚠️ 재확인필요       : ${recheckCount}건

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
※ 상세 내용은 Looker Studio 리포트 또는 Google Sheet를 확인해주세요.
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

본 메일은 자동 발송됩니다.
    `.trim();

    recipients.forEach(email => {
      GmailApp.sendEmail(email, subject, body);
    });
    Logger.log('알람 메일 발송 완료: ' + recipients.join(', '));

  } catch (e) {
    Logger.log('알람 메일 발송 오류: ' + e.message);
  }
}


// ================================================================
// 트리거 등록
// ================================================================
function createTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  Logger.log('트리거 등록 완료: onEdit only');
}


// ================================================================
// onEdit 트리거 (시트 직접 편집 시에도 동일 로직 적용)
//
// ★ Race condition 방지 가드:
//   webapp 의 completeActionRow 가 setValue 를 호출할 때 이 트리거가
//   비동기로 발동되면 monitoring_list 동시 업데이트로 데드락 발생.
//   completeActionRow 는 의도적으로 atCol(처리일시)을 status 보다 먼저
//   setValue 하므로, 이 함수에서 atCol 이 이미 채워져 있는지 확인하여
//   webapp 처리 케이스를 건너뛴다.
// ================================================================
function onEdit(e) {
  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.SHEET_QUEUE) return;

  const col   = e.range.getColumn();
  const row   = e.range.getRow();

  const S_COL = 22; // 처리상태 V열
  const V_COL = 26; // 처리일시 Z열

  if (col !== S_COL || row < 2) return;

  const status = e.range.getValue();
  const now    = new Date();

  if (status === '처리완료') {
    // [가드] 처리일시가 이미 채워져 있으면 webapp 의 completeActionRow 가
    //       방금 처리한 것 → 중복 처리 방지를 위해 즉시 종료.
    const existingAt = sheet.getRange(row, V_COL).getValue();
    if (existingAt) {
      Logger.log('[onEdit] 처리일시 기존값 존재 (' + existingAt + ') → webapp 처리 감지, 스킵');
      return;
    }

    sheet.getRange(row, V_COL)
      .setValue(Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'))
      .setFontColor('#333333')
      .setBackground('#ffffff');

    const memoVal = String(sheet.getRange(row, 23).getValue() || '').trim();
    if (memoVal !== '[수집중지]') {
      updateMonitoringListDR(sheet, row);
    } else {
      Logger.log('[onEdit] 수집중지 처리 건 - DR 업데이트 스킵');
    }
  } else if (status === '대기' || status === '재확인필요') {
    sheet.getRange(row, V_COL)
      .setValue('')
      .setBackground('#f3f3f3')
      .setFontColor('#999999');
  }
}


// ================================================================
// doPost - Cloud Scheduler 수신
// ================================================================
function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);
    const secret = params.secret;

    const EXPECTED_SECRET = PropertiesService.getScriptProperties()
                              .getProperty('SCHEDULER_SECRET');

    if (!EXPECTED_SECRET || secret !== EXPECTED_SECRET) {
      Logger.log('doPost: 인증 실패 - ' + secret);
      return ContentService.createTextOutput(
        JSON.stringify({ status: 'error', message: 'Unauthorized' })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    syncActionQueue();

    const executedAt = Utilities.formatDate(
      new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'
    );
    Logger.log('doPost: 실행 완료 - ' + executedAt);

    return ContentService.createTextOutput(
      JSON.stringify({ status: 'ok', executedAt: executedAt })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    Logger.log('doPost 오류: ' + err.message);
    throw err;
  }
}


// ================================================================
// doGet
// ================================================================
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('guide')
    .setTitle('항공 모니터링 OPS 가이드')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// ================================================================
// 5분 단위 실행 트리거 설정
// ================================================================
function setupMinuteTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('checkAndRun')
    .timeBased()
    .everyMinutes(5)
    .create();

  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();
}


// ================================================================
// 매시 30~40분 1회 syncActionQueue 호출
// ================================================================
function checkAndRun() {
  const now    = new Date();
  const hour   = now.getHours();
  const minute = now.getMinutes();

  if (hour < 7 || hour >= 22) return;
  if (minute < 30 || minute > 40) return;

  const props   = PropertiesService.getScriptProperties();
  const lastKey = 'LAST_RUN_HOUR';
  const thisSlot = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd-HH');
  const lastSlot = props.getProperty(lastKey);

  if (lastSlot === thisSlot) {
    Logger.log('[checkAndRun] 이미 실행됨 - 스킵 (' + thisSlot + ')');
    return;
  }

  props.setProperty(lastKey, thisSlot);
  Logger.log('[checkAndRun] 실행 시작 - ' + thisSlot);

  syncActionQueue();
}

function fixQueueHeader() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('action_queue');
  if (!sh) return;

  sh.clearContents();
  sh.clearConditionalFormatRules();
  sh.getDataRange().clearDataValidations();

  Logger.log('전체 초기화 완료 - syncActionQueue 실행하세요');
}