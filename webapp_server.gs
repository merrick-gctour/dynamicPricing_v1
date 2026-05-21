// ============================================================
// webapp_server.gs
// ============================================================

// ── doGet ────────────────────────────────────────────────────
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('guide')
    .setTitle('항공 요금 모니터링 OPS')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}


// ── Action Queue 읽기 ─────────────────────────────────────────
function getActionQueueData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('action_queue');
  if (!sh || sh.getLastRow() < 2) {
    Logger.log('action_queue 시트 없음 또는 데이터 없음');
    return { rows: [] };
  }

  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  const allData = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = allData[0].map(h => String(h).trim());

  const idx = (name) => {
    const i = headers.indexOf(name);
    return i > -1 ? i : -1;
  };

  const rows = [];
  for (let i = 1; i < allData.length; i++) {
    const row = allData[i];
    if (!row[0] && !row[2]) continue;

    const get = (name) => {
      const j = idx(name);
      return j > -1 ? (row[j] !== null && row[j] !== undefined ? row[j] : '') : '';
    };

    rows.push({
      _rowIdx:                i,
      collected_date:         fmtD_(get('수집일')          || get('collected_date')),
      collected_hour:         String(get('수집시각')        || get('collected_hour')   || ''),
      route:                  String(get('노선')           || get('route')            || ''),
      schedule:               String(get('일정')           || get('schedule')         || ''),
      dep_flight:             String(get('출발편명')        || get('dep_flight')       || ''),
      ret_flight:             String(get('귀국편명')        || get('ret_flight')       || ''),
      creditcard_name:        String(get('카드프로모션')    || get('creditcard_name')  || ''),
      our_rank:               get('자사순위')              || get('our_rank')          || '',
      targetRank:             get('목표순위')              || get('targetRank')        || '',
      our_price:              get('자사요금')              || get('our_price')         || '',
      target_rank_final_price:get('목표순위요금')           || get('target_rank_final_price') || '',
      diff_to_target_rank:    get('차액(net)')             || get('diff_to_target_rank') || '',
      current_dr:             get('현재DR')                || get('current_dr')        || '',
      target_dr:              get('목표DR')                || get('target_dr')         || '',
      additional_dr_needed:   get('추가필요DR')             || get('additional_dr_needed') || '',
      action_priority:        String(get('우선순위')        || get('action_priority')   || 'LOW'),
      gap_bucket:             String(get('차액구간')        || get('gap_bucket')        || ''),
      rank1_ota_name:         String(get('1위경쟁사')       || get('rank1_ota_name')    || ''),
      target_rank_ota_name:   String(get('목표순위경쟁사')  || get('target_rank_ota_name') || ''),
      fareType:               String(get('fareType')       || ''),
      code:                   String(get('모니터링코드')    || get('code')              || ''),
      action_status:          String(get('처리상태')        || get('action_status')     || '대기'),
      action_memo:            String(get('처리메모')        || get('action_memo')       || ''),
      adj_target_rank:        get('조정목표순위')           || get('adj_target_rank')   || '',
      action_by:              String(get('처리담당자')      || get('action_by')         || ''),
      action_at:              String(get('처리일시')        || get('action_at')         || ''),
      synced_at:              String(get('동기화시각')      || get('synced_at')         || ''),
    });
  }

  Logger.log('getActionQueueData: ' + rows.length + '건 반환');
  return { rows };
}


// ── 컬럼명 → 시트 컬럼 인덱스(1-indexed) 헬퍼 ────────────────
function _findCol_(headers, candidates) {
  for (const c of candidates) {
    const i = headers.findIndex(h => String(h).trim() === c);
    if (i > -1) return i + 1;
  }
  return -1;
}


// ── Action Queue 단일 필드 업데이트 (memo, adjRank 등) ───────
//   주의: action_status='처리완료' 변경 시에는 completeActionRow를 사용해야
//        race condition 없이 memo/adjRank가 함께 반영됨.
//        이 함수는 status 단독 변경 (대기/재확인필요/보류) 또는
//        memo/adjRank/by 등 단일 필드 저장 용도로 사용.
function updateActionQueueRow(rowIndex, field, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('action_queue');
  if (!sh) throw new Error('action_queue 시트를 찾을 수 없습니다.');

  const sheetRow = rowIndex + 2;
  if (sheetRow < 2 || sheetRow > sh.getLastRow()) {
    throw new Error('유효하지 않은 행: ' + sheetRow);
  }

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];

  const fieldMap = {
    'action_status':   ['처리상태',    'action_status'],
    'action_memo':     ['처리메모',    'action_memo'],
    'adj_target_rank': ['조정목표순위', 'adj_target_rank'],
    'action_by':       ['처리담당자',  'action_by'],
    'action_at':       ['처리일시',    'action_at'],
  };

  const candidates = fieldMap[field] || [field];
  const colIdx = _findCol_(headers, candidates);
  if (colIdx < 1) throw new Error('컬럼을 찾을 수 없습니다: ' + field);

  sh.getRange(sheetRow, colIdx).setValue(value);

  // 처리상태가 '대기'/'재확인필요'로 변경 시 처리일시 초기화
  if (field === 'action_status' && (value === '대기' || value === '재확인필요')) {
    const atCol = _findCol_(headers, ['처리일시', 'action_at']);
    if (atCol > 0) {
      sh.getRange(sheetRow, atCol)
        .setValue('').setBackground('#f3f3f3').setFontColor('#999999');
    }
  }

  // ⚠️ 주의: 여기서는 처리완료 → DR업데이트를 하지 않음.
  //   이 함수가 단독으로 호출되어도 memo/adjRank가 시트에 아직 저장되기 전일 수 있어
  //   race condition 발생 가능. 처리완료 처리는 completeActionRow 통해서만 수행.

  Logger.log('updateActionQueueRow: row=' + sheetRow + ' ' + field + '=' + value);
  return { ok: true };
}


// ================================================================
// completeActionRow - 처리완료 원자적 처리 ★ 신규 ★
// ================================================================
//   클라이언트에서 memo, adjRank를 함께 전달받아 시트에 일괄 저장 후
//   updateMonitoringListDR 를 호출. race condition 완전 차단.
//
//   매개변수:
//     rowIndex: 0-based 행 인덱스 (qSt.rows의 인덱스)
//     memo:     처리메모 문자열 (빈 문자열 가능)
//     adjRank:  조정목표순위 (숫자/문자 가능, 빈 문자열은 미입력)
//
//   반환:
//     { ok: true, mlUpdated: N, dr: ?, rank: ?, case: 1|2|3|4 }
// ================================================================
function completeActionRow(rowIndex, memo, adjRank) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('action_queue');
  if (!sh) throw new Error('action_queue 시트를 찾을 수 없습니다.');

  const sheetRow = rowIndex + 2;
  if (sheetRow < 2 || sheetRow > sh.getLastRow()) {
    throw new Error('유효하지 않은 행: ' + sheetRow);
  }

  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];

  const memoCol   = _findCol_(headers, ['처리메모',     'action_memo']);
  const adjCol    = _findCol_(headers, ['조정목표순위', 'adj_target_rank']);
  const statusCol = _findCol_(headers, ['처리상태',     'action_status']);
  const atCol     = _findCol_(headers, ['처리일시',     'action_at']);

  if (statusCol < 1) throw new Error('처리상태 컬럼을 찾을 수 없습니다.');

  // ─── 1. memo, adjRank, atCol 을 시트에 일괄 저장 (status 보다 먼저!) ───
  // [중요] setValue 순서:
  //   memo → adj → atCol → flush → status → flush → updateMonitoringListDR
  //
  //   이유: status='처리완료' setValue 가 installable onEdit 트리거를 발동시킴.
  //         onEdit 가 atCol 의 값으로 webapp 처리 여부를 판단 (가드).
  //         따라서 status 변경 시점에 atCol 이 미리 채워져 있어야 함.
  //         (자세한 race condition 분석은 onEdit 함수 주석 참고)
  const memoStr = String(memo || '').trim();
  if (memoCol > 0) sh.getRange(sheetRow, memoCol).setValue(memoStr);

  if (adjCol > 0) {
    const adjStr = String(adjRank || '').trim();
    sh.getRange(sheetRow, adjCol).setValue(adjStr);
  }

  // 처리일시 먼저 설정 (onEdit 가드용)
  if (atCol > 0) {
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    sh.getRange(sheetRow, atCol)
      .setValue(nowStr)
      .setFontColor('#333333')
      .setBackground('#ffffff');
  }

  // atCol 변경사항을 강제 flush (status 변경 전에 시트 반영 보장)
  SpreadsheetApp.flush();

  // 마지막에 status 변경 → onEdit 트리거 발동되지만, atCol 가드로 차단됨
  sh.getRange(sheetRow, statusCol).setValue('처리완료');

  // 시트 변경사항을 강제 flush 후 DR 업데이트 호출
  SpreadsheetApp.flush();

  // ─── 2. monitoring_list 업데이트 (4-case 분기) ───
  // [수집중지] 메모는 사전 차단
  if (memoStr === '[수집중지]') {
    Logger.log('[completeActionRow] 수집중지 처리 - DR 업데이트 스킵');
    return { ok: true, mlUpdated: 0, skipped: 'collect_stop' };
  }

  let result = { updated: 0 };
  try {
    result = updateMonitoringListDR(sh, sheetRow) || { updated: 0 };
  } catch (e) {
    Logger.log('[completeActionRow] DR 업데이트 오류: ' + e.message);
    return { ok: true, mlUpdated: 0, error: e.message };
  }

  Logger.log(`[completeActionRow] row=${sheetRow} memo="${memoStr}" adj="${adjRank}" → ml ${result.updated}행 업데이트`);

  return {
    ok: true,
    mlUpdated: result.updated || 0,
    dr: result.dr,
    rank: result.rank,
  };
}


// ── 날짜 포맷 헬퍼 ────────────────────────────────────────────
function fmtD_(v) {
  if (!v) return '';
  if (v instanceof Date) {
    return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  }
  return String(v);
}


// ── 수집 중지: monitoring_list use_yn → 'n' ──────────────────
function disableRoutesByCode(codes) {
  if (!codes || !codes.length) throw new Error('코드 목록이 없습니다.');

  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const mlSh   = ss.getSheetByName('monitoring_list');
  const aqSh   = ss.getSheetByName('action_queue');
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

  if (!mlSh) throw new Error('monitoring_list 시트를 찾을 수 없습니다.');

  const codeSet = new Set(codes.map(c => String(c).trim()));
  let mlCount = 0, aqCount = 0;

  const mlData    = mlSh.getDataRange().getValues();
  const mlHeaders = mlData[0];
  const mlCodeIdx = mlHeaders.findIndex(h => String(h).trim() === 'Code');
  const mlUseIdx  = mlHeaders.findIndex(h => String(h).trim() === 'use_yn');

  if (mlCodeIdx < 0) throw new Error('monitoring_list: Code 컬럼을 찾을 수 없습니다.');
  if (mlUseIdx  < 0) throw new Error('monitoring_list: use_yn 컬럼을 찾을 수 없습니다.');

  for (let i = 1; i < mlData.length; i++) {
    const rowCode = String(mlData[i][mlCodeIdx] || '').trim();
    if (codeSet.has(rowCode)) {
      mlSh.getRange(i + 1, mlUseIdx + 1).setValue('n');
      mlCount++;
    }
  }

  if (aqSh && aqSh.getLastRow() > 1) {
    const aqData    = aqSh.getDataRange().getValues();
    const aqHeaders = aqData[0];

    const aqCodeIdx   = aqHeaders.findIndex(h => String(h).trim() === 'code'          || String(h).trim() === '모니터링코드');
    const aqStatusIdx = aqHeaders.findIndex(h => String(h).trim() === 'action_status' || String(h).trim() === '처리상태');
    const aqAtIdx     = aqHeaders.findIndex(h => String(h).trim() === 'action_at'     || String(h).trim() === '처리일시');
    const aqMemoIdx   = aqHeaders.findIndex(h => String(h).trim() === 'action_memo'   || String(h).trim() === '처리메모');

    if (aqCodeIdx > -1 && aqStatusIdx > -1) {
      for (let i = 1; i < aqData.length; i++) {
        const rowCode = String(aqData[i][aqCodeIdx] || '').trim();
        if (codeSet.has(rowCode)) {
          // 메모를 먼저 [수집중지]로 마킹 (DR 업데이트 차단용)
          if (aqMemoIdx > -1) {
            aqSh.getRange(i + 1, aqMemoIdx + 1).setValue('[수집중지]');
          }
          aqSh.getRange(i + 1, aqStatusIdx + 1).setValue('처리완료');
          if (aqAtIdx > -1) {
            aqSh.getRange(i + 1, aqAtIdx + 1)
              .setValue(nowStr)
              .setFontColor('#333333')
              .setBackground('#ffffff');
          }
          aqCount++;
        }
      }
    }
  }

  SpreadsheetApp.flush();
  Logger.log(`disableRoutesByCode: monitoring_list ${mlCount}행 use_yn=n, action_queue ${aqCount}행 처리완료`);
  return { count: mlCount, aqCount };
}