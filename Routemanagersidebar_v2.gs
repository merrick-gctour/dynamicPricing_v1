// ============================================================
// RouteManagerSidebar.gs  (v6 - 식별자 필드 변경 차단)
//
// v5 → v6 변경점:
//   ★ saveRoute에 식별자 변경 차단 로직 추가
//      - routeKey 변경(dep/dst/dd/rd/df/rf) → 에러 throw
//      - isDirect / fareType 변경 → 에러 throw
//      → Code 무결성 보장 (Code 구성 필드 = 시트 데이터 1:1 매칭)
//      → 중복 행 발생 경로 차단
//
//   v4 → v5 변경점 (유지):
//   1. underscore prefix 제거 (_savedKey → savedKey, _existing → existing)
//   2. saveRoute targetRank 보존 (OFF 카드의 시트 값 보존)
//   3. 진단/정리 유틸 (diagnoseDuplicates, cleanupDuplicates)
// ============================================================

const DRAFT_SHEET  = 'monitoring_list';
const DICT_CC      = 'dict_creditcardcode';
const DICT_AIRPORT = 'Dict_airport';

const ML_COL = {
  Code:0, channel:1, use_yn:2, isBlock:3, priority:4,
  departure:5, destination:6, depart_date:7, return_date:8,
  type:9, isDirect:10, fareType:11, dr:12, net:13, targetRank:14,
  paxCode:15, creditcardCode:16,
  dep_seg1_carrier:17, dep_seg1_flight:18,
  dep_seg2_date:19, dep_seg2_airport:20, dep_seg2_carrier:21, dep_seg2_flight:22,
  ret_seg1_carrier:23, ret_seg1_flight:24,
  ret_seg2_airport:25, ret_seg2_date:26, ret_seg2_carrier:27, ret_seg2_flight:28,
  set0001:29, set_depart_date:30, set_return_date:31,
  selectedFlight:32, target:33,
};


// ============================================================
// 데이터 로드 (use_yn='n' 행도 포함)
// ============================================================
function getRouteManagerData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const draftSh  = ss.getSheetByName(DRAFT_SHEET);
  const ccSh     = ss.getSheetByName(DICT_CC);
  const apSh     = ss.getSheetByName(DICT_AIRPORT);
  const ftSh     = ss.getSheetByName('Dict_fareType');

  const cards      = loadCards_(ccSh);
  const regionMap  = loadRegionMap_(apSh);
  const fareTypes  = loadFareTypes_(ftSh);

  if (!draftSh || draftSh.getLastRow() < 2) {
    return { routes: [], cards, fareTypes, rowCount: 0 };
  }

  const data    = draftSh.getDataRange().getValues();
  const headers = data[0];
  const ci = buildColIdx_(headers);

  const routeMap   = new Map();
  const routeOrder = [];

  for (let i = 1; i < data.length; i++) {
    const row  = data[i];
    const dep  = String(row[ci.departure]        || '').trim().toUpperCase();
    const dst  = String(row[ci.destination]      || '').trim().toUpperCase();
    const d1f  = String(row[ci.dep_seg1_flight]  || '').trim();
    const r1f  = String(row[ci.ret_seg1_flight]  || '').trim();
    const dd   = row[ci.depart_date];
    const rd   = row[ci.return_date];
    if (!dep || !dst) continue;

    const ddStr = toDateStr_(dd);
    const rdStr = toDateStr_(rd);
    const key   = `${dep}|${dst}|${ddStr}|${rdStr}|${d1f}|${r1f}`;
    const card  = String(row[ci.creditcardCode] || '').trim();
    const useYn = String(row[ci.use_yn] || 'n').trim().toLowerCase();

    if (!routeMap.has(key)) {
      routeOrder.push(key);
      routeMap.set(key, {
        priority:         String(row[ci.priority] || '1hour').trim(),
        isBlock:          (row[ci.isBlock] === null || row[ci.isBlock] === undefined || row[ci.isBlock] === '') ? 'FALSE' : String(row[ci.isBlock]).trim().toUpperCase(),
        departure:        dep,
        destination:      dst,
        depart_date:      ddStr,
        return_date:      rdStr,
        dep_seg1_carrier: String(row[ci.dep_seg1_carrier] || '').trim(),
        dep_seg1_flight:  d1f,
        dep_seg2_date:    toDateStr_(row[ci.dep_seg2_date]),
        dep_seg2_airport: String(row[ci.dep_seg2_airport] || '').trim(),
        dep_seg2_carrier: String(row[ci.dep_seg2_carrier] || '').trim(),
        dep_seg2_flight:  String(row[ci.dep_seg2_flight]  || '').trim(),
        ret_seg1_carrier: String(row[ci.ret_seg1_carrier] || '').trim(),
        ret_seg1_flight:  r1f,
        ret_seg2_airport: String(row[ci.ret_seg2_airport] || '').trim(),
        ret_seg2_date:    toDateStr_(row[ci.ret_seg2_date]),
        ret_seg2_carrier: String(row[ci.ret_seg2_carrier] || '').trim(),
        ret_seg2_flight:  String(row[ci.ret_seg2_flight]  || '').trim(),
        isDirect:         (row[ci.isDirect] === null || row[ci.isDirect] === undefined || row[ci.isDirect] === '') ? 'TRUE' : String(row[ci.isDirect]).trim().toUpperCase(),
        fareType:         String(row[ci.fareType] || 'Y').trim().toUpperCase(),
        net:              row[ci.net] !== '' ? row[ci.net] : '',
        targetRank:       row[ci.targetRank] || 1,
        region:           regionMap.get(dst) || '기타',
        cardSettings:     [],
      });
    }

    const route = routeMap.get(key);

    // ─── 카드 행 처리 (use_yn 무관, 모두 cardSettings에 추가) ───
    const cardKey = card === '' ? '_BASE_' : card;
    let cs = route.cardSettings.find(c => c.code === cardKey);
    if (!cs) {
      cs = { code: cardKey, on: false, dr: '', targetRank: '', target: '' };
      route.cardSettings.push(cs);
    }
    cs.on         = (useYn === 'y');
    cs.dr         = row[ci.dr] !== '' ? String(row[ci.dr]) : '';
    cs.targetRank = row[ci.targetRank] !== '' ? row[ci.targetRank] : '';
    cs.target     = String(row[ci.target] || '');
    cs.existing   = true;
    cs.useYnRaw   = useYn;
  }

  // 정렬
  const REGION_ORDER = {
    '일본':0,'동남아':1,'중화권':2,'동북아':3,
    '태평양':4,'대양주':5,'미주':6,'유럽':7,'중동/아프리카':8,'기타':9,'한국':10
  };

  const routes = routeOrder.map(k => routeMap.get(k));
  routes.sort((a, b) => {
    const ra = REGION_ORDER[a.region] ?? 9;
    const rb = REGION_ORDER[b.region] ?? 9;
    if (ra !== rb) return ra - rb;
    if (a.destination !== b.destination) return a.destination.localeCompare(b.destination);
    return String(a.depart_date).localeCompare(String(b.depart_date));
  });

  // ─── cardSettings 보완: dict 카드 보충 ───
  routes.forEach(r => {
    if (!r.cardSettings.find(cs => cs.code === '_BASE_')) {
      r.cardSettings.push({
        code: '_BASE_', on: false, dr: '', targetRank: '', target: '',
        existing: false, useYnRaw: '',
      });
    }
    cards.forEach(c => {
      if (!r.cardSettings.find(cs => cs.code === c.code)) {
        r.cardSettings.push({
          code: c.code, on: false, dr: '', targetRank: '', target: '',
          existing: false, useYnRaw: '',
        });
      }
    });
    r.cardSettings.sort((a, b) => a.code.localeCompare(b.code));

    const anyOn = r.cardSettings.some(cs => cs.on === true);
    r.use_yn = anyOn ? 'y' : 'n';

    const baseCs = r.cardSettings.find(cs => cs.code === '_BASE_');
    r.hasBase = !!(baseCs && baseCs.on);
    r.baseDr  = baseCs ? (baseCs.dr || '') : '';
    r.target  = baseCs ? (baseCs.target || '') : '';

    r.savedKey = makeRouteKeyFromRoute_(r);
  });

  return { routes, cards, fareTypes, rowCount: draftSh.getLastRow() - 1 };
}


// ============================================================
// [v6] saveRoute - 식별자 변경 차단 + Soft Delete + targetRank 보존
// ============================================================
function saveRoute(routeData, oldRouteKey) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('다른 사용자가 저장 중입니다. 잠시 후 다시 시도하세요.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(DRAFT_SHEET);
    if (!sh) throw new Error(DRAFT_SHEET + ' 시트가 없습니다.');

    // 검증
    const dep = String(routeData.departure  || '').toUpperCase().trim();
    const dst = String(routeData.destination || '').toUpperCase().trim();
    if (!dep || !dst) throw new Error('출발/도착 공항이 비어있습니다.');

    const dd = toDate_(routeData.depart_date);
    const rd = toDate_(routeData.return_date);
    if (!dd || !rd) throw new Error('출발일/귀국일이 비어있습니다.');

    const df = String(routeData.dep_seg1_flight || '').trim();
    const rf = String(routeData.ret_seg1_flight || '').trim();
    if (!df || !rf) throw new Error('출발편명/귀국편명이 비어있습니다.');

    const ddYMD = fmt_(dd, 'yyyyMMdd');
    const rdYMD = fmt_(rd, 'yyyyMMdd');
    const newKey = `${dep}|${dst}|${ddYMD}|${rdYMD}|${df}|${rf}`;

    // ══════════════════════════════════════════════════════════
    // [v6] 식별자 필드 변경 차단
    //
    // Code 구성 요소(dep, dst, dd, rd, df, rf, isDirect, fareType, card, paxCode)는
    // 모두 시트 데이터와 1:1 매칭되어야 함. 한 필드라도 변경되면 Code 와
    // 시트 행 데이터가 어긋나 BQ 매칭 시 데이터 정합성 깨짐.
    //
    // → 신규 저장(oldRouteKey 없음)이 아닌 한, 식별자 필드는 모두 잠금.
    // → 수정 필요 시 비활성화(use_yn='n') 후 새 노선 추가 워크플로우.
    // ══════════════════════════════════════════════════════════
    if (oldRouteKey && oldRouteKey !== newKey) {
      throw new Error(
        '식별자 필드는 변경할 수 없습니다.\n' +
        '  기존: ' + oldRouteKey + '\n' +
        '  요청: ' + newKey + '\n' +
        '수정이 필요하면 [🚫 비활성화] 후 새 노선을 추가하세요.'
      );
    }

    // 시트 전체 read
    const headers = sh.getRange(1, 1, 1, 34).getValues()[0];
    const lastRow = sh.getLastRow();
    const allData = lastRow > 1
      ? sh.getRange(2, 1, lastRow - 1, 34).getValues()
      : [];
    const ci = buildColIdx_(headers);

    
    // [v6] isDirect / fareType 변경 차단 (routeKey 에 없는 Code 구성 요소)
    if (oldRouteKey) {
      const existingRow = allData.find(row => rowToKey_(row, ci) === oldRouteKey);
      if (existingRow) {
        // ★ [v6.1] 안전한 정규화: boolean false / 빈 값 / 문자열 모두 동일 결과
        //          기존 String(x || 'TRUE') 패턴은 false(boolean)를 'TRUE'로 잘못 평가하던 버그.
        const normYN = (v) => {
          if (v === null || v === undefined || v === '') return 'TRUE';
          if (v === true)  return 'TRUE';
          if (v === false) return 'FALSE';
          return String(v).trim().toUpperCase();
        };
        const normFT = (v) => {
          if (v === null || v === undefined || v === '') return 'Y';
          return String(v).trim().toUpperCase();
        };
        const oldIsDirect = normYN(existingRow[ci.isDirect]);
        const newIsDirect = normYN(routeData.isDirect);
        const oldFareType = normFT(existingRow[ci.fareType]);
        const newFareType = normFT(routeData.fareType);

        if (oldIsDirect !== newIsDirect) {
          throw new Error(
            'isDirect 는 변경할 수 없습니다 (Code 구성 필드).\n' +
            '  기존: ' + oldIsDirect + ' → 요청: ' + newIsDirect + '\n' +
            '수정이 필요하면 [🚫 비활성화] 후 새 노선을 추가하세요.'
          );
        }
        if (oldFareType !== newFareType) {
          throw new Error(
            'fareType 은 변경할 수 없습니다 (Code 구성 필드).\n' +
            '  기존: ' + oldFareType + ' → 요청: ' + newFareType + '\n' +
            '수정이 필요하면 [🚫 비활성화] 후 새 노선을 추가하세요.'
          );
        }
      }
    }

    const targetKeys = new Set();
    targetKeys.add(newKey);
    // (v6) oldRouteKey !== newKey 인 경우는 이미 위에서 throw 됨.
    //      여기서는 oldRouteKey === newKey 이거나 oldRouteKey === null.

    // 영향받는 행 분리 + 카드별 (Code, targetRank) 보존 매핑
    const keepRows = [];
    const oldCodes = {};   // card → 기존 Code
    const oldRanks = {};   // card → 기존 targetRank
    allData.forEach(row => {
      const rowKey = rowToKey_(row, ci);
      if (targetKeys.has(rowKey)) {
        const card = String(row[ci.creditcardCode] || '').trim();
        const code = String(row[ci.Code] || '').trim();
        const rank = row[ci.targetRank];
        if (code) oldCodes[card] = code;
        if (rank !== '' && rank != null && +rank > 0) oldRanks[card] = +rank;
      } else {
        keepRows.push(row);
      }
    });

    // routeData → 새 행 생성
    const isDirect = String(routeData.isDirect || 'TRUE').toUpperCase() === 'TRUE';
    const d2d = (!isDirect && routeData.dep_seg2_date) ? toDate_(routeData.dep_seg2_date) : null;
    const r2d = (!isDirect && routeData.ret_seg2_date) ? toDate_(routeData.ret_seg2_date) : null;

    const allSettings = routeData.cardSettings || [];

    const newRows = [];
    allSettings.forEach(cs => {
      const card = (cs.code === '_BASE_') ? '' : cs.code;
      const isOn = (cs.on === true || cs.on === 'y');
      const existingCode = oldCodes[card];

      // [Soft Delete 분기]
      if (!isOn && !existingCode) return;

      const useYn = isOn ? 'y' : 'n';
      const sf  = makeSF_(dd, dep, dst,
                          routeData.dep_seg1_carrier||'', df,
                          d2d, routeData.dep_seg2_airport||'', routeData.dep_seg2_carrier||'', routeData.dep_seg2_flight||'',
                          rd, dst, dep,
                          routeData.ret_seg1_carrier||'', rf,
                          r2d, routeData.ret_seg2_airport||'', routeData.ret_seg2_carrier||'', routeData.ret_seg2_flight||'',
                          card);
      const tgt  = makeURL_(dep, dst, dd, rd, isDirect, sf, routeData.fareType);
      const code = existingCode || makeCode_(dep, dst, dd, rd, card, isDirect, sf, routeData.fareType);

      // targetRank 결정 우선순위:
      //   1) cs.targetRank (사용자가 화면에서 입력한 값)
      //   2) oldRanks[card] (시트의 기존 값 - OFF 카드 보존)
      //   3) routeData.targetRank (노선 단위 값)
      //   4) 1 (마지막 fallback)
      let targetRank;
      if (cs.targetRank !== '' && cs.targetRank != null && +cs.targetRank > 0) {
        targetRank = +cs.targetRank;
      } else if (oldRanks[card] && oldRanks[card] > 0) {
        targetRank = oldRanks[card];
      } else if (routeData.targetRank && +routeData.targetRank > 0) {
        targetRank = +routeData.targetRank;
      } else {
        targetRank = 1;
      }

      const newRow = new Array(34).fill('');
      newRow[ML_COL.Code]            = code;
      newRow[ML_COL.channel]         = 'Naver';
      newRow[ML_COL.use_yn]          = useYn;
      newRow[ML_COL.isBlock]         = String(routeData.isBlock||'FALSE').toUpperCase()==='TRUE'?'TRUE':'FALSE';
      newRow[ML_COL.priority]        = routeData.priority || '1hour';
      newRow[ML_COL.departure]       = dep;
      newRow[ML_COL.destination]     = dst;
      newRow[ML_COL.depart_date]     = dd;
      newRow[ML_COL.return_date]     = rd;
      newRow[ML_COL.type]            = 'RT';
      newRow[ML_COL.isDirect]        = isDirect ? 'TRUE' : 'FALSE';
      newRow[ML_COL.fareType]        = routeData.fareType || 'Y';
      newRow[ML_COL.dr]              = cs.dr || '';
      newRow[ML_COL.net]             = routeData.net || '';
      newRow[ML_COL.targetRank]      = targetRank;
      newRow[ML_COL.paxCode]         = 'A01';
      newRow[ML_COL.creditcardCode]  = card;
      newRow[ML_COL.dep_seg1_carrier]= routeData.dep_seg1_carrier || '';
      newRow[ML_COL.dep_seg1_flight] = df;
      newRow[ML_COL.dep_seg2_date]   = d2d || '';
      newRow[ML_COL.dep_seg2_airport]= routeData.dep_seg2_airport || '';
      newRow[ML_COL.dep_seg2_carrier]= routeData.dep_seg2_carrier || '';
      newRow[ML_COL.dep_seg2_flight] = routeData.dep_seg2_flight || '';
      newRow[ML_COL.ret_seg1_carrier]= routeData.ret_seg1_carrier || '';
      newRow[ML_COL.ret_seg1_flight] = rf;
      newRow[ML_COL.ret_seg2_airport]= routeData.ret_seg2_airport || '';
      newRow[ML_COL.ret_seg2_date]   = r2d || '';
      newRow[ML_COL.ret_seg2_carrier]= routeData.ret_seg2_carrier || '';
      newRow[ML_COL.ret_seg2_flight] = routeData.ret_seg2_flight || '';
      newRow[ML_COL.set0001]         = card ? `A01/${card}` : 'A01';
      newRow[ML_COL.set_depart_date] = fmt_(dd, 'yyyy-MM-dd');
      newRow[ML_COL.set_return_date] = fmt_(rd, 'yyyy-MM-dd');
      newRow[ML_COL.selectedFlight]  = sf;
      newRow[ML_COL.target]          = tgt;
      newRows.push(newRow);
    });

    // 시트 재작성
    const finalRows = keepRows.concat(newRows);
    if (lastRow > 1) {
      sh.getRange(2, 1, lastRow - 1, 34).clearContent();
    }
    if (finalRows.length > 0) {
      sh.getRange(2, 1, finalRows.length, 34).setValues(finalRows);
      [ML_COL.depart_date+1, ML_COL.return_date+1,
       ML_COL.dep_seg2_date+1, ML_COL.ret_seg2_date+1].forEach(col => {
        sh.getRange(2, col, finalRows.length).setNumberFormat('yyyymmdd');
      });
    }

    const cardsOn  = newRows.filter(r => String(r[ML_COL.use_yn]).toLowerCase() === 'y').length;
    const cardsOff = newRows.length - cardsOn;

    Logger.log(`[saveRoute v6] key=${newKey} oldKey=${oldRouteKey||'(none)'} → ON ${cardsOn} / OFF ${cardsOff} (보존) / 시트총 ${finalRows.length}행`);
    return {
      ok: true,
      rowCount: finalRows.length,
      cardCount: newRows.length,
      cardsOn: cardsOn,
      cardsOff: cardsOff,
      newKey: newKey,
      savedKey: newKey,
    };
  } finally {
    lock.releaseLock();
  }
}


// ============================================================
// deactivateRoute / activateRoute / deleteRoute (변경 없음)
// ============================================================
function deactivateRoute(routeKey) {
  return _toggleRouteUseYn_(routeKey, 'n');
}

function activateRoute(routeKey) {
  return _toggleRouteUseYn_(routeKey, 'y');
}

function _toggleRouteUseYn_(routeKey, newYn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('다른 사용자가 저장 중입니다. 잠시 후 다시 시도하세요.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(DRAFT_SHEET);
    if (!sh) throw new Error(DRAFT_SHEET + ' 시트가 없습니다.');

    const headers = sh.getRange(1, 1, 1, 34).getValues()[0];
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return { ok: true, affected: 0 };

    const allData = sh.getRange(2, 1, lastRow - 1, 34).getValues();
    const ci = buildColIdx_(headers);

    let affected = 0;
    allData.forEach(row => {
      const rowKey = rowToKey_(row, ci);
      if (rowKey === routeKey) {
        const cur = String(row[ci.use_yn] || '').toLowerCase();
        if (cur !== newYn) {
          row[ci.use_yn] = newYn;
          affected++;
        }
      }
    });

    if (affected > 0) {
      sh.getRange(2, 1, allData.length, 34).setValues(allData);
      [ML_COL.depart_date+1, ML_COL.return_date+1,
       ML_COL.dep_seg2_date+1, ML_COL.ret_seg2_date+1].forEach(col => {
        sh.getRange(2, col, allData.length).setNumberFormat('yyyymmdd');
      });
    }

    Logger.log(`[_toggleRouteUseYn_] key=${routeKey} → ${newYn} (${affected}행 변경)`);
    return { ok: true, affected };
  } finally {
    lock.releaseLock();
  }
}

function deleteRoute(routeKey) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('다른 사용자가 저장 중입니다. 잠시 후 다시 시도하세요.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(DRAFT_SHEET);
    if (!sh) throw new Error(DRAFT_SHEET + ' 시트가 없습니다.');

    const headers = sh.getRange(1, 1, 1, 34).getValues()[0];
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return { ok: true, deleted: 0 };

    const allData = sh.getRange(2, 1, lastRow - 1, 34).getValues();
    const ci = buildColIdx_(headers);

    let deletedCount = 0;
    const keepRows = allData.filter(row => {
      const rowKey = rowToKey_(row, ci);
      if (rowKey === routeKey) {
        deletedCount++;
        return false;
      }
      return true;
    });

    sh.getRange(2, 1, lastRow - 1, 34).clearContent();
    if (keepRows.length > 0) {
      sh.getRange(2, 1, keepRows.length, 34).setValues(keepRows);
      [ML_COL.depart_date+1, ML_COL.return_date+1,
       ML_COL.dep_seg2_date+1, ML_COL.ret_seg2_date+1].forEach(col => {
        sh.getRange(2, col, keepRows.length).setNumberFormat('yyyymmdd');
      });
    }

    Logger.log(`[deleteRoute] (영구삭제) key=${routeKey} → ${deletedCount}카드 삭제`);
    return { ok: true, deleted: deletedCount };
  } finally {
    lock.releaseLock();
  }
}


// ============================================================
// Deprecated
// ============================================================
function saveRouteManagerData(routes) {
  throw new Error('saveRouteManagerData는 v3+에서 deprecated 되었습니다. saveRoute(routeData, oldKey)를 사용하세요.');
}


// ============================================================
// 공항 → 지역
// ============================================================
function getRegionForAirport(airportCode) {
  const map = loadRegionMap_(
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DICT_AIRPORT)
  );
  return map.get(String(airportCode).toUpperCase()) || '기타';
}


// ============================================================
// 진단/정리 유틸 (v5)
// ============================================================
function diagnoseDuplicates() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DRAFT_SHEET);
  if (!sh || sh.getLastRow() < 2) {
    Logger.log('[diagnose] 시트 없음 또는 데이터 없음');
    return { groups: 0, duplicates: 0 };
  }
  const headers = sh.getRange(1, 1, 1, 34).getValues()[0];
  const ci = buildColIdx_(headers);
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 34).getValues();

  const groups = new Map();
  data.forEach((row, i) => {
    const rk = rowToKey_(row, ci);
    const card = String(row[ci.creditcardCode] || '').trim();
    const groupKey = `${rk}|card=${card || '(BASE)'}`;
    if (!groups.has(groupKey)) groups.set(groupKey, []);
    groups.get(groupKey).push({
      sheetRow: i + 2,
      Code:     String(row[ci.Code] || '').trim(),
      use_yn:   String(row[ci.use_yn] || '').trim().toLowerCase(),
      dr:       row[ci.dr],
      targetRank: row[ci.targetRank],
    });
  });

  let dupGroupCount = 0, dupRowCount = 0;
  groups.forEach((rows, k) => {
    if (rows.length > 1) {
      dupGroupCount++;
      dupRowCount += rows.length;
      Logger.log(`[중복] ${k} (${rows.length}행)`);
      rows.forEach(r => {
        Logger.log(`  └ row#${r.sheetRow} Code=${r.Code} use_yn=${r.use_yn} dr=${r.dr} rank=${r.targetRank}`);
      });
    }
  });

  Logger.log(`[diagnose 요약] 전체 그룹 ${groups.size}개 | 중복 그룹 ${dupGroupCount}개 | 중복 행 ${dupRowCount}행`);
  return { groups: groups.size, duplicateGroups: dupGroupCount, duplicateRows: dupRowCount };
}

function cleanupDuplicates(dryRun) {
  if (dryRun === undefined) dryRun = true;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('다른 사용자가 저장 중입니다. 잠시 후 다시 시도하세요.');
  }
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DRAFT_SHEET);
    if (!sh || sh.getLastRow() < 2) {
      Logger.log('[cleanup] 시트 없음 또는 데이터 없음');
      return { removed: 0 };
    }
    const headers = sh.getRange(1, 1, 1, 34).getValues()[0];
    const ci = buildColIdx_(headers);
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, 34).getValues();

    const groups = new Map();
    data.forEach((row, i) => {
      const rk = rowToKey_(row, ci);
      const card = String(row[ci.creditcardCode] || '').trim();
      const groupKey = `${rk}|card=${card || '(BASE)'}`;
      if (!groups.has(groupKey)) groups.set(groupKey, []);
      groups.get(groupKey).push({ row, idx: i });
    });

    const keepRows = [];
    let removedCount = 0;
    groups.forEach((items, k) => {
      if (items.length === 1) {
        keepRows.push(items[0]);
        return;
      }
      items.sort((a, b) => {
        const ay = String(a.row[ci.use_yn] || '').trim().toLowerCase() === 'y' ? 0 : 1;
        const by = String(b.row[ci.use_yn] || '').trim().toLowerCase() === 'y' ? 0 : 1;
        if (ay !== by) return ay - by;
        const ad = (a.row[ci.dr] !== '' && a.row[ci.dr] != null) ? 0 : 1;
        const bd = (b.row[ci.dr] !== '' && b.row[ci.dr] != null) ? 0 : 1;
        if (ad !== bd) return ad - bd;
        return a.idx - b.idx;
      });
      keepRows.push(items[0]);
      removedCount += items.length - 1;
      Logger.log(`[cleanup] ${k}: ${items.length}행 → 1행 보존 (Code=${items[0].row[ci.Code]} use_yn=${items[0].row[ci.use_yn]})`);
      items.slice(1).forEach(it => {
        Logger.log(`  └ 제거: row#${it.idx + 2} Code=${it.row[ci.Code]} use_yn=${it.row[ci.use_yn]}`);
      });
    });

    if (dryRun) {
      Logger.log(`[cleanup DRY RUN] 제거 예정 행 수: ${removedCount}. 실제 정리하려면 cleanupDuplicatesApply() 실행`);
      return { dryRun: true, wouldRemove: removedCount };
    }

    keepRows.sort((a, b) => a.idx - b.idx);
    const finalRows = keepRows.map(it => it.row);

    sh.getRange(2, 1, sh.getLastRow() - 1, 34).clearContent();
    if (finalRows.length > 0) {
      sh.getRange(2, 1, finalRows.length, 34).setValues(finalRows);
      [ML_COL.depart_date+1, ML_COL.return_date+1,
       ML_COL.dep_seg2_date+1, ML_COL.ret_seg2_date+1].forEach(col => {
        sh.getRange(2, col, finalRows.length).setNumberFormat('yyyymmdd');
      });
    }

    Logger.log(`[cleanup APPLIED] ${removedCount}행 제거 / 최종 ${finalRows.length}행`);
    return { dryRun: false, removed: removedCount, finalRows: finalRows.length };
  } finally {
    lock.releaseLock();
  }
}

function cleanupDuplicatesApply() {
  return cleanupDuplicates(false);
}


// ============================================================
// 내부 유틸
// ============================================================

function makeRouteKeyFromRoute_(r) {
  const dep = String(r.departure || '').toUpperCase().trim();
  const dst = String(r.destination || '').toUpperCase().trim();
  const dd = String(r.depart_date || '').replace(/-/g, '');
  const rd = String(r.return_date || '').replace(/-/g, '');
  const df = String(r.dep_seg1_flight || '').trim();
  const rf = String(r.ret_seg1_flight || '').trim();
  return `${dep}|${dst}|${dd}|${rd}|${df}|${rf}`;
}

function rowToKey_(row, ci) {
  const rDep = String(row[ci.departure]   || '').trim().toUpperCase();
  const rDst = String(row[ci.destination] || '').trim().toUpperCase();
  const rDd  = row[ci.depart_date] instanceof Date
    ? fmt_(row[ci.depart_date], 'yyyyMMdd')
    : String(row[ci.depart_date] || '').replace(/-/g, '');
  const rRd  = row[ci.return_date] instanceof Date
    ? fmt_(row[ci.return_date], 'yyyyMMdd')
    : String(row[ci.return_date] || '').replace(/-/g, '');
  const rDf  = String(row[ci.dep_seg1_flight] || '').trim();
  const rRf  = String(row[ci.ret_seg1_flight] || '').trim();
  return `${rDep}|${rDst}|${rDd}|${rRd}|${rDf}|${rRf}`;
}

function loadFareTypes_(sh) {
  const fallback = [{code:'Y',name:'일반석'},{code:'P',name:'프리미엄 일반석'},{code:'C',name:'비즈니스석'},{code:'F',name:'일등석'}];
  if (!sh || sh.getLastRow() < 2) return fallback;
  const data = sh.getDataRange().getValues();
  const h    = data[0].map(x => String(x).toLowerCase().trim());
  const typeIdx = h.findIndex(x => x === 'type');
  const codeIdx = h.findIndex(x => x === 'code');
  const noteIdx = h.findIndex(x => x === 'note');
  const tIdx = typeIdx > -1 ? typeIdx : 1;
  const cIdx = codeIdx > -1 ? codeIdx : 2;
  const nIdx = noteIdx > -1 ? noteIdx : 3;
  const res = [];
  for (let i = 1; i < data.length; i++) {
    const type = String(data[i][tIdx] || '').trim().toLowerCase();
    const code = String(data[i][cIdx] || '').trim();
    if (!code) continue;
    if (typeIdx > -1 && type !== 'faretype') continue;
    const note = String(data[i][nIdx] || code).trim();
    res.push({ code, name: note });
  }
  return res.length ? res : fallback;
}

function loadCards_(sh) {
  const fallback = [
    {code:'B01',name:'KB국민카드'},{code:'B02',name:'롯데카드'},
    {code:'B05',name:'삼성카드'}, {code:'B09',name:'현대카드'},
    {code:'B12',name:'우리카드'},{code:'B19',name:'신한카드'},
    {code:'B72',name:'NH농협카드'},
  ];
  if (!sh || sh.getLastRow() < 2) return fallback;
  const data = sh.getDataRange().getValues();
  const h    = data[0].map(x => String(x).toLowerCase().trim());
  const ci   = h.findIndex(x => x === 'code');
  const ni   = h.findIndex(x => x === 'name');
  const ui   = h.findIndex(x => x.includes('use'));
  if (ci < 0 || ni < 0) return fallback;
  const res = [];
  for (let i = 1; i < data.length; i++) {
    const code = String(data[i][ci] || '').trim();
    const name = String(data[i][ni] || '').trim();
    const yn   = ui > -1 ? String(data[i][ui] || '').toLowerCase() : 'true';
    if (code && (yn === 'true' || yn === 'y' || yn === '1')) res.push({ code, name });
  }
  return res.length ? res : fallback;
}

function loadRegionMap_(sh) {
  const map = new Map();
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(row => {
    const code = String(row[0]).trim().toUpperCase();
    const reg  = String(row[4]).trim();
    if (code && reg) map.set(code, reg);
  });
  return map;
}

function buildColIdx_(headers) {
  const idx = {};
  Object.keys(ML_COL).forEach(key => { idx[key] = ML_COL[key]; });
  headers.forEach((h, i) => {
    const k = String(h).trim();
    if (k in ML_COL) idx[k] = i;
  });
  return idx;
}

function makeCode_(dep, dst, dd, rd, card, isDirect, sf, fareType) {
  const dMM = fmt_(dd, 'MMdd'), rMM = fmt_(rd, 'MMdd');
  const dir  = isDirect ? 'D' : 'C';
  const ft   = (fareType || 'Y').toUpperCase();
  const dec  = decodeURIComponent(sf);
  const m    = dec.match(/\d{8}[A-Z]{6}([A-Z0-9]{2}\d{3,4})/);
  return `NA${dep}${dst}${dMM}${rMM}${dir}${ft}A01${card}${m ? m[1] : ''}`.toUpperCase();
}

function makeSF_(dd, dep, dst, d1c, d1f, d2d, d2a, d2c, d2f,
                 rd, rdst, rdep, r1c, r1f, r2d, r2a, r2c, r2f, card) {
  const pax    = card ? `A01/${card}` : 'A01';
  const ddStr  = fmt_(dd, 'yyyyMMdd');
  const rdStr  = fmt_(rd, 'yyyyMMdd');
  let dep_;
  if (d2f && d2d) {
    const d2dStr = typeof d2d === 'string' ? d2d.replace(/-/g,'') : fmt_(d2d, 'yyyyMMdd');
    dep_ = `1:${ddStr}${dep}${d2a}${d1f}+${d2dStr}${d2a}${dst}${d2f}:${pax}:HK:${d1c}`;
  } else {
    dep_ = `1:${ddStr}${dep}${dst}${d1f}:${pax}:HK:${d1c}`;
  }
  let ret_;
  if (r2f && r2d) {
    const r2dStr = typeof r2d === 'string' ? r2d.replace(/-/g,'') : fmt_(r2d, 'yyyyMMdd');
    ret_ = `2:${rdStr}${rdst}${r2a}${r1f}+${r2dStr}${r2a}${rdep}${r2f}:${pax}:HK:${r1c}`;
  } else {
    ret_ = `2:${rdStr}${rdst}${rdep}${r1f}:${pax}:HK:${r1c}`;
  }
  return encodeURIComponent(`${dep_},${ret_}`);
}

function makeURL_(dep, dst, dd, rd, isDirect, sf, fareType) {
  const ddStr = dd instanceof Date ? fmt_(dd, 'yyyyMMdd') : String(dd).replace(/-/g,'');
  const rdStr = rd instanceof Date ? fmt_(rd, 'yyyyMMdd') : String(rd).replace(/-/g,'');
  const ENDPOINT = 'https://flight.naver.com/flights/international/';
  return ENDPOINT +
    `${dep}:airport-${dst}:airport-${ddStr}/` +
    `${dst}:airport-${dep}:airport-${rdStr}` +
    `?adult=1&isDirect=${isDirect?'true':'false'}&fareType=${fareType||'Y'}` +
    `&selectedFlight=${sf}&selectType=concurrent`;
}

function toDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  const s = String(v).trim().replace(/-/g, '');
  if (/^\d{8}$/.test(s)) {
    const d = new Date(+s.slice(0,4), +s.slice(4,6)-1, +s.slice(6,8));
    return isNaN(d.getTime()) ? null : d;
  }
  return null;
}

function toDateStr_(v) {
  if (!v) return '';
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return '';
    return fmt_(v, 'yyyy-MM-dd');
  }
  const s = String(v).trim().replace(/-/g,'');
  if (s.length === 8) return `${s.slice(0,4)}-${s.slice(4,6)}-${s.slice(6,8)}`;
  return String(v);
}

function fmt_(d, pattern) {
  if (!d || !(d instanceof Date)) return '';
  try { return Utilities.formatDate(d, 'Asia/Seoul', pattern); } catch(e) { return ''; }
}