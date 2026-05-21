// ============================================================
// MonitoringRouteManager.gs  (정리 버전)
//
// 역할:
//   - UI 헬퍼 (alert_, confirm_, ui_)
//   - Dict_airport 시트 생성/업데이트
//   - monitoring_list_draft → monitoring_list 운영 이관
//   - onOpen 메뉴
//
// 제거된 기능:
//   - route_manager 시트 관련 전체 (setupRouteManager, importFromMonitoringList 등)
//   - 시트 사이드바 카드 선택 UI
//   - 지역 정렬/색상 함수
// ============================================================


// ── UI 헬퍼 ──────────────────────────────────────────────────
// 편집기 직접 실행(▶)과 시트 메뉴 실행 양쪽 대응
function ui_() {
  return SpreadsheetApp.getUi();
}
function alert_(msg) {
  try { ui_().alert(msg); } catch(e) { Logger.log('[ALERT] ' + msg); }
}
function confirm_(title, body) {
  try {
    const res = ui_().alert(title, body, ui_().ButtonSet.YES_NO);
    return res === ui_().Button.YES;
  } catch(e) {
    Logger.log('[CONFIRM] ' + title);
    return false;
  }
}


// ── 메뉴 ─────────────────────────────────────────────────────
function onOpen() {
  ui_()
    .createMenu('🛫 모니터링 관리')
    .addItem('🌏 Dict_airport 시트 생성/업데이트',           'setupDictAirport')
    .addSeparator()
    .addItem('✅ monitoring_list_draft → 운영 이관',          'promoteToProduction')
    .addToUi();
}


// ── Dict_airport 초기 데이터 ─────────────────────────────────
const AIRPORT_SEED = [
  ['ICN','인천',          '대한민국',   '한국',          '한국'],
  ['GMP','서울(김포)',    '대한민국',   '한국',          '한국'],
  ['CJU','제주',          '대한민국',   '한국',          '한국'],
  ['PUS','부산',          '대한민국',   '한국',          '한국'],
  ['FUK','후쿠오카',      '일본',       '아시아',        '일본'],
  ['NRT','도쿄(나리타)',  '일본',       '아시아',        '일본'],
  ['HND','도쿄(하네다)',  '일본',       '아시아',        '일본'],
  ['KIX','오사카',        '일본',       '아시아',        '일본'],
  ['OKA','오키나와',      '일본',       '아시아',        '일본'],
  ['NGO','나고야',        '일본',       '아시아',        '일본'],
  ['CTS','삿포로',        '일본',       '아시아',        '일본'],
  ['SDJ','센다이',        '일본',       '아시아',        '일본'],
  ['BKK','방콕(수완나품)','태국',       '아시아',        '동남아'],
  ['DMK','방콕(돈므앙)',  '태국',       '아시아',        '동남아'],
  ['HKT','푸껫',          '태국',       '아시아',        '동남아'],
  ['CNX','치앙마이',      '태국',       '아시아',        '동남아'],
  ['SGN','호치민',        '베트남',     '아시아',        '동남아'],
  ['HAN','하노이',        '베트남',     '아시아',        '동남아'],
  ['HPH','하이퐁',        '베트남',     '아시아',        '동남아'],
  ['DAD','다낭',          '베트남',     '아시아',        '동남아'],
  ['CXR','나트랑',        '베트남',     '아시아',        '동남아'],
  ['PQC','푸꾸옥',        '베트남',     '아시아',        '동남아'],
  ['DPS','발리',          '인도네시아', '아시아',        '동남아'],
  ['CGK','자카르타',      '인도네시아', '아시아',        '동남아'],
  ['KUL','쿠알라룸푸르',  '말레이시아', '아시아',        '동남아'],
  ['BKI','코타키나발루',  '말레이시아', '아시아',        '동남아'],
  ['SIN','싱가포르',      '싱가포르',   '아시아',        '동남아'],
  ['MNL','마닐라',        '필리핀',     '아시아',        '동남아'],
  ['CRK','클라크',        '필리핀',     '아시아',        '동남아'],
  ['CEB','세부',          '필리핀',     '아시아',        '동남아'],
  ['RGN','양곤',          '미얀마',     '아시아',        '동남아'],
  ['PNH','프놈펜',        '캄보디아',   '아시아',        '동남아'],
  ['REP','씨엠립',        '캄보디아',   '아시아',        '동남아'],
  ['PVG','상하이(푸둥)',  '중국',       '아시아',        '중화권'],
  ['SHA','상하이(훙차오)','중국',       '아시아',        '중화권'],
  ['CAN','광저우',        '중국',       '아시아',        '중화권'],
  ['CGO','정저우',        '중국',       '아시아',        '중화권'],
  ['TAO','칭다오',        '중국',       '아시아',        '중화권'],
  ['PEK','베이징',        '중국',       '아시아',        '중화권'],
  ['CTU','청두',          '중국',       '아시아',        '중화권'],
  ['WUH','우한',          '중국',       '아시아',        '중화권'],
  ['HGH','항저우',        '중국',       '아시아',        '중화권'],
  ['TSN','톈진',          '중국',       '아시아',        '중화권'],
  ['TPE','타이베이',      '대만',       '아시아',        '중화권'],
  ['KHH','가오슝',        '대만',       '아시아',        '중화권'],
  ['HKG','홍콩',          '홍콩',       '아시아',        '중화권'],
  ['UBN','울란바토르',    '몽골',       '아시아',        '동북아'],
  ['ULN','울란바토르(구)','몽골',       '아시아',        '동북아'],
  ['GUM','괌',            '미국령 괌',  '태평양',        '태평양'],
  ['SPN','사이판',        '미국령',     '태평양',        '태평양'],
  ['HNL','호놀룰루',      '미국(하와이)','태평양',       '태평양'],
  ['SYD','시드니',        '호주',       '대양주',        '대양주'],
  ['MEL','멜버른',        '호주',       '대양주',        '대양주'],
  ['BNE','브리즈번',      '호주',       '대양주',        '대양주'],
  ['PER','퍼스',          '호주',       '대양주',        '대양주'],
  ['AKL','오클랜드',      '뉴질랜드',   '대양주',        '대양주'],
  ['LAX','로스앤젤레스',  '미국',       '미주',          '미주'],
  ['JFK','뉴욕(JFK)',     '미국',       '미주',          '미주'],
  ['SFO','샌프란시스코',  '미국',       '미주',          '미주'],
  ['ORD','시카고',        '미국',       '미주',          '미주'],
  ['SEA','시애틀',        '미국',       '미주',          '미주'],
  ['YVR','밴쿠버',        '캐나다',     '미주',          '미주'],
  ['YYZ','토론토',        '캐나다',     '미주',          '미주'],
  ['LHR','런던(히드로)',  '영국',       '유럽',          '유럽'],
  ['LGW','런던(개트윅)',  '영국',       '유럽',          '유럽'],
  ['LIS','리스본',        '포르투갈',   '유럽',          '유럽'],
  ['CDG','파리',          '프랑스',     '유럽',          '유럽'],
  ['FRA','프랑크푸르트',  '독일',       '유럽',          '유럽'],
  ['MUC','뮌헨',          '독일',       '유럽',          '유럽'],
  ['AMS','암스테르담',    '네덜란드',   '유럽',          '유럽'],
  ['FCO','로마',          '이탈리아',   '유럽',          '유럽'],
  ['MAD','마드리드',      '스페인',     '유럽',          '유럽'],
  ['BCN','바르셀로나',    '스페인',     '유럽',          '유럽'],
  ['VIE','빈',            '오스트리아', '유럽',          '유럽'],
  ['ZRH','취리히',        '스위스',     '유럽',          '유럽'],
  ['CPH','코펜하겐',      '덴마크',     '유럽',          '유럽'],
  ['ARN','스톡홀름',      '스웨덴',     '유럽',          '유럽'],
  ['HEL','헬싱키',        '핀란드',     '유럽',          '유럽'],
  ['WAW','바르샤바',      '폴란드',     '유럽',          '유럽'],
  ['PRG','프라하',        '체코',       '유럽',          '유럽'],
  ['IST','이스탄불',      '튀르키예',   '중동/아프리카', '중동/아프리카'],
  ['AUH','아부다비',      'UAE',        '중동/아프리카', '중동/아프리카'],
  ['DXB','두바이',        'UAE',        '중동/아프리카', '중동/아프리카'],
  ['DOH','도하',          '카타르',     '중동/아프리카', '중동/아프리카'],
  ['ADD','아디스아바바',  '에티오피아', '중동/아프리카', '중동/아프리카'],
  ['NBO','나이로비',      '케냐',       '중동/아프리카', '중동/아프리카'],
  ['JED','제다',          '사우디아라비아','중동/아프리카','중동/아프리카'],
  ['CAI','카이로',        '이집트',     '중동/아프리카', '중동/아프리카'],
];


// ── Dict_airport 시트 생성/업데이트 ─────────────────────────
function setupDictAirport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh   = ss.getSheetByName('Dict_airport');

  if (sh) {
    const ok = confirm_(
      'Dict_airport 시트가 이미 존재합니다.',
      '기존 데이터를 유지하고 누락된 공항만 추가할까요?\n(아니오: 전체 초기화)'
    );
    if (ok) {
      const existing = new Set(
        sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().map(String)
      );
      const toAdd = AIRPORT_SEED.filter(r => !existing.has(r[0]));
      if (!toAdd.length) { alert_('추가할 공항이 없습니다. 이미 최신 상태입니다.'); return; }
      sh.getRange(sh.getLastRow() + 1, 1, toAdd.length, 5).setValues(toAdd);
      alert_(toAdd.length + '개 공항이 추가되었습니다.');
      return;
    }
    sh.clearContents();
    sh.clearFormats();
  } else {
    sh = ss.insertSheet('Dict_airport');
  }

  sh.getRange(1, 1, 1, 5).setValues([['airport_code','city','country','continent','region']]);
  const hdr = sh.getRange(1, 1, 1, 5);
  hdr.setBackground('#1a73e8').setFontColor('#ffffff').setFontWeight('bold');
  sh.setFrozenRows(1);
  [100, 140, 110, 110, 110].forEach((w, i) => sh.setColumnWidth(i + 1, w));

  const REGIONS = ['한국','일본','동남아','중화권','동북아','태평양','대양주','미주','유럽','중동/아프리카','기타'];
  sh.getRange(2, 5, 200, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(REGIONS, true).setAllowInvalid(false).build()
  );

  sh.getRange(2, 1, AIRPORT_SEED.length, 5).setValues(AIRPORT_SEED);
  applyAirportColors_(sh);
  alert_('Dict_airport 시트 생성 완료! 총 ' + AIRPORT_SEED.length + '개 공항 등록.');
}

function applyAirportColors_(sh) {
  const COLORS = {
    '한국':'#E3F2FD','일본':'#E8F5E9','동남아':'#FFF8E1','중화권':'#FCE4EC',
    '동북아':'#F3E5F5','태평양':'#E0F7FA','대양주':'#E8EAF6',
    '미주':'#E3F2FD','유럽':'#FBE9E7','중동/아프리카':'#EFEBE9','기타':'#F5F5F5',
  };
  const last = sh.getLastRow();
  if (last < 2) return;
  sh.getRange(2, 1, last - 1, 5).getValues().forEach((row, i) => {
    sh.getRange(i + 2, 1, 1, 5).setBackground(COLORS[row[4]] || '#ffffff');
  });
}


// ── monitoring_list_draft → monitoring_list 운영 이관 ────────
function promoteToProduction() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const draftSh = ss.getSheetByName('monitoring_list_draft');
  const mlSh    = ss.getSheetByName('monitoring_list');

  if (!draftSh) { alert_('monitoring_list_draft 시트가 없습니다.'); return; }
  if (!mlSh)    { alert_('monitoring_list 시트가 없습니다.'); return; }

  if (!confirm_(
    '⚠️ 운영 이관 확인',
    'monitoring_list_draft 내용을\nmonitoring_list(실제 수집 시스템)에 반영합니다.\n\nQA가 완료된 상태인지 확인 후 진행하세요.\n\n계속하시겠습니까?'
  )) return;

  const draftData = draftSh.getDataRange().getValues();
  const mlHdr     = mlSh.getRange(1, 1, 1, 34).getValues();

  mlSh.clearContents();
  mlSh.getRange(1, 1, 1, 34).setValues(mlHdr);

  if (draftData.length > 1) {
    const dataRows = draftData.slice(1);
    mlSh.getRange(2, 1, dataRows.length, 34).setValues(dataRows);
    [8, 9, 20, 27].forEach(c =>
      mlSh.getRange(2, c, dataRows.length).setNumberFormat('yyyymmdd')
    );
  }

  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  alert_(
    '운영 이관 완료! (' + now + ')\n\n' +
    'monitoring_list_draft → monitoring_list\n' +
    '반영 행 수: ' + (draftData.length - 1) + '행'
  );
}