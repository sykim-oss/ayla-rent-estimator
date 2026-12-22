/**
 * 아일라 가능가 조회 시트용 Apps Script
 * 시트에서 확장 프로그램 > Apps Script를 열고 이 파일 내용을 붙여넣은 뒤 저장하세요.
 * "아일라 > 거리 계산"은 키 없이 실거래 탭의 거래에 물건까지 거리를 채웁니다.
 * "아일라 > API 키 설정" 후 "아일라 > 실거래 불러오기"를 쓰면 국토부 API에서 최신 거래를 받습니다.
 * 키는 실행한 사람의 사용자 속성에만 저장되어 시트를 함께 보는 사람에게 보이지 않습니다.
 */
const SHEET_Q = '조회', SHEET_D = '실거래', SHEET_G = '지역가중치', SHEET_C = '좌표캐시';
const API = 'https://apis.data.go.kr/1613000/RTMSDataSvcOffiRent/getRTMSDataSvcOffiRent';
const MAX_ROWS = 15000;         // 실거래 탭에 수식이 깔린 행 수
const SKIP_RENEWAL = false;     // true면 API로 불러올 때 갱신계약 제외

function onOpen() {
  SpreadsheetApp.getUi().createMenu('아일라')
    .addItem('거리 계산', 'addDistances')
    .addItem('실거래 불러오기 (API 키 필요)', 'loadDeals')
    .addItem('API 키 설정', 'setKeys')
    .addToUi();
}

function setKeys() {
  const ui = SpreadsheetApp.getUi(), p = PropertiesService.getUserProperties();
  let r = ui.prompt('공공데이터포털 일반 인증키 (Decoding 키)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() === ui.Button.OK && r.getResponseText().trim()) p.setProperty('DATA_GO_KR_KEY', r.getResponseText().trim());
  r = ui.prompt('카카오 REST API 키 (선택). 비워 두면 구글 지오코더를 씁니다.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() === ui.Button.OK && r.getResponseText().trim()) p.setProperty('KAKAO_REST_KEY', r.getResponseText().trim());
  ui.alert('저장했어요.');
}

function loadDeals() {
  const ss = SpreadsheetApp.getActive(), q = ss.getSheetByName(SHEET_Q), d = ss.getSheetByName(SHEET_D);
  const key = PropertiesService.getUserProperties().getProperty('DATA_GO_KR_KEY');
  if (!key) throw new Error('아일라 > API 키 설정을 먼저 해 주세요.');
  const addr = String(q.getRange('C6').getValue()).trim();
  const gu = String(q.getRange('C7').getValue()).trim();
  const extra = String(q.getRange('C11').getValue() || '').split(',').map(s => s.trim()).filter(Boolean);
  const radius = Number(q.getRange('C14').getValue()) || 500;
  const months = Number(q.getRange('C15').getValue()) || 12;
  const base = new Date(q.getRange('C16').getValue());
  const codes = guCodes_(ss, [gu].concat(extra));
  const origin = geocode_(addr);
  if (!origin) throw new Error('물건 주소를 좌표로 바꾸지 못했어요: ' + addr);

  const cache = loadCache_(ss), out = [];
  let fetched = 0, noCoord = 0;
  codes.forEach(c => {
    for (let i = 0; i < months; i++) {
      const ymd = Utilities.formatDate(new Date(base.getFullYear(), base.getMonth() - i, 1), 'Asia/Seoul', 'yyyyMM');
      fetchMonth_(key, c.code, ymd).forEach(o => {
        const r = parse_(o); if (!r) return;
        fetched++;
        if (SKIP_RENEWAL && r.renewal) return;
        const full = ('서울특별시 ' + (r.sgg || c.name) + ' ' + r.umd + ' ' + r.jibun).trim();
        let ll = cache.map[full];
        if (ll === undefined) { ll = geocode_(full); cache.map[full] = ll; cache.added.push([full, ll ? ll.lat : '', ll ? ll.lng : '']); Utilities.sleep(80); }
        if (!ll) { noCoord++; return; }
        const dist = haversine_(origin, ll);
        if (dist <= radius) out.push([r.rent > 0 ? '월세' : '전세', r.name, full, r.date, r.m2, r.dep, r.rent, Math.round(dist),
          '오피스텔', r.renewal ? '갱신' : '신규', r.sgg || c.name, r.umd]);
      });
    }
  });
  saveCache_(ss, cache);
  const rows = out.slice(0, MAX_ROWS);
  d.getRange(2, 1, MAX_ROWS, 12).clearContent();
  if (rows.length) d.getRange(2, 1, rows.length, 12).setValues(rows);
  const msg = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' 국토부 API, ' + codes.map(c => c.name).join('·') +
    ' ' + months + '개월, 받은 거래 ' + fetched + '건 중 반경 ' + radius + 'm 안 ' + out.length + '건' +
    (out.length > MAX_ROWS ? ' (앞 ' + MAX_ROWS + '건만 반영)' : '') + (noCoord ? ', 좌표 못 찾은 거래 ' + noCoord + '건' : '');
  q.getRange('C54').setValue(msg);
  SpreadsheetApp.getActive().toast(msg, '실거래 불러오기', 8);
}

/** 실거래 탭 거래 중 조회 구·인접 구 안의 거래에 물건까지 거리(m)를 채움. 키 필요 없음 (구글 지오코더). */
function addDistances() {
  const ss = SpreadsheetApp.getActive(), q = ss.getSheetByName(SHEET_Q), d = ss.getSheetByName(SHEET_D);
  const addr = String(q.getRange('C6').getValue()).trim();
  const gus = [String(q.getRange('C7').getValue()).trim()].concat(String(q.getRange('C11').getValue() || '').split(',').map(s => s.trim()).filter(Boolean));
  const origin = geocode_(addr);
  if (!origin) throw new Error('물건 주소를 좌표로 바꾸지 못했어요: ' + addr);
  const last = Math.min(d.getLastRow(), MAX_ROWS + 1);
  const vals = d.getRange(2, 1, last - 1, 12).getValues();   // A:L
  const cache = loadCache_(ss), dist = [];
  let done = 0, miss = 0;
  vals.forEach(v => {
    const addrRow = String(v[2] || ''), gu = String(v[10] || '');
    if (!addrRow || gus.indexOf(gu) < 0 || addrRow.indexOf('*') >= 0) { dist.push(['']); return; }   // 번지가 가려진 거래는 건너뜀
    let ll = cache.map[addrRow];
    if (ll === undefined) { ll = geocode_(addrRow); cache.map[addrRow] = ll; cache.added.push([addrRow, ll ? ll.lat : '', ll ? ll.lng : '']); Utilities.sleep(80); }
    if (!ll) { miss++; dist.push(['']); return; }
    done++; dist.push([Math.round(haversine_(origin, ll))]);
  });
  saveCache_(ss, cache);
  d.getRange(2, 8, dist.length, 1).setValues(dist);
  const msg = '거리 계산: ' + gus.join('·') + ' 거래 ' + done + '건' + (miss ? ', 좌표 못 찾음 ' + miss + '건' : '') + '. 비교 지역 방식을 "반경"으로 바꾸면 반영돼요.';
  SpreadsheetApp.getActive().toast(msg, '아일라', 8);
}

function guCodes_(ss, names) {
  const v = ss.getSheetByName(SHEET_G).getDataRange().getValues();
  const map = {}; v.slice(1).forEach(r => { if (r[0]) map[String(r[0]).trim()] = String(r[1]); });
  const seen = {}, out = [];
  names.forEach(n => { if (map[n] && !seen[n]) { seen[n] = 1; out.push({ name: n, code: map[n] }); } });
  if (!out.length) throw new Error('구 이름을 지역가중치 탭에서 찾지 못했어요.');
  return out;
}

function fetchMonth_(key, code, ymd) {
  const k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key);
  const all = []; let page = 1;
  while (true) {
    const url = API + '?serviceKey=' + k + '&LAWD_CD=' + code + '&DEAL_YMD=' + ymd + '&pageNo=' + page + '&numOfRows=1000';
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const txt = res.getContentText();
    if (res.getResponseCode() !== 200) throw new Error('국토부 API 오류 ' + res.getResponseCode() + ': ' + txt.slice(0, 200));
    let root;
    try { root = XmlService.parse(txt).getRootElement(); } catch (e) { throw new Error('국토부 API 응답을 읽지 못했어요: ' + txt.slice(0, 200)); }
    const header = root.getChild('header'), rc = header ? header.getChildText('resultCode') : '';
    if (rc && rc !== '00' && rc !== '000') throw new Error('국토부 API 응답: ' + header.getChildText('resultMsg'));
    const body = root.getChild('body'); if (!body) break;
    const items = body.getChild('items'), list = items ? items.getChildren('item') : [];
    list.forEach(e => { const o = {}; e.getChildren().forEach(ch => { o[ch.getName()] = ch.getText().trim(); }); all.push(o); });
    const total = Number(body.getChildText('totalCount') || 0);
    if (page * 1000 >= total) break;
    page++;
  }
  return all;
}

function pick_(o, names) { for (const n of names) if (o[n] !== undefined && o[n] !== '') return o[n]; return ''; }
function num_(s) { return Number(String(s).replace(/,/g, '')) || 0; }
function parse_(o) {
  const m2 = num_(pick_(o, ['excluUseAr', '전용면적'])); if (!m2) return null;
  const y = pick_(o, ['dealYear', '년']), mo = pick_(o, ['dealMonth', '월']), dd = pick_(o, ['dealDay', '일']);
  return {
    name: pick_(o, ['offiNm', '단지명', '단지']), sgg: pick_(o, ['sggNm', '시군구']), umd: pick_(o, ['umdNm', '법정동']), jibun: pick_(o, ['jibun', '지번']),
    m2: m2, dep: num_(pick_(o, ['deposit', '보증금액', '보증금'])), rent: num_(pick_(o, ['monthlyRent', '월세금액', '월세'])),
    date: new Date(Number(y), Number(mo) - 1, Number(dd) || 1), renewal: /갱신/.test(pick_(o, ['contractType', '계약구분']))
  };
}

function geocode_(addr) {
  const kk = PropertiesService.getUserProperties().getProperty('KAKAO_REST_KEY');
  if (kk) {
    const r = UrlFetchApp.fetch('https://dapi.kakao.com/v2/local/search/address.json?query=' + encodeURIComponent(addr),
      { headers: { Authorization: 'KakaoAK ' + kk }, muteHttpExceptions: true });
    if (r.getResponseCode() === 200) {
      const j = JSON.parse(r.getContentText());
      if (j.documents && j.documents.length) return { lat: Number(j.documents[0].y), lng: Number(j.documents[0].x) };
    }
    return null;
  }
  const g = Maps.newGeocoder().setRegion('kr').setLanguage('ko').geocode(addr);
  if (g.status === 'OK' && g.results.length) { const l = g.results[0].geometry.location; return { lat: l.lat, lng: l.lng }; }
  return null;
}

function haversine_(a, b) {
  const R = 6371000, r = Math.PI / 180, dLat = (b.lat - a.lat) * r, dLng = (b.lng - a.lng) * r;
  const h = Math.sin(dLat / 2) ** 2 + Math.cos(a.lat * r) * Math.cos(b.lat * r) * Math.sin(dLng / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(h));
}

function loadCache_(ss) {
  let sh = ss.getSheetByName(SHEET_C);
  if (!sh) { sh = ss.insertSheet(SHEET_C); sh.appendRow(['주소', '위도', '경도']); }
  const map = {};
  sh.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) map[r[0]] = (r[1] === '' ? null : { lat: Number(r[1]), lng: Number(r[2]) }); });
  return { sheet: sh, map: map, added: [] };
}
function saveCache_(ss, c) {
  if (c.added.length) c.sheet.getRange(c.sheet.getLastRow() + 1, 1, c.added.length, 3).setValues(c.added);
}
