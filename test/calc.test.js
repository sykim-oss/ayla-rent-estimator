// node test/calc.test.js : 페이지 계산이 시트(LibreOffice 재계산)와 같은 숫자를 내는지 확인
const { compute } = require('../web/calc.js');
const A = require('../web/assumptions.json');
const data = require('../web/data/deals.json');
const inp = { m2: 15, units: 150, radius: 500, months: 12, baseDate: '2026-12-22', band: 0.30, type: '전체', basis: '전체',
  regionWeight: 1, siteAdj: 1, lat: null, lng: null, areaMode: '동', gu: '성동구', gus: [], dongs: ['성수동1가', '성수동2가', '송정동'],
  contract: '전체', kinds: '오피스텔' };
const r = compute(data.deals, inp, A);
// 시트 v2 (2026-12-22 CSV, 성수동1가·2가·송정동 오피스텔) 값
const expect = { 'band.n': 8, 'all.n': 19, 'band.base': 16.0733, 'all.base': 13.6948, 'band.fix': 86.7957, 'all.fix': 117.0909, 'band.mg': 72.3297, 'all.mg': 98.6029 };
let bad = 0;
for (const [k, v] of Object.entries(expect)) {
  const [a, b] = k.split('.'); const got = r[a][b];
  const ok = Math.abs(got - v) < 0.001 * Math.max(1, Math.abs(v)); bad += !ok;
  console.log(k, got.toFixed(4), v, ok ? 'OK' : 'FAIL');
}
// 페이지 흐름: 주소만 넣었을 때 (예시 버튼과 같은 입력)
const { resolveAddress, suggestArea } = require('../web/calc.js');
const GU = [...new Set(data.deals.map(d => d.gu))];
const res = resolveAddress('성동구 성수동2가 아차산로5길 26', data.deals, GU);
const areaKeys = suggestArea(res.key, data.deals, 15, d => d.kind === '오피스텔');
const r2 = compute(data.deals, Object.assign({}, inp, { areaKeys }), A);
const ok2 = res.key === '성동구 성수동2가' && Math.abs(r2.all.fix - 117.0909) < 0.01 && r2.all.n === 19; bad += !ok2;
console.log('주소 흐름', res, areaKeys, r2.all.n, r2.all.fix.toFixed(2), ok2 ? 'OK' : 'FAIL');
// 띄어쓰기 없는 주소
const { normalizeAddress } = require('../web/calc.js');
for (const [q, want] of [['봉은사로314', '봉은사로 314'], ['성동구성수동2가아차산로5길26', '성동구 성수동2가아차산로5길 26'], ['하왕십리동946-16', '하왕십리동 946-16']]) {
  const got = normalizeAddress(q, GU), ok = got === want; bad += !ok; console.log('주소 정리', q, '->', got, ok ? 'OK' : 'FAIL');
}
const r3 = resolveAddress('성동구성수동2가아차산로5길26', data.deals, GU); bad += !(r3 && r3.key === '성동구 성수동2가'); console.log('붙여 쓴 주소', r3);
const r4 = resolveAddress('봉은사로314', data.deals, GU); bad += !(r4 && r4.key.startsWith('강남구')); console.log('봉은사로314', r4);
process.exit(bad ? 1 : 0);
