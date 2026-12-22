// 아일라 가능가 계산. 브라우저와 Node(테스트)에서 같이 씀.
(function (root) {
  function trimmean(xs, p) {
    const a = xs.slice().sort((x, y) => x - y);
    const k = Math.floor(Math.floor(a.length * p) / 2); // Excel·Sheets TRIMMEAN과 같은 규칙
    const b = a.slice(k, a.length - k);
    return b.length ? b.reduce((s, x) => s + x, 0) / b.length : 0;
  }
  const mean = xs => xs.length ? xs.reduce((s, x) => s + x, 0) / xs.length : 0;
  function median(xs) {
    if (!xs.length) return 0;
    const a = xs.slice().sort((x, y) => x - y), m = Math.floor(a.length / 2);
    return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2;
  }
  function haversine(a, b) {
    const R = 6371000, r = Math.PI / 180;
    const dLat = (b.lat - a.lat) * r, dLng = (b.lng - a.lng) * r;
    const h = Math.sin(dLat / 2) ** 2 + Math.cos(a.lat * r) * Math.cos(b.lat * r) * Math.sin(dLng / 2) ** 2;
    return 2 * R * Math.asin(Math.sqrt(h));
  }
  function addMonths(d, n) { const x = new Date(d); x.setMonth(x.getMonth() + n); return x; }

  // deals: [{type,name,addr,date,m2,dep,rent,lat,lng}], inp: 조회 입력, A: assumptions.json
  function compute(deals, inp, A) {
    const unitPy = Math.round(inp.m2 / A.pyeong * 10) / 10;
    const cutoff = addMonths(new Date(inp.baseDate), -inp.months);
    const origin = (inp.lat != null && inp.lng != null) ? { lat: inp.lat, lng: inp.lng } : null;
    const rows = deals.map(d => {
      const py = Math.round(d.m2 / A.pyeong * 10) / 10;
      const conv = d.rent + d.dep * A.conversionRate / 12;
      const dist = (origin && d.lat != null) ? haversine(origin, d) : null;
      const mode = inp.areaMode || '반경';
      const inArea = inp.areaKeys ? inp.areaKeys.includes(d.gu + ' ' + d.dong)
        : mode === '동' ? (inp.dongs || []).includes(d.dong) && (!inp.gu || d.gu === inp.gu || (inp.gus || []).includes(d.gu))
        : mode === '구' ? [inp.gu].concat(inp.gus || []).includes(d.gu)
        : (dist == null ? !origin : dist <= inp.radius);   // 반경: 좌표 없는 데이터는 좌표 입력이 없을 때만 포함
      const inBase = inArea &&
        (!d.date || new Date(d.date) >= cutoff) &&
        (inp.type === '전체' || d.type === inp.type) &&
        (!inp.contract || inp.contract === '전체' || d.contract === inp.contract) &&
        (!inp.kinds || inp.kinds === '오피스텔+원룸형' || !d.kind || d.kind === '오피스텔');
      const inBand = inBase && d.m2 >= inp.m2 * (1 - inp.band) && d.m2 <= inp.m2 * (1 + inp.band);
      return Object.assign({}, d, { py, conv, nocPy: conv / py, nocM2: conv / d.m2, dist, inBase, inBand });
    });
    const all = rows.filter(r => r.inBase).map(r => r.nocPy);
    const band = rows.filter(r => r.inBand).map(r => r.nocPy);
    const w = inp.regionWeight * inp.siteAdj;
    function col(nocs, base, fixP, mgP) {
      const market = base * unitPy * w, fix = market * (1 + fixP), mg = market * (1 + mgP);
      return { n: nocs.length, mean: mean(nocs), median: median(nocs), base, market,
        fix, fixMonth: fix * inp.units, fixYearEok: fix * inp.units * 12 / 10000, fixNoc: unitPy ? fix / unitPy : 0,
        mg, mgMonth: mg * inp.units, fixP, mgP };
    }
    const bandCol = col(band, trimmean(band, 2 * A.trim), A.band.fixPremium, A.band.mgPremium);
    const allCol = col(all, mean(all), A.all.fixPremium, A.all.mgPremium);
    const survey = complexSurvey(rows.filter(r => r.inBase), (A.complex || {}).minDeals || 5, (A.complex || {}).band ?? 0.2);
    const cxNocs = rows.filter(r => r.inBase && survey.adoptedKeys.has(complexKey(r))).map(r => r.nocPy);
    const cxCol = col(cxNocs, mean(cxNocs), A.all.fixPremium, A.all.mgPremium);
    const sel = inp.basis === '면적대' ? bandCol : inp.basis === '단지' ? cxCol : allCol;
    const scenarios = A.targetScenarios.map(p => ({ p, rent: allCol.market * (1 + p), month: allCol.market * (1 + p) * inp.units }));
    const sens = A.saleMarkups.map(x => {
      const price = sel.mg * (1 + x), rev = price * inp.units * (1 - A.vacancy);
      const landlord = sel.mgMonth + A.rs * Math.max(0, rev - sel.mgMonth);
      return { x, price, rev, landlord, gpMgRs: rev - landlord, gpFixed: rev - sel.fixMonth };
    });
    const tgt = A.targetMarkup ?? 0.3, tPrice = sel.mg * (1 + tgt), tRev = tPrice * inp.units * (1 - A.vacancy);
    const owner = rev => sel.mgMonth + A.rs * Math.max(0, rev - sel.mgMonth);
    const achieve = [0.6, 0.7, 0.8, 0.9, 1.0, 1.1, 1.2, 1.3].map(p => ({ p, rev: tRev * p, perUnit: inp.units ? tRev * p / inp.units / (1 - A.vacancy) : 0, owner: owner(tRev * p), fixed: sel.fixMonth }));
    const crossRev = A.rs > 0 ? sel.mgMonth + (sel.fixMonth - sel.mgMonth) / A.rs : null;
    const target = { markup: tgt, price: tPrice, rev: tRev, owner: owner(tRev), cross: tRev && crossRev != null ? crossRev / tRev : null,
      solo: sel.market * (1 - A.vacancy) };
    return { unitPy, rows, band: bandCol, all: allCol, cx: cxCol, survey, sel, scenarios, sens, achieve, target,
      vsBand: { fix: bandCol.market ? allCol.fix / bandCol.market - 1 : 0, mg: bandCol.market ? allCol.mg / bandCol.market - 1 : 0 },
      lowSample: band.length < A.minSample };
  }
  const complexKey = d => d.gu + '|' + (d.road || d.name);
  // 단지별 시세 조사: 거래 minDeals건 이상 단지의 평당 중위값 ±band 안을 채택, 위는 신축·프리미엄, 아래는 구축·저가로 제외
  function complexSurvey(rows, minDeals, band) {
    const m = new Map();
    rows.forEach(r => { const k = complexKey(r); if (!m.has(k)) m.set(k, []); m.get(k).push(r); });
    const list = [...m.entries()].map(([key, rs]) => {
      const names = new Map(); rs.forEach(r => names.set(r.name, (names.get(r.name) || 0) + 1));
      const name = [...names.entries()].sort((a, b) => b[1] - a[1])[0][0];
      return { key, name, gu: rs[0].gu, dong: rs[0].dong, road: rs[0].road || '', n: rs.length,
        m2: mean(rs.map(r => r.m2)), conv: mean(rs.map(r => r.conv)), nocPy: mean(rs.map(r => r.nocPy)) };
    });
    const big = list.filter(c => c.n >= minDeals), M = median(big.map(c => c.nocPy));
    list.forEach(c => { c.cls = c.n < minDeals ? '소규모' : c.nocPy > M * (1 + band) ? '프리미엄' : c.nocPy < M * (1 - band) ? '저가' : '채택'; });
    list.sort((a, b) => (a.cls === '채택' ? 0 : 1) - (b.cls === '채택' ? 0 : 1) || b.nocPy - a.nocPy);
    const grp = cls => { const cs = list.filter(c => cls.includes(c.cls)), n = cs.reduce((t, c) => t + c.n, 0);
      return { count: cs.length, n, nocPy: n ? cs.reduce((t, c) => t + c.nocPy * c.n, 0) / n : 0,
        lo: cs.length ? Math.min(...cs.map(c => c.nocPy)) : 0, hi: cs.length ? Math.max(...cs.map(c => c.nocPy)) : 0 }; };
    return { list, median: M, minDeals, band, adopted: grp(['채택']), premium: grp(['프리미엄']), low: grp(['저가', '소규모']), lowOnly: grp(['저가']), small: grp(['소규모']),
      adoptedKeys: new Set(list.filter(c => c.cls === '채택').map(c => c.key)) };
  }
  // 주소 문자열 -> 구·동 찾기 (거래 데이터의 지번 주소·도로명·단지명으로 찾음, 외부 서비스 없음)
  // 띄어쓰기 없이 넣은 주소 정리: '봉은사로314' -> '봉은사로 314', '강남구삼성동123' -> '강남구 삼성동 123'
  function normalizeAddress(q, guList) {
    let s = String(q || '').replace(/서울특별시|서울시/g, ' 서울 ').replace(/^서울(?=[가-힣])/, '서울 ');
    (guList || []).forEach(g => { s = s.split(g).join(' ' + g + ' '); });
    s = s.replace(/(로|길)(\d+(?:-\d+)?)(?![\d가-힣])/g, '$1 $2')
         .replace(/(동|가|리)(\d+(?:-\d+)?)(?![\d가-힣])/g, '$1 $2')
         .replace(/(\d+(?:-\d+)?)(?=[가-힣])(?!(?:길|가|번길|동|층|호))/g, '$1 ');
    return s.replace(/\s+/g, ' ').trim();
  }
  function resolveAddress(q, deals, guList) {
    q = normalizeAddress(q, guList);
    const raw = String(q || '').replace(/서울특별시|서울시|서울/g, ' ').replace(/[(),]/g, ' ').trim();
    const toks = raw.split(/\s+/).filter(Boolean);
    let gu = null;
    for (const t of toks) { const g = guList.find(x => x === t || x === t + '구'); if (g) gu = g; }
    const pool = gu ? deals.filter(d => d.gu === gu) : deals;
    const key = d => d.gu + ' ' + d.dong;
    const tally = arr => { const m = new Map(); arr.forEach(d => m.set(key(d), (m.get(key(d)) || 0) + 1)); return [...m.entries()].sort((a, b) => b[1] - a[1]); };
    const pick = (arr, how) => { const t = tally(arr); return t.length ? { key: t[0][0], how } : null; };
    const dongs = [...new Set(pool.map(d => d.dong))];
    const byLen = dongs.slice().sort((a, b) => b.length - a.length);
    for (let i = 0; i < toks.length; i++) { const dn = byLen.find(x => toks[i].startsWith(x) && toks[i].length > x.length && /^[가-힣]/.test(toks[i].slice(x.length))); if (dn) toks.splice(i, 1, dn, toks[i].slice(dn.length)); }
    for (let i = 0; i < toks.length; i++) {
      let t = toks[i];
      const alt = t.replace(/^(.+?)(\d+가)$/, (m, a, b) => a.endsWith('동') ? m : a + '동' + b);
      const exact = dongs.find(x => x === t || x === alt);
      if (exact) {
        const jib = toks[i + 1] && /^\d+(-\d+)?$/.test(toks[i + 1]) ? toks[i + 1] : null;
        const hit = jib ? pool.filter(d => d.dong === exact && d.addr.endsWith(' ' + jib)) : [];
        return pick(hit.length ? hit : pool.filter(d => d.dong === exact), hit.length ? '지번' : '동 이름');
      }
      const stem = dongs.filter(x => x.replace(/\d+가$|\d+동$/, '') === t || x.replace(/\d+가$|\d+동$/, '') === t + '동');
      if (stem.length) return pick(pool.filter(d => stem.includes(d.dong)), '동 이름');
    }
    const ri = toks.findIndex(t => /(로|길)$/.test(t));
    if (ri >= 0) {
      const road = toks[ri], num = toks[ri + 1] && /^\d+(-\d+)?$/.test(toks[ri + 1]) ? toks[ri + 1] : null;
      const rd = d => (d.road || '').split(' ')[0];
      const full = num ? pool.filter(d => d.road === road + ' ' + num) : [];
      if (full.length) return pick(full, '도로명 주소');
      const same = pool.filter(d => rd(d) === road);
      if (same.length && num) {
        const bn = d => parseInt(((d.road || '').split(' ')[1] || '0'), 10), want = parseInt(num, 10);
        const best = Math.min(...same.map(d => Math.abs(bn(d) - want)));
        return pick(same.filter(d => Math.abs(bn(d) - want) === best), '가까운 건물번호');
      }
      if (same.length) return pick(same, '도로명');
      const base = road.replace(/\d+[가-힣]?(번)?길$/, ''), n = parseInt((road.match(/(\d+)[가-힣]?(번)?길$/) || [])[1] || '0', 10);
      const cand = pool.filter(d => rd(d).startsWith(base) && rd(d).length > 0);
      if (cand.length) {
        const dist = d => { const m = rd(d).match(/(\d+)[가-힣]?(번)?길$/); return Math.abs((m ? parseInt(m[1], 10) : 0) - n); };
        const best = Math.min(...cand.map(dist));
        return pick(cand.filter(d => dist(d) === best), '가까운 도로명');
      }
    }
    const nm = toks.join(' ');
    if (nm.length >= 2) { const byName = pool.filter(d => d.name && d.name.replace(/\s/g, '').includes(nm.replace(/\s/g, ''))); if (byName.length) return pick(byName, '단지명'); }
    return null;
  }
  // 기준 동에서 시작해 같은 이름 계열 동, 같은 도로를 쓰는 동 순으로 표본이 minN 이상 될 때까지 넓힘
  function suggestArea(primaryKey, deals, minN, kindFilter) {
    const [gu, dong] = primaryKey.split(' ');
    const ok = d => !kindFilter || kindFilter(d);
    const count = k => deals.filter(d => ok(d) && d.gu + ' ' + d.dong === k).length;
    const keys = [primaryKey];
    const total = () => keys.reduce((s, k) => s + count(k), 0);
    const stem = dong.replace(/\d+가$|\d+동$/, '');
    const sib = [...new Set(deals.filter(d => d.gu === gu && d.dong !== dong && d.dong.replace(/\d+가$|\d+동$/, '') === stem).map(d => d.gu + ' ' + d.dong))];
    sib.forEach(k => { if (total() < minN && !keys.includes(k)) keys.push(k); });
    if (total() < minN) {
      const rb = d => (d.road || '').split(' ')[0].replace(/\d+[가-힣]?(번)?길$/, '');
      const roads = new Set(deals.filter(d => d.gu + ' ' + d.dong === primaryKey).map(rb).filter(Boolean));
      const m = new Map();
      deals.filter(d => ok(d) && roads.has(rb(d))).forEach(d => { const k = d.gu + ' ' + d.dong; if (!keys.includes(k)) m.set(k, (m.get(k) || 0) + 1); });
      [...m.entries()].sort((a, b) => b[1] - a[1]).forEach(([k]) => { if (total() < minN) keys.push(k); });
    }
    return keys;
  }
  const api = { compute, trimmean, haversine, normalizeAddress, resolveAddress, suggestArea, complexSurvey, complexKey };
  if (typeof module !== 'undefined') module.exports = api; else root.AylaCalc = api;
})(this);
