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
      const inArea = mode === '동' ? (inp.dongs || []).includes(d.dong) && (!inp.gu || d.gu === inp.gu || (inp.gus || []).includes(d.gu))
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
    const sel = inp.basis === '면적대' ? bandCol : allCol;
    const scenarios = A.targetScenarios.map(p => ({ p, rent: allCol.market * (1 + p), month: allCol.market * (1 + p) * inp.units }));
    const sens = A.saleMarkups.map(x => {
      const price = sel.mg * (1 + x), rev = price * inp.units * (1 - A.vacancy);
      const landlord = sel.mgMonth + A.rs * Math.max(0, rev - sel.mgMonth);
      return { x, price, rev, landlord, gpMgRs: rev - landlord, gpFixed: rev - sel.fixMonth };
    });
    return { unitPy, rows, band: bandCol, all: allCol, sel, scenarios, sens,
      vsBand: { fix: bandCol.market ? allCol.fix / bandCol.market - 1 : 0, mg: bandCol.market ? allCol.mg / bandCol.market - 1 : 0 },
      lowSample: band.length < A.minSample };
  }
  const api = { compute, trimmean, haversine };
  if (typeof module !== 'undefined') module.exports = api; else root.AylaCalc = api;
})(this);
