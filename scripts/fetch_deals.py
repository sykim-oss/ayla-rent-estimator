"""국토부 오피스텔 전월세 실거래를 받아 좌표를 붙여 web/data/deals.json으로 저장.

환경변수
  DATA_GO_KR_KEY  공공데이터포털 일반 인증키 (Decoding 키)
  KAKAO_REST_KEY  카카오 REST API 키 (주소 -> 좌표)
사용 예
  python scripts/fetch_deals.py --gu 11200,11215 --months 12
"""
import argparse, datetime as dt, json, os, sys, time, urllib.parse, urllib.request
import xml.etree.ElementTree as ET

API = "https://apis.data.go.kr/1613000/RTMSDataSvcOffiRent/getRTMSDataSvcOffiRent"
GU = {"11110": "종로구", "11140": "중구", "11170": "용산구", "11200": "성동구", "11215": "광진구", "11230": "동대문구",
      "11260": "중랑구", "11290": "성북구", "11305": "강북구", "11320": "도봉구", "11350": "노원구", "11380": "은평구",
      "11410": "서대문구", "11440": "마포구", "11470": "양천구", "11500": "강서구", "11530": "구로구", "11545": "금천구",
      "11560": "영등포구", "11590": "동작구", "11620": "관악구", "11650": "서초구", "11680": "강남구", "11710": "송파구", "11740": "강동구"}
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "web", "data", "deals.json")
CACHE = os.path.join(ROOT, "web", "data", "geocache.json")


def pick(o, *names):
    for n in names:
        if o.get(n):
            return o[n]
    return ""


def num(s):
    try:
        return float(str(s).replace(",", "").strip() or 0)
    except ValueError:
        return 0.0


def fetch_month(key, code, ymd):
    out, page = [], 1
    k = key if "%" in key else urllib.parse.quote(key, safe="")
    while True:
        url = f"{API}?serviceKey={k}&LAWD_CD={code}&DEAL_YMD={ymd}&pageNo={page}&numOfRows=1000"
        with urllib.request.urlopen(url, timeout=30) as r:
            root = ET.fromstring(r.read())
        rc = root.findtext("header/resultCode") or ""
        if rc not in ("", "00", "000"):
            raise RuntimeError(f"API {code} {ymd}: {root.findtext('header/resultMsg')}")
        items = root.findall("body/items/item")
        out += [{c.tag: (c.text or "").strip() for c in it} for it in items]
        total = int(root.findtext("body/totalCount") or 0)
        if page * 1000 >= total:
            return out
        page += 1


def geocode(addr, kakao_key, cache):
    if addr in cache:
        return cache[addr]
    req = urllib.request.Request("https://dapi.kakao.com/v2/local/search/address.json?query=" + urllib.parse.quote(addr),
                                 headers={"Authorization": "KakaoAK " + kakao_key})
    ll = None
    try:
        with urllib.request.urlopen(req, timeout=15) as r:
            docs = json.load(r).get("documents") or []
        if docs:
            ll = [float(docs[0]["y"]), float(docs[0]["x"])]
    except Exception as e:  # 실패한 주소는 캐시에 None으로 남겨 다시 묻지 않음
        print("geocode fail", addr, e, file=sys.stderr)
    cache[addr] = ll
    time.sleep(0.05)
    return ll


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--gu", required=True, help="법정동 코드 5자리, 쉼표로 구분")
    ap.add_argument("--months", type=int, default=12)
    ap.add_argument("--skip-renewal", action="store_true", help="갱신계약 제외")
    a = ap.parse_args()
    key, kakao = os.environ["DATA_GO_KR_KEY"], os.environ["KAKAO_REST_KEY"]
    cache = json.load(open(CACHE, encoding="utf-8")) if os.path.exists(CACHE) else {}
    today = dt.date.today().replace(day=1)
    deals = []
    for code in a.gu.split(","):
        code = code.strip()
        for i in range(a.months):
            y, m = divmod(today.year * 12 + today.month - 1 - i, 12)
            ymd = f"{y}{m + 1:02d}"
            for o in fetch_month(key, code, ymd):
                m2 = num(pick(o, "excluUseAr", "전용면적"))
                if not m2:
                    continue
                if a.skip_renewal and "갱신" in pick(o, "contractType", "계약구분"):
                    continue
                sgg = pick(o, "sggNm", "시군구") or GU.get(code, "")
                addr = f"서울특별시 {sgg} {pick(o, 'umdNm', '법정동')} {pick(o, 'jibun', '지번')}".strip()
                ll = geocode(addr, kakao, cache)
                rent = num(pick(o, "monthlyRent", "월세금액", "월세"))
                yy, mm, dd = pick(o, "dealYear", "년"), pick(o, "dealMonth", "월"), pick(o, "dealDay", "일") or "1"
                deals.append({"type": "월세" if rent > 0 else "전세", "name": pick(o, "offiNm", "단지명", "단지"), "addr": addr,
                              "date": f"{int(yy):04d}-{int(mm):02d}-{int(dd):02d}", "m2": m2,
                              "dep": num(pick(o, "deposit", "보증금액", "보증금")), "rent": rent,
                              "lat": ll[0] if ll else None, "lng": ll[1] if ll else None, "gu": sgg})
            print(code, ymd, len(deals))
    json.dump(cache, open(CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    meta = {"source": "국토교통부 오피스텔 전월세 실거래가 (공공데이터포털)", "updated": dt.date.today().isoformat(),
            "gu": a.gu, "months": a.months, "deals": deals}
    json.dump(meta, open(OUT, "w", encoding="utf-8"), ensure_ascii=False)
    print("saved", len(deals))


if __name__ == "__main__":
    main()
