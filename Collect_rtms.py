"""
국토교통부 아파트 매매·전월세 실거래가 수집 스크립트 (공공데이터포털 Open API)

사용법
  1) 공공데이터포털에서 세 API 활용신청 (자동승인)
     - 국토교통부_아파트 매매 실거래가 자료
     - 국토교통부_아파트 매매 실거래가 상세 자료
     - 국토교통부_아파트 전월세 실거래가 자료
  2) 마이페이지에서 '일반 인증키(Decoding)'를 복사해 환경변수 DATA_GO_KR_KEY로 설정
     (키 하나로 세 API 모두 사용)
     - Windows PowerShell: $env:DATA_GO_KR_KEY="발급받은 키"
     - macOS/Linux:        export DATA_GO_KR_KEY="발급받은 키"
  3) pip install requests pandas
  4) python Collect_rtms.py
     → rtms_rent.csv, rtms_trade_detail.csv 생성 (매매 기본까지 받으려면: python Collect_rtms.py trade)
     합치기만 다시 하려면: python Collect_rtms.py merge
     하나만 받으려면: python Collect_rtms.py rent

참고
  - 개발계정 트래픽은 API별 하루 10,000건이다. 시군구 x 개월 수가 크면 날을 나눠 돌린다.
  - 이미 받은 (시군구, 연월)은 건너뛰므로 중간에 끊겨도 다시 실행하면 이어서 받는다.
  - 응답 항목명(예: deposit, monthlyRent, contractType, preDeposit)은
    포털의 기술문서(.hwp)에서 확인한다. 이 스크립트는 응답 항목을 전부 그대로 저장한다.
"""

import os
import time
import xml.etree.ElementTree as ET

import pandas as pd
import requests

SERVICE_KEY = os.environ.get("DATA_GO_KR_KEY", "")  # 인증키는 코드에 적지 않고 환경변수로 읽는다

ENDPOINTS = {
    # 아파트 매매 실거래가 자료(기본)
    "trade": "https://apis.data.go.kr/1613000/RTMSDataSvcAptTrade/getRTMSDataSvcAptTrade",
    # 아파트 매매 실거래가 상세 자료
    "trade_detail": "https://apis.data.go.kr/1613000/RTMSDataSvcAptTradeDev/getRTMSDataSvcAptTradeDev",
    # 아파트 전월세 실거래가 자료
    "rent": "https://apis.data.go.kr/1613000/RTMSDataSvcAptRent/getRTMSDataSvcAptRent",
}

# 법정동 코드 앞 5자리(시군구). 서울 전역 + 경기 전역.
# 구가 있는 시(수원·성남·안양·안산·고양·용인 등)는 구 단위 코드로 넣어야 한다.
# 부천·화성은 구가 새로 생겨 코드가 바뀌었을 수 있어 옛 코드와 새 코드를 모두 넣었다.
# 데이터가 없는 코드는 0건으로 끝나므로 넣어 둬도 문제없다.
# 확인: 행정표준코드관리시스템(code.go.kr) > 법정동코드 조회
LAWD_CODES = {
    # ── 서울 25개 구
    "11110": "서울 종로구", "11140": "서울 중구", "11170": "서울 용산구",
    "11200": "서울 성동구", "11215": "서울 광진구", "11230": "서울 동대문구",
    "11260": "서울 중랑구", "11290": "서울 성북구", "11305": "서울 강북구",
    "11320": "서울 도봉구", "11350": "서울 노원구", "11380": "서울 은평구",
    "11410": "서울 서대문구", "11440": "서울 마포구", "11470": "서울 양천구",
    "11500": "서울 강서구", "11530": "서울 구로구", "11545": "서울 금천구",
    "11560": "서울 영등포구", "11590": "서울 동작구", "11620": "서울 관악구",
    "11650": "서울 서초구", "11680": "서울 강남구", "11710": "서울 송파구",
    "11740": "서울 강동구",
    # ── 경기
    "41111": "수원 장안구", "41113": "수원 권선구", "41115": "수원 팔달구", "41117": "수원 영통구",
    "41131": "성남 수정구", "41133": "성남 중원구", "41135": "성남 분당구",
    "41150": "의정부시",
    "41171": "안양 만안구", "41173": "안양 동안구",
    "41190": "부천시(옛 코드)", "41192": "부천 원미구", "41194": "부천 소사구", "41196": "부천 오정구",
    "41210": "광명시", "41220": "평택시", "41250": "동두천시",
    "41271": "안산 상록구", "41273": "안산 단원구",
    "41281": "고양 덕양구", "41285": "고양 일산동구", "41287": "고양 일산서구",
    "41290": "과천시", "41310": "구리시", "41360": "남양주시", "41370": "오산시",
    "41390": "시흥시", "41410": "군포시", "41430": "의왕시", "41450": "하남시",
    "41461": "용인 처인구", "41463": "용인 기흥구", "41465": "용인 수지구",
    "41480": "파주시", "41500": "이천시", "41550": "안성시", "41570": "김포시",
    "41590": "화성시(옛 코드)",
    "41591": "화성 만세구", "41593": "화성 효행구", "41595": "화성 병점구", "41597": "화성 동탄구",
    "41610": "광주시", "41630": "양주시", "41650": "포천시", "41670": "여주시",
    "41800": "연천군", "41820": "가평군", "41830": "양평군",
}

START_YM, END_YM = "202201", "202606"  # 계약년월 범위 (2022년은 계약 직전 추세 변수용)
ROWS = 1000


def month_range(start, end):
    y, m = int(start[:4]), int(start[4:])
    while f"{y}{m:02d}" <= end:
        yield f"{y}{m:02d}"
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)


def fetch(kind, lawd_cd, ym):
    rows, page = [], 1
    while True:
        params = {"serviceKey": SERVICE_KEY, "LAWD_CD": lawd_cd,
                  "DEAL_YMD": ym, "pageNo": page, "numOfRows": ROWS}
        for attempt in range(5):
            try:
                r = requests.get(ENDPOINTS[kind], params=params, timeout=30)
                root = ET.fromstring(r.content)
                break
            except Exception as e:  # 네트워크 오류·잘못된 응답 → 재시도
                print(f"  재시도 {attempt + 1}/5: {type(e).__name__}")
                time.sleep(5 * (attempt + 1))
        else:
            raise RuntimeError(f"{kind} {lawd_cd} {ym} 수집 실패")

        code = root.findtext(".//resultCode")
        if code not in ("00", "000"):
            # 결과코드가 없으면 서버가 보낸 원문 앞부분을 보여줘 원인을 확인한다
            msg = (root.findtext(".//resultMsg")
                   or root.findtext(".//returnAuthMsg")
                   or r.text[:300])
            if code == "22" or "LIMITED" in str(msg):
                raise SystemExit("\n오늘 호출 한도(10,000건)를 다 썼습니다. 내일 같은 명령으로 다시 실행하면 이어서 받습니다.")
            raise RuntimeError(f"API 오류 (HTTP {r.status_code}, 코드 {code}): {msg}")

        for item in root.iter("item"):
            rows.append({c.tag: (c.text or "").strip() for c in item})

        total = int(root.findtext(".//totalCount") or 0)
        if page * ROWS >= total:
            return rows
        page += 1


def collect(kind):
    # (시군구, 연월)마다 조각 파일로 저장 → 끊겨도 이어받기 가능, 마지막에 하나로 합침
    folder = f"raw_{kind}"
    os.makedirs(folder, exist_ok=True)

    for lawd, name in LAWD_CODES.items():
        for ym in month_range(START_YM, END_YM):
            part = os.path.join(folder, f"{lawd}_{ym}.csv")
            if os.path.exists(part):
                continue
            rows = fetch(kind, lawd, ym)
            df = pd.DataFrame(rows)
            df["_lawd"], df["_ym"] = lawd, ym
            df.to_csv(part, index=False, encoding="utf-8-sig")  # 0건이어도 파일을 남김
            print(f"{kind} {name} {ym}: {len(rows)}건")
            time.sleep(0.2)

    merge_parts(kind)


def merge_parts(kind):
    """조각 파일을 하나로 합친다. 메모리를 아끼려고 한 조각씩 이어 붙인다.
    LAWD_CODES에 있는 지역만 합치므로, 목록에서 뺀 지역의 옛 조각은 자동으로 제외된다."""
    folder = f"raw_{kind}"
    files = [f for f in sorted(os.listdir(folder))
             if f.endswith(".csv") and f.split("_")[0] in LAWD_CODES]
    cols = []
    for f in files:  # 1차: 전체 컬럼 목록 수집
        for c in pd.read_csv(os.path.join(folder, f), nrows=0).columns:
            if c not in cols:
                cols.append(c)
    out, total = f"rtms_{kind}.csv", 0
    if os.path.exists(out):
        os.remove(out)
    for i, f in enumerate(files):  # 2차: 같은 컬럼 순서로 이어 붙이기
        df = pd.read_csv(os.path.join(folder, f), dtype=str).reindex(columns=cols)
        df.to_csv(out, mode="a", index=False, header=(i == 0), encoding="utf-8-sig" if i == 0 else "utf-8")
        total += len(df)
    print(f"→ {out} 저장 ({total:,}행, 지역 {len({f.split('_')[0] for f in files})}곳)")


if __name__ == "__main__":
    import sys

    # 인자가 없으면 3개 모두, 있으면 지정한 것만 수집
    #   python Collect_rtms.py              → rent, trade_detail
    #   python Collect_rtms.py rent         → 전월세만
    kinds = sys.argv[1:] or ["rent", "trade_detail"]  # 매매 기본(trade)은 상세와 같아서 기본값에서 제외
    if kinds == ["merge"]:
        for k in ENDPOINTS:
            if os.path.isdir(f"raw_{k}"):
                merge_parts(k)
        sys.exit()
    if not SERVICE_KEY:
        sys.exit("환경변수 DATA_GO_KR_KEY에 공공데이터포털 인증키를 설정하세요.")
    for kind in kinds:
        if kind not in ENDPOINTS:
            sys.exit(f"알 수 없는 종류: {kind} (가능: {', '.join(ENDPOINTS)})")
        print(f"\n===== {kind} 수집 시작 =====")
        collect(kind)
