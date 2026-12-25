"""
외부 데이터(KOSIS·ECOS·법정동코드) 정제 스크립트

하는 일
  1) CP949 → UTF-8로 바꾸고, 월 컬럼을 'YYYY-MM' 형식으로 통일
  2) 옛 행정구역(양주군·여주군 등, 값이 전부 0)과 합계 행(서울특별시·경기도·소계·동부/읍부/면부) 제거
  3) 모든 지역에 법정동 기준 시군구 코드(sgg_code, 5자리)를 붙임
     - 구 단위 행: 실거래 데이터의 sggCd/_lawd와 그대로 결합 (예: 41111 수원 장안구)
     - 시 단위 행: 시 코드 (예: 41110 수원시) → 구 단위 거래는 sgg_code 앞 4자리 + '0'으로 결합
  4) '-'(자료 없음)는 빈칸(NaN)으로 둠
  5) ECOS 금리는 월별 한 줄(ym, 기준금리, 주담대, 전세대출) 형태로 정리

사용법: 아래 RAW 경로를 실제 파일 이름으로 바꾸고 실행 → OUT 폴더에 정제 파일 생성
"""

import os
import re

import pandas as pd

RAW = {
    "bjd_seoul": "raw/법정동코드_서울.xlsx",
    "bjd_gyeonggi": "raw/법정동코드_경기.xlsx",
    "jeonse_index": "raw/아파트전세가격지수.csv",
    "unsold": "raw/미분양.csv",
    "migration": "raw/인구이동_순이동.csv",
    "single_hh": "raw/1인가구.csv",
    "ecos_base": "raw/ecos_기준금리.csv",
    "ecos_loan": "raw/ecos_대출금리.csv",
}
OUT = "external"

OLD_COUNTIES = {"양주군", "여주군", "화성군", "파주군", "광주군", "포천군", "이천군", "용인군", "안성군", "김포군"}
TOTAL_ROWS = {"서울특별시", "경기도", "소계", "동부", "읍부", "면부"}
SIDO = {"서울": "서울특별시", "서울특별시": "서울특별시", "경기": "경기도", "경기도": "경기도"}


def sgg_table():
    """법정동코드표에서 시군구 단위(5자리) 코드표를 만든다."""
    b = pd.concat([pd.read_excel(RAW[k], dtype=str) for k in ("bjd_seoul", "bjd_gyeonggi")])
    b.columns = ["bjd_code", "bjd_name"]
    b["bjd_name"] = b["bjd_name"].str.strip()
    s = b[(b.bjd_code.str[5:] == "00000") & (b.bjd_code.str[2:5] != "000")].copy()
    parts = s.bjd_name.str.split()
    s["sido"] = parts.str[0]
    s["sgg_name"] = parts.str[-1]                       # 마지막 단어 (구 또는 시)
    s["city"] = parts.apply(lambda p: p[1] if len(p) == 3 else "")  # 구가 속한 시
    s["sgg_code"] = s.bjd_code.str[:5]
    s["level"] = s.apply(lambda r: "구(시 소속)" if r.city else ("시" if r.sgg_name.endswith("시") and r.sido == "경기도" else "시군구"), axis=1)
    return b, s[["sgg_code", "sido", "city", "sgg_name", "level"]].reset_index(drop=True)


def ym(col):
    m = re.match(r"(\d{4})[./](\d{2})", str(col))
    return f"{m.group(1)}-{m.group(2)}" if m else col


def attach_code(df, sgg, sido_col="sido", name_col="sgg_name"):
    key = sgg.drop_duplicates(["sido", "sgg_name"])[["sido", "sgg_name", "sgg_code"]]
    out = df.merge(key, left_on=[sido_col, name_col], right_on=["sido", "sgg_name"], how="left")
    miss = out[out.sgg_code.isna()][name_col].unique()
    if len(miss):
        print("  ⚠ 코드 못 찾은 지역:", list(miss))
    cols = ["sgg_code", "sido", "sgg_name"] + [c for c in df.columns if c not in (sido_col, name_col)]
    return out[cols]


def sido_from_order(names):
    """시도 컬럼이 없는 KOSIS 표: '경기도' 행 이후는 경기, 그 전은 서울."""
    sido, cur = [], "서울특별시"
    for n in names:
        if n == "경기도":
            cur = "경기도"
        sido.append(cur)
    return sido


def clean_rows(df, name_col="sgg_name"):
    df[name_col] = df[name_col].str.strip()
    return df[~df[name_col].isin(OLD_COUNTIES | TOTAL_ROWS)].copy()


def main():
    os.makedirs(OUT, exist_ok=True)
    bjd, sgg = sgg_table()
    bjd.to_csv(f"{OUT}/code_bjd_seoul_gyeonggi.csv", index=False, encoding="utf-8-sig")
    sgg.to_csv(f"{OUT}/code_sgg_seoul_gyeonggi.csv", index=False, encoding="utf-8-sig")
    print(f"code_sgg: {len(sgg)}개 시군구")

    # 전세가격지수 (시도, 시군구 2열 + 월)
    d = pd.read_csv(RAW["jeonse_index"], encoding="cp949", header=[0, 1])
    d.columns = ["sido", "sgg_name"] + [ym(c[1]) for c in d.columns[2:]]
    d["sido"] = d.sido.str.strip().map(SIDO)
    d = clean_rows(d).replace("-", pd.NA)
    d = attach_code(d, sgg)
    d.to_csv(f"{OUT}/kosis_jeonse_price_index_monthly.csv", index=False, encoding="utf-8-sig")
    print(f"전세가격지수: {d.shape}")

    # 미분양 (구분=서울/경기, 시군구)
    d = pd.read_csv(RAW["unsold"], encoding="cp949")
    d.columns = ["sido", "sgg_name"] + [ym(c) for c in d.columns[2:]]
    d["sido"] = d.sido.str.strip().map(SIDO)
    d = attach_code(clean_rows(d), sgg)
    d.to_csv(f"{OUT}/kosis_unsold_housing_monthly.csv", index=False, encoding="utf-8-sig")
    print(f"미분양: {d.shape}")

    # 인구 순이동 (시군구 1열 + 월, 머리글 2줄)
    d = pd.read_csv(RAW["migration"], encoding="cp949", header=[0, 1])
    d.columns = ["sgg_name"] + [ym(c[0]) for c in d.columns[1:]]
    d["sgg_name"] = d.sgg_name.str.strip()
    d.insert(0, "sido", sido_from_order(d.sgg_name))
    d = attach_code(clean_rows(d), sgg)
    d.to_csv(f"{OUT}/kosis_net_migration_monthly.csv", index=False, encoding="utf-8-sig")
    print(f"인구순이동: {d.shape}")

    # 1인가구 (시군구, 연령 + 연도)
    d = pd.read_csv(RAW["single_hh"], encoding="cp949", header=[0, 1])
    d.columns = ["sgg_name", "age"] + [str(c[0]) for c in d.columns[2:]]
    d["sgg_name"] = d.sgg_name.str.strip()
    d.insert(0, "sido", sido_from_order(d.sgg_name))
    d = clean_rows(d).replace("-", pd.NA)
    d = attach_code(d, sgg)
    d.to_csv(f"{OUT}/kosis_single_person_households_yearly.csv", index=False, encoding="utf-8-sig")
    print(f"1인가구: {d.shape}")

    # ECOS 금리 → 월별 한 줄
    rows = []
    for k in ("ecos_base", "ecos_loan"):
        e = pd.read_csv(RAW[k])
        e["계정항목"] = e["계정항목"].str.strip()
        rows.append(e.drop(columns=["통계표", "단위", "변환"]).set_index("계정항목").T)
    r = pd.concat(rows, axis=1).rename(columns={"한국은행 기준금리": "base_rate",
                                               "주택담보대출": "mortgage_rate",
                                               "전세자금대출": "jeonse_loan_rate"})
    r.index = [ym(i) for i in r.index]
    r = r.astype(float).rename_axis("ym").reset_index()
    r.to_csv(f"{OUT}/ecos_interest_rates_monthly.csv", index=False, encoding="utf-8-sig")
    print(f"금리: {r.shape}")


if __name__ == "__main__":
    main()
