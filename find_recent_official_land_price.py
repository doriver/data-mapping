# 좌표까지 붙은 실거래 xlsx(coordinate)에서 '매칭연도'가 25/24/23인 행의 공시지가를
# 개별공시지가 CSV(26 -> 25 -> 24년)로 다시 찾아 최신 공시지가로 덮어쓰는 스크립트.
# (실거래 '시군구' + '확정번지' <-> 공시지가 '법정동명' + '지번' + '특수지구분명'(산 여부), 법정동명은 공백 정규화 후 비교)
# 앞 연도에서 매칭 안 된 행만 다음(과거) 연도로 재매칭하고, 찾은 연도는 '최신 공시지가 년도' 컬럼에 적는다.
# 지번주소로 못 찾은 행은 법정동 변경 이력을 거꾸로 따라가 과거 법정동명으로 한 번 더 찾는다.
import gc
import glob
import os
import re
import sys

import numpy as np
import pandas as pd

if sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

# (입력 폴더, 출력 폴더) 목록. 토지/단독다가구/일반건물 실거래의 좌표 결과(coordinate)를 읽어 각자의 official_land_price 폴더에 저장한다.
# 지역마다 공시지가 CSV는 연도별로 한 번만 읽고 세 데이터셋의 같은 지역 xlsx를 모두 처리한다. (CSV 읽기가 가장 오래 걸리므로)
DATASETS = [
    (
        r"D:\dev\data\processed\traded_land_processed\coordinate",
        r"D:\dev\data\processed\traded_land_processed\official_land_price",
    ),
    (
        r"D:\dev\data\processed\traded_house_processed\coordinate",
        r"D:\dev\data\processed\traded_house_processed\official_land_price",
    ),
    (
        r"D:\dev\data\processed\traded_general_building_processed\coordinate",
        r"D:\dev\data\processed\traded_general_building_processed\official_land_price",
    ),
]
# (연도, 경로) 목록. 리스트 순서가 곧 매칭 우선순위다. (최신 연도부터)
# 지역마다 한 번에 1개 연도 csv만 메모리에 올리고, 그 연도 매칭이 끝나면 해제한 뒤 다음 연도로 넘어간다.
BASIS_DIRS = [
    ("26", r"D:\dev\data\basis\official_land_price\26"),
    ("25", r"D:\dev\data\basis\official_land_price\25"),
    ("24", r"D:\dev\data\basis\official_land_price\24"),
]
# 재매칭 대상 매칭연도. 매칭연도보다 늦은 연도의 공시지가로만 매칭한다.
# (25 -> 26년만, 24 -> 26/25년, 23 -> 26/25/24년)
TARGET_MATCH_YEARS = {"25", "24", "23"}
# 파일명이 이 이름들 중 하나로 시작하면 해당 지역으로 판별한다. (find_traded_land.py와 같은 목록)
# 실거래는 전남/광주가 "전남광주통합특별시" 1개 파일이고, 공시지가는 "전라남도"/"광주광역시"로 나뉘어 있다.
REGION_NAMES = [
    "서울특별시", "부산광역시", "대구광역시", "인천광역시", "광주광역시", "대전광역시", "울산광역시", "세종특별자치시",
    "경기도", "강원특별자치도", "충청북도", "충청남도", "전북특별자치도", "전라남도", "전남광주통합특별시",
    "경상북도", "경상남도", "제주특별자치도",
]
# 실거래 지역 1개에 공시지가 csv 여러 개를 짝지어야 하는 예외 지역.
# 여기 없는 지역은 실거래 지역명과 같은 이름의 csv 1개와 짝짓는다.
DEAL_REGION_TO_CSV_REGIONS = {
    "전남광주통합특별시": ["전라남도", "광주광역시"],
}
# 법정동명 비교 시 맨 앞 '시도' 단어를 떼고 비교하는 실거래 지역. (find_traded_land.py와 같은 이유)
# 시도 명칭이 바뀐 지역이라 연도별 공시지가의 시도명이 실거래와 다를 수 있다.
SIDO_STRIP_REGIONS = {"전남광주통합특별시", "전북특별자치도", "강원특별자치도"}
# 법정동 변경 이력. 실거래는 최신 법정동명, 공시지가는 해당 연도 시점 법정동명을 쓰므로
# 지번주소로 못 찾으면 이 이력을 거꾸로 따라가 과거 법정동명으로 다시 조회한다.
BJD_CHANGE_DIR = r"D:\dev\data\basis\bjd_change"
BJD_CHANGE_PATTERN = "tbl_bjd_code_mapping_history_*.csv"
BJD_CHANGE_ENCODING = "utf-8-sig"
CSV_ENCODING = "cp949"
CSV_CHUNK_SIZE = 200_000
CSV_USECOLS = ["법정동명", "특수지구분명", "지번", "기준연도", "기준월", "공시지가"]
# 특수지구분명이 이 값이면 산 필지로 본다. 그 외 값(일반 등)은 일반 필지로 본다.
CSV_SAN_VALUE = "산"
DEAL_DONG_COLUMN = "시군구"
DEAL_JIBUN_COLUMN = "확정번지"
DEAL_MATCH_YEAR_COLUMN = "매칭연도"
DEAL_PRICE_COLUMN = "공시지가"
NEW_YEAR_COLUMN = "최신 공시지가 년도"
HEADER_ROW = 5  # add_coordinate_nationwide.py가 만든 "_좌표" xlsx의 실제 표 헤더 행(0-index)
DATA_START_ROW = 5  # 0-index. 상단 요약 행 + 빈 줄을 남기고 그 아래부터 표 작성


"""파일명이 REGION_NAMES 중 하나로 시작하면 그 지역명을 반환한다."""
def _match_region(filename: str):
    for region in REGION_NAMES:
        if filename.startswith(region):
            return region
    return None


"""법정동명을 비교용으로 정규화한다. 앞뒤 공백을 제거하고 연속 공백(탭/전각 공백 포함)을 한 칸으로 줄인다.

    공시지가 법정동명은 "세종특별자치시  연서면 쌍전리"처럼 공백이 2칸인 경우가 있다.
    문자열이 아니면(NaN 등) 그대로 반환한다.
"""
def _normalize_dong_name(name):
    if not isinstance(name, str):
        return name
    return re.sub(r"\s+", " ", name.strip())


"""법정동명을 비교 키로 만든다. 정규화한 뒤, strip_sido면 맨 앞 '시도' 단어를 뗀다.

    SIDO_STRIP_REGIONS 지역에서만 strip_sido=True로 쓴다.
    예: "전남광주통합특별시 광산구 도산동" -> "광산구 도산동", "광주광역시 광산구 도산동" -> "광산구 도산동"
    문자열이 아니면(NaN 등) 그대로 반환한다.
"""
def _dong_compare_key(name, strip_sido: bool):
    name = _normalize_dong_name(name)
    if not strip_sido or not isinstance(name, str):
        return name
    parts = name.split(" ", 1)
    return parts[1] if len(parts) == 2 else name


"""법정동 변경 이력 csv를 읽어 {최신 법정동명: 과거 법정동명} 역방향 dict를 만든다. (find_traded_land.py와 같은 처리)

    이름은 "시도 시군구 읍면동 [리]"를 공백으로 이은 전체 이름이다.
    읍면동이 없는 시도/시군구 단위 행은 실거래 시군구와 비교할 수 없으므로 제외한다.
    같은 최신 법정동에 서로 다른 과거 이름이 2개 이상 있으면 경고를 출력하고 처음 것만 쓴다.
"""
def _load_bjd_reverse_map() -> dict:
    paths = sorted(glob.glob(os.path.join(BJD_CHANGE_DIR, BJD_CHANGE_PATTERN)))
    if not paths:
        print(f"경고: 법정동 변경 이력 파일이 없어 과거 법정동 회귀 조회를 하지 않음 ({BJD_CHANGE_DIR})")
        return {}
    path = paths[-1]  # 파일명 끝의 생성시각 기준 최신 파일
    history = pd.read_csv(path, encoding=BJD_CHANGE_ENCODING, dtype=str)
    history = history[history["prev_emd_nm"].notna() & history["next_emd_nm"].notna()]

    def full_name(row, side):
        parts = [row[f"{side}_{level}_nm"] for level in ("sido", "sgg", "emd", "ri")]
        return _normalize_dong_name(" ".join(p.strip() for p in parts if isinstance(p, str) and p.strip()))

    reverse_map = {}
    for _, row in history.iterrows():
        prev_name, next_name = full_name(row, "prev"), full_name(row, "next")
        if prev_name == next_name:
            continue
        if next_name in reverse_map and reverse_map[next_name] != prev_name:
            print(f"경고: '{next_name}'의 과거 법정동이 2개 이상 ({reverse_map[next_name]}, {prev_name}) - 처음 것만 사용")
            continue
        reverse_map[next_name] = prev_name
    print(f"법정동 변경 이력 로드: {os.path.basename(path)} (읍면동 단위 {len(reverse_map)}건)")
    return reverse_map


"""DATASETS 입력 폴더들의 xlsx와 BASIS_DIRS(연도별)의 csv를 파일명 접두어(지역명) 기준으로 짝짓는다.

    데이터셋이 달라도 같은 지역이면 한 묶음으로 모아 csv를 연도별로 한 번만 읽게 하고, xlsx마다 자기 데이터셋의 출력 폴더를 함께 기억해 둔다.
    엑셀이 파일을 열어 둘 때 생기는 잠금 파일(~$로 시작)은 읽을 수 없으므로 건너뛴다.
    DEAL_REGION_TO_CSV_REGIONS에 있는 지역(전남광주통합특별시)은 연도마다 csv 여러 개를 모두 짝짓는다.
    어떤 연도에 그 지역 csv가 (하나라도) 없으면 그 연도만 건너뛰고, 쓸 수 있는 연도가 하나도 없으면 지역을 건너뛴다.
    반환: {지역명: ([(xlsx 경로, 출력 폴더), ...], [(연도, [csv 경로, ...]), ...])}  (연도는 BASIS_DIRS 우선순위 순서)
"""
def discover_region_files():
    xlsx_by_region = {}
    for raw_dir, output_dir in DATASETS:
        for path in sorted(glob.glob(os.path.join(raw_dir, "*.xlsx"))):
            if os.path.basename(path).startswith("~$"):
                continue
            region = _match_region(os.path.basename(path))
            if region is None:
                print(f"건너뜀: 지역명을 알 수 없는 실거래가 파일 - {path}")
                continue
            xlsx_by_region.setdefault(region, []).append((path, output_dir))

    # {연도: {csv 지역명: csv 경로}}
    csv_by_year = {}
    for year, basis_dir in BASIS_DIRS:
        csv_by_region = {}
        for path in glob.glob(os.path.join(basis_dir, "*.csv")):
            region = _match_region(os.path.basename(path))
            if region is None:
                print(f"건너뜀: 지역명을 알 수 없는 공시지가 파일 - {path}")
                continue
            if region in csv_by_region:
                raise ValueError(f"{year}년 '{region}' 지역의 공시지가 파일이 2개 이상 발견됨: {csv_by_region[region]}, {path}")
            csv_by_region[region] = path
        csv_by_year[year] = csv_by_region

    region_files = {}
    for region, xlsx_items in xlsx_by_region.items():
        csv_regions = DEAL_REGION_TO_CSV_REGIONS.get(region, [region])
        csv_list = []
        for year, _ in BASIS_DIRS:
            csv_by_region = csv_by_year[year]
            csv_paths = [csv_by_region[r] for r in csv_regions if r in csv_by_region]
            # 묶어야 하는 csv 중 하나라도 없으면 그 연도 모집단이 불완전하므로 그 연도는 쓰지 않는다.
            if len(csv_paths) != len(csv_regions):
                print(f"경고: '{region}' 지역은 {year}년 공시지가 csv 짝이 없어 {year}년 매칭은 건너뜀 (csv={csv_paths}, 필요 csv 지역={csv_regions})")
                continue
            csv_list.append((year, csv_paths))
        if not csv_list:
            print(f"건너뜀: '{region}' 지역은 어느 연도에도 공시지가 csv 짝이 없음 (필요 csv 지역={csv_regions})")
            continue
        region_files[region] = (xlsx_items, csv_list)
    return region_files


"""지번주소 비교 키를 만든다: "비교용 법정동명|지번|산/일반"."""
def _address_key(dong: str, jibun: str, is_san: bool) -> str:
    return f"{dong}|{jibun}|{'산' if is_san else '일반'}"


"""실거래 한 건의 법정동 비교 키 + 확정번지로 지번주소 비교 키를 만든다. 둘 중 하나라도 비어 있으면 None.

    확정번지가 '산'으로 시작하면 '산'을 뗀 나머지를 지번으로 쓰고 산 필지 키로 만든다. (add_coordinate_nationwide와 같은 처리)
"""
def _deal_address_key(dong_key, beonji):
    if not isinstance(dong_key, str) or not dong_key or not isinstance(beonji, str) or not beonji.strip():
        return None
    beonji = beonji.strip()
    is_san = beonji.startswith("산")
    jibun = beonji[1:].lstrip() if is_san else beonji
    return _address_key(dong_key, jibun, is_san)


"""매칭연도 값을 "25" 같은 문자열로 맞춘다. (엑셀에서 25, 25.0, "25" 등으로 읽힐 수 있음) 비어 있으면 None."""
def _normalize_year(value):
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return None
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text or None


"""좌표 xlsx 1개를 읽어 매칭에 필요한 정보(현재/과거 법정동 키, 매칭연도)를 함께 담은 dict로 반환한다.

    key: 실거래 시군구(최신 법정동) 기준 지번주소 키
    prev_key: 법정동 변경 이력상 과거 법정동 기준 지번주소 키 (이력이 없으면 None)
    target: 재매칭 대상(매칭연도 25/24/23) 행 여부
    매칭연도 컬럼이 없으면 None을 반환한다.
"""
def _read_deals(xlsx_path: str, output_dir: str, reverse_map: dict, strip_sido: bool):
    # 확정번지는 값이 전부 숫자 형태면 float로 추론되므로 문자열로 고정해서 읽는다.
    # PNU는 출력에 그대로 다시 쓰이는 컬럼이라 19자리 숫자로 바뀌지 않게 문자열로 읽는다.
    # 헤더가 빈 열(Unnamed:)은 상단 통계 셀 때문에 생기는 빈 컬럼이므로 읽지 않는다. (add_coordinate_nationwide와 같은 처리)
    deals = pd.read_excel(
        xlsx_path, header=HEADER_ROW, dtype={"PNU": str, DEAL_JIBUN_COLUMN: str}, engine="calamine",
        usecols=lambda col: not str(col).startswith("Unnamed:"),
    )
    if DEAL_MATCH_YEAR_COLUMN not in deals.columns:
        print(f"건너뜀: '{DEAL_MATCH_YEAR_COLUMN}' 컬럼이 없는 파일 - {xlsx_path}")
        return None

    # 시군구 고유값만 정규화/이력 조회해 map으로 펼친다.
    full_dong_by_name = {name: _normalize_dong_name(name) for name in deals[DEAL_DONG_COLUMN].dropna().unique()}
    full_dong = deals[DEAL_DONG_COLUMN].map(full_dong_by_name)
    dong_key = full_dong.map(lambda d: _dong_compare_key(d, strip_sido))
    prev_dong_key = full_dong.map(lambda d: _dong_compare_key(reverse_map.get(d), strip_sido) if isinstance(d, str) else None)

    key = pd.Series(
        [_deal_address_key(d, b) for d, b in zip(dong_key, deals[DEAL_JIBUN_COLUMN])], index=deals.index, dtype=object,
    )
    prev_key = pd.Series(
        [_deal_address_key(d, b) for d, b in zip(prev_dong_key, deals[DEAL_JIBUN_COLUMN])], index=deals.index, dtype=object,
    )
    match_year = deals[DEAL_MATCH_YEAR_COLUMN].map(_normalize_year)
    target = match_year.isin(TARGET_MATCH_YEARS) & key.notna()
    # 매칭연도 비교용 정수 (대상이 아닌 행은 비교에 쓰지 않으므로 아무 값이나 상관없다)
    match_year_int = pd.to_numeric(match_year.where(target), errors="coerce")

    # 대상 행에서 조회할 법정동 비교 키(현재 + 과거)
    needed_dongs = set(dong_key[target].dropna()) | set(prev_dong_key[target].dropna())

    deals[NEW_YEAR_COLUMN] = pd.Series([None] * len(deals), index=deals.index, dtype=object)
    return {
        "xlsx": xlsx_path,
        "output_dir": output_dir,
        "deals": deals,
        "key": key,
        "prev_key": prev_key,
        "target": target,
        "match_year_int": match_year_int,
        "needed_dongs": needed_dongs,
        "year_counts": {},
        "fallback_counts": {},
    }


"""연도 1개 공시지가 csv들을 청크로 읽어, needed_dongs에 해당하는 행만 지번주소 키 -> 공시지가 Series로 만든다.

    csv_paths가 여러 개(전남광주통합특별시 -> 전라남도 + 광주광역시)면 모두 읽어 하나로 합친다.
    strip_sido면 법정동명에서 시도를 뗀 비교 키(_dong_compare_key)로 바꿔 둔다. (needed_dongs도 같은 키여야 한다.)
    산 여부는 '특수지구분명'이 CSV_SAN_VALUE("산")인지로 판단한다.
    같은 키에 여러 행(예: 1월 정기공시 + 7월 수시공시)이 있으면 기준연도·기준월이 가장 늦은 1건만 쓴다.
"""
def _load_price_by_key(region: str, csv_paths: list, needed_dongs: set, strip_sido: bool, year: str) -> pd.Series:
    parts = []
    for csv_path in csv_paths:
        for chunk in pd.read_csv(
            csv_path, encoding=CSV_ENCODING, dtype=str, usecols=CSV_USECOLS, chunksize=CSV_CHUNK_SIZE
        ):
            # 청크 안 고유 법정동명은 수백 개 수준이므로, 고유값만 정규화해 map으로 펼친다.
            dong_names = chunk["법정동명"]
            normalized = {name: _dong_compare_key(name, strip_sido) for name in dong_names.dropna().unique()}
            chunk["법정동명"] = dong_names.map(normalized)
            sub = chunk[chunk["법정동명"].isin(needed_dongs) & chunk["지번"].notna()]
            if len(sub):
                parts.append(sub)
    if not parts:
        print(f"[{region}] {year}년 공시지가 후보 건수(대상 법정동 내): 0")
        return pd.Series(dtype=float)

    prices = pd.concat(parts, ignore_index=True)
    jibun = prices["지번"].str.strip()
    # 혹시 지번에 '산'이 붙어 있어도 실거래 키와 같은 형식이 되도록 뗀다. (산 여부는 특수지구분명으로 판단)
    jibun = jibun.str.replace(r"^산\s*", "", regex=True)
    is_san = prices["특수지구분명"].fillna("").str.strip() == CSV_SAN_VALUE
    prices["key"] = prices["법정동명"] + "|" + jibun + "|" + pd.Series(np.where(is_san, "산", "일반"), index=prices.index)
    prices["공시지가"] = pd.to_numeric(prices["공시지가"], errors="coerce")
    prices["기준연도"] = pd.to_numeric(prices["기준연도"], errors="coerce")
    prices["기준월"] = pd.to_numeric(prices["기준월"], errors="coerce")
    prices = prices[prices["공시지가"].notna() & (jibun != "")]
    # 기준연도·기준월 오름차순 정렬 후 키별 마지막 행 = 가장 최신 공시
    prices = prices.sort_values(["기준연도", "기준월"], na_position="first", kind="stable")
    prices = prices.drop_duplicates("key", keep="last")
    print(f"[{region}] {year}년 공시지가 후보 키 수(대상 법정동 내): {len(prices)}")
    return pd.Series(prices["공시지가"].values, index=prices["key"].values)


"""연도 1개 공시지가(price_by_key)로 item(xlsx 1개)의 아직 못 찾은 대상 행을 매칭한다.

    대상: 매칭연도 25/24/23 이고, 매칭연도 < 이번 연도이고, 앞 연도에서 아직 매칭 안 된 행.
    현재 법정동 키로 먼저 찾고, 못 찾은 행만 과거 법정동 키(prev_key)로 다시 찾는다.
    성공한 행은 '공시지가'를 덮어쓰고 '최신 공시지가 년도'에 이번 연도를 적는다.
"""
def _match_year(item: dict, price_by_key: pd.Series, year: str):
    deals = item["deals"]
    pending = item["target"] & deals[NEW_YEAR_COLUMN].isna() & (item["match_year_int"] < int(year))
    if not pending.any() or price_by_key.empty:
        item["year_counts"][year] = 0
        item["fallback_counts"][year] = 0
        return

    idx = pending[pending].index
    matched = item["key"].loc[idx].map(price_by_key)
    missing = matched.isna()
    fallback = item["prev_key"].loc[idx[missing.values]].map(price_by_key)
    fallback_count = int(fallback.notna().sum())
    matched.loc[fallback.index] = fallback

    success = matched.notna()
    success_idx = matched.index[success.values]
    deals.loc[success_idx, DEAL_PRICE_COLUMN] = matched[success].values
    deals.loc[success_idx, NEW_YEAR_COLUMN] = year
    item["year_counts"][year] = int(success.sum())
    item["fallback_counts"][year] = fallback_count


"""결과 xlsx를 저장하고 요약 통계 dict를 반환한다. '최신 공시지가 년도' 컬럼은 '공시지가' 바로 뒤에 둔다."""
def _write_output(region: str, item: dict) -> dict:
    deals = item["deals"]
    columns = [c for c in deals.columns if c != NEW_YEAR_COLUMN]
    if DEAL_PRICE_COLUMN in columns:
        columns.insert(columns.index(DEAL_PRICE_COLUMN) + 1, NEW_YEAR_COLUMN)
    else:
        columns.append(NEW_YEAR_COLUMN)
    deals = deals[columns]

    total_count = len(deals)
    target_count = int(item["target"].sum())
    matched_count = int(deals[NEW_YEAR_COLUMN].notna().sum())
    success_rate = matched_count / target_count if target_count else 0
    year_text = ", ".join(
        f"{year}년 {item['year_counts'].get(year, 0)}건(과거 법정동 회귀 {item['fallback_counts'].get(year, 0)}건)"
        for year, _ in BASIS_DIRS
    )

    xlsx_path = item["xlsx"]
    output_dir = item["output_dir"]
    _xlsx_name, _xlsx_ext = os.path.splitext(os.path.basename(xlsx_path))
    output_path = os.path.join(output_dir, f"{_xlsx_name}_공시지가{_xlsx_ext}")
    os.makedirs(output_dir, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        deals.to_excel(writer, sheet_name="실거래가", index=False, startrow=DATA_START_ROW)
        sheet = writer.sheets["실거래가"]
        sheet["A1"] = f"전체 건수: {total_count}"
        sheet["A2"] = f"최신 공시지가 재매칭 대상(매칭연도 25/24/23) 건수: {target_count}"
        sheet["A3"] = f"최신 공시지가 매칭 성공 건수: {matched_count} (성공률 {success_rate:.1%})"
        sheet["A4"] = f"연도별 매칭 건수: {year_text}"

    print(f"[{region}] {os.path.basename(xlsx_path)} 최신 공시지가 매칭 {matched_count} / {target_count} ({year_text})")
    print(f"[{region}] 완료: {output_path}")
    return {
        "region": region,
        "xlsx": xlsx_path,
        "total": total_count,
        "target": target_count,
        "matched": matched_count,
        "output": output_path,
    }


"""같은 지역의 xlsx 여러 개(데이터셋 무관)가 공시지가를 공유하므로, csv는 지역·연도당 한 번만 읽는다.

    xlsx_items: [(xlsx 경로, 출력 폴더), ...]
    csv_list: [(연도, [csv 경로, ...]), ...]  (최신 연도부터)
"""
def process_region_group(region: str, xlsx_items: list, csv_list: list, reverse_map: dict) -> list:
    strip_sido = region in SIDO_STRIP_REGIONS
    items = []
    for xlsx_path, output_dir in xlsx_items:
        item = _read_deals(xlsx_path, output_dir, reverse_map, strip_sido)
        if item is not None:
            items.append(item)
    if not items:
        return []

    needed_dongs = set().union(*(item["needed_dongs"] for item in items))
    if needed_dongs:
        for year, csv_paths in csv_list:
            # 이번 연도로 찾을 행이 남아 있는 파일이 없으면 csv를 읽지 않는다.
            if not any((item["target"] & item["deals"][NEW_YEAR_COLUMN].isna() & (item["match_year_int"] < int(year))).any() for item in items):
                continue
            price_by_key = _load_price_by_key(region, csv_paths, needed_dongs, strip_sido, year)
            for item in items:
                _match_year(item, price_by_key, year)
            # 이 연도 공시지가는 다음 연도 처리 전에 해제한다.
            del price_by_key
            gc.collect()

    summaries = [_write_output(region, item) for item in items]
    del items
    gc.collect()
    return summaries


def main():
    region_files = discover_region_files()
    if not region_files:
        print("처리할 지역 파일 쌍을 찾지 못했습니다.")
        return

    reverse_map = _load_bjd_reverse_map()
    summaries = []
    for region, (xlsx_items, csv_list) in region_files.items():
        summaries.extend(process_region_group(region, xlsx_items, csv_list, reverse_map))

    print("\n=== 전국 최신 공시지가 처리 요약 ===")
    for s in summaries:
        print(f"[{s['region']}] {os.path.basename(s['xlsx'])} 매칭 {s['matched']} / {s['target']} -> {s['output']}")
    region_count = len(set(s["region"] for s in summaries))
    print(f"전체 처리 파일 수: {len(summaries)} (지역 수: {region_count}), 총 최신 공시지가 매칭 성공: {sum(s['matched'] for s in summaries)}")


if __name__ == "__main__":
    main()
