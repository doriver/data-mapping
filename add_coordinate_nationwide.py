# xlsx 데이터에 지번주소(법정동명 + 지번)를 기준으로 SHP에서 얻은 좌표(centroid)를 추가하는 스크립트.
# (실거래 '시군구' + '확정번지' <-> 지적도 법정동명(A3) + 지번(A4), 법정동명은 공백 정규화 후 비교)
# 지역(서울/경기/... 등)별로 실거래가(매핑) xlsx와 지적도 SHP가 따로 존재할 수 있고,
# 일부 지역(예: 경기)은 SHP가 용량 문제로 여러 파트로 쪼개져 있을 수 있으므로,
# data/raw, data/basis를 훑어 파일명 접두어(지역명)로 짝을 찾아 지역별로 순회 처리한다.
import gc
import glob
import os
import re
import sys

import geopandas as gpd
import numpy as np
import pandas as pd

if sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")

RAW_DIR = r"D:\dev\data\processed\traded_house_processed\land"
BASIS_DIR = r"D:\dev\data\basis\cadastral_map"
# find_land_nationwide.py 와 동일한 지역 판별 목록.
REGION_NAMES = [
    "서울", "부산", "대구", "인천", "광주", "대전", "울산", "세종",
    "경기", "강원", "충청북", "충청남", "전북", "전라남", "경상북", "경상남", "제주",
]
SHP_ENCODING = "cp949"
SHP_PNU_FIELD = "A1"  # 지적도 SHP 필드명. 서울/경기 SHP 기준으로 확인됨(다른 지역은 다를 수 있음)
# 지번주소 매핑에 쓰는 지적도 필드. (세종/강원/전남광주통합특별시 SHP 기준으로 확인)
SHP_DONG_FIELD = "A3"  # 법정동명 (예: "세종특별자치시  반곡동", 공백이 2칸인 경우가 있어 정규화해서 비교)
SHP_JIBUN_FIELD = "A4"  # 지번 (예: "830-134"). 산 필지도 '산' 없이 숫자만 들어 있다.
SHP_JIBUN_LABEL_FIELD = "A5"  # 지번+지목 표기 (예: "830-134 대", "산72-6 임"). '산'으로 시작하면 산 필지로 본다.
DEAL_DONG_COLUMN = "시군구"
DEAL_JIBUN_COLUMN = "확정번지"
HEADER_ROW = 5  # 2 , find_land(_nationwide)가 만든 "_매핑" xlsx의 실제 표 헤더 행(0-index)
OUTPUT_DIR = r"D:\dev\data\processed\traded_whole\coordinate"
DATA_START_ROW = 5  # 0-index. 상단 요약 행 + 빈 줄을 남기고 그 아래부터 표 작성


def _match_region(filename: str):
    """파일명이 REGION_NAMES 중 하나로 시작하면 그 지역명을 반환한다."""
    for region in REGION_NAMES:
        if filename.startswith(region):
            return region
    return None


def discover_region_files():
    """RAW_DIR의 xlsx와 BASIS_DIR의 shp를 파일명 접두어(지역명) 기준으로 짝짓는다.

    같은 지역의 실거래가(매핑) xlsx는 연도별로 여러 개 있을 수 있으므로 개수 제한 없이 모두 모은다.
    같은 지역의 SHP도 용량 문제로 여러 파트로 쪼개져 있을 수 있으므로(예: 경기_26_지적도(2).shp)
    csv와 달리 지역당 1개로 제한하지 않고 모두 모아 이후 합쳐서 사용한다.
    """
    xlsx_by_region = {}
    for path in glob.glob(os.path.join(RAW_DIR, "*.xlsx")):
        region = _match_region(os.path.basename(path))
        if region is None:
            print(f"건너뜀: 지역명을 알 수 없는 실거래가 파일 - {path}")
            continue
        xlsx_by_region.setdefault(region, []).append(path)

    shp_by_region = {}
    for path in glob.glob(os.path.join(BASIS_DIR, "*.shp")):
        region = _match_region(os.path.basename(path))
        if region is None:
            print(f"건너뜀: 지역명을 알 수 없는 지적도 파일 - {path}")
            continue
        shp_by_region.setdefault(region, []).append(path)

    region_files = {}
    for region in xlsx_by_region.keys() | shp_by_region.keys():
        xlsx_paths = xlsx_by_region.get(region)
        shp_paths = shp_by_region.get(region)
        if not xlsx_paths or not shp_paths:
            print(f"건너뜀: '{region}' 지역은 xlsx/shp 짝이 없음 (xlsx={xlsx_paths}, shp={shp_paths})")
            continue
        region_files[region] = (xlsx_paths, shp_paths)
    return region_files


"""법정동명/시군구를 비교용으로 정규화한다. 앞뒤 공백을 제거하고 연속 공백(탭/전각 공백 포함)을 한 칸으로 줄인다.

    실거래 '시군구'와 지적도 법정동명(A3)의 공백 표기가 달라도(예: "세종특별자치시  반곡동") 같은 키가 되게 한다.
    (find_building_land.normalize_sigungu와 같은 정규화. 파일 간 의존을 두지 않으려고 여기에도 정의한다)
    문자열이 아니면(NaN 등) 그대로 반환한다.
"""
def normalize_sigungu(name):
    if not isinstance(name, str):
        return name
    return re.sub(r"\s+", " ", name.strip())


"""지번주소 비교 키를 만든다: "정규화 법정동명|지번|산/일반".

    지적도 A4에는 '산'이 없어 같은 동의 '72'(일반)와 '산72'가 같은 지번으로 보이므로, 산 여부를 키에 함께 넣어 구분한다.
"""
def _address_key(dong: str, jibun: str, is_san: bool) -> str:
    return f"{dong}|{jibun}|{'산' if is_san else '일반'}"


"""실거래 한 건의 시군구 + 확정번지로 지번주소 비교 키를 만든다. 둘 중 하나라도 비어 있으면 None.

    확정번지가 '산'으로 시작하면 '산'을 뗀 나머지를 지번으로 쓰고 산 필지 키로 만든다. (find_building_land와 같은 처리)
"""
def _deal_address_key(sigungu, beonji):
    dong = normalize_sigungu(sigungu)
    if not isinstance(dong, str) or not isinstance(beonji, str) or not beonji.strip():
        return None
    beonji = beonji.strip()
    is_san = beonji.startswith("산")
    jibun = beonji[1:].lstrip() if is_san else beonji
    return _address_key(dong, jibun, is_san)


"""지역의 SHP 파트들을 모두 읽어 지번주소 키 -> (경도, 위도) Series 쌍으로 합친다.

    파트마다 원본(투영) 좌표계에서 representative_point(폴리곤 내부가 보장되는 점)를
    구한 뒤, 그 점만 위경도(EPSG:4326/WGS84) 좌표계로 변환한다.
    centroid(무게중심)는 오목한 필지에서 폴리곤 밖으로 벗어날 수 있어 사용하지 않는다.
    키는 법정동명(A3, 정규화) + 지번(A4) + 산 여부(A5가 '산'으로 시작하는지)다.
    파트가 겹쳐 같은 필지(같은 키 + 같은 PNU)가 두 번 나오면 첫 값만 쓰고,
    같은 키에 서로 다른 필지(PNU)가 2개 이상이면 어느 쪽인지 알 수 없으므로 그 키는 매핑에서 뺀다.
"""
def _load_coord_by_address(region: str, shp_paths: list) -> tuple:
    parts = []
    for shp_path in shp_paths:
        # geometry 계산과 키 생성에 필요한 필드만 읽어 불필요한 속성 컬럼 로딩을 피한다.
        # PNU(A1)는 매핑 키가 아니라, 파트 간 같은 필지 중복을 가려내는 데만 쓴다.
        gdf = gpd.read_file(
            shp_path, encoding=SHP_ENCODING,
            columns=[SHP_PNU_FIELD, SHP_DONG_FIELD, SHP_JIBUN_FIELD, SHP_JIBUN_LABEL_FIELD],
        )
        print(f"[{region}] {os.path.basename(shp_path)} 레코드 수: {len(gdf)}, 원본 좌표계(CRS): {gdf.crs}")

        point = gdf.geometry.representative_point()
        point_4326 = point.to_crs(epsg=4326)

        # 법정동명 고유값은 수천 개 수준이므로 고유값만 정규화해 map으로 펼친다.
        dong = gdf[SHP_DONG_FIELD].map({name: normalize_sigungu(name) for name in gdf[SHP_DONG_FIELD].unique()})
        jibun = gdf[SHP_JIBUN_FIELD].str.strip()
        is_san = gdf[SHP_JIBUN_LABEL_FIELD].fillna("").str.strip().str.startswith("산")
        key = dong + "|" + jibun + "|" + pd.Series(np.where(is_san, "산", "일반"), index=gdf.index)
        # 법정동명/지번이 비어 있으면 키가 NaN이 되고, 실거래와 매칭될 수 없으므로 뺀다.
        valid = key.notna() & (jibun.fillna("") != "")
        parts.append(pd.DataFrame({
            "key": key[valid].values,
            "pnu": gdf.loc[valid, SHP_PNU_FIELD].values,
            "lon": point_4326.x[valid].values,
            "lat": point_4326.y[valid].values,
        }))
        del gdf, point, point_4326, dong, jibun, is_san, key

    coords = pd.concat(parts, ignore_index=True)
    # 파트 여러 개를 합쳤을 때 같은 필지(키와 PNU가 모두 같음)가 겹치는 경우, 첫 번째 값만 남긴다.
    same_parcel = coords.duplicated(subset=["key", "pnu"])
    if same_parcel.any():
        print(f"[{region}] SHP 파트 간 중복 필지 {same_parcel.sum()}건 발견 - 첫 값 사용")
        coords = coords[~same_parcel]
    # 같은 지번주소에 서로 다른 필지가 여러 개면 좌표를 정할 수 없으므로 매핑에서 뺀다.
    ambiguous = coords["key"].duplicated(keep=False)
    if ambiguous.any():
        print(f"[{region}] 같은 지번주소에 필지가 2개 이상인 키 {coords.loc[ambiguous, 'key'].nunique()}개 - 매핑에서 제외")
        coords = coords[~ambiguous]
    print(f"[{region}] 전체 지적도 지번주소 키 수(파트 {len(shp_paths)}개 합산): {len(coords)}")

    lon_by_key = pd.Series(coords["lon"].values, index=coords["key"].values)
    lat_by_key = pd.Series(coords["lat"].values, index=coords["key"].values)
    return lon_by_key, lat_by_key


def _add_coordinates_and_write(region: str, xlsx_path: str, lon_by_key: pd.Series, lat_by_key: pd.Series) -> dict:
    # 확정번지는 값이 전부 숫자 형태(예: "1556")면 float로 추론돼 "1556.0"이 되므로 문자열로 고정해서 읽는다.
    deals = pd.read_excel(xlsx_path, header=HEADER_ROW, dtype={"PNU": str, DEAL_JIBUN_COLUMN: str})
    total_count = len(deals)
    address_key = pd.Series(
        [_deal_address_key(s, b) for s, b in zip(deals[DEAL_DONG_COLUMN], deals[DEAL_JIBUN_COLUMN])],
        index=deals.index, dtype=object,
    )
    target_count = address_key.notna().sum()
    print(f"[{region}] {os.path.basename(xlsx_path)} 전체 행 수: {total_count}, 확정번지 있는 행 수: {target_count}")

    deals["경도x"] = address_key.map(lon_by_key)
    deals["위도y"] = address_key.map(lat_by_key)

    matched_count = deals.loc[address_key.notna(), "경도x"].notna().sum()
    print(f"[{region}] {os.path.basename(xlsx_path)} 좌표 매칭 성공 건수: {matched_count} / {target_count}")

    _xlsx_name, _xlsx_ext = os.path.splitext(os.path.basename(xlsx_path))
    output_path = os.path.join(OUTPUT_DIR, f"{_xlsx_name}_좌표{_xlsx_ext}")
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        deals.to_excel(writer, sheet_name="실거래가", index=False, startrow=DATA_START_ROW)
        sheet = writer.sheets["실거래가"]
        sheet["A1"] = f"전체 건수: {total_count}"
        sheet["A2"] = f"확정번지 있는 행 수: {target_count}"
        sheet["A3"] = f"좌표 매칭 성공 건수: {matched_count}"
        success_rate = matched_count / target_count if target_count else 0
        sheet["F3"] = f"좌표 매칭 성공률: {success_rate:.1%}"

    print(f"[{region}] 완료: {output_path}")

    return {
        "region": region,
        "file": os.path.basename(xlsx_path),
        "xlsx": xlsx_path,
        "total": total_count,
        "target": target_count,
        "matched": matched_count,
        "success_rate": success_rate,
        "output": output_path,
    }


def process_region_group(region: str, xlsx_paths: list, shp_paths: list) -> list:
    """같은 지역의 xlsx 여러 개가 좌표 매핑을 공유하므로, SHP는 지역당 한 번만 읽는다."""
    lon_by_key, lat_by_key = _load_coord_by_address(region, shp_paths)

    summaries = []
    for xlsx_path in xlsx_paths:
        summaries.append(_add_coordinates_and_write(region, xlsx_path, lon_by_key, lat_by_key))

    # 이 지역의 좌표 매핑(lon_by_key/lat_by_key)은 다음 지역 처리 전에 해제한다.
    del lon_by_key, lat_by_key
    gc.collect()
    return summaries


def main():
    region_files = discover_region_files()
    if not region_files:
        print("처리할 지역 파일 쌍을 찾지 못했습니다.")
        return

    summaries = []
    for region, (xlsx_paths, shp_paths) in region_files.items():
        summaries.extend(process_region_group(region, xlsx_paths, shp_paths))

    print("\n=== 전국 좌표 추가 처리 요약 ===")
    for s in summaries:
        print(f"[{s['region']}] {os.path.basename(s['xlsx'])} 매칭 {s['matched']} / {s['target']} -> {s['output']}")
    region_count = len(set(s["region"] for s in summaries))
    print(f"전체 처리 파일 수: {len(summaries)} (지역 수: {region_count}), 총 좌표 매칭 성공: {sum(s['matched'] for s in summaries)}")

    # 원본 파일명별 핵심 통계(확정번지 있는 행 수, 좌표 매칭 성공 건수, 좌표 매칭 성공률)를
    # 개별 좌표 xlsx를 일일이 열어보지 않고 한눈에 비교할 수 있도록 별도 요약 xlsx로 모아둔다.
    summary_rows = [
        {
            "원본파일명": s["file"],
            "확정번지 있는 행 수": s["target"],
            "좌표 매칭 성공 건수": s["matched"],
            "좌표 매칭 성공률": f"{s['success_rate']:.1%}",
        }
        for s in summaries
    ]
    if summary_rows:
        avg_success_rate = sum(s["success_rate"] for s in summaries) / len(summaries)
        summary_rows.append({
            "원본파일명": "평균",
            "확정번지 있는 행 수": "",
            "좌표 매칭 성공 건수": "",
            "좌표 매칭 성공률": f"{avg_success_rate:.1%}",
        })

        os.makedirs(OUTPUT_DIR, exist_ok=True)
        summary_path = os.path.join(OUTPUT_DIR, "통계_요약_좌표추가.xlsx")
        pd.DataFrame(summary_rows).to_excel(summary_path, sheet_name="통계", index=False)
        print(f"통계 요약 저장: {summary_path}")


if __name__ == "__main__":
    main()
