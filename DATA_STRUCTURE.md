# D:\dev\data 디렉토리 구조

- `basis` : 매핑에 사용하는 기준 데이터 (토지특성정보, 건축물대장, 법정동명 변화이력, 지적도)
- `processed` : 가공 결과
- `raw` : 실거래 원본 데이터

```
D:\dev\data
├── basis                                  # 매핑 기준 데이터
│   ├── bjd_change                         # 법정동 코드 변경 이력 CSV 1개 (tbl_bjd_code_mapping_history_*.csv)
│   ├── building_ledger                    # 건축물대장 CSV 2개 (총괄표제부, 표제부 / 2026_09)
│   │   └── closed                         # 폐쇄·말소대장 CSV 2개 (총괄표제부, 표제부 / 2026_09)
│   ├── cadastral_map                      # 지역별 지적도 Shapefile 46세트 (.shp/.shx/.dbf/.prj/.cpg, 2606 기준)
│   ├── land_characteristics
│   │   └── 23 / 24 / 25 / 26              # 연도별·시도별 토지특성정보 CSV (각 17개, 수백MB~1GB)
│   └── official_land_price
│       └── 24 / 25 / 26                   # 연도별·시도별 개별공시지가 CSV (각 17개)
│
├── processed                              # 가공 결과
│   ├── traded_general_building_processed  # 일반건물(상업업무용·공장창고등) 실거래, 256개 = 시도×연도×2종
│   │   ├── overall                        # 1단계: 총괄표제부 매핑 결과   (*_총괄매핑.xlsx)
│   │   ├── building                       # 2단계: 표제부(건물) 매핑 결과  (*_총괄매핑_매핑.xlsx)
│   │   ├── land                           # 3단계: 토지 매핑 결과         (*_토지매핑.xlsx)
│   │   ├── coordinate                     # 4단계: 좌표 추가              (*_좌표.xlsx)
│   │   ├── official_land_price            # 5단계: 공시지가 추가          (*_공시지가.xlsx)
│   │   └── 통계                           # 단계별 요약통계 xlsx 4개 + 일반건물_건물정보.xlsx
│   ├── traded_house_processed             # 단독다가구 실거래, 128개 = 시도×연도
│   │   ├── overall / building / land / coordinate / official_land_price   # 위와 같은 단계 구조
│   │   └── 통계                           # 단계별 요약통계 xlsx 4개 + 단독다가구_건물정보.xlsx
│   ├── traded_land_processed              # 토지 실거래, 128개 = 시도×연도
│   │   ├── land                           # 토지 매핑 결과   (*_토지_실거래가_매핑.xlsx)
│   │   ├── coordinate                     # 좌표 추가        (*_매핑_좌표.xlsx)
│   │   ├── official_land_price            # 공시지가 추가    (*_좌표_공시지가.xlsx)
│   │   └── 통계                           # 요약통계 xlsx 2개
│   └── traded_whole                       # 유형 통합본
│       ├── building                       # 단독다가구/일반건물 건물정보 xlsx 2개
│       └── statistics
│           ├── general_building           # 연도별 일반건물 요약통계 16개 (공장창고등/상업업무용 × 연도)
│           ├── house                      # 연도별 단독다가구 요약통계 8개
│           └── land                       # 연도별 토지매핑 요약통계 8개
│
└── raw                                    # 실거래 원본
    ├── apartment_sale                     # 아파트 매매: 월별 하위폴더 99개 (예: 2019-01-01_2019-01-31/source.xlsx + .check.json)
    ├── multi_family_sale                  # 연립다세대 매매: 월별 하위폴더 95개 (구성은 위와 같음)
    ├── officetel_sale                     # 오피스텔 매매: 월별 하위폴더 95개 (구성은 위와 같음)
    ├── statistics                         # 요약통계 xlsx 3개 (단독다가구/일반건물/토지)
    ├── traded_general_building_raw        # 일반건물 실거래 원본 256개 (시도_연도_상업업무용|공장창고등_실거래가.xlsx)
    ├── traded_house_raw                   # 단독다가구 실거래 원본 128개 (시도_연도_단독다가구_실거래가.xlsx)
    └── traded_land_raw                    # 토지 실거래 원본 128개 (시도_연도_토지_실거래가.xlsx)
```

## 참고

- **가공 순서**: `processed` 아래 파일명에 단계마다 접미사가 하나씩 붙는다.
  raw → 총괄매핑 → 표제부 매핑 → 토지매핑 → 좌표 → 공시지가 순서로 보인다.
  토지 실거래는 건물 매핑 단계 없이 토지매핑부터 시작한다.
- **파일 형식**: 실거래 데이터는 모두 시도·연도별 `.xlsx`이고 2019년부터 있다.
- **용량**: `basis`의 기준 데이터는 대부분 시도별 대용량 CSV다.
