# 최근 공시지가 찾기

원본데이터에서 '매칭연도' 컬럼값이 25,24,23 인 row들에 대해서 , 기준데이터인 공시지가 데이터에 26 -> 25 -> 24년도 매핑을 통해 최신 공시지가를 찾는다.    
앞 년도에서 매칭 안된 행들만 과거 년도로 재매칭. 매칭된 공시지가를 기존 원본데이터의 '공시지가' 컬럼에 덮어쓴다. 그리고 해당 공시지가의 년도를 '최신 공시지가 년도' 컬럼을 새로만들어 입력한다.

* 매칭연도가 25인 경우는 26년 공시지가로만 매핑하면 됨
* 매칭연도가 24인 경우는 26, 25년 으로만 매핑하면 됨
* 매칭연도가 23인 경우는 26, 25, 24년으로 매핑하면 됨


## 데이터 경로들

* 원본 데이터 경로 : D:\dev\data\processed\traded_land_processed\coordinate , D:\dev\data\processed\traded_house_processed\coordinate , D:\dev\data\processed\traded_general_building_processed\coordinate
* 기준데이터 경로 : D:\dev\data\basis\official_land_price , D:\dev\data\basis\bjd_change
* 결과파일 경로 : D:\dev\data\processed\traded_land_processed\official_land_price , D:\dev\data\processed\traded_house_processed\official_land_price ,D:\dev\data\processed\traded_general_building_processed\official_land_price

## 매핑 방법
지번주소가 같은것을 매핑, 공시지가 데이터의 '특수지구분명' 으로 산 여부 판단
* 지번주소 비교할때 정규화 필요
* 지번주소로 찾지 못한거는 기준데이터의 '법정동 변경 이력'을 통해 과거 주소로 회귀해서 찾는다. 


## 참고 스크립트
find_traded_land.py , add_coordinate_nationwide.py



