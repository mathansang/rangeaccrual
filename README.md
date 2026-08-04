# Range Accrual Toolkit

이 저장소는 Hull-White 1-factor 기반의 Single Range Accrual 계산을 위한 Excel/VBA 도구와 관련 스크립트들을 담고 있습니다.

## 개요

- Excel 매크로 기반의 range accrual 시뮬레이션/프라이싱 로직 포함
- VBA 모듈: Hull-White 1F, Single Range Accrual, 유틸리티 함수
- Python 보조 스크립트 및 로그 디렉터리 포함
- 모델 설명 문서: [doc/spread.md](doc/spread.md)

## 폴더 구조

- components/: VBA 모듈 파일
- singleRangeAccrual_toolkit_v13.xlsm: 메인 Excel 파일

## 주요 파일

- [components/SingleRangeAccrual.bas](components/SingleRangeAccrual.bas)
- [components/HullWhite1F.bas](components/HullWhite1F.bas)
- [components/Utils.bas](components/Utils.bas)
- [doc/spread.md](doc/spread.md)

## 참고사항

- 본 저장소는 Excel/VBA 기반의 계산 로직과 관련 설명서를 중심으로 구성되어 있습니다.
- 상세 수식 및 모델 설명은 [doc/spread.md](doc/spread.md) 를 참고하세요.

## 사용 방법

1. Excel 파일 [singleRangeAccrual_toolkit_v13.xlsm](singleRangeAccrual_toolkit_v13.xlsm) 를 열어 VBA 매크로를 실행합니다.
2. 필요 시 [components](components) 의 모듈을 확인하고 수정합니다.
3. Python 스크립트가 필요한 경우 [pyscripts](pyscripts) 디렉터리를 참고합니다.
