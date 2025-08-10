# 크림 사이트 검색 자동화 도구

시트 파일에서 품번을 읽어 크림(KREAM) 사이트에서 자동으로 검색하고 결과를 시트에 기록하는 파이썬 도구입니다.

## 주요 기능

- 엑셀 시트에서 품번 데이터 자동 추출
- 크림 사이트에서 자동 검색 (브라우저 창 시각적 확인 가능)
- 검색 결과에 따른 시트 셀 색상 자동 변경
  - 검색 결과 있음: 노란색 배경 + G열에 product_img status_value 데이터 입력
  - 검색 결과 없음: 회색 배경
- 상세한 로깅으로 각 단계별 진행 상황 확인 가능
- 모듈화된 구조로 쉬운 유지보수 및 트러블슈팅

## 설치 및 설정

1. 필요한 패키지 설치:
```bash
pip install -r requirements.txt
```

2. Playwright 브라우저 설치:
```bash
playwright install chromium
```

## 사용법

```bash
python kream_search_automation.py <엑셀파일명> <시트명>
```

### 예시
```bash
python kream_search_automation.py products.xlsx Sheet1
```

## 시트 파일 요구사항

- 엑셀 파일(.xlsx) 형식
- '품번' 열이 존재해야 함
- 검색 결과는 G열에 자동 입력됨

## 로그 파일

프로그램 실행 중 모든 활동은 `kream_search.log` 파일에 기록됩니다.

## 구조

- `ExcelHandler`: 엑셀 파일 읽기/쓰기 담당
- `KreamSearcher`: 크림 사이트 검색 자동화 담당
- `KreamSearchAutomation`: 전체 프로세스 오케스트레이션
- `SearchResult`: 검색 결과 데이터 구조