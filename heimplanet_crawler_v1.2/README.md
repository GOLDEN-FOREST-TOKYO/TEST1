# HEIMPLANET Crawler v1.2

HEIMPLANET / SIDEKICK 일본 공식 Shopify 스토어(`https://heimplanet.store/`)의 공개 상품 정보를 수집하는 Python GUI 크롤러입니다.

## v1.2 변경 사항

- 엑셀 저장 시 1행과 2행을 헤더로 사용합니다.
- 1행: 사람이 보기 쉬운 한국어 목차명
- 2행: 프로그램 / SQL이 읽을 표준 컬럼명
- 3행부터 실제 상품 데이터가 저장됩니다.
- v1.1의 변경 사항을 유지합니다.
  - 상품번호와 이미지 폴더/파일명에서 `HP-` 접두어 제거
  - `이미지수`는 실제 저장 성공 이미지 파일 수로 기록

## 구성

- `heimplanet_crawler.py`: GUI 크롤러 본체
- `requirements.txt`: Python 의존성
- `install.bat`: 의존성 설치
- `run.bat`: 프로그램 실행
- `PROMPT.md`: 제작 프롬프트

## 설치 / 실행

1. `install.bat` 실행
2. `run.bat` 실행

또는 터미널에서:

```bat
python -m pip install -r requirements.txt
python heimplanet_crawler.py
```

## 주요 기능

- 전체 상품 일괄 수집
  - `/collections/all/products.json?limit=250&page=N` 기반
- 컬렉션별 수집
  - `tents`, `accessories`, `bags`, `tarps`, `re-store`
- 수동 상품 URL 추가
- 키워드 검색 결과 누적
- 체크 상품 또는 전체 상품 엑셀 저장
- 저장 시 상세 JSON, JS, HTML을 재확인해 설명/스펙/이미지 보강
- 상품 이미지 다운로드
- worker thread 기반 수집/저장, main thread 기반 GUI 업데이트

## 엑셀 헤더 구조

```text
1행: 한국어 표시명
2행: SQL 표준 컬럼명
3행부터: 실제 데이터
```

## 저장 구조

```text
저장_위치/
├── products_YYMMDDHHMM.xlsx
├── T010067/
│   ├── T010067.jpg
│   ├── T010067_1.jpg
│   └── T010067_N.jpg
```

옵션별 저장 옵션 사용 시:

```text
T010067_48161422213342/
```

## 참고

- HTML 렌더링 없이 `requests + BeautifulSoup4`만 사용합니다.
- `cart`, `checkout`, `account`, `orders` 등 비공개/거래 영역은 수집하지 않습니다.
- 이미지 다운로드 실패는 전체 저장 실패로 처리하지 않고 로그에만 기록합니다.
