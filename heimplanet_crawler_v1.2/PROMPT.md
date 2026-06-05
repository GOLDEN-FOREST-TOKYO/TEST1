# HEIMPLANET Crawler v1.2 Prompt

HEIMPLANET / SIDEKICK 일본 공식 Shopify 사이트 상품 정보를 수집하는 Python GUI 크롤러를 만들어줘.

## 프로그램

- 폴더명: `heimplanet_crawler_v1.2`
- 프로그램명: `HEIMPLANET Crawler v1.2`
- 버전: `V1.2`
- 기존 버전 폴더는 덮어쓰지 않고 새 폴더로 작성

## 기본 조건

- Python 3.11
- GUI: tkinter + ttk
- 크롤링: requests + BeautifulSoup4
- 파서: lxml
- 엑셀 저장: openpyxl
- HTML 렌더링 없이 requests + BeautifulSoup만 사용

## 사이트 구조

- 기본 URL: `https://heimplanet.store/`
- Shopify 기반 스토어
- 상품 URL 패턴: `/products/{handle}`, `/products/{handle}?variant={variant_id}`
- 전체 상품 수집 엔드포인트:
  - `/collections/all/products.json?limit=250&page=N`

## v1.2 엑셀 저장 규칙

- 엑셀 저장 시 1행과 2행을 헤더로 사용한다.
- 1행은 사람이 보기 쉬운 한국어 목차명으로 저장한다.
- 2행은 프로그램 / SQL이 읽을 표준 컬럼명으로 저장한다.
- 실제 데이터는 3행부터 저장한다.
- `이미지수`는 실제 폴더에 저장 성공한 이미지 파일 수로 기록한다.

## 엑셀 1행 / 2행 매핑

| 1행 목차명 | 2행 SQL 컬럼명 |
|---|---|
| No. | input_row_no |
| 상품번호 | product_code |
| 원본 SKU | source_sku |
| product_id | source_product_id |
| variant_id | source_variant_id |
| handle | source_handle |
| 바코드 | barcode |
| 상품명 | source_product_name |
| 브랜드 | brand |
| 가격 | price_jpy |
| 정가 | list_price_jpy |
| 할인율 | discount_rate |
| 상태 | source_status |
| 대분류 | source_main_category |
| 중분류 | source_sub_category |
| 카테고리 | source_category |
| 상품유형 | product_type |
| 색상 | color |
| 사이즈 | size |
| 옵션 | option_name |
| 상품소개 | source_intro |
| 상품설명 | source_description |
| 스펙 | source_spec |
| 상세 사이즈 | source_size_detail |
| 소재 | source_material |
| 중량 | source_weight |
| 구성품/부속품 | source_included_items |
| 주의사항 | source_caution |
| 설명 전체 | source_full_description |
| 이미지수 | image_count |
| 상품 URL | source_url |
| 대표 이미지 URL | source_main_image_url |
| 게시일 | source_published_at |
| 수정일 | source_updated_at |

## 상품번호 / 이미지 저장

- 상품번호는 `variant.sku`를 최우선 사용한다.
- `HP-` 접두어는 붙이지 않는다.
- 이미지 파일명:
  - `{상품번호}.jpg`
  - `{상품번호}_1.jpg`
  - `{상품번호}_2.jpg`

## 산출물

- `heimplanet_crawler.py`
- `requirements.txt`
- `run.bat`
- `install.bat`
- `README.md`
