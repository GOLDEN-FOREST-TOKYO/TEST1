# HEIMPLANET Crawler v1.0 Prompt

HEIMPLANET / SIDEKICK 일본 공식 Shopify 사이트 상품 정보를 수집하는 Python GUI 크롤러를 만들어줘.

## 프로그램
- 폴더명: `heimplanet_crawler_v1.0`
- 프로그램명: `HEIMPLANET Crawler v1.0`
- 버전: `V1.0`
- 기존 폴더는 덮어쓰지 않고 새 폴더로 작성

## 기본 조건
- Python 3.11
- GUI: tkinter + ttk
- 테마: 화이트 / 블랙 / 그레이 중심, 수집 버튼은 딥 그린 포인트
- 크롤링: requests + BeautifulSoup4
- 파서: lxml
- 엑셀 저장: openpyxl
- HTML 렌더링 없이 requests + BeautifulSoup만 사용

## 사이트 구조
- 기본 URL: `https://heimplanet.store/`
- Shopify 기반 스토어
- 상품 URL 패턴: `/products/{handle}`, `/products/{handle}?variant={variant_id}`
- 상품 URL 정규식: `/products/[^/?#]+`

## 전체 상품 수집
- 전체 상품 수가 적으므로 기본 수집 방식은 전체 상품 일괄 수집으로 한다.
- 상품 수집 탭의 기본 분류는 `전체`로 설정한다.
- `전체 상품 수집` 버튼을 별도로 제공한다.
- 전체 수집 엔드포인트:
  - `https://heimplanet.store/collections/all/products.json?limit=250&page=1`
  - `page`를 증가시키며 빈 배열이 나오면 종료
- 상품 기본 정보는 전체 JSON에서 가져오고, 저장 또는 상세 수집 시 상세 JSON/JS/HTML을 보강한다.

## 주요 공개 엔드포인트
- 전체 상품 JSON: `/collections/all/products.json?limit=250`
- 컬렉션 목록 JSON: `/collections.json`
- 컬렉션별 상품 JSON: `/collections/{collection_handle}/products.json?limit=250`
- 개별 상품 JSON: `/products/{handle}.json`
- 개별 상품 JS: `/products/{handle}.js`
- 검색: `/search?q={검색어}&type=product`

## 수집 대상 / 제외 대상
- 허용: 공개 상품, 컬렉션, 페이지, 블로그
- 제외: `/cart`, `/checkout`, `/checkouts`, `/account`, `/orders`, `/admin`, `/services`, 추천상품 AJAX, 필터/정렬 조합 URL

## 상품번호 규칙
- 상품번호는 `variant.sku`를 최우선 사용
- 최종 상품번호는 `HP-{SKU}` 형식
- fallback:
  1. `variant.sku`
  2. `product.handle`
  3. `product.id`
  4. JSON-LD Product `sku`
  5. `item_{해시값 5자리}`

## 컬렉션 후보
- 전체
- `tents` / テント
- `accessories` / アクセサリー&ギア
- `bags` / バッグ&アパレル
- `tarps` / タープ
- `re-store` / RE-STORE

## 탭 구성
1. 상품 수집
2. 링크 관리
3. 키워드 검색
4. 저장 / 설정

## 상품 정보 추출
- 목록/JSON: 상품 URL, handle, product id, 상품명, vendor, product_type, 가격, 정가, 할인율, 판매 상태, 옵션명, variant id, SKU, barcode, 대표 이미지, 전체 이미지, 카테고리, published_at, updated_at
- 상세: JSON-LD Product, Shopify product JSON, Shopify JS, HTML 탭 정보를 함께 활용
- HTML 추가 정보: 상품소개, 商品説明, Tent Details, 仕様/スペック, 素材, 重量, サイズ/寸法, 収納サイズ, 付属品, 注意事項

## 이미지
- Shopify CDN 상품 이미지를 모두 수집
- 로고, 아이콘, SVG, 배너, 공통 UI 이미지는 제외
- 같은 base path 이미지는 중복 제거
- 파일명:
  - `HP-{상품번호}.jpg`
  - `HP-{상품번호}_1.jpg`
  - `HP-{상품번호}_2.jpg`

## 저장 구조
```text
{저장_위치}/
├── products_YYMMDDHHMM.xlsx
├── HP-T010067/
│   ├── HP-T010067.jpg
│   ├── HP-T010067_1.jpg
│   └── HP-T010067_N.jpg
```

옵션별 저장 옵션 사용 시:

```text
HP-T010067_48161422213342/
```

## 산출물
- `heimplanet_crawler.py`
- `requirements.txt`
- `run.bat`
- `install.bat`
- `README.md`
