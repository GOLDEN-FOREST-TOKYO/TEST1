from __future__ import annotations

import hashlib
import json
import queue
import re
import threading
import time
import webbrowser
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable
from urllib.parse import parse_qsl, quote_plus, urlencode, urljoin, urlparse, urlunparse

import requests
import tkinter as tk
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from tkinter import filedialog, messagebox, ttk


APP_NAME = "HEIMPLANET Crawler v1.2"
APP_VERSION = "V1.2"
BASE_URL = "https://heimplanet.store/"
DEFAULT_DELAY = 0.7
DEFAULT_TIMEOUT = 20
BRAND_FALLBACK = "HEIMPLANET"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/126.0 Safari/537.36 HEIMPLANETCrawler/1.0"
)

PRODUCT_RE = re.compile(r"/products/([^/?#]+)")
INVALID_FILENAME_RE = re.compile(r'[\\/:*?"<>|\r\n\t]+')
DROP_QUERY_PREFIXES = ("utm_",)
DROP_QUERY_KEYS = {"gclid", "gbraid", "fpc", "_pos", "_sid", "_ss", "oseid", "preview_theme_id"}
KEEP_QUERY_KEYS = {"variant"}

COLLECTIONS = [
    ("전체", "all"),
    ("テント", "tents"),
    ("アクセサリー&ギア", "accessories"),
    ("バッグ&アパレル", "bags"),
    ("タープ", "tarps"),
    ("RE-STORE", "re-store"),
]

EXCEL_COLUMNS = [
    "No.",
    "상품번호",
    "원본 SKU",
    "product_id",
    "variant_id",
    "handle",
    "barcode",
    "상품명",
    "브랜드",
    "가격",
    "정가",
    "할인율",
    "상태",
    "대분류",
    "중분류",
    "카테고리",
    "product_type",
    "색상",
    "사이즈",
    "옵션",
    "상품소개",
    "商品説明",
    "仕様/スペック",
    "サイズ",
    "素材",
    "重量",
    "セット内容/付属品",
    "注意事項",
    "설명 전체",
    "이미지수",
    "상품 URL",
    "대표 이미지 URL",
    "published_at",
    "updated_at",
]

EXCEL_DISPLAY_COLUMNS = [
    "No.",
    "상품번호",
    "원본 SKU",
    "product_id",
    "variant_id",
    "handle",
    "바코드",
    "상품명",
    "브랜드",
    "가격",
    "정가",
    "할인율",
    "상태",
    "대분류",
    "중분류",
    "카테고리",
    "상품유형",
    "색상",
    "사이즈",
    "옵션",
    "상품소개",
    "상품설명",
    "스펙",
    "상세 사이즈",
    "소재",
    "중량",
    "구성품/부속품",
    "주의사항",
    "설명 전체",
    "이미지수",
    "상품 URL",
    "대표 이미지 URL",
    "게시일",
    "수정일",
]

EXCEL_SQL_COLUMNS = [
    "input_row_no",
    "product_code",
    "source_sku",
    "source_product_id",
    "source_variant_id",
    "source_handle",
    "barcode",
    "source_product_name",
    "brand",
    "price_jpy",
    "list_price_jpy",
    "discount_rate",
    "source_status",
    "source_main_category",
    "source_sub_category",
    "source_category",
    "product_type",
    "color",
    "size",
    "option_name",
    "source_intro",
    "source_description",
    "source_spec",
    "source_size_detail",
    "source_material",
    "source_weight",
    "source_included_items",
    "source_caution",
    "source_full_description",
    "image_count",
    "source_url",
    "source_main_image_url",
    "source_published_at",
    "source_updated_at",
]

EXCEL_COLUMNS = EXCEL_DISPLAY_COLUMNS


def compact_text(value: str | None) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def html_to_text(value: str | None) -> str:
    if not value:
        return ""
    soup = BeautifulSoup(value, "lxml")
    return "\n".join(line for line in (compact_text(x) for x in soup.stripped_strings) if line)


def clean_filename(value: str, fallback: str = "item") -> str:
    cleaned = INVALID_FILENAME_RE.sub("_", value or "").strip(" ._")
    return cleaned or fallback


def yen_int(value: object) -> int | None:
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return int(value)
    digits = re.sub(r"[^\d]", "", str(value))
    return int(digits) if digits else None


def price_text(value: object) -> str:
    amount = yen_int(value)
    return f"¥{amount:,}" if amount is not None else ""


def discount_text(price: object, compare_at: object) -> str:
    p = yen_int(price)
    c = yen_int(compare_at)
    if p is None or c is None or c <= 0 or p >= c:
        return ""
    return f"{round((c - p) / c * 100)}% OFF"


def absolute_url(url: str | None, base: str = BASE_URL) -> str:
    if not url:
        return ""
    if url.startswith("//"):
        return "https:" + url
    return urljoin(base, url)


def normalize_product_url(url: str | None) -> str:
    full = absolute_url(url)
    parsed = urlparse(full)
    query_pairs = []
    for key, value in parse_qsl(parsed.query, keep_blank_values=True):
        if key in KEEP_QUERY_KEYS:
            query_pairs.append((key, value))
    return urlunparse(
        (parsed.scheme or "https", parsed.netloc or urlparse(BASE_URL).netloc, parsed.path.rstrip("/"), "", urlencode(query_pairs), "")
    )


def normalize_image_url(url: str | None) -> str:
    full = absolute_url(url)
    if not full:
        return ""
    parsed = urlparse(full)
    if not parsed.netloc:
        return ""
    query_pairs = [(k, v) for k, v in parse_qsl(parsed.query, keep_blank_values=True) if k != "width"]
    return urlunparse((parsed.scheme or "https", parsed.netloc, parsed.path, "", urlencode(query_pairs), ""))


def image_dedupe_key(url: str) -> str:
    parsed = urlparse(normalize_image_url(url))
    return f"{parsed.netloc}{parsed.path}".lower()


def looks_like_product_image(url: str) -> bool:
    value = (url or "").lower()
    if not value:
        return False
    if value.endswith(".svg") or "logo" in value or "icon" in value or "sprite" in value:
        return False
    return "cdn.shopify.com" in value or "/cdn/shop/" in value or "/s/files/" in value


def first_value(value: object) -> str:
    if isinstance(value, list):
        return compact_text(str(value[0])) if value else ""
    if isinstance(value, dict):
        return compact_text(json.dumps(value, ensure_ascii=False))
    return compact_text(str(value)) if value is not None else ""


@dataclass
class ProductRecord:
    key: str
    checked: bool = True
    product_id: str = ""
    variant_id: str = ""
    handle: str = ""
    sku: str = ""
    product_number: str = ""
    barcode: str = ""
    title: str = ""
    brand: str = BRAND_FALLBACK
    price: str = ""
    compare_at_price: str = ""
    discount: str = ""
    status: str = ""
    major_category: str = ""
    middle_category: str = ""
    category: str = ""
    product_type: str = ""
    color: str = ""
    size: str = ""
    option: str = ""
    intro: str = ""
    description: str = ""
    specs: str = ""
    size_text: str = ""
    material: str = ""
    weight: str = ""
    set_contents: str = ""
    caution: str = ""
    full_description: str = ""
    images: list[str] = field(default_factory=list)
    saved_image_count: int = 0
    product_url: str = ""
    representative_image_url: str = ""
    published_at: str = ""
    updated_at: str = ""
    keywords: set[str] = field(default_factory=set)
    enriched: bool = False

    def add_category(self, category: str) -> None:
        if category and category not in self.category.split(" / "):
            self.category = " / ".join([x for x in [self.category, category] if x])

    def add_keyword(self, keyword: str) -> None:
        if keyword:
            self.keywords.add(keyword)

    @property
    def keyword_text(self) -> str:
        return ", ".join(sorted(self.keywords))


class HeimplanetClient:
    def __init__(self, delay: float = DEFAULT_DELAY, timeout: int = DEFAULT_TIMEOUT, log=None):
        self.delay = delay
        self.timeout = timeout
        self.log = log or (lambda message: None)
        self.session = requests.Session()
        self.session.headers.update({"User-Agent": USER_AGENT, "Accept-Language": "ja,en;q=0.8,ko;q=0.7"})

    def _sleep(self) -> None:
        if self.delay > 0:
            time.sleep(self.delay)

    def get(self, url: str) -> requests.Response | None:
        try:
            self._sleep()
            response = self.session.get(url, timeout=self.timeout)
            response.raise_for_status()
            return response
        except requests.RequestException as exc:
            self.log(f"[HTTP] {url} - {exc}")
            return None

    def get_json(self, url: str) -> dict:
        response = self.get(url)
        if not response:
            return {}
        try:
            return response.json()
        except ValueError as exc:
            self.log(f"[JSON] {url} - {exc}")
            return {}

    def fetch_all_products(self, max_pages: int = 5) -> list[dict]:
        products: list[dict] = []
        seen: set[str] = set()
        for page in range(1, max_pages + 1):
            url = f"{BASE_URL}collections/all/products.json?limit=250&page={page}"
            data = self.get_json(url)
            page_products = data.get("products") or []
            if not page_products:
                break
            for product in page_products:
                handle = str(product.get("handle") or product.get("id") or "")
                if handle in seen:
                    continue
                seen.add(handle)
                products.append(product)
            if len(page_products) < 250:
                break
        return products

    def fetch_collection_products(self, handle: str, max_pages: int = 5) -> list[dict]:
        if handle == "all":
            return self.fetch_all_products(max_pages=max_pages)
        products: list[dict] = []
        seen: set[str] = set()
        for page in range(1, max_pages + 1):
            url = f"{BASE_URL}collections/{handle}/products.json?limit=250&page={page}"
            data = self.get_json(url)
            page_products = data.get("products") or []
            if not page_products:
                break
            for product in page_products:
                key = str(product.get("handle") or product.get("id") or "")
                if key in seen:
                    continue
                seen.add(key)
                products.append(product)
            if len(page_products) < 250:
                break
        return products

    def fetch_collections(self) -> list[tuple[str, str, int]]:
        data = self.get_json(f"{BASE_URL}collections.json")
        result = []
        for collection in data.get("collections") or []:
            result.append(
                (
                    compact_text(collection.get("title")),
                    compact_text(collection.get("handle")),
                    int(collection.get("products_count") or 0),
                )
            )
        return result

    def search_product_urls(self, keyword: str) -> list[str]:
        url = f"{BASE_URL}search?q={quote_plus(keyword)}&type=product"
        response = self.get(url)
        if not response:
            return []
        soup = BeautifulSoup(response.text, "lxml")
        urls: list[str] = []
        seen: set[str] = set()
        for href in [a.get("href") for a in soup.select('a[href*="/products/"]')]:
            normalized = normalize_product_url(href)
            match = PRODUCT_RE.search(normalized)
            if not match:
                continue
            key = match.group(1)
            if key not in seen:
                seen.add(key)
                urls.append(normalized)
        return urls

    def fetch_product_json_by_handle(self, handle: str) -> dict:
        return (self.get_json(f"{BASE_URL}products/{handle}.json") or {}).get("product") or {}

    def fetch_product_js_by_handle(self, handle: str) -> dict:
        return self.get_json(f"{BASE_URL}products/{handle}.js")

    def fetch_product_html_by_handle(self, handle: str) -> str:
        response = self.get(f"{BASE_URL}products/{handle}")
        return response.text if response else ""


def status_from_values(available: bool | None, text: str = "", compare_at: object = None, price: object = None) -> str:
    tokens: list[str] = []
    lowered = text.lower()
    if available is True or "instock" in lowered or "カートに追加" in text:
        tokens.append("판매중")
    if available is False or "outofstock" in lowered or "売り切れ" in text or "sold out" in lowered:
        tokens.append("품절")
    if compare_at not in (None, "", 0) and yen_int(price) is not None and yen_int(compare_at) and yen_int(price) < yen_int(compare_at):
        tokens.append("세일")
    if "new" in lowered:
        tokens.append("신상품")
    return " / ".join(dict.fromkeys(tokens)) or "확인필요"


def product_number_from(sku: str, handle: str, product_id: str) -> str:
    raw = compact_text(sku) or compact_text(handle) or compact_text(product_id)
    if not raw:
        raw = "item_" + hashlib.sha1(handle.encode("utf-8")).hexdigest()[:5]
    if raw.upper().startswith("HP-"):
        raw = raw[3:]
    return clean_filename(raw)


def option_parts(variant: dict) -> tuple[str, str, str]:
    values = [compact_text(variant.get(f"option{i}")) for i in range(1, 4)]
    values = [x for x in values if x and x != "Default Title"]
    color = values[0] if values else ""
    size = values[1] if len(values) > 1 else ""
    option = " / ".join(values)
    title = compact_text(variant.get("title"))
    if not option and title and title != "Default Title":
        option = title
        color = title
    return color, size, option


def build_records_from_product(
    product: dict,
    category: str = "",
    keyword: str = "",
    split_variants: bool = False,
) -> list[ProductRecord]:
    handle = compact_text(product.get("handle"))
    product_id = compact_text(str(product.get("id") or ""))
    variants = product.get("variants") or [{}]
    selected_variants = variants if split_variants else variants[:1]
    images = [normalize_image_url(img.get("src")) for img in product.get("images") or [] if isinstance(img, dict)]
    images = dedupe_images(images)
    body_text = html_to_text(product.get("body_html") or product.get("description"))
    records: list[ProductRecord] = []
    for variant in selected_variants:
        sku = compact_text(variant.get("sku"))
        variant_id = compact_text(str(variant.get("id") or ""))
        key = f"{handle}:{variant_id}" if split_variants and variant_id else handle
        color, size, option = option_parts(variant)
        compare_at = variant.get("compare_at_price")
        price = variant.get("price")
        record = ProductRecord(
            key=key,
            product_id=product_id,
            variant_id=variant_id,
            handle=handle,
            sku=sku,
            product_number=product_number_from(sku, handle, product_id),
            barcode=compact_text(variant.get("barcode")),
            title=compact_text(product.get("title")),
            brand=compact_text(product.get("vendor")) or BRAND_FALLBACK,
            price=price_text(price),
            compare_at_price=price_text(compare_at),
            discount=discount_text(price, compare_at),
            status=status_from_values(variant.get("available"), compare_at=compare_at, price=price),
            major_category=category,
            middle_category="",
            category=category,
            product_type=compact_text(product.get("product_type") or product.get("type")),
            color=color,
            size=size,
            option=option,
            intro=body_text,
            description=body_text,
            full_description=body_text,
            images=images.copy(),
            product_url=normalize_product_url(f"{BASE_URL}products/{handle}" + (f"?variant={variant_id}" if variant_id else "")),
            representative_image_url=images[0] if images else "",
            published_at=compact_text(product.get("published_at")),
            updated_at=compact_text(product.get("updated_at")),
        )
        record.add_keyword(keyword)
        records.append(record)
    return records


def dedupe_images(urls: Iterable[str]) -> list[str]:
    result: list[str] = []
    seen: set[str] = set()
    for url in urls:
        normalized = normalize_image_url(url)
        if not looks_like_product_image(normalized):
            continue
        key = image_dedupe_key(normalized)
        if key in seen:
            continue
        seen.add(key)
        result.append(normalized)
    return result


def collect_json_ld(soup: BeautifulSoup) -> list[dict]:
    result: list[dict] = []
    for script in soup.select('script[type="application/ld+json"]'):
        raw = script.string or script.get_text()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        items = data if isinstance(data, list) else [data]
        for item in items:
            if isinstance(item, dict):
                result.append(item)
    return result


def find_jsonld_product(items: list[dict]) -> dict:
    for item in items:
        graph = item.get("@graph")
        if isinstance(graph, list):
            found = find_jsonld_product([x for x in graph if isinstance(x, dict)])
            if found:
                return found
        item_type = item.get("@type")
        if item_type == "Product" or (isinstance(item_type, list) and "Product" in item_type):
            return item
    return {}


def find_breadcrumbs(items: list[dict]) -> list[str]:
    for item in items:
        item_type = item.get("@type")
        if item_type != "BreadcrumbList":
            continue
        crumbs = []
        for elem in item.get("itemListElement") or []:
            if isinstance(elem, dict):
                name = elem.get("name") or (elem.get("item") or {}).get("name") if isinstance(elem.get("item"), dict) else elem.get("name")
                if name:
                    crumbs.append(compact_text(name))
        return crumbs
    return []


SECTION_PATTERNS = {
    "specs": [r"(?:仕様|スペック|Tent Details)\s*[:：]?\s*(.+?)(?=(?:素材|サイズ|重量|収納サイズ|付属品|注意事項)\s*[:：]?|$)"],
    "material": [r"(?:素材|マテリアル)\s*[:：]?\s*(.+?)(?=(?:サイズ|重量|収納サイズ|付属品|注意事項)\s*[:：]?|$)"],
    "weight": [r"(?:重量)\s*[:：]?\s*([^\n。]+)"],
    "size_text": [r"(?:サイズ|寸法|収納サイズ|インナーテント高さ)\s*[:：]?\s*(.+?)(?=(?:素材|重量|付属品|注意事項)\s*[:：]?|$)"],
    "set_contents": [r"(?:付属品|セット内容)\s*[:：]?\s*(.+?)(?=(?:注意事項|素材|重量)\s*[:：]?|$)"],
    "caution": [r"(?:注意事項|ご注意)\s*[:：]?\s*(.+)$"],
}


def extract_sections_from_text(text: str) -> dict[str, str]:
    normalized = "\n".join(compact_text(line) for line in text.splitlines() if compact_text(line))
    result = {key: "" for key in SECTION_PATTERNS}
    for key, patterns in SECTION_PATTERNS.items():
        for pattern in patterns:
            match = re.search(pattern, normalized, flags=re.I | re.S)
            if match:
                result[key] = compact_text(match.group(1))
                break
    return result


def enrich_record(client: HeimplanetClient, record: ProductRecord) -> ProductRecord:
    if record.enriched or not record.handle:
        return record

    product_json = client.fetch_product_json_by_handle(record.handle)
    if product_json:
        rebuilt = build_records_from_product(product_json, record.category, split_variants=True)
        replacement = None
        for candidate in rebuilt:
            if record.variant_id and candidate.variant_id == record.variant_id:
                replacement = candidate
                break
        replacement = replacement or (rebuilt[0] if rebuilt else None)
        if replacement:
            preserved_checked = record.checked
            preserved_keywords = record.keywords.copy()
            preserved_category = record.category
            record.__dict__.update(replacement.__dict__)
            record.checked = preserved_checked
            record.keywords = preserved_keywords
            if preserved_category:
                record.add_category(preserved_category)

    product_js = client.fetch_product_js_by_handle(record.handle)
    if product_js:
        if not record.description:
            record.description = html_to_text(product_js.get("description"))
        media_images = []
        for media in product_js.get("media") or []:
            if isinstance(media, dict):
                if media.get("media_type") == "image":
                    media_images.append(media.get("src") or (media.get("preview_image") or {}).get("src"))
                elif media.get("media_type") == "video":
                    for source in media.get("sources") or []:
                        if isinstance(source, dict) and source.get("url"):
                            media_images.append((media.get("preview_image") or {}).get("src"))
        record.images = dedupe_images([*record.images, *media_images])

    html = client.fetch_product_html_by_handle(record.handle)
    if html:
        soup = BeautifulSoup(html, "lxml")
        jsonld_items = collect_json_ld(soup)
        product_ld = find_jsonld_product(jsonld_items)
        if product_ld:
            record.title = record.title or compact_text(product_ld.get("name"))
            record.description = record.description or compact_text(product_ld.get("description"))
            record.sku = record.sku or compact_text(product_ld.get("sku"))
            brand = product_ld.get("brand")
            if isinstance(brand, dict):
                record.brand = record.brand or compact_text(brand.get("name"))
            offers = product_ld.get("offers")
            if isinstance(offers, list):
                offers = offers[0] if offers else {}
            if isinstance(offers, dict):
                record.status = status_from_values(None, compact_text(offers.get("availability"))) or record.status
                if not record.price:
                    record.price = price_text(offers.get("price"))
            images = product_ld.get("image")
            if isinstance(images, str):
                record.images = dedupe_images([*record.images, images])
            elif isinstance(images, list):
                record.images = dedupe_images([*record.images, *[first_value(x) for x in images]])

        crumbs = find_breadcrumbs(jsonld_items)
        if crumbs:
            record.major_category = crumbs[0] if len(crumbs) >= 1 else record.major_category
            record.middle_category = crumbs[1] if len(crumbs) >= 2 else record.middle_category

        og_image = soup.select_one('meta[property="og:image"], meta[property="og:image:secure_url"]')
        if og_image and og_image.get("content"):
            record.images = dedupe_images([*record.images, og_image.get("content")])
        html_images = []
        for img in soup.select("img"):
            html_images.append(img.get("src"))
            srcset = img.get("srcset") or ""
            for candidate in srcset.split(","):
                html_images.append(candidate.strip().split(" ")[0])
        record.images = dedupe_images([*record.images, *html_images])

        main = soup.select_one("main") or soup.body or soup
        page_text = "\n".join(main.stripped_strings)
        sections = extract_sections_from_text(page_text)
        record.specs = record.specs or sections["specs"]
        record.material = record.material or sections["material"]
        record.weight = record.weight or sections["weight"]
        record.size_text = record.size_text or sections["size_text"]
        record.set_contents = record.set_contents or sections["set_contents"]
        record.caution = record.caution or sections["caution"]
        if not record.full_description:
            record.full_description = "\n".join(x for x in [record.intro, record.description, record.specs] if x)

    record.images = dedupe_images(record.images)
    record.representative_image_url = record.images[0] if record.images else record.representative_image_url
    if record.sku and not record.product_number:
        record.product_number = product_number_from(record.sku, record.handle, record.product_id)
    record.enriched = True
    return record


def record_to_excel_row(index: int, record: ProductRecord) -> list[object]:
    return [
        index,
        record.product_number,
        record.sku,
        record.product_id,
        record.variant_id,
        record.handle,
        record.barcode,
        record.title,
        record.brand,
        record.price,
        record.compare_at_price,
        record.discount,
        record.status,
        record.major_category,
        record.middle_category,
        record.category,
        record.product_type,
        record.color,
        record.size,
        record.option,
        record.intro,
        record.description,
        record.specs,
        record.size_text,
        record.material,
        record.weight,
        record.set_contents,
        record.caution,
        record.full_description,
        record.saved_image_count,
        record.product_url,
        record.representative_image_url,
        record.published_at,
        record.updated_at,
    ]


def save_records_to_excel(
    client: HeimplanetClient,
    records: list[ProductRecord],
    output_dir: Path,
    split_variant_folder: bool,
    download_images: bool,
    log,
) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    for index, record in enumerate(records, 1):
        log(f"[상세] {index}/{len(records)} {record.title or record.handle}")
        enrich_record(client, record)

    if download_images:
        for record in records:
            folder_name = record.product_number
            if split_variant_folder and record.variant_id:
                folder_name = f"{folder_name}_{record.variant_id}"
            product_dir = output_dir / clean_filename(folder_name)
            product_dir.mkdir(parents=True, exist_ok=True)
            saved_count = 0
            for i, image_url in enumerate(record.images):
                suffix = "" if i == 0 else f"_{i}"
                image_path = product_dir / f"{clean_filename(record.product_number)}{suffix}.jpg"
                try:
                    response = client.get(image_url)
                    if not response:
                        continue
                    image_path.write_bytes(response.content)
                    saved_count += 1
                except OSError as exc:
                    log(f"[이미지] {image_url} - {exc}")
            record.saved_image_count = saved_count
    else:
        for record in records:
            record.saved_image_count = 0

    wb = Workbook()
    ws = wb.active
    ws.title = "products"
    ws.append(EXCEL_DISPLAY_COLUMNS)
    ws.append(EXCEL_SQL_COLUMNS)
    ws.freeze_panes = "A3"
    header_fill = PatternFill("solid", fgColor="222222")
    for cell in ws[1]:
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sql_fill = PatternFill("solid", fgColor="E8E5DD")
    for cell in ws[2]:
        cell.font = Font(color="222222", bold=True)
        cell.fill = sql_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for idx, record in enumerate(records, 1):
        ws.append(record_to_excel_row(idx, record))

    widths = {
        "A": 6,
        "B": 22,
        "C": 18,
        "H": 38,
        "I": 18,
        "J": 12,
        "K": 12,
        "M": 16,
        "P": 24,
        "U": 42,
        "V": 42,
        "W": 42,
        "AC": 52,
        "AE": 48,
        "AF": 48,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=3):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    stamp = datetime.now().strftime("%y%m%d%H%M")
    xlsx_path = output_dir / f"products_{stamp}.xlsx"
    wb.save(xlsx_path)
    return xlsx_path


class HeimplanetCrawlerApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1320x820")
        self.minsize(1100, 700)
        self.ui_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.product_records: dict[str, ProductRecord] = {}
        self.link_records: dict[str, ProductRecord] = {}
        self.search_records: dict[str, ProductRecord] = {}
        self.collection_var = tk.StringVar(value="전체")
        self.base_url_var = tk.StringVar(value=BASE_URL)
        self.max_pages_var = tk.IntVar(value=5)
        self.delay_var = tk.DoubleVar(value=DEFAULT_DELAY)
        self.timeout_var = tk.IntVar(value=DEFAULT_TIMEOUT)
        self.split_variants_var = tk.BooleanVar(value=False)
        self.download_images_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="준비됨")
        self.progress_var = tk.DoubleVar(value=0)
        self._build_style()
        self._build_ui()
        self.after(100, self._drain_ui_queue)

    def _build_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), background="#F7F6F2")
        style.configure("TFrame", background="#F7F6F2")
        style.configure("TLabelframe", background="#F7F6F2")
        style.configure("TLabelframe.Label", background="#F7F6F2", foreground="#111111", font=("Segoe UI", 10, "bold"))
        style.configure("TLabel", background="#F7F6F2", foreground="#222222")
        style.configure("TButton", padding=(10, 6))
        style.configure("Accent.TButton", background="#355E3B", foreground="#FFFFFF", font=("Segoe UI", 10, "bold"))
        style.map("Accent.TButton", background=[("active", "#2E4F33")], foreground=[("active", "#FFFFFF")])
        style.configure("Treeview", rowheight=28, font=("Segoe UI", 9), background="#FFFFFF", fieldbackground="#FFFFFF")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#E8E5DD", foreground="#111111")
        style.configure("Horizontal.TProgressbar", troughcolor="#E8E5DD", background="#355E3B")

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        top = ttk.Frame(root)
        top.pack(fill="x", pady=(0, 8))
        ttk.Label(top, text="공유 URL").pack(side="left")
        ttk.Entry(top, textvariable=self.base_url_var, width=52).pack(side="left", padx=(8, 12))
        ttk.Label(top, text="최대 페이지").pack(side="left")
        ttk.Spinbox(top, textvariable=self.max_pages_var, from_=1, to=50, width=5).pack(side="left", padx=(6, 12))
        ttk.Label(top, text="delay").pack(side="left")
        ttk.Spinbox(top, textvariable=self.delay_var, from_=0.0, to=10.0, increment=0.1, width=6).pack(side="left", padx=(6, 12))
        ttk.Label(top, text="timeout").pack(side="left")
        ttk.Spinbox(top, textvariable=self.timeout_var, from_=3, to=120, width=6).pack(side="left", padx=(6, 12))
        ttk.Checkbutton(top, text="옵션별 행 분리", variable=self.split_variants_var).pack(side="left", padx=(4, 12))
        ttk.Checkbutton(top, text="이미지 저장", variable=self.download_images_var).pack(side="left")

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True)
        self._build_collect_tab()
        self._build_links_tab()
        self._build_search_tab()
        self._build_settings_tab()

        bottom = ttk.Frame(root)
        bottom.pack(fill="x", pady=(8, 0))
        ttk.Label(bottom, textvariable=self.status_var).pack(side="left")
        ttk.Progressbar(bottom, variable=self.progress_var, maximum=100, length=220).pack(side="right")

    def _build_collect_tab(self) -> None:
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text="상품 수집")

        bar = ttk.Frame(tab)
        bar.pack(fill="x")
        ttk.Label(bar, text="분류").pack(side="left")
        self.category_combo = ttk.Combobox(bar, textvariable=self.collection_var, values=[x[0] for x in COLLECTIONS], state="readonly", width=24)
        self.category_combo.pack(side="left", padx=(8, 8))
        ttk.Button(bar, text="상품 URL 갱신", command=self.update_collections).pack(side="left", padx=4)
        ttk.Button(bar, text="전체 상품 수집", style="Accent.TButton", command=self.collect_all_products).pack(side="left", padx=4)
        ttk.Button(bar, text="선택 분류 수집", command=self.collect_selected_collection).pack(side="left", padx=4)
        ttk.Button(bar, text="리스트 클리어", command=lambda: self.clear_records("products")).pack(side="left", padx=4)
        ttk.Button(bar, text="상품 목록 엑셀 저장", command=lambda: self.save_tab("products")).pack(side="left", padx=4)
        ttk.Button(bar, text="전체 선택", command=lambda: self.set_all_checked("products", True)).pack(side="left", padx=(16, 4))
        ttk.Button(bar, text="전체 해제", command=lambda: self.set_all_checked("products", False)).pack(side="left", padx=4)

        filter_bar = ttk.Frame(tab)
        filter_bar.pack(fill="x", pady=6)
        ttk.Label(filter_bar, text="필터").pack(side="left")
        self.product_filter_var = tk.StringVar()
        self.product_filter_var.trace_add("write", lambda *_: self.refresh_tree("products"))
        ttk.Entry(filter_bar, textvariable=self.product_filter_var, width=42).pack(side="left", padx=8)

        self.product_tree = self._make_tree(
            tab,
            ("check", "no", "thumb", "number", "title", "brand", "price", "compare", "discount", "status", "option", "category", "url"),
            ("체크", "No.", "썸네일", "상품번호", "상품명", "브랜드", "가격", "정가", "할인율", "상태", "색상/옵션", "카테고리", "URL"),
        )
        self.product_log = self._make_log(tab)

    def _build_links_tab(self) -> None:
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text="링크 관리")

        input_frame = ttk.LabelFrame(tab, text="수동 상품 URL 추가", padding=8)
        input_frame.pack(fill="x")
        self.links_text = tk.Text(input_frame, height=4, wrap="none")
        self.links_text.pack(fill="x", expand=True)
        bar = ttk.Frame(tab)
        bar.pack(fill="x", pady=6)
        ttk.Button(bar, text="URL 추가", command=self.add_manual_urls).pack(side="left", padx=4)
        ttk.Button(bar, text="추가 후 상세 수집", style="Accent.TButton", command=self.add_and_enrich_manual_urls).pack(side="left", padx=4)
        ttk.Button(bar, text="입력 비우기", command=lambda: self.links_text.delete("1.0", "end")).pack(side="left", padx=4)
        ttk.Button(bar, text="전체 선택", command=lambda: self.set_all_checked("links", True)).pack(side="left", padx=(16, 4))
        ttk.Button(bar, text="전체 해제", command=lambda: self.set_all_checked("links", False)).pack(side="left", padx=4)
        ttk.Button(bar, text="체크 상세 수집", style="Accent.TButton", command=lambda: self.enrich_tab("links")).pack(side="left", padx=4)
        ttk.Button(bar, text="선택 페이지 열기", command=lambda: self.open_selected("links")).pack(side="left", padx=4)
        ttk.Button(bar, text="결과 지우기", command=lambda: self.clear_records("links")).pack(side="left", padx=4)
        ttk.Button(bar, text="링크 결과 엑셀 저장", command=lambda: self.save_tab("links")).pack(side="left", padx=4)

        self.link_tree = self._make_tree(
            tab,
            ("check", "no", "title", "brand", "status", "category", "url"),
            ("체크", "No.", "상품명", "브랜드", "상태", "카테고리", "URL"),
        )

    def _build_search_tab(self) -> None:
        tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(tab, text="키워드 검색")

        bar = ttk.Frame(tab)
        bar.pack(fill="x")
        ttk.Label(bar, text="키워드").pack(side="left")
        self.keyword_var = tk.StringVar()
        ttk.Entry(bar, textvariable=self.keyword_var, width=38).pack(side="left", padx=8)
        ttk.Button(bar, text="키워드 검색", style="Accent.TButton", command=self.search_keyword).pack(side="left", padx=4)
        ttk.Button(bar, text="검색어 지우기", command=lambda: self.keyword_var.set("")).pack(side="left", padx=4)
        ttk.Button(bar, text="결과 지우기", command=lambda: self.clear_records("search")).pack(side="left", padx=4)
        ttk.Button(bar, text="전체 선택", command=lambda: self.set_all_checked("search", True)).pack(side="left", padx=(16, 4))
        ttk.Button(bar, text="전체 해제", command=lambda: self.set_all_checked("search", False)).pack(side="left", padx=4)
        ttk.Button(bar, text="체크 상세 수집", style="Accent.TButton", command=lambda: self.enrich_tab("search")).pack(side="left", padx=4)
        ttk.Button(bar, text="선택 페이지 열기", command=lambda: self.open_selected("search")).pack(side="left", padx=4)
        ttk.Button(bar, text="검색 결과 엑셀 저장", command=lambda: self.save_tab("search")).pack(side="left", padx=4)

        self.search_tree = self._make_tree(
            tab,
            ("check", "no", "thumb", "number", "title", "brand", "price", "status", "option", "keyword", "url"),
            ("체크", "No.", "썸네일", "상품번호", "상품명", "브랜드", "가격", "상태", "색상/옵션", "키워드", "URL"),
        )
        self.search_log = self._make_log(tab)

    def _build_settings_tab(self) -> None:
        tab = ttk.Frame(self.notebook, padding=12)
        self.notebook.add(tab, text="저장 / 설정")
        text = (
            "HEIMPLANET 전체 상품 수집 기본 경로\n"
            "https://heimplanet.store/collections/all/products.json?limit=250\n\n"
            "상세 저장 시 /products/{handle}.json, /products/{handle}.js, HTML을 함께 확인합니다.\n"
            "robots.txt 기준으로 cart, checkout, account, orders 영역은 수집하지 않습니다."
        )
        ttk.Label(tab, text=text, justify="left").pack(anchor="w")
        ttk.Button(tab, text="선택 탭 저장 위치 지정 후 저장", style="Accent.TButton", command=self.save_current_tab).pack(anchor="w", pady=16)
        self.settings_log = self._make_log(tab)

    def _make_tree(self, parent: ttk.Frame, columns: tuple[str, ...], headings: tuple[str, ...]) -> ttk.Treeview:
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True, pady=(6, 6))
        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="extended")
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        widths = {
            "check": 56,
            "no": 56,
            "thumb": 80,
            "number": 140,
            "title": 280,
            "brand": 120,
            "price": 100,
            "compare": 100,
            "discount": 90,
            "status": 110,
            "option": 150,
            "category": 180,
            "keyword": 180,
            "url": 360,
        }
        for col, heading in zip(columns, headings):
            tree.heading(col, text=heading)
            tree.column(col, width=widths.get(col, 120), minwidth=50, stretch=col in {"title", "url", "category"})
        tree.bind("<Double-1>", lambda event, t=tree: self.toggle_tree_item(t))
        return tree

    def _make_log(self, parent: ttk.Frame) -> tk.Text:
        log = tk.Text(parent, height=7, wrap="word", bg="#111111", fg="#F4F0E8", insertbackground="#F4F0E8")
        log.pack(fill="x")
        return log

    def make_client(self, log_target: str = "products") -> HeimplanetClient:
        return HeimplanetClient(
            delay=float(self.delay_var.get()),
            timeout=int(self.timeout_var.get()),
            log=lambda message: self.queue_log(log_target, message),
        )

    def queue_log(self, target: str, message: str) -> None:
        self.ui_queue.put(("log", (target, message)))

    def queue_status(self, message: str, progress: float | None = None) -> None:
        self.ui_queue.put(("status", (message, progress)))

    def _drain_ui_queue(self) -> None:
        try:
            while True:
                action, payload = self.ui_queue.get_nowait()
                if action == "log":
                    target, message = payload
                    self._append_log(target, str(message))
                elif action == "status":
                    message, progress = payload
                    self.status_var.set(str(message))
                    if progress is not None:
                        self.progress_var.set(float(progress))
                elif action == "refresh":
                    self.refresh_tree(str(payload))
                elif action == "message":
                    title, message = payload
                    messagebox.showinfo(str(title), str(message))
        except queue.Empty:
            pass
        self.after(100, self._drain_ui_queue)

    def _append_log(self, target: str, message: str) -> None:
        widget = {
            "products": getattr(self, "product_log", None),
            "search": getattr(self, "search_log", None),
            "links": getattr(self, "settings_log", None),
            "settings": getattr(self, "settings_log", None),
        }.get(target) or getattr(self, "settings_log", None)
        if widget:
            widget.insert("end", f"{datetime.now().strftime('%H:%M:%S')} {message}\n")
            widget.see("end")

    def run_worker(self, func) -> None:
        threading.Thread(target=func, daemon=True).start()

    def update_collections(self) -> None:
        def worker() -> None:
            client = self.make_client("products")
            self.queue_status("컬렉션 확인 중...", 10)
            collections = client.fetch_collections()
            for title, handle, count in collections:
                self.queue_log("products", f"[컬렉션] {title} ({handle}) {count}개")
            self.queue_status("컬렉션 확인 완료", 100)

        self.run_worker(worker)

    def collect_all_products(self) -> None:
        self.collect_collection("전체", "all")

    def collect_selected_collection(self) -> None:
        display = self.collection_var.get()
        handle = next((h for name, h in COLLECTIONS if name == display), "all")
        self.collect_collection(display, handle)

    def collect_collection(self, display: str, handle: str) -> None:
        def worker() -> None:
            client = self.make_client("products")
            self.queue_status(f"{display} 수집 중...", 5)
            products = client.fetch_collection_products(handle, max_pages=int(self.max_pages_var.get()))
            self.queue_log("products", f"[수집] {display}: {len(products)}개 상품")
            for index, product in enumerate(products, 1):
                records = build_records_from_product(product, category=display, split_variants=bool(self.split_variants_var.get()))
                for record in records:
                    existing = self.product_records.get(record.key)
                    if existing:
                        existing.add_category(display)
                    else:
                        self.product_records[record.key] = record
                self.queue_status(f"{display} 수집 중... {index}/{len(products)}", 5 + index / max(len(products), 1) * 90)
            self.ui_queue.put(("refresh", "products"))
            self.queue_status(f"{display} 수집 완료: {len(products)}개", 100)

        self.run_worker(worker)

    def add_manual_urls(self) -> None:
        self._add_manual_urls(enrich=False)

    def add_and_enrich_manual_urls(self) -> None:
        self._add_manual_urls(enrich=True)

    def _add_manual_urls(self, enrich: bool) -> None:
        raw = self.links_text.get("1.0", "end")
        urls = [normalize_product_url(line.strip()) for line in raw.splitlines() if line.strip()]
        handles = []
        for url in urls:
            match = PRODUCT_RE.search(url)
            if match:
                handles.append(match.group(1))
        if not handles:
            messagebox.showwarning(APP_NAME, "추가할 상품 URL이 없습니다.")
            return

        def worker() -> None:
            client = self.make_client("links")
            for index, handle in enumerate(dict.fromkeys(handles), 1):
                data = client.fetch_product_json_by_handle(handle)
                if not data:
                    continue
                for record in build_records_from_product(data, category="수동 URL", split_variants=bool(self.split_variants_var.get())):
                    if enrich:
                        enrich_record(client, record)
                    self.link_records[record.key] = record
                self.queue_status(f"수동 URL 처리 중... {index}/{len(handles)}", index / max(len(handles), 1) * 100)
            self.ui_queue.put(("refresh", "links"))
            self.queue_status("수동 URL 추가 완료", 100)

        self.run_worker(worker)

    def search_keyword(self) -> None:
        keyword = compact_text(self.keyword_var.get())
        if not keyword:
            messagebox.showwarning(APP_NAME, "검색어를 입력하세요.")
            return

        def worker() -> None:
            client = self.make_client("search")
            self.queue_log("search", f"[검색] {keyword}")
            urls = client.search_product_urls(keyword)
            self.queue_log("search", f"[검색] {keyword}: {len(urls)}개 URL")
            for index, url in enumerate(urls, 1):
                match = PRODUCT_RE.search(url)
                if not match:
                    continue
                data = client.fetch_product_json_by_handle(match.group(1))
                for record in build_records_from_product(data, keyword=keyword, split_variants=bool(self.split_variants_var.get())):
                    existing = self.search_records.get(record.key)
                    if existing:
                        existing.add_keyword(keyword)
                    else:
                        self.search_records[record.key] = record
                self.queue_status(f"키워드 검색 처리 중... {index}/{len(urls)}", index / max(len(urls), 1) * 100)
            self.ui_queue.put(("refresh", "search"))
            self.queue_status("키워드 검색 완료", 100)

        self.run_worker(worker)

    def enrich_tab(self, tab: str) -> None:
        records = self.get_selected_or_checked_records(tab, checked_only=True)
        if not records:
            messagebox.showwarning(APP_NAME, "상세 수집할 체크 상품이 없습니다.")
            return

        def worker() -> None:
            client = self.make_client(tab)
            for index, record in enumerate(records, 1):
                self.queue_status(f"상세 수집 중... {index}/{len(records)}", index / max(len(records), 1) * 100)
                enrich_record(client, record)
            self.ui_queue.put(("refresh", tab))
            self.queue_status("상세 수집 완료", 100)

        self.run_worker(worker)

    def save_current_tab(self) -> None:
        selected = self.notebook.tab(self.notebook.select(), "text")
        tab = "products"
        if selected == "링크 관리":
            tab = "links"
        elif selected == "키워드 검색":
            tab = "search"
        self.save_tab(tab)

    def save_tab(self, tab: str) -> None:
        records = self.get_selected_or_checked_records(tab, checked_only=True)
        if not records:
            records = list(self.records_for_tab(tab).values())
        if not records:
            messagebox.showwarning(APP_NAME, "저장할 상품이 없습니다.")
            return
        output = filedialog.askdirectory(title="저장 위치 선택")
        if not output:
            return
        output_dir = Path(output)

        def worker() -> None:
            client = self.make_client(tab)
            try:
                path = save_records_to_excel(
                    client,
                    records,
                    output_dir,
                    split_variant_folder=bool(self.split_variants_var.get()),
                    download_images=bool(self.download_images_var.get()),
                    log=lambda message: self.queue_log(tab, message),
                )
                self.queue_status(f"저장 완료: {path}", 100)
                self.ui_queue.put(("message", ("저장 완료", str(path))))
            except Exception as exc:  # keep GUI alive on unexpected save errors
                self.queue_log(tab, f"[저장 오류] {exc}")
                self.queue_status("저장 실패", 0)

        self.run_worker(worker)

    def open_selected(self, tab: str) -> None:
        tree = self.tree_for_tab(tab)
        item = tree.focus()
        if not item:
            return
        record = self.records_for_tab(tab).get(item)
        if record and record.product_url:
            webbrowser.open(record.product_url)

    def clear_records(self, tab: str) -> None:
        self.records_for_tab(tab).clear()
        self.refresh_tree(tab)

    def set_all_checked(self, tab: str, checked: bool) -> None:
        for record in self.records_for_tab(tab).values():
            record.checked = checked
        self.refresh_tree(tab)

    def toggle_tree_item(self, tree: ttk.Treeview) -> None:
        item = tree.focus()
        if not item:
            return
        for records in (self.product_records, self.link_records, self.search_records):
            if item in records:
                records[item].checked = not records[item].checked
                break
        if tree is self.product_tree:
            self.refresh_tree("products")
        elif tree is self.link_tree:
            self.refresh_tree("links")
        else:
            self.refresh_tree("search")

    def records_for_tab(self, tab: str) -> dict[str, ProductRecord]:
        if tab == "links":
            return self.link_records
        if tab == "search":
            return self.search_records
        return self.product_records

    def tree_for_tab(self, tab: str) -> ttk.Treeview:
        if tab == "links":
            return self.link_tree
        if tab == "search":
            return self.search_tree
        return self.product_tree

    def get_selected_or_checked_records(self, tab: str, checked_only: bool = False) -> list[ProductRecord]:
        records = self.records_for_tab(tab)
        checked = [r for r in records.values() if r.checked]
        if checked_only:
            return checked
        tree = self.tree_for_tab(tab)
        selected = [records[item] for item in tree.selection() if item in records]
        return selected or checked

    def refresh_tree(self, tab: str) -> None:
        tree = self.tree_for_tab(tab)
        records = list(self.records_for_tab(tab).values())
        tree.delete(*tree.get_children())
        filter_text = ""
        if tab == "products":
            filter_text = compact_text(self.product_filter_var.get()).lower()
        visible = []
        for record in records:
            haystack = " ".join([record.title, record.product_number, record.category, record.product_type, record.product_url]).lower()
            if filter_text and filter_text not in haystack:
                continue
            visible.append(record)
        for index, record in enumerate(visible, 1):
            values = self.tree_values(tab, index, record)
            tree.insert("", "end", iid=record.key, values=values)
        self.status_var.set(f"{tab}: {len(visible)}개 표시 / {len(records)}개")

    def tree_values(self, tab: str, index: int, record: ProductRecord) -> tuple[object, ...]:
        check = "[x]" if record.checked else "[ ]"
        if tab == "links":
            return (check, index, record.title, record.brand, record.status, record.category, record.product_url)
        if tab == "search":
            return (
                check,
                index,
                "img" if record.representative_image_url else "",
                record.product_number,
                record.title,
                record.brand,
                record.price,
                record.status,
                record.option,
                record.keyword_text,
                record.product_url,
            )
        return (
            check,
            index,
            "img" if record.representative_image_url else "",
            record.product_number,
            record.title,
            record.brand,
            record.price,
            record.compare_at_price,
            record.discount,
            record.status,
            record.option,
            record.category,
            record.product_url,
        )


def main() -> None:
    app = HeimplanetCrawlerApp()
    app.mainloop()


if __name__ == "__main__":
    main()
