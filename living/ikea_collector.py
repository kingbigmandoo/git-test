import json
import os
import time
from typing import Any
from urllib.parse import urljoin, urlparse

import pandas as pd
from playwright.sync_api import sync_playwright


# --------------------------------------------------
# 기본 설정
# --------------------------------------------------

CATEGORY_NAME = "HOME_FRAGRANCE"

CATEGORY_URL = (
    "https://www.ikea.com/kr/en/cat/"
    "home-fragrance-42926/"
)
# 여기에서 셋팅 하시면 됩니다 

MAX_PRODUCTS = 100   
OUTPUT_FOLDER = "output"
OUTPUT_EXCEL_FILE = "ikea_home_fragrance_products.xlsx"
OUTPUT_CSV_FILE = "ikea_home_fragrance_products.csv"


# --------------------------------------------------
# JSON-LD에서 상품 정보 찾기
# --------------------------------------------------

def find_product_data(data: Any) -> dict | None:
    """JSON-LD 안에서 @type이 Product인 데이터를 찾습니다."""

    if isinstance(data, dict):
        data_type = data.get("@type")

        if data_type == "Product":
            return data

        if isinstance(data_type, list) and "Product" in data_type:
            return data

        for value in data.values():
            result = find_product_data(value)
            if result:
                return result

    elif isinstance(data, list):
        for item in data:
            result = find_product_data(item)
            if result:
                return result

    return None


# --------------------------------------------------
# 가격 정리
# --------------------------------------------------

def clean_price(value: Any) -> int:
    """가격을 숫자만 남겨 정수로 변환합니다."""

    if value is None:
        return 0

    numbers_only = "".join(
        character
        for character in str(value)
        if character.isdigit()
    )

    return int(numbers_only) if numbers_only else 0


# --------------------------------------------------
# 이미지 주소 처리
# --------------------------------------------------

def normalize_url(value: Any, base_url: str) -> str:
    """상대 주소와 // 주소를 완전한 https 주소로 바꿉니다."""

    if not isinstance(value, str):
        return ""

    value = value.strip()

    if not value or value.startswith("data:"):
        return ""

    if value.startswith("//"):
        return f"https:{value}"

    return urljoin(base_url, value)


def looks_like_image_url(url: str) -> bool:
    """
    URL이 상품 페이지가 아니라 실제 이미지 주소인지 확인합니다.

    이케아 이미지는 보통 /images/ 경로 또는
    jpg, jpeg, png, webp, avif 확장자를 포함합니다.
    """

    if not url:
        return False

    parsed = urlparse(url)
    path = parsed.path.lower()

    # 상품 상세페이지 주소는 이미지로 인정하지 않습니다.
    if "/p/" in path and "/images/" not in path:
        return False

    image_extensions = (
        ".jpg",
        ".jpeg",
        ".png",
        ".webp",
        ".avif",
        ".gif",
    )

    return (
        "/images/" in path
        or "/image/" in path
        or path.endswith(image_extensions)
    )


def extract_image_from_value(
    image_value: Any,
    base_url: str
) -> str:
    """
    JSON-LD의 image 값이 문자열, 리스트, 딕셔너리 중
    어떤 구조로 들어와도 실제 이미지 URL을 찾습니다.
    """

    if isinstance(image_value, str):
        candidate = normalize_url(image_value, base_url)
        return candidate if looks_like_image_url(candidate) else ""

    if isinstance(image_value, list):
        for item in image_value:
            candidate = extract_image_from_value(item, base_url)
            if candidate:
                return candidate
        return ""

    if isinstance(image_value, dict):
        # 사이트마다 이미지 URL 키가 다를 수 있어 여러 키를 확인합니다.
        image_keys = (
            "contentUrl",
            "url",
            "thumbnailUrl",
            "src",
            "image",
        )

        for key in image_keys:
            if key not in image_value:
                continue

            candidate = extract_image_from_value(
                image_value.get(key),
                base_url
            )

            if candidate:
                return candidate

    return ""


def get_meta_content(page, selector: str) -> str:
    """meta 태그의 content 값을 안전하게 가져옵니다."""

    locator = page.locator(selector)

    if locator.count() == 0:
        return ""

    return locator.first.get_attribute("content") or ""


def get_srcset_largest_url(srcset: str, base_url: str) -> str:
    """srcset에서 가장 큰 이미지 후보인 마지막 주소를 가져옵니다."""

    if not srcset:
        return ""

    items = [item.strip() for item in srcset.split(",") if item.strip()]

    for item in reversed(items):
        raw_url = item.split()[0]
        candidate = normalize_url(raw_url, base_url)

        if looks_like_image_url(candidate):
            return candidate

    return ""


def collect_product_image_url(
    page,
    product_data: dict,
    product_url: str
) -> str:
    """
    실제 상품 이미지 링크를 다음 순서로 찾습니다.

    1. JSON-LD의 image
    2. og:image
    3. twitter:image
    4. 상품 영역의 img src/srcset
    """

    # 1. JSON-LD 이미지
    image_url = extract_image_from_value(
        product_data.get("image"),
        product_url
    )

    if image_url:
        return image_url

    # 2~3. SNS 공유용 대표 이미지
    meta_selectors = (
        "meta[property='og:image']",
        "meta[property='og:image:secure_url']",
        "meta[name='twitter:image']",
        "meta[name='twitter:image:src']",
    )

    for selector in meta_selectors:
        candidate = normalize_url(
            get_meta_content(page, selector),
            product_url
        )

        if looks_like_image_url(candidate):
            return candidate

    # 4. 화면에 표시된 상품 이미지
    image_locators = page.locator(
        "main img[src*='/images/'], "
        "main img[srcset*='/images/'], "
        "img[src*='/images/products/'], "
        "img[srcset*='/images/products/']"
    )

    for index in range(min(image_locators.count(), 30)):
        image = image_locators.nth(index)

        src = image.get_attribute("src") or ""
        candidate = normalize_url(src, product_url)

        if looks_like_image_url(candidate):
            return candidate

        srcset = image.get_attribute("srcset") or ""
        candidate = get_srcset_largest_url(srcset, product_url)

        if candidate:
            return candidate

    return ""


# --------------------------------------------------
# 카테고리 페이지에서 상품 링크 수집
# --------------------------------------------------

def collect_product_links(page) -> list[str]:
    """이케아 카테고리 페이지에서 /p/ 상품 링크를 수집합니다."""

    print("카테고리 페이지를 여는 중입니다.")

    page.goto(
        CATEGORY_URL,
        wait_until="domcontentloaded",
        timeout=60000
    )

    page.wait_for_timeout(5000)

    product_urls: list[str] = []
    previous_count = 0
    unchanged_count = 0

    for scroll_index in range(30):
        page.mouse.wheel(0, 3000)
        page.wait_for_timeout(1500)

        links = page.locator("a[href*='/p/']")

        for index in range(links.count()):
            href = links.nth(index).get_attribute("href")

            if not href:
                continue

            href = urljoin(CATEGORY_URL, href)
            href = href.split("?")[0]

            if href not in product_urls:
                product_urls.append(href)

            if len(product_urls) >= MAX_PRODUCTS:
                break

        current_count = len(product_urls)

        print(
            f"스크롤 {scroll_index + 1}회: "
            f"상품 링크 {current_count}개"
        )

        if current_count >= MAX_PRODUCTS:
            break

        if current_count == previous_count:
            unchanged_count += 1
        else:
            unchanged_count = 0

        previous_count = current_count

        if unchanged_count >= 5:
            print("추가로 불러올 상품이 없어 링크 수집을 종료합니다.")
            break

    return product_urls[:MAX_PRODUCTS]


# --------------------------------------------------
# 상품 페이지에서 데이터 수집
# --------------------------------------------------

def collect_product_detail(page, product_url: str) -> dict | None:
    """상품 상세페이지에서 상품 정보와 실제 이미지 링크를 수집합니다."""

    try:
        page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=60000
        )

        page.wait_for_timeout(2500)

        scripts = page.locator("script[type='application/ld+json']")

        for index in range(scripts.count()):
            script_text = scripts.nth(index).text_content()

            if not script_text:
                continue

            try:
                json_data = json.loads(script_text)
            except json.JSONDecodeError:
                continue

            product_data = find_product_data(json_data)

            if not product_data:
                continue

            offer = product_data.get("offers", {})

            if isinstance(offer, list):
                offer = offer[0] if offer else {}

            if not isinstance(offer, dict):
                offer = {}

            product_name = product_data.get("name", "")
            description = product_data.get("description", "")

            # 핵심 수정: 상품 페이지가 아닌 실제 이미지 URL만 저장
            image_url = collect_product_image_url(
                page,
                product_data,
                product_url
            )

            price = clean_price(offer.get("price"))
            currency = offer.get("priceCurrency", "KRW")
            availability = offer.get("availability", "")

            sku = (
                product_data.get("sku")
                or product_data.get("productID")
                or ""
            )

            brand_value = product_data.get("brand", "IKEA")

            if isinstance(brand_value, dict):
                brand = brand_value.get("name", "IKEA")
            else:
                brand = str(brand_value)

            if not image_url:
                print("주의: 이미지 링크를 찾지 못했습니다.")

            return {
                "external_source": "IKEA",
                "external_id": sku,
                "category_code": CATEGORY_NAME,
                "product_name": product_name,
                "brand": brand,
                "description": description,
                "price": price,
                "currency": currency,
                "stock_status": availability,

                # Flask 화면의 img src에 넣을 실제 이미지 링크
                "thumbnail_url": image_url,

                # 출처 확인용 상품 상세페이지 주소
                "source_url": product_url,
                "use_product": "검토",
                "mood_code": ""
            }

        print("상품 데이터를 찾지 못했습니다.")
        print(product_url)
        return None

    except Exception as error:
        print("상품 수집 실패")
        print(product_url)
        print(error)
        return None


# --------------------------------------------------
# 엑셀 및 CSV 저장
# --------------------------------------------------

def save_files(products: list[dict]) -> None:
    """수집 결과를 엑셀과 CSV로 저장합니다."""

    if not products:
        print("저장할 상품이 없습니다.")
        return

    os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    excel_output_path = os.path.join(
        OUTPUT_FOLDER,
        OUTPUT_EXCEL_FILE
    )

    csv_output_path = os.path.join(
        OUTPUT_FOLDER,
        OUTPUT_CSV_FILE
    )

    dataframe = pd.DataFrame(products)

    dataframe = dataframe.drop_duplicates(
        subset=["external_id", "source_url"],
        keep="first"
    )

    # 보기 편하게 이미지 링크를 상품 페이지 링크보다 앞에 둡니다.
    column_order = [
        "external_source",
        "external_id",
        "category_code",
        "product_name",
        "brand",
        "description",
        "price",
        "currency",
        "stock_status",
        "thumbnail_url",
        "source_url",
        "use_product",
        "mood_code",
    ]

    dataframe = dataframe.reindex(columns=column_order)

    dataframe.to_excel(
        excel_output_path,
        index=False,
        sheet_name="products"
    )

    dataframe.to_csv(
        csv_output_path,
        index=False,
        encoding="utf-8-sig"
    )

    print()
    print("-" * 50)
    print("상품 데이터 저장 완료")
    print(f"상품 수: {len(dataframe)}개")
    print(f"엑셀 저장 위치: {excel_output_path}")
    print(f"CSV 저장 위치: {csv_output_path}")
    print("thumbnail_url 열: 실제 상품 이미지 링크")
    print("source_url 열: 상품 상세페이지 주소")
    print("-" * 50)


# --------------------------------------------------
# 실행
# --------------------------------------------------

def main() -> None:
    collected_products: list[dict] = []

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(channel="chrome",headless=False)

        page = browser.new_page(
            viewport={"width": 1440, "height": 1000}
        )

        try:
            product_urls = collect_product_links(page)

            print()
            print(f"상품 링크 {len(product_urls)}개를 찾았습니다.")

            for index, product_url in enumerate(
                product_urls,
                start=1
            ):
                print()
                print(
                    f"[{index}/{len(product_urls)}] "
                    f"상품 수집 중"
                )
                print(product_url)

                product = collect_product_detail(page, product_url)

                if product:
                    collected_products.append(product)

                    print(
                        f"수집 성공: "
                        f"{product.get('product_name', '')}"
                    )
                    print(
                        "이미지 링크: "
                        f"{product.get('thumbnail_url', '')}"
                    )
                else:
                    print("수집 실패 또는 데이터 없음")

                time.sleep(2)

        finally:
            browser.close()

    save_files(collected_products)


if __name__ == "__main__":
    main()