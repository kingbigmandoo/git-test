"""
오늘의집 카테고리 통합 상품 수집기
================================

목적
----
- 여러 오늘의집 카테고리를 한 번에 순회합니다.
- 무한 스크롤로 상품 링크와 카드 정보를 수집합니다.
- 실제 상품 이미지 URL을 CSV/Excel에 저장합니다.
- 필요할 때만 상세페이지를 방문해 설명·재고·정확한 브랜드 정보를 보완합니다.
- 실행 중간마다 체크포인트를 저장해 중단 후 재실행할 수 있습니다.

설치
----
pip install pandas openpyxl playwright
playwright install chromium

실행
----
python ohouse_all_products_collector.py

중요 설정
---------
1) LIST_ONLY_MODE = True
   - 전체 목록 확보에 적합합니다.
   - 카테고리 카드에서 상품명·브랜드·가격·이미지·상품 URL을 수집합니다.

2) LIST_ONLY_MODE = False
   - 상품 상세페이지까지 순서대로 방문합니다.
   - 설명·재고·JSON-LD 정보가 더 정확하지만 요청 수가 크게 늘어납니다.

3) MAX_PRODUCTS_PER_CATEGORY = None
   - 화면에서 더 이상 상품이 늘어나지 않을 때까지 수집합니다.
   - 시험 실행은 30, 100처럼 숫자로 설정하세요.

주의
----
- 로그인 우회, CAPTCHA 우회, 차단 회피 기능은 포함하지 않습니다.
- 사이트에 과도한 부하를 주지 않도록 대기시간을 유지하세요.
- 공개된 상품 정보를 프로젝트용으로 필요한 범위에서만 사용하세요.
"""

from __future__ import annotations

import json
import os
import random
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import urljoin, urlparse

import pandas as pd
from playwright.sync_api import (
    Browser,
    BrowserContext,
    Page,
    Playwright,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)


# ==================================================
# 1. 수집 대상 설정
# ==================================================

# 현재 프로젝트에서 사용하는 네 가지 카테고리입니다.
# 다른 카테고리를 추가할 때는 오늘의집 카테고리 URL만 한 줄 더 넣으면 됩니다.
CATEGORY_TARGETS: dict[str, str] = {
    "SOFA": "https://ohou.se/store/category?category_id=10140000",
    "SIDE_TABLE": "https://ohou.se/store/category?category_id=10150002",
    "LIGHTING": "https://ohou.se/store/category?category_id=28000000",
    "DIFFUSER": "https://ohou.se/store/category?category_id=11020002",
}

# True: 목록 카드에서 바로 저장 / False: 상세페이지까지 방문
LIST_ONLY_MODE = True

# None이면 추가 상품이 더 이상 나타나지 않을 때까지 수집합니다.
# 먼저 시험하려면 30 또는 100으로 바꾸세요.
MAX_PRODUCTS_PER_CATEGORY: int | None = None

# 무한 스크롤 안전 상한입니다.
MAX_SCROLL_ROUNDS = 1000

# 상품 수가 몇 회 연속 늘지 않으면 해당 카테고리를 종료할지 설정합니다.
UNCHANGED_LIMIT = 10

# 상세페이지 모드에서 상품 사이 대기시간
DETAIL_DELAY_RANGE = (1.3, 2.3)

# 스크롤 사이 대기시간
SCROLL_DELAY_RANGE = (1.0, 1.8)

# 브라우저를 화면에 표시합니다.
HEADLESS = False

# 기존 체크포인트가 있으면 이어서 수집합니다.
RESUME_FROM_CHECKPOINT = True

OUTPUT_FOLDER = Path("output_ohouse")
OUTPUT_EXCEL_FILE = "ohouse_all_products.xlsx"
OUTPUT_CSV_FILE = "ohouse_all_products.csv"
CHECKPOINT_CSV_FILE = "ohouse_products_checkpoint.csv"
LINKS_JSON_FILE = "ohouse_collected_links.json"
FAILED_CSV_FILE = "ohouse_failed_urls.csv"

SOURCE_NAME = "OHOUSE"
CURRENCY = "KRW"

PRODUCT_LINK_PATTERNS = (
    "/productions/",
    "/goods/",
)


# ==================================================
# 2. 공통 유틸리티
# ==================================================

def random_wait(delay_range: tuple[float, float]) -> None:
    """고정 간격 요청을 피하고 서버 부하를 줄이기 위해 잠시 기다립니다."""

    time.sleep(random.uniform(*delay_range))


def clean_text(value: Any) -> str:
    """줄바꿈과 반복 공백을 제거합니다."""

    if value is None:
        return ""

    return re.sub(r"\s+", " ", str(value)).strip()


def clean_price(value: Any) -> int:
    """'249,000원', '52% 249,000' 등에서 가격 숫자를 추출합니다."""

    if value is None:
        return 0

    text = clean_text(value)

    # 쉼표가 포함된 금액을 먼저 찾습니다.
    comma_numbers = re.findall(r"\d{1,3}(?:,\d{3})+", text)

    if comma_numbers:
        # 할인율보다 실제 판매가격일 가능성이 높은 마지막 금액 사용
        return int(comma_numbers[-1].replace(",", ""))

    # JSON-LD처럼 순수 숫자 또는 소수로 들어온 경우
    number_match = re.search(r"\d+(?:\.\d+)?", text)

    if not number_match:
        return 0

    try:
        return int(float(number_match.group()))
    except ValueError:
        return 0


def normalize_url(value: Any, base_url: str) -> str:
    """상대주소, // 주소를 완전한 HTTPS 주소로 변환합니다."""

    if not isinstance(value, str):
        return ""

    value = value.strip()

    if not value or value.startswith("data:"):
        return ""

    if value.startswith("//"):
        value = f"https:{value}"

    return urljoin(base_url, value)


def normalize_product_url(value: Any, base_url: str) -> str:
    """오늘의집 상품 주소를 정규화하고 추적 쿼리를 제거합니다."""

    url = normalize_url(value, base_url)

    if not url:
        return ""

    if not any(pattern in url for pattern in PRODUCT_LINK_PATTERNS):
        return ""

    # 상품을 구분하는 데 필요 없는 광고·유입 쿼리 제거
    return url.split("?")[0].split("#")[0]


def extract_external_id(product_url: str) -> str:
    """상품 URL에서 오늘의집 상품 번호를 추출합니다."""

    patterns = (
        r"/productions/(\d+)",
        r"/goods/(\d+)",
    )

    for pattern in patterns:
        match = re.search(pattern, product_url)

        if match:
            return match.group(1)

    return ""


def looks_like_image_url(url: str) -> bool:
    """상품 상세주소가 아니라 실제 이미지 URL인지 확인합니다."""

    if not url:
        return False

    parsed = urlparse(url)
    path = parsed.path.lower()

    if any(pattern in path for pattern in PRODUCT_LINK_PATTERNS):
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
        "image.ohousecdn.com" in parsed.netloc
        or "ohousecdn.com" in parsed.netloc
        or "/image/" in path
        or "/images/" in path
        or path.endswith(image_extensions)
    )


def extract_srcset_largest(srcset: str, base_url: str) -> str:
    """srcset의 마지막 또는 가장 큰 이미지 후보를 가져옵니다."""

    if not srcset:
        return ""

    candidates = []

    for item in srcset.split(","):
        item = item.strip()

        if not item:
            continue

        parts = item.split()
        raw_url = parts[0]
        descriptor = parts[1] if len(parts) > 1 else ""

        score = 0

        if descriptor.endswith("w"):
            try:
                score = int(descriptor[:-1])
            except ValueError:
                score = 0
        elif descriptor.endswith("x"):
            try:
                score = int(float(descriptor[:-1]) * 1000)
            except ValueError:
                score = 0

        candidates.append((score, normalize_url(raw_url, base_url)))

    for _, candidate in sorted(candidates, reverse=True):
        if looks_like_image_url(candidate):
            return candidate

    return ""


def get_meta_content(page: Page, selector: str) -> str:
    """meta 태그 content 값을 안전하게 반환합니다."""

    locator = page.locator(selector)

    if locator.count() == 0:
        return ""

    return clean_text(locator.first.get_attribute("content") or "")


def detect_block_page(page: Page) -> bool:
    """로그인 강제, CAPTCHA, 접근 제한 화면을 감지합니다."""

    try:
        text = clean_text(page.locator("body").inner_text(timeout=5000)).lower()
    except Exception:
        return False

    warning_terms = (
        "captcha",
        "비정상적인 접근",
        "접근이 제한",
        "잠시 후 다시",
        "로봇이 아닙니다",
        "보안 확인",
    )

    return any(term in text for term in warning_terms)


def parse_total_count(page: Page) -> int | None:
    """카테고리 화면의 '전체 5,810개' 숫자를 읽습니다."""

    try:
        body_text = page.locator("body").inner_text(timeout=5000)
    except Exception:
        return None

    match = re.search(r"전체\s*([\d,]+)\s*개", body_text)

    if not match:
        return None

    return int(match.group(1).replace(",", ""))


# ==================================================
# 3. JSON-LD 탐색
# ==================================================

def find_product_data(data: Any) -> dict[str, Any] | None:
    """중첩된 JSON-LD에서 @type=Product 객체를 재귀적으로 찾습니다."""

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


def extract_image_from_value(image_value: Any, base_url: str) -> str:
    """JSON-LD image 필드의 문자열·배열·객체 구조를 모두 처리합니다."""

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
        keys = (
            "contentUrl",
            "url",
            "thumbnailUrl",
            "src",
            "image",
        )

        for key in keys:
            if key not in image_value:
                continue

            candidate = extract_image_from_value(
                image_value.get(key),
                base_url,
            )

            if candidate:
                return candidate

    return ""


# ==================================================
# 4. 카테고리 페이지 카드 수집
# ==================================================

CARD_EXTRACTION_SCRIPT = r"""
() => {
    const productPatterns = ["/productions/", "/goods/"];

    function isProductHref(href) {
        return Boolean(href) && productPatterns.some(
            (pattern) => href.includes(pattern)
        );
    }

    function absoluteUrl(value) {
        if (!value) return "";

        try {
            return new URL(value, window.location.href).href
                .split("?")[0]
                .split("#")[0];
        } catch (error) {
            return "";
        }
    }

    function pickText(root, selectors) {
        for (const selector of selectors) {
            const element = root.querySelector(selector);

            if (element && element.textContent) {
                const text = element.textContent
                    .replace(/\s+/g, " ")
                    .trim();

                if (text) return text;
            }
        }

        return "";
    }

    function pickImage(root) {
        const images = Array.from(root.querySelectorAll("img"));

        for (const image of images) {
            const candidates = [
                image.currentSrc,
                image.getAttribute("src"),
                image.getAttribute("data-src"),
                image.getAttribute("data-original"),
                image.getAttribute("data-lazy-src"),
            ].filter(Boolean);

            for (const candidate of candidates) {
                if (candidate.startsWith("data:")) continue;

                try {
                    const absolute = new URL(
                        candidate,
                        window.location.href
                    ).href;

                    if (
                        absolute.includes("ohousecdn.com") ||
                        /\.(jpg|jpeg|png|webp|avif|gif)(?:\?|$)/i.test(
                            absolute
                        )
                    ) {
                        return absolute;
                    }
                } catch (error) {
                    // 다음 후보 확인
                }
            }

            const srcset = image.getAttribute("srcset") || "";

            if (srcset) {
                const items = srcset
                    .split(",")
                    .map((item) => item.trim())
                    .filter(Boolean);

                for (const item of items.reverse()) {
                    const source = item.split(/\s+/)[0];

                    try {
                        const absolute = new URL(
                            source,
                            window.location.href
                        ).href;

                        if (absolute) return absolute;
                    } catch (error) {
                        // 다음 후보 확인
                    }
                }
            }
        }

        return "";
    }

    function findCard(anchor) {
        const semanticCard = anchor.closest(
            [
                "article",
                "[class*='production-item']",
                "[class*='product-item']",
                "[class*='commerce-product']",
                "[data-testid*='product']",
            ].join(",")
        );

        if (semanticCard) return semanticCard;

        let node = anchor;

        for (let depth = 0; depth < 7 && node; depth += 1) {
            const text = (node.innerText || "").trim();
            const productLinks = Array.from(
                node.querySelectorAll("a[href]")
            ).filter((item) => isProductHref(item.getAttribute("href")));

            if (
                text.length >= 10 &&
                text.length <= 1000 &&
                productLinks.length >= 1 &&
                productLinks.length <= 4
            ) {
                return node;
            }

            node = node.parentElement;
        }

        return anchor.parentElement || anchor;
    }

    function meaningfulLines(text) {
        return text
            .split("\n")
            .map((line) => line.replace(/\s+/g, " ").trim())
            .filter(Boolean)
            .filter((line) => ![
                "특가",
                "무료배송",
                "배송비 별도",
                "조건부 무료배송",
                "오늘출발",
            ].includes(line));
    }

    const anchors = Array.from(document.querySelectorAll("a[href]"))
        .filter((anchor) => isProductHref(anchor.getAttribute("href")));

    const results = [];
    const seen = new Set();

    for (const anchor of anchors) {
        const productUrl = absoluteUrl(anchor.getAttribute("href"));

        if (!productUrl || seen.has(productUrl)) continue;

        seen.add(productUrl);

        const card = findCard(anchor);
        const cardText = (card.innerText || "")
            .replace(/\u00a0/g, " ")
            .trim();
        const lines = meaningfulLines(cardText);

        const brand = pickText(card, [
            ".product-brand",
            "[class*='product-brand']",
            "[class*='brand-name']",
            "[class*='brand']",
        ]);

        let productName = pickText(card, [
            ".product-name",
            "[class*='product-name']",
            "[class*='production-item__header__name']",
            "[class*='name']",
        ]);

        const anchorLabel = (
            anchor.getAttribute("aria-label") ||
            anchor.getAttribute("title") ||
            ""
        ).trim();

        if (!productName && anchorLabel) {
            productName = anchorLabel;
        }

        if (!productName) {
            const filtered = lines.filter((line) => {
                if (/^\d{1,3}%$/.test(line)) return false;
                if (/^[\d,]+\s*원?$/.test(line)) return false;
                if (/리뷰\s*[\d,]+/.test(line)) return false;
                if (/스크랩\s*[\d,]+/.test(line)) return false;
                if (/최대\s*[\d,]+/.test(line)) return false;
                if (/평일\s*\d/.test(line)) return false;
                return line.length >= 3;
            });

            productName = filtered.find(
                (line) => line !== brand && line.length >= 5
            ) || "";
        }

        const priceText = pickText(card, [
            "[class*='price']",
            "[data-testid*='price']",
        ]) || lines.find((line) => /[\d,]+\s*원?/.test(line)) || "";

        results.push({
            source_url: productUrl,
            brand: brand,
            product_name: productName,
            price_text: priceText,
            thumbnail_url: pickImage(card),
            card_text: cardText,
        });
    }

    return results;
}
"""


def extract_cards_from_page(page: Page) -> list[dict[str, Any]]:
    """현재 화면 DOM에서 상품 카드를 추출합니다."""

    try:
        result = page.evaluate(CARD_EXTRACTION_SCRIPT)
    except Exception as error:
        print(f"카드 DOM 분석 실패: {error}")
        return []

    return result if isinstance(result, list) else []


def try_click_more_button(page: Page) -> bool:
    """보이는 '더보기' 버튼이 있으면 클릭합니다."""

    button_texts = (
        "상품 더보기",
        "더보기",
        "더 보기",
    )

    for text in button_texts:
        locator = page.get_by_role(
            "button",
            name=re.compile(rf"^{re.escape(text)}$"),
        )

        try:
            if locator.count() > 0 and locator.first.is_visible():
                locator.first.click(timeout=3000)
                page.wait_for_timeout(1200)
                return True
        except Exception:
            continue

    return False


def scroll_category_page(page: Page) -> None:
    """한 화면 단위로 내려 동적 상품 로딩을 발생시킵니다."""

    page.evaluate(
        """
        () => {
            const amount = Math.max(
                window.innerHeight * 0.92,
                900
            );
            window.scrollBy(0, amount);
        }
        """
    )


def collect_category_products(
    page: Page,
    category_code: str,
    category_url: str,
) -> list[dict[str, Any]]:
    """
    카테고리에서 화면상 제공되는 상품을 끝까지 수집합니다.

    주의:
    사이트가 특정 수 이상을 더 이상 제공하지 않으면,
    화면에서 실제로 노출 가능한 범위까지만 수집됩니다.
    """

    print()
    print("=" * 70)
    print(f"[{category_code}] 카테고리 열기")
    print(category_url)
    print("=" * 70)

    page.goto(
        category_url,
        wait_until="domcontentloaded",
        timeout=90000,
    )

    page.wait_for_timeout(5000)

    if detect_block_page(page):
        raise RuntimeError(
            "접근 제한 또는 보안 확인 화면이 감지되었습니다."
        )

    total_count = parse_total_count(page)

    if total_count is not None:
        print(f"화면 표시 전체 상품 수: {total_count:,}개")
    else:
        print("화면의 전체 상품 수를 읽지 못했습니다.")

    products_by_url: dict[str, dict[str, Any]] = {}
    unchanged_count = 0
    previous_count = 0

    for scroll_round in range(1, MAX_SCROLL_ROUNDS + 1):
        cards = extract_cards_from_page(page)

        for card in cards:
            source_url = normalize_product_url(
                card.get("source_url"),
                category_url,
            )

            if not source_url:
                continue

            external_id = extract_external_id(source_url)

            product = {
                "external_source": SOURCE_NAME,
                "external_id": external_id,
                "category_code": category_code,
                "product_name": clean_text(
                    card.get("product_name")
                ),
                "brand": clean_text(card.get("brand")),
                "description": "",
                "price": clean_price(card.get("price_text")),
                "currency": CURRENCY,
                "stock_status": "",
                "thumbnail_url": normalize_url(
                    card.get("thumbnail_url"),
                    category_url,
                ),
                "source_url": source_url,
                "category_source_url": category_url,
                "use_product": "검토",
                "mood_code": "",
                "collected_at": datetime.now().isoformat(
                    timespec="seconds"
                ),
            }

            existing = products_by_url.get(source_url)

            if existing:
                # 새로 발견한 값이 더 충실하면 기존 빈 칸을 보완합니다.
                for key, value in product.items():
                    if not existing.get(key) and value:
                        existing[key] = value
            else:
                products_by_url[source_url] = product

            if (
                MAX_PRODUCTS_PER_CATEGORY is not None
                and len(products_by_url)
                >= MAX_PRODUCTS_PER_CATEGORY
            ):
                break

        current_count = len(products_by_url)

        print(
            f"스크롤 {scroll_round:>3}회 | "
            f"중복 제거 상품 {current_count:,}개"
        )

        if (
            MAX_PRODUCTS_PER_CATEGORY is not None
            and current_count >= MAX_PRODUCTS_PER_CATEGORY
        ):
            print(
                f"설정한 최대 수량 "
                f"{MAX_PRODUCTS_PER_CATEGORY:,}개에 도달했습니다."
            )
            break

        if total_count is not None and current_count >= total_count:
            print("화면 표시 전체 상품 수에 도달했습니다.")
            break

        if current_count == previous_count:
            unchanged_count += 1
        else:
            unchanged_count = 0

        previous_count = current_count

        clicked_more = try_click_more_button(page)

        if not clicked_more:
            scroll_category_page(page)

        random_wait(SCROLL_DELAY_RANGE)

        if detect_block_page(page):
            print("접근 제한 화면이 감지되어 현재까지 결과를 저장합니다.")
            break

        if unchanged_count >= UNCHANGED_LIMIT:
            print(
                f"상품 수가 {UNCHANGED_LIMIT}회 연속 늘지 않아 "
                "카테고리 수집을 종료합니다."
            )
            break

    return list(products_by_url.values())


# ==================================================
# 5. 상세페이지 보완 수집
# ==================================================

def collect_product_image_url(
    page: Page,
    product_data: dict[str, Any],
    product_url: str,
    fallback_url: str = "",
) -> str:
    """JSON-LD → Open Graph → DOM → 목록 카드 순으로 이미지를 찾습니다."""

    candidate = extract_image_from_value(
        product_data.get("image"),
        product_url,
    )

    if candidate:
        return candidate

    meta_selectors = (
        "meta[property='og:image']",
        "meta[property='og:image:secure_url']",
        "meta[name='twitter:image']",
        "meta[name='twitter:image:src']",
    )

    for selector in meta_selectors:
        candidate = normalize_url(
            get_meta_content(page, selector),
            product_url,
        )

        if looks_like_image_url(candidate):
            return candidate

    image_locators = page.locator(
        "main img, "
        "article img, "
        "img[src*='ohousecdn'], "
        "img[srcset*='ohousecdn']"
    )

    for index in range(min(image_locators.count(), 40)):
        image = image_locators.nth(index)

        src = image.get_attribute("src") or ""
        candidate = normalize_url(src, product_url)

        if looks_like_image_url(candidate):
            return candidate

        data_src = (
            image.get_attribute("data-src")
            or image.get_attribute("data-original")
            or ""
        )
        candidate = normalize_url(data_src, product_url)

        if looks_like_image_url(candidate):
            return candidate

        srcset = image.get_attribute("srcset") or ""
        candidate = extract_srcset_largest(srcset, product_url)

        if candidate:
            return candidate

    fallback = normalize_url(fallback_url, product_url)

    return fallback if looks_like_image_url(fallback) else ""


def extract_json_ld_product(page: Page) -> dict[str, Any]:
    """상세페이지의 모든 JSON-LD 스크립트에서 Product를 찾습니다."""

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

        if product_data:
            return product_data

    return {}


def fallback_title_from_meta(page: Page) -> str:
    """JSON-LD 상품명이 없을 때 og:title 또는 title을 사용합니다."""

    title = get_meta_content(page, "meta[property='og:title']")

    if title:
        return re.sub(
            r"\s*[|\-]\s*오늘의집.*$",
            "",
            title,
            flags=re.IGNORECASE,
        ).strip()

    try:
        title = clean_text(page.title())
    except Exception:
        return ""

    return re.sub(
        r"\s*[|\-]\s*오늘의집.*$",
        "",
        title,
        flags=re.IGNORECASE,
    ).strip()


def fallback_brand_from_page(page: Page) -> str:
    """JSON-LD 브랜드가 없을 때 화면의 브랜드 후보를 찾습니다."""

    selectors = (
        ".product-brand",
        "[class*='product-brand']",
        "[class*='brand-name']",
        "[class*='brand']",
    )

    for selector in selectors:
        locator = page.locator(selector)

        try:
            if locator.count() > 0:
                text = clean_text(locator.first.inner_text())

                if 1 < len(text) <= 80:
                    return text
        except Exception:
            continue

    return ""


def fallback_price_from_page(page: Page) -> int:
    """JSON-LD 가격이 없을 때 meta 및 화면 텍스트에서 가격을 찾습니다."""

    meta_selectors = (
        "meta[property='product:price:amount']",
        "meta[property='og:price:amount']",
    )

    for selector in meta_selectors:
        price = clean_price(get_meta_content(page, selector))

        if price:
            return price

    selectors = (
        "[class*='price']",
        "[data-testid*='price']",
    )

    for selector in selectors:
        locator = page.locator(selector)

        try:
            for index in range(min(locator.count(), 10)):
                price = clean_price(locator.nth(index).inner_text())

                if price >= 100:
                    return price
        except Exception:
            continue

    return 0


def collect_product_detail(
    page: Page,
    basic_product: dict[str, Any],
) -> dict[str, Any] | None:
    """상품 상세페이지에서 카드 정보를 보완합니다."""

    product_url = basic_product["source_url"]

    try:
        page.goto(
            product_url,
            wait_until="domcontentloaded",
            timeout=90000,
        )

        page.wait_for_timeout(2500)

        if detect_block_page(page):
            raise RuntimeError("접근 제한 화면 감지")

        product_data = extract_json_ld_product(page)

        offer = product_data.get("offers", {})

        if isinstance(offer, list):
            offer = offer[0] if offer else {}

        if not isinstance(offer, dict):
            offer = {}

        brand_value = product_data.get("brand", "")

        if isinstance(brand_value, dict):
            brand = clean_text(brand_value.get("name"))
        else:
            brand = clean_text(brand_value)

        product_name = clean_text(product_data.get("name"))
        description = clean_text(product_data.get("description"))
        price = clean_price(offer.get("price"))
        availability = clean_text(offer.get("availability"))

        if not product_name:
            product_name = fallback_title_from_meta(page)

        if not brand:
            brand = fallback_brand_from_page(page)

        if not price:
            price = fallback_price_from_page(page)

        if not description:
            description = get_meta_content(
                page,
                "meta[name='description']",
            )

        image_url = collect_product_image_url(
            page,
            product_data,
            product_url,
            fallback_url=basic_product.get("thumbnail_url", ""),
        )

        external_id = (
            clean_text(product_data.get("sku"))
            or clean_text(product_data.get("productID"))
            or basic_product.get("external_id", "")
            or extract_external_id(product_url)
        )

        result = dict(basic_product)
        result.update(
            {
                "external_id": external_id,
                "product_name": (
                    product_name
                    or basic_product.get("product_name", "")
                ),
                "brand": (
                    brand
                    or basic_product.get("brand", "")
                ),
                "description": description,
                "price": price or basic_product.get("price", 0),
                "stock_status": availability,
                "thumbnail_url": (
                    image_url
                    or basic_product.get("thumbnail_url", "")
                ),
                "collected_at": datetime.now().isoformat(
                    timespec="seconds"
                ),
            }
        )

        return result

    except Exception as error:
        print(f"상세페이지 수집 실패: {product_url}")
        print(f"원인: {error}")
        return None


# ==================================================
# 6. 저장 및 체크포인트
# ==================================================

COLUMN_ORDER = [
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
    "category_source_url",
    "use_product",
    "mood_code",
    "collected_at",
]


def dataframe_from_products(
    products: list[dict[str, Any]],
) -> pd.DataFrame:
    """상품 리스트를 중복 제거된 표로 변환합니다."""

    dataframe = pd.DataFrame(products)

    if dataframe.empty:
        return pd.DataFrame(columns=COLUMN_ORDER)

    for column in COLUMN_ORDER:
        if column not in dataframe.columns:
            dataframe[column] = ""

    dataframe["price"] = (
        pd.to_numeric(
            dataframe["price"],
            errors="coerce",
        )
        .fillna(0)
        .astype(int)
    )

    dataframe = dataframe.drop_duplicates(
        subset=["source_url"],
        keep="last",
    )

    dataframe = dataframe.reindex(columns=COLUMN_ORDER)

    return dataframe


def save_checkpoint(products: list[dict[str, Any]]) -> None:
    """실행 중간 결과를 CSV로 저장합니다."""

    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    dataframe = dataframe_from_products(products)
    checkpoint_path = OUTPUT_FOLDER / CHECKPOINT_CSV_FILE

    dataframe.to_csv(
        checkpoint_path,
        index=False,
        encoding="utf-8-sig",
    )


def save_link_index(products: list[dict[str, Any]]) -> None:
    """수집한 상품 URL과 카테고리 관계를 JSON으로 저장합니다."""

    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    payload = [
        {
            "external_id": product.get("external_id", ""),
            "category_code": product.get("category_code", ""),
            "source_url": product.get("source_url", ""),
        }
        for product in products
    ]

    path = OUTPUT_FOLDER / LINKS_JSON_FILE

    path.write_text(
        json.dumps(
            payload,
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )


def load_checkpoint() -> list[dict[str, Any]]:
    """이전 체크포인트가 있으면 불러옵니다."""

    if not RESUME_FROM_CHECKPOINT:
        return []

    checkpoint_path = OUTPUT_FOLDER / CHECKPOINT_CSV_FILE

    if not checkpoint_path.exists():
        return []

    try:
        dataframe = pd.read_csv(
            checkpoint_path,
            encoding="utf-8-sig",
            dtype=str,
        ).fillna("")

        products = dataframe.to_dict(orient="records")

        for product in products:
            product["price"] = clean_price(product.get("price"))

        print(
            f"이전 체크포인트 {len(products):,}개를 불러왔습니다."
        )
        return products

    except Exception as error:
        print(f"체크포인트 불러오기 실패: {error}")
        return []


def save_failed_urls(failed_rows: list[dict[str, str]]) -> None:
    """상세페이지 수집 실패 목록을 저장합니다."""

    if not failed_rows:
        return

    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    dataframe = pd.DataFrame(failed_rows)

    dataframe.to_csv(
        OUTPUT_FOLDER / FAILED_CSV_FILE,
        index=False,
        encoding="utf-8-sig",
    )


def save_final_files(products: list[dict[str, Any]]) -> None:
    """최종 CSV와 Excel을 저장합니다."""

    if not products:
        print("저장할 상품이 없습니다.")
        return

    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    dataframe = dataframe_from_products(products)

    csv_path = OUTPUT_FOLDER / OUTPUT_CSV_FILE
    excel_path = OUTPUT_FOLDER / OUTPUT_EXCEL_FILE

    dataframe.to_csv(
        csv_path,
        index=False,
        encoding="utf-8-sig",
    )

    category_summary = (
        dataframe.groupby("category_code", dropna=False)
        .size()
        .reset_index(name="product_count")
        .sort_values("category_code")
    )

    missing_summary = pd.DataFrame(
        {
            "field": [
                "product_name",
                "brand",
                "price",
                "thumbnail_url",
            ],
            "missing_count": [
                int((dataframe["product_name"] == "").sum()),
                int((dataframe["brand"] == "").sum()),
                int((dataframe["price"] == 0).sum()),
                int((dataframe["thumbnail_url"] == "").sum()),
            ],
        }
    )

    with pd.ExcelWriter(
        excel_path,
        engine="openpyxl",
    ) as writer:
        dataframe.to_excel(
            writer,
            sheet_name="products",
            index=False,
        )
        category_summary.to_excel(
            writer,
            sheet_name="category_summary",
            index=False,
        )
        missing_summary.to_excel(
            writer,
            sheet_name="quality_check",
            index=False,
        )

        worksheet = writer.sheets["products"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        widths = {
            "A": 16,
            "B": 15,
            "C": 16,
            "D": 55,
            "E": 24,
            "F": 70,
            "G": 14,
            "H": 10,
            "I": 22,
            "J": 70,
            "K": 70,
            "L": 60,
            "M": 12,
            "N": 14,
            "O": 22,
        }

        for column_letter, width in widths.items():
            worksheet.column_dimensions[column_letter].width = width

    print()
    print("-" * 70)
    print("오늘의집 상품 데이터 저장 완료")
    print(f"최종 상품 수: {len(dataframe):,}개")
    print(f"CSV:   {csv_path}")
    print(f"Excel: {excel_path}")
    print("thumbnail_url: 실제 상품 이미지 주소")
    print("source_url: 오늘의집 상품 상세주소")
    print("-" * 70)


# ==================================================
# 7. 브라우저 설정
# ==================================================

def create_browser(
    playwright: Playwright,
) -> tuple[Browser, BrowserContext, Page]:
    """오늘의집 수집용 브라우저와 페이지를 생성합니다."""

    browser = playwright.chromium.launch(
        headless=HEADLESS,
    )

    context = browser.new_context(
        viewport={
            "width": 1440,
            "height": 1100,
        },
        locale="ko-KR",
        timezone_id="Asia/Seoul",
        user_agent=(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/150.0.0.0 Safari/537.36"
        ),
    )

    # 영상·폰트는 수집에 필요하지 않아 로딩량을 줄입니다.
    def route_handler(route) -> None:
        resource_type = route.request.resource_type

        if resource_type in {"media", "font"}:
            route.abort()
        else:
            route.continue_()

    context.route("**/*", route_handler)

    page = context.new_page()
    page.set_default_timeout(15000)

    return browser, context, page


# ==================================================
# 8. 전체 실행
# ==================================================

def merge_products(
    base_products: list[dict[str, Any]],
    new_products: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """source_url 기준으로 기존·신규 데이터를 병합합니다."""

    product_map: dict[str, dict[str, Any]] = {}

    for product in base_products + new_products:
        source_url = clean_text(product.get("source_url"))

        if not source_url:
            continue

        existing = product_map.get(source_url)

        if not existing:
            product_map[source_url] = dict(product)
            continue

        for key, value in product.items():
            if value not in ("", None, 0):
                existing[key] = value

    return list(product_map.values())


def collect_all_category_links(page: Page) -> list[dict[str, Any]]:
    """설정된 모든 카테고리를 한 번에 순회합니다."""

    all_products: list[dict[str, Any]] = []

    for category_code, category_url in CATEGORY_TARGETS.items():
        try:
            category_products = collect_category_products(
                page,
                category_code,
                category_url,
            )

            all_products = merge_products(
                all_products,
                category_products,
            )

            save_checkpoint(all_products)
            save_link_index(all_products)

            print(
                f"[{category_code}] 완료: "
                f"{len(category_products):,}개"
            )

        except Exception as error:
            print(
                f"[{category_code}] 카테고리 수집 중 오류: "
                f"{error}"
            )
            save_checkpoint(all_products)

    return all_products


def enrich_product_details(
    page: Page,
    products: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, str]]]:
    """목록 상품을 상세페이지 정보로 보완합니다."""

    enriched_products: list[dict[str, Any]] = []
    failed_rows: list[dict[str, str]] = []

    total = len(products)

    for index, product in enumerate(products, start=1):
        print()
        print(
            f"[상세 {index:,}/{total:,}] "
            f"{product.get('source_url', '')}"
        )

        detail = collect_product_detail(page, product)

        if detail:
            enriched_products.append(detail)

            print(
                f"성공: "
                f"{detail.get('product_name', '')}"
            )
            print(
                f"이미지: "
                f"{detail.get('thumbnail_url', '')}"
            )
        else:
            # 상세 실패 시에도 목록에서 확보한 기본 정보는 보존합니다.
            enriched_products.append(product)
            failed_rows.append(
                {
                    "category_code": clean_text(
                        product.get("category_code")
                    ),
                    "source_url": clean_text(
                        product.get("source_url")
                    ),
                }
            )

        if index % 10 == 0:
            save_checkpoint(enriched_products)

        random_wait(DETAIL_DELAY_RANGE)

    return enriched_products, failed_rows


def main() -> None:
    """프로그램 진입점입니다."""

    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    checkpoint_products = load_checkpoint()

    with sync_playwright() as playwright:
        browser, context, page = create_browser(playwright)

        try:
            newly_collected = collect_all_category_links(page)

            combined_products = merge_products(
                checkpoint_products,
                newly_collected,
            )

            if LIST_ONLY_MODE:
                final_products = combined_products
                failed_rows: list[dict[str, str]] = []
            else:
                final_products, failed_rows = enrich_product_details(
                    page,
                    combined_products,
                )

            save_checkpoint(final_products)
            save_link_index(final_products)
            save_failed_urls(failed_rows)
            save_final_files(final_products)

        except KeyboardInterrupt:
            print()
            print("사용자가 실행을 중단했습니다.")
            print("현재까지 결과를 체크포인트로 저장합니다.")

            partial_products = merge_products(
                checkpoint_products,
                newly_collected
                if "newly_collected" in locals()
                else [],
            )

            save_checkpoint(partial_products)
            save_link_index(partial_products)

        finally:
            context.close()
            browser.close()


if __name__ == "__main__":
    main()
