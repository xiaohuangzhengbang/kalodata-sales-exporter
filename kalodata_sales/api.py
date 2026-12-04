"""Read the documented Kalodata product rank endpoint."""

from __future__ import annotations

import json
import time
from urllib.error import HTTPError, URLError
from urllib.request import HTTPRedirectHandler, Request, build_opener

from .inputs import MARKETS, Product, normalize


RANK_URL = "https://www.kalodata.com/openapi/v1/tiktok/product/rank"
PAGE_SIZE = 100


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


def rank_page(opener, payload: dict[str, object], secret: str) -> list[dict]:
    request = Request(
        RANK_URL, data=json.dumps(payload).encode("utf-8"), method="POST",
        headers={"Content-Type": "application/json", "Accept": "application/json", "Secret-Key": secret},
    )
    try:
        with opener.open(request, timeout=30) as response:
            result = json.load(response)
    except HTTPError as error:
        raise ValueError(f"Kalodata 请求失败 HTTP {error.code}") from error
    except (URLError, TimeoutError, json.JSONDecodeError) as error:
        raise ValueError("Kalodata 请求失败，无法读取 JSON 响应") from error
    if not isinstance(result, dict):
        raise ValueError("Kalodata 响应格式无效")
    if result.get("success") is not True:
        message = str(result.get("message") or "接口未返回成功").replace(secret, "[redacted]")
        code = str(result.get("code") or "").replace(secret, "[redacted]")
        raise ValueError(f"Kalodata {code} {message}")
    rows = result.get("data")
    if not isinstance(rows, list) or not all(isinstance(row, dict) for row in rows):
        raise ValueError("Kalodata 成功响应缺少商品列表")
    return rows


def fetch_products(queries: list[tuple[str, str]], date_range: str, pages: int, secret: str) -> list[Product]:
    products = []
    opener = build_opener(NoRedirect())
    next_request = 0.0
    for market, keyword in queries:
        currency = MARKETS[market][1]
        for page in range(1, pages + 1):
            delay = next_request - time.monotonic()
            if delay > 0:
                time.sleep(delay)
            next_request = time.monotonic() + 1.05
            payload = {
                "region": market, "language": "en-US", "currency": currency,
                "date_range": date_range, "sort_field": {"field": "sales_volumn", "type": "DESC"},
                "page_size": PAGE_SIZE, "page_number": page, "keyword": keyword, "need_image": 1,
            }
            try:
                rows = rank_page(opener, payload, secret)
                for index, row in enumerate(rows, 1):
                    tagged = {**row, "market": market, "currency": currency, "搜索词": keyword, "来源页": page}
                    products.append(normalize(tagged, f"{market} 第 {page} 页第 {index} 条", market))
            except ValueError as error:
                raise ValueError(f"{market} 第 {page} 页 {error}") from error
            if len(rows) < PAGE_SIZE:
                break
    return products
