"""Normalize product records from local exports and the official rank response."""

from __future__ import annotations

import csv
import io
import json
import re
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import urlsplit

from openpyxl import load_workbook


MARKETS = {
    "US": ("美国", "USD"), "BR": ("巴西", "BRL"), "MX": ("墨西哥", "MXN"),
    "JP": ("日本", "JPY"), "GB": ("英国", "GBP"), "DE": ("德国", "EUR"),
    "FR": ("法国", "EUR"), "ES": ("西班牙", "EUR"), "IT": ("意大利", "EUR"),
    "PL": ("波兰", "PLN"), "NL": ("荷兰", "EUR"), "BE": ("比利时", "EUR"),
    "CZ": ("捷克", "CZK"), "AT": ("奥地利", "EUR"), "GR": ("希腊", "EUR"),
    "PT": ("葡萄牙", "EUR"), "HU": ("匈牙利", "HUF"), "IE": ("爱尔兰", "EUR"),
    "ID": ("印度尼西亚", "IDR"), "MY": ("马来西亚", "MYR"), "PH": ("菲律宾", "PHP"),
    "SG": ("新加坡", "SGD"), "TH": ("泰国", "THB"), "VN": ("越南", "VND"),
}
MARKET_NAMES = {name: code for code, (name, _) in MARKETS.items()}
MARKET_NAMES.update({
    "印尼": "ID", "UK": "GB", "捷克共和国": "CZ", "UNITED STATES": "US",
    "UNITED KINGDOM": "GB", "SINGAPORE": "SG", "INDONESIA": "ID", "MALAYSIA": "MY",
    "PHILIPPINES": "PH", "THAILAND": "TH", "VIETNAM": "VN", "GERMANY": "DE",
    "FRANCE": "FR", "ITALY": "IT", "SPAIN": "ES", "NETHERLANDS": "NL",
    "HUNGARY": "HU", "BRAZIL": "BR", "MEXICO": "MX", "JAPAN": "JP",
    "POLAND": "PL", "BELGIUM": "BE", "CZECHIA": "CZ", "CZECH REPUBLIC": "CZ",
    "AUSTRIA": "AT", "GREECE": "GR", "PORTUGAL": "PT", "IRELAND": "IE",
})

MONEY_MARKERS = {
    "S$": "SGD", "M$": "MXN", "R$": "BRL", "£": "GBP", "€": "EUR", "Rp": "IDR",
    "RM": "MYR", "₱": "PHP", "฿": "THB", "₫": "VND", "zł": "PLN", "Kč": "CZK",
    "Ft": "HUF", "円": "JPY",
}
CURRENCIES = {currency for _, currency in MARKETS.values()} | {"CNY"}


@dataclass
class Product:
    market: str
    product_id: str
    title: str
    sales: int
    currency: str
    revenue: object = None
    unit_price: object = None
    material: str = ""
    category: object = None
    cover_url: str | None = None
    cover_bytes: bytes | None = None
    extra: dict[str, object] = field(default_factory=dict)
    source: str = ""

    @property
    def reference(self) -> bool:
        return self.material in {"竹纤维及竹浆", "竹质部件或组合", "材料参考", "参考"}


def field_key(value: object) -> str:
    return re.sub(r"[\s_\-()/]+", "", unicodedata.normalize("NFKC", str(value)).casefold())


FIELDS = {
    "market": ("market", "country", "region", "国家", "站点", "市场", "国家/地区"),
    "product_id": ("product_id", "pid", "商品 ID", "商品编号", "产品 ID"),
    "title": ("title", "product_name", "product_title", "商品原名", "商品名称", "商品标题", "产品名称"),
    "sales": ("sales", "sale", "sales_volume", "sales_volumn", "units_sold", "销量", "销量（件）", "销售件数"),
    "currency": ("currency", "currency_code", "货币", "币种", "本币"),
    "revenue": ("revenue", "gmv", "成交额", "成交金额", "成交额（原显示）", "成交额（网页值）"),
    "unit_price": ("unit_price", "average_price", "平均销售价", "均价", "平均售价"),
    "material": ("material", "材料分类"),
    "category": ("category", "品类", "商品类目"),
    "cover_url": ("cover_url", "image_url", "master_image_url", "封面网址", "封面链接", "商品封面"),
    "photo": ("商品图 / 商品 ID", "商品主图", "商品图片"),
    "rank": ("站内排名", "站内样本排名", "排名", "rank"),
}
ALIASES = {field_key(alias): key for key, aliases in FIELDS.items() for alias in aliases}
REQUIRED = {"product_id", "title", "sales"}


def market_code(value: object) -> str:
    text = unicodedata.normalize("NFKC", str(value)).strip().upper()
    if text in MARKETS:
        return text
    if text in MARKET_NAMES:
        return MARKET_NAMES[text]
    raise ValueError(f"无法识别站点 {value!r}，请使用 US、GB、SG 等站点代码")


def product_id(value: object) -> str:
    if isinstance(value, float) or (isinstance(value, int) and value >= 10**15):
        raise ValueError("商品 ID 必须按文本导入，Excel 数字格式可能已截断")
    pid = re.sub(r"^ID\s+", "", str(value).strip(), flags=re.IGNORECASE)
    if not re.fullmatch(r"[0-9]{1,30}", pid):
        raise ValueError("商品 ID 必须为完整的数字文本")
    return pid


def units(value: object) -> int:
    text = unicodedata.normalize("NFKC", str(value)).strip().replace(",", "").removesuffix("件").strip()
    suffixes = {"K": 1000, "M": 1_000_000, "B": 1_000_000_000, "万": 10_000, "亿": 100_000_000}
    multiplier = suffixes.get(text[-1:].upper(), 1)
    if multiplier != 1:
        text = text[:-1]
    try:
        number = Decimal(text) * multiplier
    except InvalidOperation as error:
        raise ValueError(f"销量格式无效 {value!r}") from error
    if not number.is_finite() or number < 0 or number != number.to_integral_value():
        raise ValueError(f"销量必须为非负整数 {value!r}")
    return int(number)


def amount_currency(value: object, expected: str) -> str | None:
    if not isinstance(value, str):
        return None
    text = value.strip()
    codes = re.findall(r"(?<![a-z])[a-z]{3}(?![a-z])", text, re.IGNORECASE)
    for code in codes:
        if code.upper() in CURRENCIES:
            return code.upper()
    for marker, code in MONEY_MARKERS.items():
        if text.startswith(marker) or text.endswith(marker):
            return code
    if text.startswith("$"):
        return expected if expected in {"USD", "SGD", "MXN"} else "USD"
    if text.startswith(("¥", "￥")):
        return expected if expected in {"JPY", "CNY"} else "CNY"
    return None


def is_blank(value: object) -> bool:
    return value is None or value == "" or value in ("--", "-", "—")


def normalize(record: dict[str, object], source: str, fallback: str | None = None) -> Product:
    fields = {}
    extra = {}
    for header, value in record.items():
        key = ALIASES.get(field_key(header))
        if key:
            if not is_blank(value):
                fields[key] = value
        elif not is_blank(value):
            extra[header] = value
    try:
        market = market_code(fields.get("market") or fallback)
        if fallback and market != fallback:
            raise ValueError(f"文件标记为 {fallback}，本行属于 {market}")
        expected = MARKETS[market][1]
        currency = fields.get("currency")
        if currency and amount_currency(str(currency), expected) != expected:
            raise ValueError(f"{market} 的本币应为 {expected}，源币种为 {currency}")
        for key in ("revenue", "unit_price"):
            value = fields.get(key)
            detected = amount_currency(value, expected)
            if detected and detected != expected:
                raise ValueError(f"{market} 金额 {value!r} 使用了 {detected}，请导出 {expected}")
            if value is not None and not detected and not currency:
                raise ValueError(f"{market} 的金额缺少币种，请添加 {expected} 的币种列")
        title = str(fields.get("title", "")).strip()
        if not title:
            raise ValueError("缺少商品名称")
        cover = fields.get("cover_url")
        if cover:
            cover = str(cover)
            url = urlsplit(cover)
            if url.scheme != "https" or not url.hostname:
                cover = None
        return Product(
            market=market, product_id=product_id(fields.get("product_id")), title=title,
            sales=units(fields.get("sales")), currency=expected, revenue=fields.get("revenue"),
            unit_price=fields.get("unit_price"), material=str(fields.get("material", "")),
            category=fields.get("category"), cover_url=cover, extra=extra, source=source,
        )
    except ValueError as error:
        raise ValueError(f"{source} {error}") from error


def header_index(rows: list[list[object]]) -> int | None:
    for index, row in enumerate(rows[:30]):
        fields = {ALIASES.get(field_key(cell)) for cell in row if cell is not None}
        if REQUIRED <= fields:
            return index
    return None


def from_csv(path: Path, fallback: str | None) -> list[Product]:
    content = path.read_bytes()
    try:
        text = content.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = content.decode("gb18030")
    rows = list(csv.reader(io.StringIO(text), delimiter="\t" if path.suffix.lower() == ".tsv" else ","))
    index = header_index(rows)
    if index is None:
        raise ValueError(f"{path.name} 找不到商品 ID、商品名称和销量列")
    headers = rows[index]
    products = []
    for row_number, row in enumerate(rows[index + 1:], index + 2):
        if not any(value.strip() for value in row):
            continue
        if len(row) > len(headers):
            raise ValueError(f"{path.name} 第 {row_number} 行字段数超出表头")
        data = {key: value for key, value in zip(headers, row) if key}
        products.append(normalize(data, f"{path.name} 第 {row_number} 行", fallback))
    return products


def from_xlsx(path: Path, fallback: str | None) -> list[Product]:
    book = load_workbook(path, data_only=True, keep_links=False)
    products = []
    try:
        for sheet in book:
            preview = [[cell.value for cell in row] for row in sheet.iter_rows(max_row=min(sheet.max_row, 30))]
            index = header_index(preview)
            if index is None:
                continue
            headers = preview[index]
            keys = [ALIASES.get(field_key(header)) for header in headers]
            photos_by_row = {}
            if "photo" in keys:
                photo = keys.index("photo")
                for picture in sheet._images:
                    anchor = getattr(picture.anchor, "_from", None)
                    if anchor is not None and anchor.col == photo:
                        photos_by_row[anchor.row + 1] = picture
            default_market = fallback or MARKET_NAMES.get(sheet.title)
            if sheet.title.upper() in MARKETS:
                default_market = fallback or sheet.title.upper()
            for row_number, row in enumerate(sheet.iter_rows(min_row=index + 2), index + 2):
                if not any(cell.value is not None for cell in row):
                    continue
                data = {}
                for header, key, cell in zip(headers, keys, row):
                    if header is None:
                        continue
                    data[str(header)] = cell.hyperlink.target if key == "cover_url" and cell.hyperlink else cell.value
                source = f"{path.name}/{sheet.title} 第 {row_number} 行"
                product = normalize(data, source, default_market)
                if row_number in photos_by_row:
                    product.cover_bytes = photos_by_row[row_number]._data()
                products.append(product)
    finally:
        book.close()
    if not products:
        raise ValueError(f"{path.name} 找不到含商品记录的工作表")
    return products


def load_products(spec: str) -> list[Product]:
    hint, separator, name = spec.partition("=")
    if separator and re.fullmatch(r"[A-Za-z]{2}", hint):
        fallback, path = market_code(hint), Path(name)
    else:
        fallback, path = None, Path(spec)
    if path.suffix.lower() in {".csv", ".tsv"}:
        return from_csv(path, fallback)
    if path.suffix.lower() == ".xlsx":
        return from_xlsx(path, fallback)
    raise ValueError(f"文件 {path.name} 应为 CSV、TSV 或 XLSX")


def cell_text(value: object) -> object:
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value
