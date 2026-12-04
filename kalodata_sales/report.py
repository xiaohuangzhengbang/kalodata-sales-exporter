"""Build a filtered, image-embedded Excel report from product records."""

from __future__ import annotations

import io
import tempfile
import threading
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from itertools import islice
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from openpyxl import Workbook
from openpyxl.drawing.image import Image as SheetImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image, ImageOps

from .inputs import MARKETS, Product, cell_text


SOURCE = "https://www.kalodata.com/product"
IMAGE_BASE = "https://img.kalowave.cn/tiktok.product/"
BODY_FONT = Font(name="Arial", size=10, color="203044")
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="24364B")
STRIPE = PatternFill("solid", fgColor="DFEFF5")
CENTER = Alignment(horizontal="center", vertical="center")
LIMIT_BYTES = 5_000_000
HEADERS = [
    "站内排名", "商品图 / 商品 ID", "商品原名", "销量（件）", "成交额（原显示）", "平均销售价", "本币",
    "材料分类", "品类", "商品 ID", "封面网址", "封面状态",
]


@dataclass(frozen=True)
class ReportResult:
    markets: int
    ranked: int
    reference: int
    images: int


def select_rows(products: list[Product], limit: int) -> dict[str, list[tuple[int, Product]]]:
    unique: dict[tuple[str, str], Product] = {}
    for product in products:
        key = product.market, product.product_id
        previous = unique.get(key)
        if previous and product.sales != previous.sales:
            raise ValueError(f"{product.market} 商品 {product.product_id} 的销量冲突，请核对输入期间")
        unique.setdefault(key, product)

    by_market: dict[str, list[Product]] = {}
    for product in unique.values():
        if product.sales > 0:
            by_market.setdefault(product.market, []).append(product)
    markets = {}
    for market, rows in by_market.items():
        rows.sort(key=lambda product: (-product.sales, product.product_id))
        main = [product for product in rows if not product.reference][:limit]
        if not main:
            continue
        selected = list(enumerate(main, 1))
        groups = sorted({product.material for product in rows if product.reference})
        for group in groups:
            reference = [product for product in rows if product.material == group][:limit]
            selected.extend(enumerate(reference, 1))
        markets[market] = selected
    return markets


def cover_url(product: Product) -> str:
    return product.cover_url or f"{IMAGE_BASE}{product.product_id}/cover.png"


def thumbnail(raw: bytes) -> bytes | None:
    try:
        with Image.open(io.BytesIO(raw)) as image:
            if min(image.size) < 16:
                return None
            if image.format in {"JPEG", "PNG"} and max(image.size) <= 256:
                image.load()
                return raw
            photo = ImageOps.exif_transpose(image).convert("RGBA")
            photo.thumbnail((160, 160), Image.Resampling.LANCZOS)
            canvas = Image.new("RGB", (160, 160), "white")
            canvas.paste(photo, ((160 - photo.width) // 2, (160 - photo.height) // 2), photo)
            output = io.BytesIO()
            canvas.save(output, "JPEG", quality=88, optimize=True)
            return output.getvalue()
    except (OSError, Image.DecompressionBombError):
        return None


def prepare_covers(products: list[Product], directory: Path | None, download: bool) -> list[bytes | None]:
    paused = threading.Event()

    def get(product: Product) -> bytes | None:
        if product.cover_bytes:
            embedded = thumbnail(product.cover_bytes)
            if embedded:
                return embedded
        if directory:
            for suffix in (".jpg", ".jpeg", ".png", ".webp"):
                path = directory / (product.product_id + suffix)
                if path.is_file():
                    local = thumbnail(path.read_bytes())
                    if local:
                        return local
        if not download or paused.is_set():
            return None
        try:
            request = Request(cover_url(product), headers={"Accept": "image/*"})
            with urlopen(request, timeout=12) as response:
                raw = response.read(LIMIT_BYTES + 1)
            return thumbnail(raw) if len(raw) <= LIMIT_BYTES else None
        except HTTPError as error:
            if error.code == 429:
                paused.set()
        except (URLError, TimeoutError, ValueError):
            pass
        return None

    with ThreadPoolExecutor(max_workers=4) as workers:
        return list(workers.map(get, products))


def literal(cell, value):
    cell.value = cell_text(value)
    if isinstance(cell.value, str):
        cell.data_type = "s"


def heading(sheet, title: str, period: str, source: str):
    sheet.sheet_view.showGridLines = False
    sheet["A2"] = title
    sheet["A2"].font = Font(name="Arial", size=16, bold=True, color="182A40")
    sheet.row_dimensions[2].height = 25
    sheet["A4"] = "Kalodata 商品榜"
    sheet["A4"].hyperlink = SOURCE
    sheet["A4"].style = "Hyperlink"
    for row, value in ((5, period), (6, source)):
        sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
        literal(sheet.cell(row, 1), value)
        sheet.cell(row, 1).font = BODY_FONT
        sheet.row_dimensions[row].height = 19


def table(sheet, headers: list[str], records: list[list[object]], name: str):
    last_column = get_column_letter(len(headers))
    for column, label in enumerate(headers, 1):
        cell = sheet.cell(9, column, label)
        cell.font, cell.fill, cell.alignment = HEADER_FONT, HEADER_FILL, CENTER
    sheet.row_dimensions[9].height = 35
    for row, values in enumerate(records, 10):
        for column, value in enumerate(values, 1):
            cell = sheet.cell(row, column)
            literal(cell, value)
            cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="center")
            if row % 2 == 0:
                cell.fill = STRIPE
    listing = Table(displayName=name, ref=f"A9:{last_column}{9 + len(records)}")
    listing.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(listing)


def place_image(sheet, row: int, raw: bytes):
    picture = SheetImage(io.BytesIO(raw))
    picture.anchor = TwoCellAnchor(
        editAs="twoCell",
        _from=AnchorMarker(col=1, row=row - 1, colOff=pixels_to_EMU(48), rowOff=pixels_to_EMU(4)),
        to=AnchorMarker(col=1, row=row - 1, colOff=pixels_to_EMU(108), rowOff=pixels_to_EMU(64)),
    )
    sheet.add_image(picture)


def country_sheet(book: Workbook, market: str, rows: list[tuple[int, Product]], covers: list[bytes | None],
                  period: str, source: str, attempted: bool) -> list[object]:
    name, currency = MARKETS[market]
    sheet = book.create_sheet(name)
    heading(sheet, f"Kalodata {name}商品销量榜", period, f"{market}  {currency}　　{source}")
    extras = dict.fromkeys(key for _, product in rows for key in product.extra if key not in HEADERS)
    records = []
    for (rank, product), cover in zip(rows, covers):
        status = "已嵌入" if cover else ("未取得" if attempted else "缺图")
        records.append([
            rank, f"ID {product.product_id}", product.title, product.sales, product.revenue,
            product.unit_price, currency, product.material or "主榜", product.category,
            product.product_id, "查看封面", status, *(product.extra.get(key) for key in extras),
        ])
    table(sheet, [*HEADERS, *extras], records, f"Products{market}")
    for column, width in enumerate((12, 25, 61, 15, 21, 18, 10, 21, 19, 24, 21, 14), 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    for column in range(len(HEADERS) + 1, len(HEADERS) + len(extras) + 1):
        sheet.column_dimensions[get_column_letter(column)].width = 22
    for row, ((_, product), cover) in enumerate(zip(rows, covers), 10):
        sheet.row_dimensions[row].height = 64
        sheet.cell(row, 2).alignment = Alignment(horizontal="center", vertical="bottom")
        sheet.cell(row, 3).alignment = Alignment(vertical="center", wrap_text=True)
        sheet.cell(row, 4).number_format = "#,##0"
        sheet.cell(row, 10).number_format = "@"
        sheet.cell(row, 11).hyperlink = cover_url(product)
        sheet.cell(row, 11).font = Font(name="Arial", size=10, color="176295", underline="single")
        if cover:
            place_image(sheet, row, cover)
    sheet.freeze_panes = "D10"
    main = [product for _, product in rows if not product.reference]
    return [name, market, currency, len(main), len(rows) - len(main),
            sum(product.sales for product in main), sum(cover is not None for cover in covers)]


def build_report(products: list[Product], output: Path, *, limit: int, period: str, source: str,
                 image_dir: Path | None = None, download: bool = False, overwrite: bool = False) -> ReportResult:
    if output.suffix.lower() != ".xlsx":
        raise ValueError("输出文件应使用 .xlsx 后缀")
    if output.exists() and not overwrite:
        raise ValueError(f"输出文件已存在 {output}，使用 --overwrite 可替换")
    markets = select_rows(products, limit)
    if not markets:
        raise ValueError("输入中没有销量大于零的主榜商品")
    book = Workbook()
    summary = book.active
    summary.title = "市场总览"
    stats = []
    covers = iter(prepare_covers([product for rows in markets.values() for _, product in rows], image_dir, download))
    for market, rows in markets.items():
        market_covers = list(islice(covers, len(rows)))
        stats.append(country_sheet(book, market, rows, market_covers, period, source, bool(download or image_dir)))

    heading(summary, "Kalodata 各国商品销量榜", period, source)
    table(summary, ["国家", "站点", "本币", "主榜商品", "参考商品", "主榜销量（件）", "已嵌入封面"], stats, "Markets")
    for column, width in enumerate((19, 12, 11, 17, 17, 21, 20), 1):
        summary.column_dimensions[get_column_letter(column)].width = width
    for row in range(10, 10 + len(stats)):
        summary.cell(row, 6).number_format = "#,##0"
    summary.freeze_panes = "A10"
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=output.parent) as directory:
        temp = Path(directory) / output.name
        book.save(temp)
        if output.exists() and not overwrite:
            raise ValueError(f"输出文件已存在 {output}")
        temp.replace(output)
    return ReportResult(len(stats), sum(row[3] for row in stats), sum(row[4] for row in stats),
                        sum(row[6] for row in stats))
