"""Command-line entry point for import, ranking queries and Excel export."""

from __future__ import annotations

import argparse
import os
from datetime import date
from pathlib import Path
from zipfile import BadZipFile

from .api import fetch_products
from .inputs import load_products, market_code
from .report import build_report


def positive(value: str) -> int:
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError("请输入大于零的整数")
    return number


def period(start: date | None, end: date | None) -> str:
    if start is None and end is None:
        return "统计期间以输入文件为准"
    if start is None or end is None or start > end:
        raise ValueError("请同时提供 --start 和 --end，结束日期不得早于开始日期")
    return f"统计期间 {start.isoformat()} 至 {end.isoformat()}"


def queries_from(options: list[str]) -> list[tuple[str, str]]:
    result = []
    for option in options:
        market, separator, keyword = option.partition("=")
        if not separator or not keyword.strip():
            raise ValueError("搜索请使用 --query US=bamboo 形式")
        result.append((market_code(market), keyword.strip()))
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成带商品图、按市场分表的 Kalodata 销量榜")
    modes = parser.add_subparsers(dest="mode", required=True)
    local = modes.add_parser("export", help="导入 CSV、TSV 或 XLSX")
    local.add_argument("inputs", nargs="+", metavar="[站点=]文件", help="例如 US=us.csv，可指定多个文件")
    api = modes.add_parser("fetch", help="通过 Kalodata 官方 API 查询并生成 Excel")
    api.add_argument("--query", action="append", required=True, metavar="站点=关键词", help="例如 US=bamboo，可重复")
    api.add_argument("--pages", type=positive, default=1, help="每个搜索最多查询的页数，每页 100 条")
    for command in (local, api):
        api_dates = command is api
        command.add_argument("--start", type=date.fromisoformat, required=api_dates, metavar="YYYY-MM-DD")
        command.add_argument("--end", type=date.fromisoformat, required=api_dates, metavar="YYYY-MM-DD")
        command.add_argument("-o", "--output", type=Path, required=True, help="输出 .xlsx 文件")
        command.add_argument("--limit", type=positive, default=100, help="各站主榜和各材料参考分组保留的最大行数")
        command.add_argument("--include", action="append", default=[], help="商品名命中至少一个指定文字")
        command.add_argument("--exclude", action="append", default=[], help="移除商品名包含指定文字的行")
        command.add_argument("--image-dir", type=Path, help="复用按商品 ID 命名的本地主图目录")
        command.add_argument("--download-covers", action="store_true", help="联网补充缺少的商品封面")
        command.add_argument("--overwrite", action="store_true", help="替换同名输出文件")

    args = parser.parse_args(argv)
    try:
        description = period(args.start, args.end)
        if args.output.suffix.lower() != ".xlsx":
            raise ValueError("输出文件应使用 .xlsx 后缀")
        if args.output.exists() and not args.overwrite:
            raise ValueError(f"输出文件已存在 {args.output}，使用 --overwrite 可替换")
        if args.image_dir and not args.image_dir.is_dir():
            raise ValueError(f"封面目录不存在 {args.image_dir}")
        if args.mode == "export":
            products = [product for file in args.inputs for product in load_products(file)]
            source = "输入文件样本，按销量降序"
        else:
            if (args.end - args.start).days >= 30:
                raise ValueError("Kalodata 产品榜 API 统计期间最多 30 个自然日")
            secret = os.environ.get("KALODATA_SECRET_KEY", "").strip()
            if not secret:
                raise ValueError("请设置环境变量 KALODATA_SECRET_KEY")
            date_range = f"{args.start.isoformat()}~{args.end.isoformat()}"
            products = fetch_products(queries_from(args.query), date_range, args.pages, secret)
            source = f"Kalodata 官方产品榜，每个搜索最多 {args.pages} 页"
        include = [word.casefold() for word in args.include]
        exclude = [word.casefold() for word in args.exclude]
        matched = []
        for product in products:
            title = product.title.casefold()
            if include and not any(word in title for word in include):
                continue
            if any(word in title for word in exclude):
                continue
            matched.append(product)
        result = build_report(
            matched, args.output, limit=args.limit, period=description, source=source,
            image_dir=args.image_dir, download=args.download_covers, overwrite=args.overwrite,
        )
    except (ValueError, OSError, BadZipFile) as error:
        parser.exit(2, f"错误 {error}\n")
    print(f"已生成 {args.output}，{result.markets} 个站点，主榜 {result.ranked} 行，"
          f"材料参考 {result.reference} 行，嵌入 {result.images} 张封面。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
