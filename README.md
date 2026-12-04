# Kalodata 商品销量表生成器

把 Kalodata 商品数据整理成 Excel。先看市场总览，再打开任一国家工作表查看销量排名、商品封面、原始 ID 和本币金额。每个站点默认最多 100 条主榜记录，零销量商品和空站点省略。

[下载 14 站实际销量样表](./竹制品-各国销量榜-带图-有数据站点.xlsx)

## 快速开始

需要 Python 3.10 或更新版本。下载或克隆仓库，在项目目录运行以下命令。

```sh
git clone https://github.com/xiaohuangzhengbang/kalodata-sales-exporter.git
cd kalodata-sales-exporter
python -m pip install .
kalodata-sales export examples/products.csv -o report.xlsx --start 2026-11-02 --end 2026-12-01 --download-covers
```

示例 CSV 摘自仓库中的历史销量表。运行后打开 `report.xlsx`。已在原工作簿内嵌入的封面会直接复用。`--download-covers` 补充可访问的封面，`--image-dir ./covers` 可优先读取按商品 ID 命名的 JPG、PNG 或 WebP。

## 导入自己的表格

支持 CSV、TSV 和 XLSX。表头至少包含商品 ID、商品名称、销量和站点。也可在文件名前单独指定站点。

```sh
kalodata-sales export US=us.csv SG=sg.xlsx -o comparison.xlsx --download-covers
kalodata-sales export "竹制品-各国销量榜-带图-有数据站点.xlsx" -o rebuilt.xlsx --start 2026-11-02 --end 2026-12-01
```

| 字段 | 示例 | 说明 |
| --- | --- | --- |
| `market` 或 `站点` | `US` | XLSX 可按站点命名工作表 |
| `product_id` 或 `商品 ID` | `1729442635410542851` | XLSX 中用文本保留完整 ID |
| `product_name` 或 `商品原名` | `Bamboo Toothbrush` | 商品标题 |
| `sales` 或 `销量（件）` | `3678` | 支持整数和 `万`、`K` 等显示单位 |
| `currency` 或 `本币` | `USD` | 金额为纯数字时须填站点本币 |
| `revenue` 或 `成交额（原显示）` | `$3.05万` | 可选，保留原金额显示 |
| `unit_price` 或 `平均销售价` | `$8.29` | 可选 |
| `cover_url` 或 `封面网址` | HTTPS 封面地址 | 可选 |
| `material` 或 `材料分类` | `竹材成品` | 可选，竹纤维及竹浆、竹质部件或组合可以作为材料参考 |

其它有值的字段会保留。销量并列时按商品 ID 排序，同站点同 ID 去重。请使用同一统计期的数据，如发现重复商品的销量不同，命令会提示核对。`--include` 和 `--exclude` 可按商品标题筛选，`--limit` 可调整每组记录上限。

## 用官方 API 拉取

在 Kalodata Open Center 开通 API 后，将自己的密钥设置到 `KALODATA_SECRET_KEY` 环境变量。接口需要相应的访问权限及额度。

```powershell
$env:KALODATA_SECRET_KEY = Read-Host 'Kalodata Secret Key'
kalodata-sales fetch --query US=bamboo --query ID=bambu --start 2026-11-02 --end 2026-12-01 -o report.xlsx --download-covers
```

每条搜索输入 `站点代码=当地关键词`，最多查询 30 天。默认每条搜索查询一页，每页 100 条候选。用 `--pages` 增加候选页数，用 `--exclude` 移除标题里已知的无关词。排名和销量合计都基于取得的样本。接口拒绝请求时，命令显示错误并停止。

[Kalodata 官方商品榜 API 文档](https://www.kalodata.com/open-center/docs?endpoint=%2Fopenapi%2Fv1%2Ftiktok%2Fproduct%2Frank)

## 开发与验证

```sh
python -m unittest discover -s tests
python -m kalodata_sales --help
```

代码采用 MIT 许可证。历史样表中的数据和商品图片保留各自来源的权利。
