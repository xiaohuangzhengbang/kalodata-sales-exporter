import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import load_workbook
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor
from PIL import Image

from kalodata_sales.api import fetch_products
from kalodata_sales.inputs import load_products, normalize
from kalodata_sales.report import select_rows


ROOT = Path(__file__).resolve().parent.parent


class ReportWorkflow(unittest.TestCase):
    def test_cli_import_ranks_and_reuses_embedded_image(self):
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch)
            source = folder / "input.csv"
            source.write_text(
                "market,product_id,product_name,sales,currency,revenue,extra\n"
                "US,1729442635410542851,=Literal title,31,USD,$310,original\n"
                "US,1731844591071826285,Board,20,USD,$180,second\n"
                "GB,1729643109620095122,Tray,8,GBP,£96,\n"
                "SG,1729478803157714415,Mat,0,SGD,S$0,\n",
                encoding="utf-8",
            )
            image = folder / "1729442635410542851.jpg"
            Image.new("RGB", (48, 48), "#c09050").save(image)
            output = folder / "report.xlsx"
            command = [
                sys.executable, "-m", "kalodata_sales", "export", str(source),
                "-o", str(output), "--image-dir", str(folder), "--limit", "1",
            ]
            subprocess.run(command, check=True, cwd=ROOT, capture_output=True)
            report = load_workbook(output)
            self.assertEqual(report.sheetnames, ["市场总览", "美国", "英国"])
            self.assertEqual(report["市场总览"]["F10"].value, 31)
            self.assertEqual(report["英国"]["G10"].value, "GBP")
            self.assertEqual(report["美国"]["C10"].value, "=Literal title")
            self.assertEqual(report["美国"]["C10"].data_type, "s")
            self.assertEqual(report["美国"]["J10"].value, "1729442635410542851")
            self.assertEqual(report["美国"]["M10"].value, "original")
            self.assertEqual(report["美国"].freeze_panes, "D10")
            anchor = report["美国"]._images[0].anchor
            self.assertIsInstance(anchor, TwoCellAnchor)
            self.assertEqual((anchor._from.row, anchor._from.col, anchor.editAs), (9, 1, "twoCell"))
            report.close()
            products = load_products(str(output))
            self.assertEqual(products[0].cover_bytes, image.read_bytes())
            self.assertEqual(products[0].sales, 31)

    def test_currency_mismatch_and_conflicting_duplicates_are_visible(self):
        row = {"market": "SG", "product_id": "1729478803157714415", "title": "Mat", "sales": 5}
        with self.assertRaisesRegex(ValueError, "SGD"):
            normalize({**row, "currency": "USD", "revenue": "$19"}, "test")
        first = normalize(row, "test")
        second = normalize({**row, "sales": 6}, "test")
        with self.assertRaisesRegex(ValueError, "销量冲突"):
            select_rows([first, second], 100)

    def test_rank_request_uses_native_currency_and_documented_sales_field(self):
        opener = Mock()
        opener.open.return_value = io.BytesIO(json.dumps({
            "success": True,
            "data": [{
                "product_id": "1729478803157714415", "product_name": "Mat", "sales_volumn": 27,
                "unit_price": 9, "revenue": 242.9, "live_revenue": 48,
            }],
        }).encode())
        with patch("kalodata_sales.api.build_opener", return_value=opener):
            records = fetch_products([("SG", "bamboo")], "2026-11-02~2026-12-01", 1, "test-key")
        request = opener.open.call_args.args[0]
        params = json.loads(request.data)
        self.assertEqual(request.method, "POST")
        self.assertEqual(request.get_header("Secret-key"), "test-key")
        self.assertEqual(params["currency"], "SGD")
        self.assertEqual(params["sort_field"], {"field": "sales_volumn", "type": "DESC"})
        self.assertEqual(params["page_number"], 1)
        self.assertEqual((records[0].sales, records[0].revenue, records[0].extra["live_revenue"]), (27, 242.9, 48))


if __name__ == "__main__":
    unittest.main()
