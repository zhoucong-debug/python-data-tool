import io
import tempfile
import unittest
from contextlib import redirect_stderr
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

import pandas as pd
from openpyxl import load_workbook

from app import create_app, main
from processor import DataError, SAMPLES, load_batch, process
from report import export_excel


def sample(text, encoding="utf-8"):
    return load_batch([("表格.csv", text.encode(encoding))])


class CleaningTests(unittest.TestCase):
    def test_mixed_input_demo(self):
        batch = load_batch((p.name, p.read_bytes()) for p in SAMPLES)
        result = process(batch)
        self.assertEqual(result.metrics, dict(original=1286, removed=38, dropped=0, filled=26,
                                             result=1248, filtered=0, empty=0))
        self.assertEqual(result.data["订单编号"].nunique(), 1248)
        self.assertEqual(result.fields[4]["total"], 2412)
        self.assertAlmostEqual(result.fields[5]["total"], 578499.2)
        self.assertTrue(pd.isna(batch.raw.iloc[2, 2]))

    def test_trim_and_gbk(self):
        batch = sample(" 编号 ,备注,得分\n0002, NA ,10\n0002,NA,10\n0003,空,2\n", "gbk")
        self.assertEqual(len(process(batch, trim=False).data), 3)
        self.assertEqual(len(process(batch, dedupe=False).data), 3)
        result = process(batch, sort="得分")
        self.assertEqual(result.data["编号"].tolist(), ["0003", "0002"])
        self.assertEqual(result.data["备注"].tolist(), ["空", "NA"])

    def test_merge_by_name_and_header_order(self):
        a = "编号,城市\n01,南京\n02,杭州\n"
        b = "城市,编号,姓名\n南京,01,小林\n"
        batch = load_batch([("a.csv", a.encode()), ("b.csv", b.encode("utf-16"))])
        result = process(batch, key="编号", missing="keep")
        self.assertEqual(result.data.columns.tolist(), ["编号", "城市", "姓名"])
        self.assertEqual(result.data["城市"].tolist(), ["南京", "杭州"])
        self.assertEqual(result.metrics["empty"], 2)

    def test_missing_options_and_empty_key(self):
        batch = sample("证件号,姓名,分数,日期,空列\n001,王,1,2026-01-01,\n,李,2,,\n,,,,\n, 张 ,,,\n")
        r = process(batch, key="证件号")
        self.assertEqual(len(r.data), 3)
        self.assertEqual(r.data.iloc[2].tolist()[1:3], ["张", 1.5])
        self.assertEqual(r.metrics["filled"], 1)
        self.assertEqual(r.metrics["empty"], 7)
        self.assertEqual(process(batch, missing="zero").data.iloc[2]["分数"], 0)
        self.assertEqual(process(batch, missing="keep").metrics["filled"], 0)
        self.assertEqual(process(batch, missing="drop").metrics["dropped"], 3)
        self.assertTrue(process(batch, missing="drop").data.empty)

    def test_filter_literal_search_numeric_date_sort_missing(self):
        batch = sample("顾客,金额,下单日期\nA.,10,2025-10-01\nB,20,2025-09-01\nC,8,2025-10-02\nD,,\n")
        filters = [dict(column="金额", op="ge", value="8"),
                   dict(column="下单日期", op="ge", value="2025-10-01")]
        r = process(batch, filters=filters, sort="金额", descending=True)
        self.assertEqual(r.data["金额"].tolist(), [10, 8])
        self.assertEqual(process(batch, search=".").data["顾客"].tolist(), ["A."])
        self.assertEqual(process(batch, filters=[dict(column="下单日期", op="blank")]).data["顾客"].tolist(), ["D"])
        self.assertEqual(process(batch, sort="金额", missing="keep", descending=True).data.iloc[-1]["顾客"], "D")
        with self.assertRaises(DataError):
            process(batch, filters=[dict(column="金额", op="lt", value="abc")])

    def test_invalid_files(self):
        for text in ("", "A,A\n1,2", "A, B\n1,2,3", ",B\n1,2", "表头\n"):
            with self.subTest(text=text), self.assertRaises(DataError):
                sample(text)
        for name in ("坏文件.xlsx", "未知格式.png"):
            with self.subTest(name=name), self.assertRaisesRegex(DataError, name):
                load_batch([(name, b"broken")])

    def test_text_is_literal_in_excel_and_has_no_links(self):
        r = process(sample("订单编号,备注\n000023,=1+2\n000025,https://example.com\n000026,{=3+4}\n"))
        content = export_excel(r)
        book = load_workbook(io.BytesIO(content))
        self.assertEqual(book.sheetnames, ["处理结果", "统计报表", "处理记录"])
        self.assertEqual(book.active["A2"].value, "000023")
        self.assertEqual(book.active["B2"].data_type, "s")
        self.assertEqual(book.active["B4"].data_type, "s")
        self.assertIsNone(book.active["B3"].hyperlink)
        self.assertEqual(book.active.freeze_panes, "B2")
        self.assertEqual(book.active.auto_filter.ref, "A1:B4")

    def test_empty_result_excel(self):
        r = process(sample("名称,价格\nA,51\nB,0\n"), search="不存在")
        content = export_excel(r)
        wb = load_workbook(io.BytesIO(content), data_only=True)
        self.assertEqual(wb.active.max_row, 1)
        self.assertEqual(wb["统计报表"]["F8"].value, 0)
        self.assertEqual(wb["统计报表"]["C14"].value, "—")
        self.assertIsNone(ZipFile(io.BytesIO(content)).testzip())

    def test_cli_prevents_overwrite(self):
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "结果.xlsx"
            target.write_bytes(b"existing")
            with patch("sys.argv", ["app.py", "--demo", "-o", str(target)]), redirect_stderr(io.StringIO()):
                with self.assertRaises(SystemExit):
                    main()
            self.assertEqual(target.read_bytes(), b"existing")


class InterfaceTests(unittest.TestCase):
    def setUp(self):
        app = create_app()
        app.testing = True
        self.client = app.test_client()
        self.headers = {"X-Local-Tool": "1"}

    def test_local_access(self):
        with self.client.get("/") as home:
            self.assertEqual(home.status_code, 200)
        self.assertEqual(self.client.post("/api/import").status_code, 403)
        self.assertEqual(self.client.get("/", headers={"Host": "other.example"}).status_code, 400)

    def test_import_preview_export_clear(self):
        csv = "编号,金额\n01,25\n02,40\n03,10\n04,40\n"
        uploaded = self.client.post("/api/import", headers=self.headers,
                                    data={"files": (io.BytesIO(csv.encode()), "金额.csv")})
        token = uploaded.json["token"]
        request = dict(token=token, size=1, page=2, rules=dict(sort="金额", descending=True,
                        filters=[dict(column="金额", op="gt", value="10")]))
        preview = self.client.post("/api/preview", headers=self.headers, json=request).json
        self.assertEqual(preview["rows"], [["04", "40"]])
        self.assertEqual(preview["total"], 3)
        exported = self.client.post("/api/export", headers=self.headers, json=request)
        book = load_workbook(io.BytesIO(exported.data), data_only=True)
        self.assertEqual([row[0] for row in list(book.active.values)[1:]], ["02", "04", "01"])
        self.assertEqual(book["统计报表"]["C14"].value, 105)
        self.assertEqual(book["统计报表"]["F8"].value, 3)
        self.client.post("/api/clear", headers=self.headers, json=dict(token=token))
        self.assertEqual(self.client.post("/api/preview", headers=self.headers, json=request).status_code, 410)


if __name__ == "__main__":
    unittest.main()
