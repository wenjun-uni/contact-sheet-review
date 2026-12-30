"""Offline tests. Create only synthetic fixtures inside a temporary directory."""

import json
import os
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "local"))
from customer_sheet import export_rows, load_rows


class CustomerSheetTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.source = self.root / "客户清单.xlsx"
        self.dest = self.root / "核对记录.xlsx"

    def fixture(self, lines, other=False):
        wb = Workbook()
        ws = wb.active
        ws.title = "客户"
        for line in lines:
            ws.append(line)
        if other:
            ws = wb.create_sheet("备份")
            ws.append(["微信号", "联系人"])
            ws.append(["backup_id", "后备"])
        wb.save(self.source)
        wb.close()
        return self.source

    def test_volumes_and_export(self):
        for n in (100, 1000):
            with self.subTest(size=n):
                src = self.fixture(
                    [
                        ["微信号"],
                        [],
                        [
                            "地区",
                            "联系人姓名",
                            "企业名称",
                            "等级",
                            "WeChat ID",
                            "客户需求",
                            "授权联系",
                            "行业",
                            "其他",
                        ],
                        *[
                            [
                                "东区",
                                f"示例{i}",
                                f"公司{i // 2}",
                                "A",
                                f"fake_{i:04}",
                                "样品",
                                "",
                                "制造",
                                f"原始值{i}",
                            ]
                            for i in range(n)
                        ],
                    ]
                )
                original = src.read_bytes()
                rows = load_rows(src)
                self.assertEqual(len(rows), n)
                self.assertEqual(len({r["greeting"] for r in rows}), n)
                for i, row in enumerate(rows):
                    self.assertEqual(row["remark"], f"公司{i // 2}·示例{i}")
                    self.assertEqual(row["row"], i + 4)
                    self.assertEqual(row["status"], "待添加")
                    self.assertEqual(row["consent"], "unknown")
                    self.assertIn("样品", row["greeting"])
                    self.assertEqual(row["original"][-1], ["其他", f"原始值{i}"])
                rows[0].update(updated_at="2026-01-01T00:00:00+08:00", result="演练")
                out = self.root / f"result-{n}.xlsx"
                export_rows(json.loads(json.dumps(rows)), out)
                self.assertEqual(src.read_bytes(), original)
                self.assertEqual(out.stat().st_mode & 0o077, 0)
                wb = load_workbook(out, read_only=True, data_only=False)
                self.assertEqual(wb.active.max_row, n + 1)
                self.assertEqual(wb.active["Q2"].value, rows[0]["updated_at"])
                self.assertEqual(wb.active["R2"].value, "演练")
                wb.close()
                reloaded = load_rows(out)
                self.assertEqual(len(reloaded), n)
                self.assertEqual(reloaded[0]["original"], rows[0]["original"])

    def test_transitive_and_consent(self):
        src = self.fixture(
            [
                ["手机号", "微信ID", "公司名", "联系人", "已授权", "勿扰", "申请语"],
                ["+1 202-555-0100", "Mock_a", "甲", "陈", "是", "", "指定内容"],
                ["+12025550101", "mock_b", "乙", "王", "是"],
                ["+12025550100", "MOCK_B", "丙", "高", "是"],
                ["", "blocked", "丁", "刘", "是"],
                ["", "Blocked", "丁", "刘", "是", "是"],
                ["", "allowed", "戊", "李", "是", "否"],
                ["", "refused", "己", "曾", "不同意"],
            ]
        )
        rows = load_rows(src)
        self.assertEqual(rows[0]["phone"], "+12025550100")
        self.assertEqual(rows[0]["greeting"], "指定内容")
        self.assertEqual(
            [r["status"] for r in rows],
            ["待核对", "重复", "重复", "禁止联系", "重复", "待添加", "禁止联系"],
        )
        self.assertEqual(
            [r["duplicate_of"] for r in rows], [None, 2, 2, None, 5, None, None]
        )
        self.assertEqual(
            [r["consent"] for r in rows],
            ["unknown", "unknown", "unknown", "no", "no", "yes", "no"],
        )

    def test_previous_status(self):
        src = self.fixture(
            [
                ["微信号", "姓名", "状态"],
                ["testA", "一"],
                ["TESTA", "一", "已申请"],
                ["testB", "二", "已通过"],
                ["testC", "三", "陌生状态"],
                ["testD", "四", "搜索不到"],
                ["", "无账号"],
                ["testE", "五", "已是好友"],
                ["testF", "六", "异常"],
            ]
        )
        self.assertEqual(
            [r["status"] for r in load_rows(src)],
            [
                "已申请",
                "重复",
                "已通过",
                "待核对",
                "搜索不到",
                "异常",
                "已通过",
                "异常",
            ],
        )

    def test_formula_and_overwrite_protection(self):
        src = self.fixture(
            [
                ["微信号", "联系人", "联系授权", "打招呼语", "自定义字段"],
                [
                    "fake_1",
                    "模拟",
                    "是",
                    "=1+1",
                    '=HYPERLINK("https://invalid.example")',
                ],
            ]
        )
        rows = load_rows(src)
        self.assertEqual(rows[0]["status"], "异常")
        self.assertEqual(rows[0]["consent"], "unknown")
        self.assertIn("公式", rows[0]["reason"])
        rows[0]["result"] = "=2+2"
        with self.assertRaises(FileExistsError):
            export_rows(rows, src)
        export_rows(rows, self.dest)
        wb = load_workbook(self.dest, data_only=False)
        self.assertFalse(any(c.data_type == "f" for c in wb.active[2]))
        self.assertEqual(wb.active["R2"].value, "=2+2")
        self.assertEqual(wb.active["V2"].value, "=1+1")
        wb.close()
        with self.assertRaises(FileExistsError):
            export_rows(rows, self.dest)
        link = self.root / "链接.xlsx"
        os.symlink(self.root / "无文件.xlsx", link)
        with self.assertRaises(FileExistsError):
            export_rows(rows, link)

    def test_ambiguous_table_or_headers(self):
        src = self.fixture([["WXID", "联系人"], ["extract_fake", "甲"]], other=True)
        with self.assertRaisesRegex(ValueError, "多个工作表"):
            load_rows(src)
        self.assertEqual(load_rows(src, sheet="备份")[0]["wechat"], "backup_id")
        with self.assertRaisesRegex(ValueError, "未找到指定"):
            load_rows(src, sheet="不存在")
        src = self.fixture([["微信号", "WXID", "联系人"], ["alpha", "beta", "甲"]])
        with self.assertRaisesRegex(ValueError, "重复含义"):
            load_rows(src)
        src = self.fixture([["姓名", "公司"], ["陈", "示例"]])
        with self.assertRaisesRegex(ValueError, "表头"):
            load_rows(src)


if __name__ == "__main__":
    unittest.main()
