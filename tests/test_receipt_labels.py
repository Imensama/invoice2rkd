import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import xlrd

from invoice2rkd import core
from invoice2rkd.batch import Batch
from invoice2rkd.excel_writer import write_workbook
from test_money import invoice


SELLER = "合成供应商"


def historical(name, spec):
    return {"seller": SELLER, "name": name, "spec": spec, "unit": "件"}


class ReceiptLabels(unittest.TestCase):
    def test_only_unique_compatible_labels_are_reused(self):
        catalog = core.Catalog([historical("固定支架", "M6×20")])
        self.assertEqual(catalog.receipt_pair(SELLER, "金属固定支架", "M6*20"), ("固定支架", "M6×20"))
        self.assertEqual(catalog.receipt_pair(SELLER, "固定支架M6×20", ""), ("固定支架", "M6×20"))
        for seller, name, spec in (
            ("其他供应商", "金属固定支架", "M6*20"),
            (SELLER, "金属固定支架", "M8*20"),
            (SELLER, "金属固定支架", ""),
            (SELLER, "固定支架10件装", "M6*20"),
        ):
            self.assertEqual(catalog.receipt_pair(seller, name, spec), (name, spec))
        catalog.add_rows([historical("金属固定支架", "M6×20")])
        self.assertEqual(catalog.receipt_pair(SELLER, "加强金属固定支架", "M6*20"),
                         ("加强金属固定支架", "M6*20"))

    def test_learn_single_workbook_then_export_and_keep_original_columns(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            old, new = root / "历史测试.xls", root / "新测试.xls"
            inv = invoice()
            inv.seller = SELLER
            line = inv.items[0]
            line.name, line.spec = "固定支架", "M6×20"
            with patch.object(core, "USER_DIR", root), patch.object(core, "RESOURCES", core.ResourceStore()):
                write_workbook([inv], old)
                self.assertEqual(core.learn_from_folder(str(old))[0], 1)
                line.name, line.spec = "金属固定支架", "M6*20"
                write_workbook([inv], new)
                sheet = xlrd.open_workbook(new, formatting_info=True).sheet_by_index(0)
                self.assertEqual(sheet.row_values(3, 1, 3), ["固定支架", "M6×20"])
                self.assertEqual(sheet.row_values(3, 13, 15), ["金属固定支架", "M6*20"])
                self.assertTrue(sheet.colinfo_map[13].hidden and sheet.colinfo_map[14].hidden)
                self.assertEqual((sheet.colinfo_map[1].width, sheet.colinfo_map[2].width), (6992, 7152))
                self.assertEqual(sheet.row_values(3, 7, 10), [100.0, 13.0, 113.0])

                line.receipt_name, line.receipt_spec = "人工简称", ""
                batch = Batch.create(root / "batches")
                batch.result.invoices = [inv]
                batch.save()
                restored = Batch.load(batch.job_id, root / "batches").result.invoices[0]
                self.assertEqual(restored.items[0].receipt_pair(SELLER), ("人工简称", ""))
                manual = root / "手工简称.xls"
                write_workbook([restored], manual)
                sheet = xlrd.open_workbook(manual).sheet_by_index(0)
                self.assertEqual(sheet.row_values(3, 1, 3), ["人工简称", ""])
                self.assertEqual(sheet.row_values(3, 13, 15), ["金属固定支架", "M6*20"])

    def test_remembered_labels_survive_restart_and_distinguish_supplier_and_model(self):
        with tempfile.TemporaryDirectory() as directory, patch.object(core, "USER_DIR", Path(directory)):
            store = core.ResourceStore()
            store.save_receipt_alias(SELLER, "金属固定支架", "M6×20", "人工简称", "")
            restored = core.ResourceStore()
            self.assertEqual(restored.receipt_pair(SELLER, "金属固定支架", "M6*20"), ("人工简称", ""))
            self.assertEqual(restored.receipt_pair(SELLER, "金属固定支架", "M8*20"), ("金属固定支架", "M8*20"))
            self.assertEqual(restored.receipt_pair("不同供应商", "金属固定支架", "M6*20"),
                             ("金属固定支架", "M6*20"))
