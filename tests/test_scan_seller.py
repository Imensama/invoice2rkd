import unittest
from unittest.mock import patch

from invoice2rkd import core
from test_money import page


def ocr_boxes(*cells):
    result = [
        ([[x, y], [x + width, y], [x + width, y + 8], [x, y + 8]], text, 0.99)
        for text, x, y, width in cells
    ]
    return core.boxes_from_result(result)


class ScanSeller(unittest.TestCase):
    def test_ocr_name_maps_from_different_layouts_to_model(self):
        name = "青杉测试设备有限公司"
        for cells in (
            [("名称：" + name, 460, -20, 220)],
            [("名", 447, -20, 12), ("称", 465, -20, 12), ("：", 479, -20, 8),
             ("青杉测试", 545, -20, 65), ("设备有限公司", 620, -20, 95)],
            [(name, 550, -20, 190)],
            [("销售方信息", 14, -20, 68), ("名称：" + name, 130, -20, 225)],
        ):
            with self.subTest(cells=cells):
                buyer = [] if cells[0][1] == 14 else [("名称：云峰测试采购有限公司", 25, -20, 280)]
                boxes = ocr_boxes(*buyer, *cells, ("名称：页脚广告有限公司", 550, 145, 220))
                self.assertEqual(page(extra_boxes=boxes).seller, name)

    def test_buyer_and_unrelated_names_do_not_become_the_seller(self):
        boxes = ocr_boxes(
            ("名称：另一家采购有限公司", 25, -20, 260),
            ("统一社会信用代码：A123", 440, -20, 220),
            ("发票备注：样例技术有限公司", 520, -5, 260),
            ("名称：页脚广告有限公司", 550, 145, 220),
        )
        self.assertEqual(page(extra_boxes=boxes).seller, "")

    def test_unlabelled_company_near_a_separate_seller_marker(self):
        name = "青杉测试设备有限公司"
        boxes = ocr_boxes(("销售方信息", 450, -40, 100), (name, 535, -20, 220))
        self.assertEqual(page(extra_boxes=boxes).seller, name)

    def test_recognized_name_is_not_replaced_by_similar_catalog_entry(self):
        name = "青杉测试设备有限公司"
        boxes = ocr_boxes(("名称：" + name, 470, -20, 230))
        with patch.object(core.RESOURCES.catalog, "sellers", {"青杉测试设施有限公司"}):
            self.assertEqual(page(extra_boxes=boxes).seller, name)

    def test_conflicting_seller_names_remain_unresolved(self):
        boxes = ocr_boxes(("名称：青杉测试设备有限公司", 470, -25, 225),
                          ("名称：青松测试设备有限公司", 470, -10, 225))
        self.assertEqual(page(extra_boxes=boxes).seller, "")
