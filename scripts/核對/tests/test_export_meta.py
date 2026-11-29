# -*- coding: utf-8 -*-
"""匯出檔中繼資料：店別條件用地點代碼或門市代碼都算 13 店範圍；兩個都設就不是完整資料。"""
import os
import sys
import tempfile
import unittest

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import export_loader as X

STORES = '050, 063, 064, 054, 055, 068, 024, 046, 057, 025, 004, 005, 009'


def make(conds):
    """做一份最小的匯出檔：中繼資料列＋條件列＋含全部 NEED 欄位的表頭。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(['說明', 'BISHOP & 銷售分析作業'])
    ws.append(['導出時間', '2026-11-29 14:22:52'])
    ws.append([])
    for c in conds:
        ws.append(list(c))
    ws.append([])
    ws.append(X.NEED + [f'其他{i}' for i in range(5)])
    f = tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False)
    f.close()
    wb.save(f.name)
    return f.name


class ExportMeta(unittest.TestCase):
    def tearDown(self):
        os.unlink(self.path)

    def test_store_code_condition_same_as_location(self):
        # 11/29 Yuni 用「門市代碼 IN」匯出，內容跟「地點代碼 IN」版全等
        self.path = make([('門市代碼', ' IN ', STORES), ('單據日期', ' BETWEEN ', '2026-11-28, 2026-11-28')])
        self.assertIsNone(X.check_file(self.path))
        self.assertEqual(len(X._scope(self.path)[2]), 13)

    def test_both_store_conditions_rejected(self):
        # 地點代碼 13 店＋門市代碼只有 024：若後面那列蓋掉前面，會把只有 024 的檔當成 13 店，蓋掉其他店當天資料
        for conds in ([('門市代碼', ' IN ', '024'), ('地點代碼', ' IN ', STORES)],
                      [('地點代碼', ' IN ', STORES), ('門市代碼', ' IN ', '024')]):
            self.path = make(conds + [('單據日期', ' BETWEEN ', '2026-11-28, 2026-11-28')])
            self.assertIsNotNone(X.check_file(self.path), conds)
            os.unlink(self.path)
        self.path = make([])


if __name__ == '__main__':
    unittest.main()
