"""Check the records WPS/Excel will actually follow for each pivot cache."""
import sys
import unittest
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "app/browser"), str(ROOT / "app")]
from browser_jobs import pivot, sheet


class PivotExportTest(unittest.TestCase):
    def test_each_cache_reads_its_own_records_after_sheet_reorder(self):
        book = Workbook()
        book.remove(book.active)
        for i in range(1, 4):
            source = sheet(book, f"底表{i}", ["SKU", "数量"], [(f"SKU-{i}", i)] * i)
            target = book.create_sheet(f"汇总{i}", 0)
            pivot(book, target, "数量汇总", source, "SKU", ["数量"], cache_id=100+i)
        output = BytesIO()
        book.save(output)
        output.seek(0)
        loaded = load_workbook(output)
        for i in range(1, 4):
            cache = loaded[f"汇总{i}"]._pivots[0].cache
            self.assertEqual(cache.cacheSource.worksheetSource.sheet, f"底表{i}")
            self.assertEqual(cache.recordCount, i)
            self.assertEqual(len(cache.records.r), i)
            self.assertEqual(sum(row._fields[1].v for row in cache.records.r), i*i)
        loaded.close()


if __name__ == "__main__":
    unittest.main()
