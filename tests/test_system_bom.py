import csv
import sys
import tempfile
import unittest
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from build_should_cost_workbook_v1x import load_leaves

class IdentityTests(unittest.TestCase):
    def load(self, rows):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / 'bom.csv'
            with p.open('w', newline='', encoding='utf-8') as f:
                w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
            return load_leaves(p)

    def test_multilevel_qty_and_unknown_mass(self):
        fields = ['CS Part','Quantity','Quantity Basis','Parent Part No']
        rows = [dict(zip(fields, r)) for r in [('A','2','',''),('B','3','per parent','A'),('C','4','per parent','B')]]
        result = self.load(rows)
        self.assertEqual([r['qty'] for r in result], [2,6,24])
        self.assertIsNone(result[2]['net_weight'])

    def test_duplicate_part_without_identity_rejected(self):
        with self.assertRaisesRegex(ValueError, 'ambiguous'):
            self.load([{'CS Part':'A','Quantity':'1'},{'CS Part':'A','Quantity':'2'}])

    def test_positions_preserved(self):
        result = self.load([{'CS Part':'A','Quantity':'1','Record ID':'P1'}, {'CS Part':'A','Quantity':'2','Record ID':'P2'}])
        self.assertEqual([r['record_id'] for r in result], ['P1','P2'])

if __name__ == '__main__': unittest.main()
