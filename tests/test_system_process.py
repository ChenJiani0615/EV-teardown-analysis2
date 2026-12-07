import sys
import unittest
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
import build_should_cost_workbook_v1x as g

class ProcessTests(unittest.TestCase):
    def test_quantity(self):
        self.assertAlmostEqual(g.process_total([([1.76],[1],4),([2.5],[1],6)]),22.04)
    def test_serial_yield(self):
        # First step cost 2, yield .8; second 3, yield .5:
        # upstream cost also bears downstream scrap: (2/.8 + 3)/.5 = 11.
        self.assertAlmostEqual(g.process_total([([2,3],[.8,.5],2)]),22)
    def test_invalid_yield(self):
        with self.assertRaises(ValueError): g.process_total([([2],[0],1)])

if __name__=='__main__': unittest.main()
