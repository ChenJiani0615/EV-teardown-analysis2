import importlib.util
import unittest
from pathlib import Path
p=Path(__file__).resolve().parents[1]/'.github/skills/ev-teardown-benchmark/scripts/benchmark_basis_check.py'
spec=importlib.util.spec_from_file_location('gate',p);g=importlib.util.module_from_spec(spec);spec.loader.exec_module(g)

class BenchmarkTests(unittest.TestCase):
    def test_conditional_needs_adjustment(self):
        errors=[];g.check_engineering_row(['M01','条件可比','','','候选 目标 验证 判定'],'A',1,errors)
        self.assertTrue(errors)
    def test_incomparable_not_ranked(self):
        errors=[];g.check_engineering_row(['M01','不可比','行业最佳','','候选 目标 验证 判定'],'A',1,errors)
        self.assertTrue(errors)
    def test_missing_insight(self):
        errors=[];g.check_engineering_row(['M01','直接可比','','',''],'A',1,errors)
        self.assertTrue(errors)

    def test_english_insight_does_not_need_fixed_keywords(self):
        errors=[];g.check_engineering_row(['M01','直接可比','','','Keep the locator separate until aged clearance measurements satisfy the drawing limit.'],'A',1,errors)
        self.assertFalse(errors)

if __name__=='__main__': unittest.main()
