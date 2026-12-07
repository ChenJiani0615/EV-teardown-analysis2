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
    def test_target_and_criterion(self):
        errors=[];g.check_engineering_row(['M01','直接可比','','','recommend adoption'],'A',1,errors)
        self.assertTrue(errors)

if __name__=='__main__': unittest.main()
