"""Run the maintained unit suite and record actual results for release evidence."""
import sys
import unittest
from project import ROOT, write_json

suite = unittest.defaultTestLoader.discover(str(ROOT / 'tests'), pattern='test_*.py')
result = unittest.TextTestRunner(verbosity=2).run(suite)
write_json(ROOT / 'build/unit-test-results.json', dict(
    status='PASS' if result.wasSuccessful() else 'FAIL', count=result.testsRun,
    failures=[str(test) for test, _ in result.failures],
    errors=[str(test) for test, _ in result.errors], skipped=[str(test) for test, _ in result.skipped]))
sys.exit(0 if result.wasSuccessful() else 1)
