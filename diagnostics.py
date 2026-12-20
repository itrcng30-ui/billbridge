"""Public offline diagnostics; never connect to a company or inspect bills."""
import io
import json
from pathlib import Path
import unittest
import test_public_smoke


def run_self_check(report_path, bill_path=None):
    if bill_path is not None:
        raise ValueError("Community diagnostics use synthetic data only; omit --self-check-bill.")
    stream = io.StringIO()
    suite = unittest.defaultTestLoader.loadTestsFromModule(test_public_smoke)
    result = unittest.TextTestRunner(stream=stream, verbosity=2).run(suite)
    report = {"ok": result.wasSuccessful(), "tests_run": result.testsRun,
              "tally_connections": 0, "output": stream.getvalue()}
    Path(report_path).write_text(json.dumps(report, indent=2), encoding="utf-8")
    return 0 if report["ok"] else 1
