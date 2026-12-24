"""Run with python tests/test_persistence.py without starting the bridge."""
import ast
import json
import os
from pathlib import Path
import tempfile
import time
import unittest
from unittest.mock import patch

source = Path(__file__).resolve().parents[1] / "excel_bridge.py"
tree = ast.parse(source.read_text(encoding="utf-8"))
names = {"_replace_json", "_clean_portfolio_position", "_num_or_none", "set_portfolio"}
tree.body = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
USE_PG = False
PORTFOLIO_KINDS = {"live", "cash", "static"}
PORTFOLIO_MAX = 500
exec(compile(tree, str(source), "exec"))


class PersistenceTests(unittest.TestCase):
    def setUp(self):
        global PORTFOLIO_FILE
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        PORTFOLIO_FILE = Path(folder.name) / "portfolio.json"
        self.row = {"kind": "live", "id": "a", "ticker": "AMD", "shares": 2}
        self.assertTrue(set_portfolio([self.row])[0])
        self.original = PORTFOLIO_FILE.read_bytes()

    def test_replace_failure_preserves_last_copy(self):
        with patch.object(os, "replace", side_effect=OSError("disk full")):
            self.assertFalse(set_portfolio([])[0])
        self.assertEqual(PORTFOLIO_FILE.read_bytes(), self.original)
        self.assertEqual(list(PORTFOLIO_FILE.parent.iterdir()), [PORTFOLIO_FILE])

    def test_reject_incomplete_updates(self):
        for rows in [[self.row, {}], [self.row] * 501, None]:
            self.assertFalse(set_portfolio(rows)[0])
            self.assertEqual(PORTFOLIO_FILE.read_bytes(), self.original)

    def test_explicit_empty_portfolio(self):
        self.assertTrue(set_portfolio([])[0])
        self.assertEqual(json.loads(PORTFOLIO_FILE.read_text())["positions"], [])


if __name__ == "__main__":
    unittest.main()
