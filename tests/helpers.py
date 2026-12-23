"""Shared code for the tests."""
import io
import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from toolbox_cli import get_converter_by_id


class ToolTestCase(unittest.TestCase):
    """Runs every test inside its own temporary folder."""

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.addCleanup(os.chdir, os.getcwd())
        os.chdir(tmp.name)

    def convert(self, tool_id, *filenames, answers=""):
        # A StringIO is not a TTY, so the file selection menu is skipped
        with mock.patch("sys.stdin", io.StringIO(answers)):
            return get_converter_by_id(tool_id).convert(list(filenames))

    def read(self, filename):
        with open(filename, encoding="utf-8") as f:
            return f.read()
