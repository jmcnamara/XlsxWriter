###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2027, John McNamara, jmcnamara@cpan.org
#

import unittest
from io import StringIO

from xlsxwriter.worksheet import Worksheet


class TestWriteFilterColumn(unittest.TestCase):
    """
    Test the Worksheet _write_filter_column() method.

    """

    def setUp(self):
        self.fh = StringIO()
        self.worksheet = Worksheet()
        self.worksheet._set_filehandle(self.fh)

    def test_write_filter_column(self):
        """Test the _write_filter_column() method"""

        self.worksheet._write_filter_column(0, 1, ["East"])

        exp = """<filterColumn colId="0"><filters><filter val="East"/></filters></filterColumn>"""
        got = self.fh.getvalue()

        self.assertEqual(exp, got)


class TestParseFilterTokens(unittest.TestCase):
    """Regression test for issue: Blankson treated as Blanks."""

    def setUp(self):
        self.worksheet = Worksheet()

    def test_literal_blankson_is_not_blanks(self):
        operator, token = self.worksheet._parse_filter_tokens(
            "x == Blankson", ["x", "==", "Blankson"]
        )
        self.assertEqual(operator, 2)
        self.assertEqual(token, "Blankson")

    def test_blanks_still_special(self):
        operator, token = self.worksheet._parse_filter_tokens(
            "x == Blanks", ["x", "==", "Blanks"]
        )
        self.assertEqual(operator, 2)
        self.assertEqual(token, "blanks")

    def test_nonblanks_still_special(self):
        operator, token = self.worksheet._parse_filter_tokens(
            "x == NonBlanks", ["x", "==", "NonBlanks"]
        )
        self.assertEqual(operator, 5)
        self.assertEqual(token, " ")
