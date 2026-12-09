###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2026, John McNamara, jmcnamara@cpan.org
#

import unittest
from io import StringIO

from xlsxwriter.sharedstrings import SharedStringTable
from xlsxwriter.worksheet import Worksheet


class TestDynamicArrayFormula(unittest.TestCase):
    """Test dynamic array formula routing and cached result types."""

    def _assemble(self, formula, value):
        fh = StringIO()
        worksheet = Worksheet()
        worksheet._set_filehandle(fh)
        worksheet.str_table = SharedStringTable()
        worksheet.select()
        worksheet.write_formula(0, 0, formula, None, value)
        worksheet._assemble_xml_file()
        return fh.getvalue()

    def test_stockhistory_is_written_as_a_dynamic_array(self):
        xml = self._assemble(
            '=STOCKHISTORY("MSFT",DATE(2024,1,1),DATE(2024,2,1))', 0
        )

        self.assertIn('cm="1"', xml)
        self.assertIn("_xlfn.STOCKHISTORY", xml)

    def test_cached_boolean_result_keeps_boolean_type(self):
        xml = self._assemble('=REGEXEXTRACT(A1,"[0-9]+")', True)

        self.assertIn('t="b"', xml)
        self.assertIn("<v>1</v>", xml)

    def test_cached_error_result_keeps_error_type(self):
        xml = self._assemble('=REGEXEXTRACT(A1,"[0-9]+")', "#N/A")

        self.assertIn('t="e"', xml)
        self.assertIn("<v>#N/A</v>", xml)
