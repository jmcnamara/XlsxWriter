###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2026, John McNamara, jmcnamara@cpan.org
#

from xlsxwriter.sharedstrings import SharedStringTable
from xlsxwriter.workbook import Workbook

from ..excel_comparison_test import ExcelComparisonTest


class TestCompareXLSXFiles(ExcelComparisonTest):
    """
    Test file created by XlsxWriter against a file created by Excel.

    """

    def setUp(self):
        self.set_filename("hyperlink53.xlsx")

        self.ignore_files = [
            "xl/calcChain.xml",
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ]

    def test_create_file(self):
        """Test the creation of a simple XlsxWriter file with hyperlinks."""

        workbook = Workbook(self.got_filename)

        worksheet = workbook.add_worksheet()
        url_format = workbook.get_default_url_format()

        # Maintain the links but overwrite the strings with formulas.
        worksheet.write_url(0, 0, r"file:///C:\Temp\Book1.xlsx#Sheet1!A1")
        worksheet.write_formula(0, 0, "=1+1", url_format, 2)

        worksheet.write_url(1, 0, "https://www.rust-lang.org/learn#get-started")
        worksheet.write_formula(1, 0, "=1+2", url_format, 3)

        # Reset the SST for testing.
        workbook.str_table = SharedStringTable()

        workbook.close()

        self.assertExcelEqual()
