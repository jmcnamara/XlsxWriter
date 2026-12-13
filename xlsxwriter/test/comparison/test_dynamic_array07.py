###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2026, John McNamara, jmcnamara@cpan.org
#

from xlsxwriter.workbook import Workbook

from ..excel_comparison_test import ExcelComparisonTest


class TestCompareXLSXFiles(ExcelComparisonTest):
    """
    Test file created by XlsxWriter against a file created by Excel.

    """

    def setUp(self):
        self.set_filename("dynamic_array07.xlsx")

        self.ignore_files = [
            "xl/calcChain.xml",
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ]

    def test_create_file(self):
        """Test the creation of a file with trim range references."""

        workbook = Workbook(self.got_filename)

        worksheet1 = workbook.add_worksheet()
        worksheet2 = workbook.add_worksheet("Sheet 2")
        worksheet1.excel_version = 2010
        worksheet2.excel_version = 2010

        worksheet1.write("A1", 1)
        worksheet1.write("B10", 2)
        worksheet2.write("A1", 5)

        worksheet1.write("D1", "=A1:.A10", None, 1)
        worksheet1.write("D2", "=B1.:B10", None, 2)
        worksheet1.write("D3", "=A1.:.A10", None, 1)
        worksheet1.write("D4", "=$A$1:.$A$10", None, 1)
        worksheet1.write("D5", "=$B$1.:$B$10", None, 2)
        worksheet1.write("D6", "=$A$1.:.$A$10", None, 1)
        worksheet1.write("D7", "=$A1:.A$10", None, 1)
        worksheet1.write("D8", "=A:.A", None, 1)
        worksheet1.write("D9", "='Sheet 2'!A1:.A10", None, 5)
        worksheet1.write("D10", "=A1.:.A10+1", None, 2)

        workbook.close()

        self.assertExcelEqual()
