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
        self.set_filename("dynamic_array05.xlsx")

        self.ignore_files = [
            "xl/calcChain.xml",
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ]

    def test_create_file(self):
        """Test the creation of a file with newer future functions."""

        workbook = Workbook(self.got_filename, {"use_future_functions": True})

        worksheet = workbook.add_worksheet()
        worksheet.excel_version = 2010

        worksheet.write("A1", "abc123")
        worksheet.write("A2", 1)
        worksheet.write("A3", 3)

        worksheet.write_formula("B1", '=REGEXTEST(A1,"[0-9]+")', None, True)
        worksheet.write_formula("B2", '=REGEXREPLACE(A1,"[0-9]+","#")', None, "abc#")
        worksheet.write_formula("B3", "=PERCENTOF(A2,A2:A3)", None, 0.25)

        workbook.close()

        self.assertExcelEqual()
