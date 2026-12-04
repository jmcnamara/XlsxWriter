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
        self.set_filename("autofit11.xlsx")

        self.ignore_files = [
            "xl/calcChain.xml",
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ]

    def test_create_file(self):
        """Test the creation of a simple XlsxWriter file."""

        workbook = Workbook(self.got_filename)

        worksheet = workbook.add_worksheet()

        worksheet.write_formula(0, 0, "=9999+1", None, 10000)

        worksheet.autofit()

        workbook.close()

        self.assertExcelEqual()

    def test_create_file_with_constant_memory(self):
        """Test the creation of a simple XlsxWriter file."""

        # Ignore the row elements since constant_memory doesn't write spans.
        self.ignore_elements = {"xl/worksheets/sheet1.xml": ["<row"]}

        workbook = Workbook(
            self.got_filename, {"constant_memory": True, "in_memory": False}
        )

        worksheet = workbook.add_worksheet()

        worksheet.write_formula(0, 0, "=9999+1", None, 10000)

        worksheet.autofit()

        workbook.close()

        self.assertExcelEqual()
