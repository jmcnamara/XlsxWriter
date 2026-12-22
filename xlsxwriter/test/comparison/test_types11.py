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
        self.set_filename("types11.xlsx")

    def test_write_nan_and_inf(self):
        """Test writing NAN/INF as Excel errors."""

        workbook = Workbook(self.got_filename)
        worksheet = workbook.add_worksheet()

        worksheet.write(0, 0, float("nan"))
        worksheet.write(1, 0, float("inf"))
        worksheet.write(2, 0, float("-inf"))

        workbook.close()

        self.assertExcelEqual()

    def test_write_nan_and_inf_write_number(self):
        """Test writing NAN/INF as Excel errors."""

        workbook = Workbook(self.got_filename)
        worksheet = workbook.add_worksheet()

        worksheet.write_number(0, 0, float("nan"))
        worksheet.write_number(1, 0, float("inf"))
        worksheet.write_number(2, 0, float("-inf"))

        workbook.close()

        self.assertExcelEqual()

    def test_write_nan_and_inf_constant_memory(self):
        """Test writing NAN/INF as Excel errors in constant_memory mode."""

        workbook = Workbook(self.got_filename, {"constant_memory": True})
        worksheet = workbook.add_worksheet()

        worksheet.write(0, 0, float("nan"))
        worksheet.write(1, 0, float("inf"))
        worksheet.write(2, 0, float("-inf"))

        workbook.close()

        # Ignore the row elements since constant_memory doesn't write spans.
        self.ignore_elements = {"xl/worksheets/sheet1.xml": ["<row"]}

        self.assertExcelEqual()
