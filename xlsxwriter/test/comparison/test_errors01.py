###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2027, John McNamara, jmcnamara@cpan.org
#

from xlsxwriter.workbook import Workbook
from xlsxwriter.worksheet import Worksheet

from ..excel_comparison_test import ExcelComparisonTest


class TestCompareXLSXFiles(ExcelComparisonTest):
    """
    Test file created by XlsxWriter against a file created by Excel.

    """

    def setUp(self):
        self.set_filename("errors01.xlsx")

    def test_create_file(self):
        """Test writing Excel error values."""

        workbook = Workbook(self.got_filename)
        worksheet = workbook.add_worksheet()

        worksheet.write_error(0, 0, "#DIV/0!")
        worksheet.write_error(1, 0, "#N/A")
        worksheet.write_error(2, 0, "#NAME?")
        worksheet.write_error(3, 0, "#NULL!")
        worksheet.write_error(4, 0, "#NUM!")
        worksheet.write_error(5, 0, "#REF!")
        worksheet.write_error(6, 0, "#VALUE!")

        workbook.close()

        self.assertExcelEqual()

    def test_create_file_with_a1_notation(self):
        """Test writing Excel error values."""

        workbook = Workbook(self.got_filename)
        worksheet = workbook.add_worksheet()

        worksheet.write_error("A1", "#DIV/0!")
        worksheet.write_error("A2", "#N/A")
        worksheet.write_error("A3", "#NAME?")
        worksheet.write_error("A4", "#NULL!")
        worksheet.write_error("A5", "#NUM!")
        worksheet.write_error("A6", "#REF!")
        worksheet.write_error("A7", "#VALUE!")

        workbook.close()

        self.assertExcelEqual()

    def test_create_file_constant_memory(self):
        """Test writing Excel error values in constant_memory mode."""

        workbook = Workbook(self.got_filename, {"constant_memory": True})
        worksheet = workbook.add_worksheet()

        worksheet.write_error(0, 0, "#DIV/0!")
        worksheet.write_error(1, 0, "#N/A")
        worksheet.write_error(2, 0, "#NAME?")
        worksheet.write_error(3, 0, "#NULL!")
        worksheet.write_error(4, 0, "#NUM!")
        worksheet.write_error(5, 0, "#REF!")
        worksheet.write_error(6, 0, "#VALUE!")

        workbook.close()

        # Ignore the row elements since constant_memory doesn't write spans.
        self.ignore_elements = {"xl/worksheets/sheet1.xml": ["<row"]}

        self.assertExcelEqual()

    def test_invalid_error_value(self):
        """Test an invalid Excel error value."""

        worksheet = Worksheet()

        with self.assertRaises(ValueError):
            worksheet.write_error(0, 0, "#BAD!")
