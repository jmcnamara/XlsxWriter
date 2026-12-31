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
        self.set_filename("rich_string13.xlsx")

    def test_create_file(self):
        """Test a rich string with a user defined default format."""

        workbook = Workbook(
            self.got_filename,
            {
                "default_format_properties": {
                    "font_name": "Calibri",
                    "font_size": 20,
                    "font_scheme": "minor",
                },
                "default_row_height": 35,
                "default_column_width": 128,
            },
        )

        worksheet = workbook.add_worksheet()
        worksheet.set_paper(9)
        worksheet.vertical_dpi = 200

        small = workbook.add_format({"font_size": 11})
        big = workbook.add_format({"font_size": 20})

        worksheet.write_rich_string(0, 0, small, "small", big, " BIG ", small, "small")

        workbook.close()

        self.assertExcelEqual()
