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
        self.set_filename("default_format20.xlsx")

        # Ignore increased shared string count.
        self.ignore_files = ["xl/sharedStrings.xml"]

    def test_create_file(self):
        """Test setting the default format with a table total row."""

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

        worksheet.write(0, 0, "Column1")
        worksheet.write(0, 1, "Column2")
        worksheet.write(1, 0, 1)

        worksheet.add_table(
            0,
            0,
            2,
            1,
            {
                "total_row": True,
                "columns": [{"total_string": "Total"}, {}],
            },
        )

        worksheet.write(4, 0, "name")

        workbook.close()

        self.assertExcelEqual()
