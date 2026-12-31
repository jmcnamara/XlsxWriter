###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2027, John McNamara, jmcnamara@cpan.org
#

from xlsxwriter.workbook import Workbook

from ..excel_comparison_test import ExcelComparisonTest


class TestCompareXLSXFiles(ExcelComparisonTest):
    """
    Test file created by XlsxWriter against a file created by Excel.

    """

    def setUp(self):
        self.set_filename("default_format16.xlsx")

    def test_create_file(self):
        """Test the creation of a file with a non-theme Calibri font"""

        workbook = Workbook(self.got_filename)

        worksheet = workbook.add_worksheet()

        calibri_normal = workbook.add_format(
            {"font_name": "Calibri", "font_size": 11, "font_scheme": "none"}
        )

        worksheet.write_string(0, 0, "Hello")
        worksheet.write_string(1, 0, "Hello", calibri_normal)

        workbook.close()

        self.assertExcelEqual()
