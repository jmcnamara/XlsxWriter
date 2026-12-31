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
        self.set_filename("image21.xlsx")

        # Ignore the calcPr attributes in this older Excel file.
        self.ignore_elements = {"xl/workbook.xml": ["<calcPr"]}

    def test_create_file(self):
        """Test the creation of a simple XlsxWriter file with image(s)."""

        workbook = Workbook(self.got_filename)

        worksheet = workbook.add_worksheet()

        worksheet.write(2000, 0, "Here")
        worksheet.insert_image(2000, 1, self.image_dir + "logo.png")

        workbook.close()

        self.assertExcelEqual()
