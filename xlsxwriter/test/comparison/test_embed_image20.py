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

        self.set_filename("embed_image20.xlsx")

    def test_create_file(self):
        """Test the creation of a simple XlsxWriter file with image(s)."""

        workbook = Workbook(self.got_filename)

        worksheet = workbook.add_worksheet()

        worksheet.embed_image(
            0, 0, self.image_dir + "red.png", {"description": "First"}
        )
        worksheet.embed_image(
            1, 0, self.image_dir + "red.png", {"description": "Second"}
        )
        worksheet.embed_image(
            2, 0, self.image_dir + "red.png", {"description": "First"}
        )

        workbook.close()

        self.assertExcelEqual()

    def test_create_file_with_constant_memory(self):
        """Test the creation of a simple XlsxWriter file with image(s)."""

        # Ignore the row elements since constant_memory doesn't write spans.
        self.ignore_elements = {"xl/worksheets/sheet1.xml": ["<row"]}

        workbook = Workbook(
            self.got_filename, {"constant_memory": True, "in_memory": False}
        )

        worksheet = workbook.add_worksheet()

        worksheet.embed_image(
            0, 0, self.image_dir + "red.png", {"description": "First"}
        )
        worksheet.embed_image(
            1, 0, self.image_dir + "red.png", {"description": "Second"}
        )
        worksheet.embed_image(
            2, 0, self.image_dir + "red.png", {"description": "First"}
        )

        workbook.close()

        self.assertExcelEqual()
