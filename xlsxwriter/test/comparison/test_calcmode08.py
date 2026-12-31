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
        self.set_filename("calcmode08.xlsx")

    def test_create_file(self):
        """Test iterative calculation with the manual calculation mode."""

        workbook = Workbook(self.got_filename)
        workbook.add_worksheet()

        workbook.set_calc_mode("manual")
        workbook.set_calc_iterations(100, 0.001)

        workbook.close()

        self.assertExcelEqual()
