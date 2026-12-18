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
        self.set_filename("chart_bar25.xlsx")

        self.ignore_elements = {
            "xl/charts/chart1.xml": ['<c:crosses val="autoZero"'],
            "xl/worksheets/sheet1.xml": ["<pageSetup"],
        }

    def test_create_file(self):
        """Test the creation of a simple XlsxWriter file."""

        workbook = Workbook(self.got_filename)

        worksheet = workbook.add_worksheet()
        worksheet.set_portrait()
        chart = workbook.add_chart({"type": "bar"})

        chart.axis_ids = [101556224, 101558144]
        chart.axis2_ids = [94696960, 94695424]

        data = [[27, 33, 44, 12, 1], [6, 8, 6, 4, 2]]

        worksheet.write_column("A1", data[0])
        worksheet.write_column("B1", data[1])

        chart.add_series({"values": "=Sheet1!$A$1:$A$5"})
        chart.add_series({"values": "=Sheet1!$B$1:$B$5", "y2_axis": 1})

        # Bar charts use the y2 axis as the secondary value axis.
        chart.set_y2_axis({"min": 1, "max": 16, "log_base": 2})

        worksheet.insert_chart("E9", chart)

        workbook.close()

        self.assertExcelEqual()
