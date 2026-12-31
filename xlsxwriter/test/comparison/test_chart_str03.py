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
        self.set_filename("chart_str03.xlsx")

    def test_create_file(self):
        """Test the creation of a simple XlsxWriter file with rich strings in the chart data."""

        workbook = Workbook(self.got_filename)

        worksheet = workbook.add_worksheet()
        chart = workbook.add_chart({"type": "column"})
        bold = workbook.add_format({"bold": True})

        chart.axis_ids = [46922368, 58561280]

        worksheet.write_rich_string("B1", "Net ", bold, "Sales")
        worksheet.write("A2", "North")
        worksheet.write_rich_string("A3", "South & ", bold, "East")
        worksheet.write("A4", "West")
        worksheet.write_column("B2", [10, 20, 30])

        chart.add_series(
            {
                "name": "=Sheet1!$B$1",
                "categories": "=Sheet1!$A$2:$A$4",
                "values": "=Sheet1!$B$2:$B$4",
            }
        )

        chart.set_title({"name": "Title"})

        worksheet.insert_chart("E9", chart)

        workbook.close()

        self.assertExcelEqual()
