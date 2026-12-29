###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2026, John McNamara, jmcnamara@cpan.org
#

import unittest
from io import BytesIO
from xml.etree import ElementTree
from zipfile import ZipFile

from xlsxwriter.workbook import Workbook


class TestChartCache(unittest.TestCase):
    """Test chart caches populated from worksheet cells."""

    def setUp(self):
        output = BytesIO()
        with Workbook(output, {"in_memory": True}) as workbook:
            worksheet = workbook.add_worksheet()
            bold = workbook.add_format({"bold": True})
            worksheet.write_rich_string("B1", "Net ", bold, "Sales")
            worksheet.write("A2", "North")
            worksheet.write_rich_string("A3", "South & ", bold, "East")
            worksheet.write("A4", "West")
            worksheet.write_column("B2", [10, 20, 30])

            chart = workbook.add_chart({"type": "column"})
            chart.add_series(
                {
                    "name": "=Sheet1!$B$1",
                    "categories": "=Sheet1!$A$2:$A$4",
                    "values": "=Sheet1!$B$2:$B$4",
                }
            )
            worksheet.insert_chart("D1", chart)

        with ZipFile(output) as xlsx:
            root = ElementTree.fromstring(xlsx.read("xl/charts/chart1.xml"))
        self.series = root.find(".//{*}ser")

    def test_rich_string_category(self):
        """A rich string must not shift subsequent category indices."""
        cache = self.series.find("{*}cat/{*}strRef/{*}strCache")
        points = [(p.get("idx"), p.findtext("{*}v")) for p in cache.findall("{*}pt")]
        self.assertEqual(points, [("0", "North"), ("1", "South & East"), ("2", "West")])
        self.assertEqual(cache.find("{*}ptCount").get("val"), "3")

    def test_rich_string_series_name(self):
        """Use the plain text of a rich string for a linked series name."""
        cache = self.series.find("{*}tx/{*}strRef/{*}strCache")
        self.assertEqual(cache.findtext("{*}pt/{*}v"), "Net Sales")
