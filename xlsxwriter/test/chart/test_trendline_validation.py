###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2026, John McNamara, jmcnamara@cpan.org
#

import unittest

from xlsxwriter.chart import Chart


class TestTrendlineValidation(unittest.TestCase):
    """
    Test the Chart trendline option validation.

    """

    def setUp(self):
        self.chart = Chart()

    def get_trendline(self, values, trendline):
        return self.chart._get_trendline_properties(trendline, values)

    def test_trendline_defaults(self):
        """Test the default order and period"""

        trendline = self.get_trendline("=Sheet1!$A$1:$A$8", {"type": "polynomial"})
        self.assertEqual(trendline["order"], 2)

        trendline = self.get_trendline("=Sheet1!$A$1:$A$8", {"type": "moving_average"})
        self.assertEqual(trendline["period"], 2)

    def test_trendline_polynomial_order(self):
        """Test the polynomial order range"""

        for order, is_ok in [(1, False), (2, True), (6, True), (7, False)]:
            trendline = {"type": "polynomial", "order": order}

            if is_ok:
                self.assertIsNotNone(self.get_trendline("=Sheet1!$A$1:$A$8", trendline))
            else:
                with self.assertWarns(UserWarning):
                    self.assertIsNone(
                        self.get_trendline("=Sheet1!$A$1:$A$8", trendline)
                    )

    def test_trendline_moving_average_period(self):
        """Test the moving average period range"""

        for period, is_ok in [
            (1, False),
            (2, True),
            (4, True),
            (255, True),
            (256, False),
        ]:
            trendline = {"type": "moving_average", "period": period}

            if is_ok:
                self.assertIsNotNone(
                    self.get_trendline("=Sheet1!$A$1:$A$300", trendline)
                )
            else:
                with self.assertWarns(UserWarning):
                    self.assertIsNone(
                        self.get_trendline("=Sheet1!$A$1:$A$300", trendline)
                    )

    def test_trendline_moving_average_points(self):
        """Test the moving average period against the number of data points"""

        for period, is_ok in [(9, True), (10, False), (20, False)]:
            trendline = {"type": "moving_average", "period": period}

            for values in ["=Sheet1!$A$1:$A$10", "='Sheet 1'!$A$1:$J$1"]:
                if is_ok:
                    self.assertIsNotNone(self.get_trendline(values, trendline))
                else:
                    with self.assertWarns(UserWarning):
                        self.assertIsNone(self.get_trendline(values, trendline))

        # The data point limit isn't applied to ranges that can't be parsed.
        trendline = {"type": "moving_average", "period": 20}
        values = "=(Sheet1!$A$1:$A$2,Sheet1!$A$5:$A$6)"

        self.assertIsNotNone(self.get_trendline(values, trendline))
