###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2026, John McNamara, jmcnamara@cpan.org
#

import unittest

from xlsxwriter.worksheet import Worksheet


class TestExpandHeaderFooterCodes(unittest.TestCase):
    """
    Test the Worksheet _expand_header_footer_codes() method.

    """

    def test_expand_header_footer_codes(self):
        testcases = [
            # Check for the long codes.
            ["&L&[Tab]&C&[Date]&R&[File]", "&L&A&C&D&R&F"],
            ["&L&[Page]&C&[Path]&R&[Time]", "&L&P&C&Z&R&T"],
            ["&L&[Pages]&C&[Picture]", "&L&N&C&G"],
            # Check for escaped ampersands before the codes.
            ["&C&&[Page]", "&C&&[Page]"],
            ["&C&&&[Page]", "&C&&&P"],
            ["&C&&&&[Page]", "&C&&&&[Page]"],
            ["&C&&[Picture]", "&C&&[Picture]"],
            # Check for strings without codes.
            ["", ""],
            ["&", "&"],
            ["&[Foo]", "&[Foo]"],
            ["Page &P of &N", "Page &P of &N"],
        ]

        for string, exp in testcases:
            got = Worksheet._expand_header_footer_codes(string)
            self.assertEqual(exp, got)
