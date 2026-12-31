###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2027, John McNamara, jmcnamara@cpan.org
#

import math
import unittest
from collections import namedtuple
from io import StringIO

from xlsxwriter.worksheet import Worksheet


class TestWriteCell(unittest.TestCase):
    """
    Test the Worksheet _write_cell() method.

    """

    def setUp(self):
        self.fh = StringIO()
        self.worksheet = Worksheet()
        self.worksheet._set_filehandle(self.fh)

    def test_write_cell_number(self):
        """Test the _write_cell() method for numbers."""

        cell_tuple = namedtuple("Number", "number, format")
        cell = cell_tuple(1, None)

        self.worksheet._write_cell(0, 0, cell)

        exp = """<c r="A1"><v>1</v></c>"""
        got = self.fh.getvalue()

        self.assertEqual(exp, got)

    def test_write_cell_string(self):
        """Test the _write_cell() method for strings."""

        cell_tuple = namedtuple("String", "string, format")
        cell = cell_tuple(0, None)

        self.worksheet._write_cell(3, 1, cell)

        exp = """<c r="B4" t="s"><v>0</v></c>"""
        got = self.fh.getvalue()

        self.assertEqual(exp, got)

    def test_write_cell_inline_string(self):
        """Test the _write_cell() method for constant_memory strings."""

        self.worksheet.constant_memory = True

        cell_tuple = namedtuple("String", "string, format")
        cell = cell_tuple("<r>abc</r>", None)

        self.worksheet._write_cell(3, 1, cell)

        exp = """<c r="B4" t="inlineStr"><is><t>&lt;r&gt;abc&lt;/r&gt;</t></is></c>"""
        got = self.fh.getvalue()

        self.assertEqual(exp, got)

    def test_write_cell_inline_rich_string(self):
        """Test the _write_cell() method for constant_memory rich strings."""

        self.worksheet.constant_memory = True

        cell_tuple = namedtuple("RichString", "string, format, raw_string")
        cell = cell_tuple("<r><t>abc</t></r>", None, "abc")

        self.worksheet._write_cell(3, 1, cell)

        exp = """<c r="B4" t="inlineStr"><is><r><t>abc</t></r></is></c>"""
        got = self.fh.getvalue()

        self.assertEqual(exp, got)

    def test_write_cell_formula01(self):
        """Test the _write_cell() method for formulas."""

        cell_tuple = namedtuple("Formula", "formula, format, value")
        cell = cell_tuple("A3+A5", None, 0)

        self.worksheet._write_cell(1, 2, cell)

        exp = """<c r="C2"><f>A3+A5</f><v>0</v></c>"""
        got = self.fh.getvalue()

        self.assertEqual(exp, got)

    def test_write_cell_formula02(self):
        """Test the _write_cell() method for formulas."""

        cell_tuple = namedtuple("Formula", "formula, format, value")
        cell = cell_tuple("A3+A5", None, 7)

        self.worksheet._write_cell(1, 2, cell)

        exp = """<c r="C2"><f>A3+A5</f><v>7</v></c>"""
        got = self.fh.getvalue()

        self.assertEqual(exp, got)

    def test_write_cell_formula_result_types(self):
        """Test the _write_cell() method for formula result types."""

        cell_tuple = namedtuple("Formula", "formula, format, value")

        testcases = [
            [True, '<c r="A1" t="b"><f>A3+A5</f><v>1</v></c>'],
            ["#N/A", '<c r="A1" t="e"><f>A3+A5</f><v>#N/A</v></c>'],
            ["abc", '<c r="A1" t="str"><f>A3+A5</f><v>abc</v></c>'],
            ["123", '<c r="A1" t="str"><f>A3+A5</f><v>123</v></c>'],
            ["a\x0bb", '<c r="A1" t="str"><f>A3+A5</f><v>a_x000B_b</v></c>'],
            ["_x000B_", '<c r="A1" t="str"><f>A3+A5</f><v>_x005F_x000B_</v></c>'],
            [math.nan, '<c r="A1" t="e"><f>A3+A5</f><v>#NUM!</v></c>'],
            [math.inf, '<c r="A1" t="e"><f>A3+A5</f><v>#DIV/0!</v></c>'],
            [-math.inf, '<c r="A1" t="e"><f>A3+A5</f><v>#DIV/0!</v></c>'],
        ]

        for value, exp in testcases:
            self.fh = StringIO()
            self.worksheet._set_filehandle(self.fh)

            self.worksheet._write_cell(0, 0, cell_tuple("A3+A5", None, value))

            got = self.fh.getvalue()
            self.assertEqual(exp, got)

    def test_write_cell_array_formula_result_types(self):
        """Test the _write_cell() method for array formula result types."""

        cell_tuple = namedtuple("ArrayFormula", "formula, format, value, range, atype")

        testcases = [
            [0, '<c r="A1"><f t="array" ref="A1">A3+A5</f><v>0</v></c>'],
            [True, '<c r="A1" t="b"><f t="array" ref="A1">A3+A5</f><v>1</v></c>'],
            [
                "#N/A",
                '<c r="A1" t="e"><f t="array" ref="A1">A3+A5</f><v>#N/A</v></c>',
            ],
            [
                "abc",
                '<c r="A1" t="str"><f t="array" ref="A1">A3+A5</f><v>abc</v></c>',
            ],
            [
                "123",
                '<c r="A1" t="str"><f t="array" ref="A1">A3+A5</f><v>123</v></c>',
            ],
            [
                math.nan,
                '<c r="A1" t="e"><f t="array" ref="A1">A3+A5</f><v>#NUM!</v></c>',
            ],
            [
                math.inf,
                '<c r="A1" t="e"><f t="array" ref="A1">A3+A5</f><v>#DIV/0!</v></c>',
            ],
            [
                -math.inf,
                '<c r="A1" t="e"><f t="array" ref="A1">A3+A5</f><v>#DIV/0!</v></c>',
            ],
        ]

        for value, exp in testcases:
            self.fh = StringIO()
            self.worksheet._set_filehandle(self.fh)

            self.worksheet._write_cell(
                0, 0, cell_tuple("A3+A5", None, value, "A1", "static")
            )

            got = self.fh.getvalue()
            self.assertEqual(exp, got)
