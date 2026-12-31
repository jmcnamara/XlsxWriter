###############################################################################
#
# Tests for XlsxWriter.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c), 2013-2027, John McNamara, jmcnamara@cpan.org
#

import unittest
from io import StringIO

from xlsxwriter.image import Image
from xlsxwriter.rich_value import RichValue
from xlsxwriter.rich_value_structure import RichValueStructure
from xlsxwriter.workbook import EmbeddedImages

from ..helperfunctions import _xml_to_list


class TestAssembleRichValue(unittest.TestCase):
    """
    Test assembling complete rich value files.

    """

    def test_assemble_with_mixed_alt_text(self):
        """
        Check for a structure for each type of image, with and without alt
        text, in the order they are first used.
        """
        self.maxDiff = None

        image1 = Image("xlsxwriter/test/comparison/images/red.png")
        image2 = Image("xlsxwriter/test/comparison/images/blue.png")
        image2.description = "Some alt text"
        image3 = Image("xlsxwriter/test/comparison/images/grey.png")
        registry = EmbeddedImages()
        registry.get_image_index(image1)
        registry.get_image_index(image2)
        registry.get_image_index(image3)

        fh = StringIO()
        rich_value = RichValue()
        rich_value._set_filehandle(fh)
        rich_value.embedded_images = registry.values
        rich_value._assemble_xml_file()

        exp = _xml_to_list("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="3">
                  <rv s="0">
                    <v>0</v>
                    <v>5</v>
                  </rv>
                  <rv s="1">
                    <v>1</v>
                    <v>5</v>
                    <v>Some alt text</v>
                  </rv>
                  <rv s="0">
                    <v>2</v>
                    <v>5</v>
                  </rv>
                </rvData>
                """)

        got = _xml_to_list(fh.getvalue())

        self.assertEqual(exp, got)

        fh = StringIO()
        rich_value_structure = RichValueStructure()
        rich_value_structure._set_filehandle(fh)
        rich_value_structure.embedded_images = registry.values
        rich_value_structure._assemble_xml_file()

        exp = _xml_to_list("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="2">
                  <s t="_localImage">
                    <k n="_rvRel:LocalImageIdentifier" t="i"/>
                    <k n="CalcOrigin" t="i"/>
                  </s>
                  <s t="_localImage">
                    <k n="_rvRel:LocalImageIdentifier" t="i"/>
                    <k n="CalcOrigin" t="i"/>
                    <k n="Text" t="s"/>
                  </s>
                </rvStructures>
                """)

        got = _xml_to_list(fh.getvalue())

        self.assertEqual(exp, got)

    def test_assemble_with_decorative(self):
        """
        Check for a separate value when the same image and alt text is used
        with a different decorative setting.
        """
        self.maxDiff = None

        image = Image("xlsxwriter/test/comparison/images/red.png")
        image.description = "Some alt text"

        registry = EmbeddedImages()
        self.assertEqual(1, registry.get_image_index(image))
        image.decorative = True
        self.assertEqual(2, registry.get_image_index(image))
        image.decorative = False
        self.assertEqual(1, registry.get_image_index(image))
        self.assertEqual(1, len(registry.images))

        fh = StringIO()
        rich_value = RichValue()
        rich_value._set_filehandle(fh)
        rich_value.embedded_images = registry.values
        rich_value._assemble_xml_file()

        exp = _xml_to_list("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="2">
                  <rv s="0">
                    <v>0</v>
                    <v>5</v>
                    <v>Some alt text</v>
                  </rv>
                  <rv s="0">
                    <v>0</v>
                    <v>6</v>
                    <v>Some alt text</v>
                  </rv>
                </rvData>
                """)

        got = _xml_to_list(fh.getvalue())

        self.assertEqual(exp, got)
