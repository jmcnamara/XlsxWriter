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
from struct import pack

from xlsxwriter.exceptions import UndefinedImageSize, UnsupportedImageFormat
from xlsxwriter.image import Image


class TestImageProperties(unittest.TestCase):
    """
    Test the properties of an Image object.
    """

    def test_image_properties01(self):
        """Test the Image class properties."""
        image = Image("xlsxwriter/test/comparison/images/red.png")

        self.assertEqual(image.image_type, "PNG")
        self.assertEqual(image.width, 32)
        self.assertEqual(image.height, 32)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_properties02(self):
        """Test the Image class properties."""
        with open("xlsxwriter/test/comparison/images/red.png", "rb") as image_file:
            image_data = BytesIO(image_file.read())

        image = Image(image_data)

        self.assertEqual(image.image_type, "PNG")
        self.assertEqual(image.width, 32)
        self.assertEqual(image.height, 32)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_properties03(self):
        """Test the Image class properties."""
        image = Image("xlsxwriter/test/comparison/images/red_64x20.png")

        self.assertEqual(image.image_type, "PNG")
        self.assertEqual(image.width, 64)
        self.assertEqual(image.height, 20)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_properties04(self):
        """Test a top-down BMP (negative height)."""
        image = Image("xlsxwriter/test/comparison/images/red_topdown_32x32.bmp")

        self.assertEqual(image.image_type, "BMP")
        self.assertEqual(image.width, 32)
        self.assertEqual(image.height, 32)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_properties05(self):
        """Test a top-down BMP (negative height)."""
        image = Image("xlsxwriter/test/comparison/images/red_topdown_20x12.bmp")

        self.assertEqual(image.image_type, "BMP")
        self.assertEqual(image.width, 20)
        self.assertEqual(image.height, 12)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_properties06(self):
        """Test that a GIF with dimensions >= 32768 are read as unsigned."""
        image = Image("xlsxwriter/test/comparison/images/black_40000x45000.gif")

        self.assertEqual(image.image_type, "GIF")
        self.assertEqual(image.width, 40000)
        self.assertEqual(image.height, 45000)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_too_small(self):
        """Test that a truncated/too-small file raises UnsupportedImageFormat."""
        # Create and test a 12-byte buffer with a valid BMP marker but is too
        # short to hold the image markers/dimensions read from the header.
        image_data = BytesIO(b"BM" + b"\x00" * 10)

        with self.assertRaises(UnsupportedImageFormat):
            Image(image_data)

    def test_image_wmf_zero_inch(self):
        """Test that a WMF with a zero inch value doesn't divide by zero."""
        # A placeable WMF header with a malformed zero "inch" scaling value.
        data = bytearray(44)
        data[0:4] = pack("<L", 0x9AC6CDD7)  # Placeable WMF marker.
        data[10:12] = pack("<h", 100)  # Bounding box x2.
        data[12:14] = pack("<h", 100)  # Bounding box y2.
        data[14:16] = pack("<H", 0)  # Logical units per inch (malformed).

        with self.assertRaises(UndefinedImageSize):
            Image(BytesIO(bytes(data)))

    def test_image_emf_zero_frame(self):
        """Test that an EMF with a zero frame extent doesn't divide by zero."""
        # An EMF header with a malformed zero rectangular frame.
        data = bytearray(44)
        data[0:4] = pack("<l", 1)  # EMF iType marker.
        data[16:20] = pack("<l", 99)  # Bounding box x2.
        data[20:24] = pack("<l", 99)  # Bounding box y2.
        # Rectangular frame is left as zero (malformed).
        data[40:44] = b" EMF"  # EMF signature marker.

        image = Image(BytesIO(bytes(data)))

        self.assertEqual(image.image_type, "EMF")
        self.assertEqual(image.width, 100)
        self.assertEqual(image.height, 100)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_bmp_negative_width(self):
        """Test that a BMP with a negative width raises UndefinedImageSize."""
        data = bytearray(54)
        data[0:2] = b"BM"
        data[18:22] = pack("<l", -100)  # Width (malformed).
        data[22:26] = pack("<l", 50)  # Height.

        with self.assertRaises(UndefinedImageSize):
            Image(BytesIO(bytes(data)))

    def test_image_png_truncated(self):
        """Test that a truncated PNG chunk raises UnsupportedImageFormat."""
        data = b"\x89PNG\r\n\x1a\n"
        data += pack(">I4sII5s", 13, b"IHDR", 32, 32, b"\x08\x02\x00\x00\x00")
        data += b"\x00" * 4  # IHDR CRC.
        data += pack(">I4sIIb", 9, b"pHYs", 3780, 3780, 1)
        data += b"\x00" * 4  # pHYs CRC.
        data += b"\x00\x00\x00"  # Truncated chunk header.

        with self.assertRaises(UnsupportedImageFormat):
            Image(BytesIO(data))

    def test_image_jpg_truncated(self):
        """Test that a truncated JPEG segment raises UnsupportedImageFormat."""
        data = b"\xff\xd8"
        data += pack(">HH5sBBBHH", 0xFFE0, 16, b"JFIF\x00", 1, 1, 1, 96, 96)
        data += b"\x00\x00"
        data += pack(">HH", 0xFFFE, 18) + b"x" * 16  # Comment.
        data += pack(">HHBHHB", 0xFFC0, 11, 8, 32, 32, 1) + b"\x01\x11\x00"
        data += b"\xff\xe1\x00"  # Truncated segment header.

        with self.assertRaises(UnsupportedImageFormat):
            Image(BytesIO(data))

    def test_image_emf_reversed_frame(self):
        """Test that an EMF with a reversed frame uses the default dpi."""
        data = bytearray(44)
        data[0:4] = pack("<l", 1)  # EMF iType marker.
        data[16:20] = pack("<l", 99)  # Bounding box x2.
        data[20:24] = pack("<l", 99)  # Bounding box y2.
        data[24:28] = pack("<l", 2540)  # Frame x1 (reversed).
        data[28:32] = pack("<l", 2540)  # Frame y1 (reversed).
        data[40:44] = b" EMF"  # EMF signature marker.

        image = Image(BytesIO(bytes(data)))

        self.assertEqual(image.width, 100)
        self.assertEqual(image.height, 100)
        self.assertEqual(image.x_dpi, 96)
        self.assertEqual(image.y_dpi, 96)

    def test_image_small_gif(self):
        """Test that a small, but valid, 43 byte GIF isn't rejected."""
        data = bytes.fromhex(
            "47494638396101000100800000000000ffffff21f904010000000"
            "02c00000000010001000002024401003b"
        )

        image = Image(BytesIO(data))

        self.assertEqual(image.image_type, "GIF")
        self.assertEqual(image.width, 1)
        self.assertEqual(image.height, 1)
