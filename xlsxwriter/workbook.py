###############################################################################
#
# Workbook - A class for writing the Excel XLSX Workbook file.
#
# SPDX-License-Identifier: BSD-2-Clause
#
# Copyright (c) 2013-2027, John McNamara, jmcnamara@cpan.org
#

# Standard packages.
import math
import operator
import os
import re
import time
import warnings
import zipfile
from collections import namedtuple
from datetime import date
from decimal import Decimal
from fractions import Fraction
from io import StringIO
from typing import IO, Any, AnyStr, Dict, List, Literal, Optional, Tuple, Union
from warnings import warn
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, LargeZipFile, ZipFile, ZipInfo

# Package imports.
from xlsxwriter import xmlwriter
from xlsxwriter.chart_area import ChartArea
from xlsxwriter.chart_bar import ChartBar
from xlsxwriter.chart_column import ChartColumn
from xlsxwriter.chart_doughnut import ChartDoughnut
from xlsxwriter.chart_line import ChartLine
from xlsxwriter.chart_pie import ChartPie
from xlsxwriter.chart_radar import ChartRadar
from xlsxwriter.chart_scatter import ChartScatter
from xlsxwriter.chart_stock import ChartStock
from xlsxwriter.chartsheet import Chartsheet
from xlsxwriter.exceptions import (
    CustomUIFileError,
    DuplicateWorksheetName,
    FileCreateError,
    FileSizeError,
    InvalidWorksheetName,
    PivotTableError,
    ThemeFileError,
)
from xlsxwriter.format import Format
from xlsxwriter.image import Image
from xlsxwriter.packager import Packager
from xlsxwriter.pivot_cache import PivotCache
from xlsxwriter.pivot_table import PivotTableSource
from xlsxwriter.sharedstrings import SharedStringTable
from xlsxwriter.theme import THEME_XML_2007, THEME_XML_2023
from xlsxwriter.utility import (
    _datetime_to_w3cdtf,
    _has_invalid_name_chars,
    _utf16_len,
    xl_cell_to_rowcol,
)
from xlsxwriter.worksheet import Worksheet


class Workbook(xmlwriter.XMLwriter):
    """
    A class for writing the Excel XLSX Workbook file.


    """

    ###########################################################################
    #
    # Public API.
    #
    ###########################################################################
    chartsheet_class = Chartsheet
    worksheet_class = Worksheet

    def __init__(
        self,
        filename: Optional[Union[str, IO[AnyStr], os.PathLike]] = None,
        options: Optional[Dict[str, Any]] = None,
    ) -> None:
        """
        Constructor.

        """
        if options is None:
            options = {}

        super().__init__()

        self.filename = filename

        self.tmpdir = options.get("tmpdir", None)
        self.date_1904 = options.get("date_1904", False)
        self.strings_to_numbers = options.get("strings_to_numbers", False)
        self.strings_to_formulas = options.get("strings_to_formulas", True)
        self.strings_to_urls = options.get("strings_to_urls", True)
        self.nan_inf_to_errors = options.get("nan_inf_to_errors", False)
        self.default_date_format = options.get("default_date_format", None)
        self.constant_memory = options.get("constant_memory", False)
        self.in_memory = options.get("in_memory", False)
        self.excel2003_style = options.get("excel2003_style", False)
        self.excel_2023_theme = options.get("excel_2023_theme", False)
        self.remove_timezone = options.get("remove_timezone", False)
        self.use_future_functions = options.get("use_future_functions", False)
        self.default_row_height = options.get("default_row_height", 20)
        self.default_col_width = options.get("default_column_width", 64)
        self.default_format_properties = options.get(
            "default_format_properties", {"font_name": "Calibri", "font_size": 11}
        )
        self.default_format = None

        self.max_url_length = options.get("max_url_length", 2079)
        if self.max_url_length < 255:
            self.max_url_length = 2079

        if options.get("use_zip64"):
            self.allow_zip64 = True
        else:
            self.allow_zip64 = False

        self.worksheet_meta = WorksheetMeta()
        self.selected = 0
        self.fileclosed = 0
        self.internal_fh = 0
        self.sheet_name = "Sheet"
        self.chart_name = "Chart"
        self.sheetname_count = 0
        self.chartname_count = 0
        self.worksheets_objs = []
        self.charts = []
        self.drawings = []
        self.pivot_caches: List[PivotCache] = []
        self.sheetnames = {}
        self.formats = []
        self.xf_formats = []
        self.xf_format_indices = {}
        self.dxf_formats = []
        self.dxf_format_indices = {}
        self.palette = []
        self.font_count = 0
        self.num_formats = []
        self.defined_names = []
        self.named_ranges = []
        self.custom_colors = []
        self.doc_properties = {}
        self.custom_properties = []
        self.num_vml_files = 0
        self.num_comment_files = 0
        self.x_window = 240
        self.y_window = 15
        self.window_width = 16095
        self.window_height = 9660
        self.tab_ratio = 600
        self.str_table = SharedStringTable()
        self.vba_project = None
        self.vba_project_is_stream = False
        self.vba_project_signature = None
        self.vba_project_signature_is_stream = False
        self.vba_codename = None
        self.image_types = {}
        self.images = []
        self.border_count = 0
        self.fill_count = 0
        self.drawing_count = 0
        self.calc_mode = "auto"
        self.calc_on_load = True
        self.calc_id = 124519
        self.calc_iterations = None
        self.has_comments = False
        self.read_only = 0
        self.has_metadata = False
        self.has_embedded_images = False
        self.has_dynamic_functions = False
        self.embedded_images = EmbeddedImages()
        self.feature_property_bags = set()
        self.default_theme_version: str = "124226"
        self.theme_xml: str = THEME_XML_2007

        self.custom_uis: Dict[str, Tuple[Union[str, os.PathLike], bytes]] = {}

        # We can't do 'constant_memory' mode while doing 'in_memory' mode.
        if self.in_memory:
            self.constant_memory = False

        # Add the default cell format.
        if self.excel_2023_theme:
            self.default_theme_version = "202300"
            self.theme_xml: str = THEME_XML_2023

            format_properties = {
                "font_name": "Aptos Narrow",
                "font_size": 11,
                "font_scheme": "minor",
            }
            self._set_default_format(format_properties, 20, 64)

        elif self.excel2003_style:
            # This is a deprecated workaround for Excel 2003 style default format.
            format_properties = {
                "font_name": "Arial",
                "font_size": 10,
                "font_scheme": False,
                "theme": -1,
            }
            self._set_default_format(
                format_properties, self.default_row_height, self.default_col_width
            )
            self.default_format.set_font_family(0)

        else:
            self._set_default_format(
                self.default_format_properties,
                self.default_row_height,
                self.default_col_width,
            )

        # Add a default URL format.
        format_properties = self.default_format_properties.copy()
        format_properties["hyperlink"] = True
        format_properties["font_scheme"] = "none"
        self.default_url_format = self.add_format(format_properties)

        # Add the default date format.
        if self.default_date_format is not None:
            self.default_date_format = self.add_format(
                {"num_format": self.default_date_format}
            )

    def __enter__(self):
        """Return self object to use with "with" statement."""
        return self

    def __exit__(self, type, value, traceback) -> None:
        # pylint: disable=redefined-builtin
        """Close workbook when exiting "with" statement."""
        self.close()

    def add_worksheet(
        self, name: Optional[str] = None, worksheet_class=None
    ) -> Worksheet:
        """
        Add a new worksheet to the Excel workbook.

        Args:
            name: The worksheet name. Defaults to 'Sheet1', etc.

        Returns:
            Reference to a worksheet object.

        """
        if worksheet_class is None:
            worksheet_class = self.worksheet_class

        return self._add_sheet(name, worksheet_class=worksheet_class)

    def add_chartsheet(
        self, name: Optional[str] = None, chartsheet_class=None
    ) -> Chartsheet:
        """
        Add a new chartsheet to the Excel workbook.

        Args:
            name: The chartsheet name. Defaults to 'Sheet1', etc.

        Returns:
            Reference to a chartsheet object.

        """
        if chartsheet_class is None:
            chartsheet_class = self.chartsheet_class

        return self._add_sheet(name, worksheet_class=chartsheet_class)

    def add_format(self, properties=None) -> Format:
        """
        Add a new Format to the Excel Workbook.

        Args:
            properties: The format properties.

        Returns:
            Reference to a Format object.

        """
        format_properties = self.default_format_properties.copy()

        if properties:
            format_properties.update(properties)

            # Set a user font name after any default font scheme, so that it
            # can turn off the theme scheme.
            if "font_name" in properties and "font_scheme" not in properties:
                format_properties["font_name"] = format_properties.pop("font_name")

        xf_format = Format(
            format_properties, self.xf_format_indices, self.dxf_format_indices
        )

        # Store the format reference.
        self.formats.append(xf_format)

        return xf_format

    def add_chart(self, options: Dict[str, Any]) -> Optional[
        Union[
            ChartArea,
            ChartBar,
            ChartColumn,
            ChartDoughnut,
            ChartLine,
            ChartPie,
            ChartRadar,
            ChartScatter,
            ChartStock,
        ]
    ]:
        """
        Create a chart object.

        Args:
            options: The chart type and subtype options.

        Returns:
            Reference to a Chart object.

        """

        # Type must be specified so we can create the required chart instance.
        chart_type = options.get("type")
        if chart_type is None:
            warn("Chart type must be defined in add_chart()")
            return None

        if chart_type == "area":
            chart = ChartArea(options)
        elif chart_type == "bar":
            chart = ChartBar(options)
        elif chart_type == "column":
            chart = ChartColumn(options)
        elif chart_type == "doughnut":
            chart = ChartDoughnut()
        elif chart_type == "line":
            chart = ChartLine(options)
        elif chart_type == "pie":
            chart = ChartPie()
        elif chart_type == "radar":
            chart = ChartRadar(options)
        elif chart_type == "scatter":
            chart = ChartScatter(options)
        elif chart_type == "stock":
            chart = ChartStock()
        else:
            warn(f"Unknown chart type '{chart_type}' in add_chart()")
            return None

        # Set the embedded chart name if present.
        if "name" in options:
            chart.chart_name = options["name"]

        chart.embedded = True
        chart.date_1904 = self.date_1904
        chart.remove_timezone = self.remove_timezone

        self.charts.append(chart)

        return chart

    def add_vba_project(self, vba_project: str, is_stream: bool = False) -> int:
        """
        Add a vbaProject binary to the Excel workbook.

        Args:
            vba_project: The vbaProject binary file name.
            is_stream:   vba_project is an in memory byte stream.

        Returns:
            0 on success.

        """
        if not is_stream and not os.path.exists(vba_project):
            warn(f"VBA project binary file '{vba_project}' not found.")
            return -1

        if self.vba_codename is None:
            self.vba_codename = "ThisWorkbook"

        self.vba_project = vba_project
        self.vba_project_is_stream = is_stream

        return 0

    def add_signed_vba_project(
        self,
        vba_project: str,
        signature: str,
        project_is_stream: bool = False,
        signature_is_stream: bool = False,
    ) -> Literal[0, -1]:
        """
        Add a vbaProject binary and a vbaProjectSignature binary to the
        Excel workbook.

        Args:
            vba_project:           The vbaProject binary file name.
            signature:             The vbaProjectSignature binary file name.
            project_is_stream:     vba_project is an in memory byte stream.
            signature_is_stream:   signature is an in memory byte stream.

        Returns:
            0 on success.

        """
        if self.add_vba_project(vba_project, project_is_stream) == -1:
            return -1

        if not signature_is_stream and not os.path.exists(signature):
            warn(f"VBA project signature binary file '{signature}' not found.")
            return -1

        self.vba_project_signature = signature
        self.vba_project_signature_is_stream = signature_is_stream

        return 0

    def use_custom_theme(self, theme: Union[str, os.PathLike, IO[AnyStr]]) -> None:
        """
        Add a custom theme to the Excel workbook.

        Args:
            theme: The custom theme as a file path (string or PathLike),
                   or in-memory string as a StringIO object.

        Raises:
            IOError: If the file cannot be read.
            ThemeFileError: If the theme file is invalid or unsupported.
            TypeError: If the theme parameter type is not supported.

        """
        theme_xml = ""

        if isinstance(theme, (str, os.PathLike)):
            theme_xml = self._read_theme_from_file(theme)

        elif isinstance(theme, StringIO):
            theme_xml = theme.getvalue()

        else:
            raise TypeError(
                "Theme must be a file path (string or PathLike), or StringIO object."
            )

        # Simple check to see if the file is text/XML.
        if not theme_xml.startswith("<?xml") or "<a:theme" not in theme_xml:
            raise ThemeFileError(f"Invalid XML theme file: '{theme}'.")

        # Check for Excel 2007 theme files that contain images as fills. These
        # aren't currently supported.
        if "<a:blipFill>" in theme_xml:
            raise ThemeFileError(
                "Theme file contains image fills which aren't currently "
                f"supported: '{theme}'."
            )

        self.theme_xml = theme_xml
        self.default_theme_version = ""

    def add_custom_ui(self, custom_ui: Union[str, os.PathLike]) -> None:
        """
        Add a custom ribbon UI XML file to the Excel workbook.

        Args:
            custom_ui: The Custom UI XML file path (string or PathLike).

        Raises:
            OSError: If the file cannot be read.
            CustomUIFileError: If the file isn't valid Custom UI XML, or a
                file of the same format was already added.

        """
        # Read the file once so the saved part is the one that was checked.
        with open(custom_ui, mode="rb") as custom_ui_file:
            custom_ui_data = custom_ui_file.read()

        try:
            root_tag = ElementTree.fromstring(custom_ui_data).tag
        except ElementTree.ParseError as e:
            raise CustomUIFileError(
                f"Invalid XML in Custom UI file '{custom_ui}': {e}."
            ) from e

        # Map the root namespace to the Excel 2007 or 2010+ part name.
        schema = "http://schemas.microsoft.com/office"
        part_names = {
            f"{{{schema}/2006/01/customui}}customUI": "customUI",
            f"{{{schema}/2009/07/customui}}customUI": "customUI14",
        }

        part_name = part_names.get(root_tag)

        if part_name is None:
            raise CustomUIFileError(
                f"Unrecognized root element or namespace in Custom UI file "
                f"'{custom_ui}'."
            )

        if part_name in self.custom_uis:
            raise CustomUIFileError(
                f"Custom UI file '{custom_ui}' has the same namespace as "
                f"'{self.custom_uis[part_name][0]}'. Only one of each is allowed."
            )

        self.custom_uis[part_name] = (custom_ui, custom_ui_data)

    def close(self) -> None:
        """
        Call finalization code and close file.

        Args:
            None.

        Returns:
            Nothing.

        """
        # pylint: disable=raise-missing-from
        if not self.fileclosed:
            try:
                self._store_workbook()
            except OSError as e:
                raise FileCreateError(e)
            except LargeZipFile:
                raise FileSizeError(
                    "Filesize would require ZIP64 extensions. "
                    "Use workbook.use_zip64()."
                )

            self.fileclosed = True

            # Ensure all constant_memory temp files are closed.
            if self.constant_memory:
                for worksheet in self.worksheets():
                    worksheet._opt_close()

        else:
            warn("Calling close() on already closed file.")

    def set_size(self, width: int, height: int) -> None:
        """
        Set the size of a workbook window.

        Args:
            width:  Width  of the window in pixels.
            height: Height of the window in pixels.

        Returns:
            Nothing.

        """
        # Convert the width/height to twips at 96 dpi.
        if width:
            self.window_width = int(width * 1440 / 96)
        else:
            self.window_width = 16095

        if height:
            self.window_height = int(height * 1440 / 96)
        else:
            self.window_height = 9660

    def set_tab_ratio(self, tab_ratio: Optional[Union[int, float]] = None) -> None:
        """
        Set the ratio between worksheet tabs and the horizontal slider.

        Args:
            tab_ratio: The tab ratio, 0 <= tab_ratio <= 100

        Returns:
            Nothing.

        """
        if tab_ratio is None:
            return

        if tab_ratio < 0 or tab_ratio > 100:
            warn(f"Tab ratio '{tab_ratio}' outside: 0 <= tab_ratio <= 100")
        else:
            self.tab_ratio = int(tab_ratio * 10)

    def set_properties(self, properties) -> None:
        """
        Set the document properties such as Title, Author etc.

        Args:
            properties: Dictionary of document properties.

        Returns:
            Nothing.

        """
        self.doc_properties = properties

    def set_custom_property(
        self,
        name: str,
        value: Union[bool, date, float, Decimal, Fraction, Any],
        property_type: Optional[
            Literal["bool", "date", "number", "number_int", "text"]
        ] = None,
    ) -> Literal[0, -1]:
        """
        Set a custom document property.

        Args:
            name:          The name of the custom property.
            value:         The value of the custom property.
            property_type: The type of the custom property. Optional.

        Returns:
            0 on success.

        """
        if name is None or value is None:
            warn(
                "The name and value parameters must be non-None in "
                "set_custom_property()"
            )
            return -1

        if property_type is None:
            # Determine the property type from the Python type.
            if isinstance(value, bool):
                property_type = "bool"
            elif isinstance(value, date):
                property_type = "date"
            elif isinstance(value, int):
                property_type = "number_int"
            elif isinstance(value, (float, int, Decimal, Fraction)):
                property_type = "number"
            else:
                property_type = "text"

        # Convert non-string values to strings to have a single data type.
        if property_type == "bool":
            value = str(value).lower()

        if property_type == "date":
            value = _datetime_to_w3cdtf(value)

        if property_type in ("number", "number_int"):
            value = str(value)

        if property_type == "text" and _utf16_len(value) > 255:
            warn(
                f"Length of 'value' parameter exceeds Excel's limit of 255 "
                f"characters in set_custom_property(): '{value}'"
            )

        if _utf16_len(name) > 255:
            warn(
                f"Length of 'name' parameter exceeds Excel's limit of 255 "
                f"characters in set_custom_property(): '{name}'"
            )

        self.custom_properties.append((name, value, property_type))

        return 0

    def set_calc_mode(
        self, mode: Literal["manual", "auto_except_tables", "auto"], calc_id=None
    ) -> None:
        """
        Set the Excel calculation mode for the workbook.

        Args:
            mode: String containing one of:
                * manual
                * auto_except_tables
                * auto

        Returns:
            Nothing.

        """
        self.calc_mode = mode

        if mode == "manual":
            self.calc_on_load = False
        elif mode == "auto_except_tables":
            self.calc_mode = "autoNoTable"

        # Leave undocumented for now. Rarely required.
        if calc_id:
            self.calc_id = calc_id

    def set_calc_iterations(
        self, max_iterations: int = 100, max_change: float = 0.001
    ) -> None:
        """
        Enable iterative calculation for formulas with circular references.

        Args:
            max_iterations: The maximum number of iterations, 1 to 32767.
                            Defaults to 100.
            max_change:     The maximum change between iterations. Must be
                            >= 0. Defaults to 0.001.

        Returns:
            Nothing.

        Raises:
            ValueError: If max_iterations or max_change are out of range.

        """
        if not 1 <= max_iterations <= 32767:
            raise ValueError(
                f"Calculation iterations '{max_iterations}' outside Excel "
                f"range: 1 <= max_iterations <= 32767."
            )

        if not (max_change >= 0 and math.isfinite(max_change)):
            raise ValueError(f"Calculation maximum change '{max_change}' must be >= 0.")

        self.calc_iterations = (max_iterations, max_change)

    def define_name(self, name: str, formula: str) -> Literal[0, -1]:
        # Create a defined name in Excel. We handle global/workbook level
        # names and local/worksheet names.
        """
        Create a defined name in the workbook.

        Args:
            name:    The defined name.
            formula: The cell or range that the defined name refers to.

        Returns:
            0 on success.

        """
        sheet_index = None
        sheetname = ""

        # Remove the = sign from the formula if it exists.
        if formula.startswith("="):
            formula = formula.lstrip("=")

        # Local defined names are formatted like "Sheet1!name" or, with a
        # quoted sheet name, like "'Sheet 1'!name".
        match = re.match(r"^('(?:[^']|'')+')!([^!]+)$", name) or re.match(
            r"^([^!]+)!([^!]+)$", name
        )

        if match:
            sheetname = match.group(1)
            name = match.group(2)
            sheet_index = self._get_sheet_index(sheetname)

            # Warn if the sheet index wasn't found.
            if sheet_index is None:
                warn(f"Unknown sheet name '{sheetname}' in defined_name()")
                return -1
        else:
            # Use -1 to indicate global names.
            sheet_index = -1

        # Warn if the defined name contains invalid chars as defined by Excel.
        if _has_invalid_name_chars(name):
            warn(f"Invalid Excel characters in defined_name(): '{name}'")
            return -1

        # Warn if the defined name exceeds Excel's maximum length.
        if _utf16_len(name) > 255:
            warn(
                f"Name '{name}' in define_name() exceeds Excel's limit of 255 "
                f"characters"
            )
            return -1

        # Warn if the defined name looks like a cell name.
        if re.match(r"^[a-zA-Z][a-zA-Z]?[a-dA-D]?\d+$", name):
            warn(f"Name looks like a cell name in defined_name(): '{name}'")
            return -1

        # Warn if the name looks like a R1C1 cell reference.
        if re.match(r"^[rcRC]$", name) or re.match(r"^[rcRC]\d+[rcRC]\d+$", name):
            warn(f"Invalid name '{name}' like a RC cell ref in defined_name()")
            return -1

        self.defined_names.append([name, sheet_index, formula, False])

        return 0

    def worksheets(self) -> List[Worksheet]:
        """
        Return a list of the worksheet objects in the workbook.

        Args:
            None.

        Returns:
            A list of worksheet objects.

        """
        return self.worksheets_objs

    def get_worksheet_by_name(self, name: str) -> Optional[Worksheet]:
        """
        Return a worksheet object in the workbook using the sheetname.

        Args:
            name: The name of the worksheet.

        Returns:
            A worksheet object or None.

        """
        return self.sheetnames.get(name)

    def get_default_url_format(self) -> Format:
        """
        Get the default url format used when a user defined format isn't
        specified with write_url(). The format is the hyperlink style defined
        by Excel for the default theme.

        Args:
            None.

        Returns:
            A format object.

        """
        return self.default_url_format

    def use_zip64(self) -> None:
        """
        Allow ZIP64 extensions when writing xlsx file zip container.

        Args:
            None.

        Returns:
            Nothing.

        """
        self.allow_zip64 = True

    def set_vba_name(self, name: Optional[str] = None) -> None:
        """
        Set the VBA name for the workbook. By default the workbook is referred
        to as ThisWorkbook in VBA.

        Args:
            name: The VBA name for the workbook.

        Returns:
            Nothing.

        """
        if name is not None:
            self.vba_codename = name
        else:
            self.vba_codename = "ThisWorkbook"

    def read_only_recommended(self) -> None:
        """
        Set the Excel "Read-only recommended" option when saving a file.

        Args:
            None.

        Returns:
            Nothing.

        """
        self.read_only = 2

    ###########################################################################
    #
    # Private API.
    #
    ###########################################################################

    def _assemble_xml_file(self) -> None:
        # Assemble and write the XML file.

        # Prepare format object for passing to Style.pm.
        self._prepare_format_properties()

        # Write the XML declaration.
        self._xml_declaration()

        # Write the workbook element.
        self._write_workbook()

        # Write the fileVersion element.
        self._write_file_version()

        # Write the fileSharing element.
        self._write_file_sharing()

        # Write the workbookPr element.
        self._write_workbook_pr()

        # Write the bookViews element.
        self._write_book_views()

        # Write the sheets element.
        self._write_sheets()

        # Write the workbook defined names.
        self._write_defined_names()

        # Write the calcPr element.
        self._write_calc_pr()

        # Write the pivotCaches element.
        self._write_pivot_caches()

        # Close the workbook tag.
        self._xml_end_tag("workbook")

        # Close the file.
        self._xml_close()

    def _store_workbook(self) -> None:
        # pylint: disable=consider-using-with
        # Create the xlsx/zip file.
        xlsx_file = ZipFile(
            self.filename,
            "w",
            compression=ZIP_DEFLATED,
            allowZip64=self.allow_zip64,
        )

        # Assemble worksheets into a workbook.
        packager = self._get_packager()

        # Add a default worksheet if non have been added.
        if not self.worksheets():
            self.add_worksheet()

        # Ensure that at least one worksheet has been selected.
        if self.worksheet_meta.activesheet == 0:
            self.worksheets_objs[0].selected = 1
            self.worksheets_objs[0].hidden = 0

        # Set the active sheet.
        for sheet in self.worksheets():
            if sheet.index == self.worksheet_meta.activesheet:
                sheet.active = 1

        # Set the sheet vba_codename the workbook has a vbaProject binary.
        if self.vba_project:
            for sheet in self.worksheets():
                if sheet.vba_codename is None:
                    sheet.set_vba_name()

        # Convert the SST strings data structure.
        self._prepare_sst_string_data()

        # Prepare the worksheet VML elements such as comments and buttons.
        self._prepare_vml()

        # Set the defined names for the worksheets such as Print Titles.
        self._prepare_defined_names()

        # Prepare the drawings, charts and images.
        self._prepare_drawings()

        # Add cached data to charts.
        self._add_chart_data()

        # Prepare the worksheet tables.
        self._prepare_tables()

        # Prepare the worksheet pivot tables and pivot caches.
        self._prepare_pivot_tables()

        # Prepare the metadata file links.
        self._prepare_metadata()

        # Package the workbook.
        packager._add_workbook(self)
        packager._set_tmpdir(self.tmpdir)
        packager._set_in_memory(self.in_memory)
        xml_files = packager._create_package()

        # Free up the Packager object.
        packager = None

        # Add XML sub-files to the Zip file with their Excel filename.
        for file_id, file_data in enumerate(xml_files):
            os_filename, xml_filename, is_binary = file_data

            if self.in_memory:
                # Set sub-file timestamp to Excel's timestamp of 1/1/1980.
                zipinfo = ZipInfo(xml_filename, (1980, 1, 1, 0, 0, 0))

                # Copy compression type from parent ZipFile.
                zipinfo.compress_type = xlsx_file.compression

                if is_binary:
                    xlsx_file.writestr(zipinfo, os_filename.getvalue())
                else:
                    xlsx_file.writestr(zipinfo, os_filename.getvalue().encode("utf-8"))
            else:
                # The sub-files are tempfiles on disk, i.e, not in memory.

                # Set sub-file timestamp to 31/1/1980 due to portability
                # issues setting it to Excel's timestamp of 1/1/1980.
                timestamp = time.mktime((1980, 1, 31, 0, 0, 0, 0, 0, -1))
                os.utime(os_filename, (timestamp, timestamp))

                try:
                    xlsx_file.write(os_filename, xml_filename)
                    os.remove(os_filename)
                except LargeZipFile:
                    # Close open temp files on zipfile.LargeZipFile exception.
                    for i in range(file_id, len(xml_files) - 1):
                        os.remove(xml_files[i][0])
                    raise

        xlsx_file.close()

    def _add_sheet(self, name, worksheet_class=None):
        # Utility for shared code in add_worksheet() and add_chartsheet().

        if worksheet_class:
            worksheet = worksheet_class()
        else:
            worksheet = self.worksheet_class()

        sheet_index = len(self.worksheets_objs)
        name = self._check_sheetname(name, isinstance(worksheet, Chartsheet))

        # Initialization data to pass to the worksheet.
        init_data = {
            "name": name,
            "index": sheet_index,
            "str_table": self.str_table,
            "worksheet_meta": self.worksheet_meta,
            "constant_memory": self.constant_memory,
            "tmpdir": self.tmpdir,
            "date_1904": self.date_1904,
            "strings_to_numbers": self.strings_to_numbers,
            "strings_to_formulas": self.strings_to_formulas,
            "strings_to_urls": self.strings_to_urls,
            "nan_inf_to_errors": self.nan_inf_to_errors,
            "default_date_format": self.default_date_format,
            "default_url_format": self.default_url_format,
            "default_format": self.default_format,
            "workbook_add_format": self.add_format,
            "excel2003_style": self.excel2003_style,
            "remove_timezone": self.remove_timezone,
            "max_url_length": self.max_url_length,
            "use_future_functions": self.use_future_functions,
            "embedded_images": self.embedded_images,
            "default_row_height": self.default_row_height,
            "default_col_width": self.default_col_width,
            "max_digit_width": self.max_digit_width,
            "cell_padding": self.cell_padding,
            "max_col_width": self.max_col_width,
        }

        worksheet._initialize(init_data)

        self.worksheets_objs.append(worksheet)
        self.sheetnames[name] = worksheet

        return worksheet

    def _check_sheetname(self, sheetname, is_chartsheet=False):
        # Check for valid worksheet names. We check the length, if it contains
        # any invalid chars and if the sheetname is unique in the workbook.
        invalid_char = re.compile(r"[\[\]:*?/\\]")

        # Increment the Sheet/Chart number used for default sheet names below.
        if is_chartsheet:
            self.chartname_count += 1
        else:
            self.sheetname_count += 1

        # Supply default Sheet/Chart sheetname if none has been defined.
        if sheetname is None or sheetname == "":
            if is_chartsheet:
                sheetname = self.chart_name + str(self.chartname_count)
            else:
                sheetname = self.sheet_name + str(self.sheetname_count)

        # Check that sheet sheetname is <= 31. Excel limit.
        if _utf16_len(sheetname) > 31:
            raise InvalidWorksheetName(
                f"Excel worksheet name '{sheetname}' must be <= 31 chars."
            )

        # Check that sheetname doesn't contain any invalid characters.
        if invalid_char.search(sheetname):
            raise InvalidWorksheetName(
                f"Invalid Excel character '[]:*?/\\' in sheetname '{sheetname}'."
            )

        # Check that sheetname doesn't start or end with an apostrophe.
        if sheetname.startswith("'") or sheetname.endswith("'"):
            raise InvalidWorksheetName(
                f'Sheet name cannot start or end with an apostrophe "{sheetname}".'
            )

        # Check that the worksheet name doesn't already exist since this is a
        # fatal Excel error. The check must be case insensitive like Excel.
        for worksheet in self.worksheets():
            if sheetname.lower() == worksheet.name.lower():
                raise DuplicateWorksheetName(
                    f"Sheetname '{sheetname}', with case ignored, is already in use."
                )

        return sheetname

    def _prepare_format_properties(self) -> None:
        # Prepare all Format properties prior to passing them to styles.py.

        # Separate format objects into XF and DXF formats.
        self._prepare_formats()

        # Set the font index for the format objects.
        self._prepare_fonts()

        # Set the number format index for the format objects.
        self._prepare_num_formats()

        # Set the border index for the format objects.
        self._prepare_borders()

        # Set the fill index for the format objects.
        self._prepare_fills()

    def _prepare_formats(self) -> None:
        # Iterate through the XF Format objects and separate them into
        # XF and DXF formats. The XF and DF formats then need to be sorted
        # back into index order rather than creation order.
        xf_formats = []
        dxf_formats = []

        # Sort into XF and DXF formats.
        for xf_format in self.formats:
            if xf_format.xf_index is not None:
                xf_formats.append(xf_format)

            if xf_format.dxf_index is not None:
                dxf_formats.append(xf_format)

        # Pre-extend the format lists.
        self.xf_formats = [None] * len(xf_formats)
        self.dxf_formats = [None] * len(dxf_formats)

        # Rearrange formats into index order.
        for xf_format in xf_formats:
            index = xf_format.xf_index
            self.xf_formats[index] = xf_format

        for dxf_format in dxf_formats:
            index = dxf_format.dxf_index
            self.dxf_formats[index] = dxf_format

    def _set_default_xf_indices(self) -> None:
        # Set the default index for each format. Only used for testing.

        formats = list(self.formats)

        # Delete the default url format.
        del formats[1]

        # Skip the default date format if set.
        if self.default_date_format is not None:
            del formats[1]

        # Set the remaining formats.
        for xf_format in formats:
            xf_format._get_xf_index()

    def _prepare_fonts(self) -> None:
        # Iterate through the XF Format objects and give them an index to
        # non-default font elements.
        fonts = {}
        index = 0

        for xf_format in self.xf_formats:
            key = xf_format._get_font_key()
            if key in fonts:
                # Font has already been used.
                xf_format.font_index = fonts[key]
                xf_format.has_font = False
            else:
                # This is a new font.
                fonts[key] = index
                xf_format.font_index = index
                xf_format.has_font = True
                index += 1

        self.font_count = index

        # For DXF formats we only need to check if the properties have changed.
        for xf_format in self.dxf_formats:
            # The only font properties that can change for a DXF format are:
            # color, bold, italic, underline and strikethrough.
            if (
                xf_format.font_color
                or xf_format.bold
                or xf_format.italic
                or xf_format.underline
                or xf_format.font_strikeout
            ):
                xf_format.has_dxf_font = True

    def _prepare_num_formats(self) -> None:
        # User defined records in Excel start from index 0xA4.
        unique_num_formats = {}
        num_formats = []
        index = 164

        for xf_format in self.xf_formats + self.dxf_formats:
            num_format = xf_format.num_format

            # Check if num_format is an index to a built-in number format.
            if not isinstance(num_format, str):
                num_format = int(num_format)

                # Number format '0' is indexed as 1 in Excel.
                if num_format == 0:
                    num_format = 1

                xf_format.num_format_index = num_format
                continue

            if num_format == "0":
                # Number format '0' is indexed as 1 in Excel.
                xf_format.num_format_index = 1
                continue

            if num_format == "General":
                # The 'General' format has an number format index of 0.
                xf_format.num_format_index = 0
                continue

            if num_format in unique_num_formats:
                # Number xf_format has already been used.
                xf_format.num_format_index = unique_num_formats[num_format]
            else:
                # Add a new number xf_format.
                unique_num_formats[num_format] = index
                xf_format.num_format_index = index
                index += 1

                # Only increase font count for XF formats (not DXF formats).
                if xf_format.xf_index:
                    num_formats.append(num_format)

        self.num_formats = num_formats

    def _prepare_borders(self) -> None:
        # Iterate through the XF Format objects and give them an index to
        # non-default border elements.
        borders = {}
        index = 0

        for xf_format in self.xf_formats:
            key = xf_format._get_border_key()

            if key in borders:
                # Border has already been used.
                xf_format.border_index = borders[key]
                xf_format.has_border = False
            else:
                # This is a new border.
                borders[key] = index
                xf_format.border_index = index
                xf_format.has_border = True
                index += 1

        self.border_count = index

        # For DXF formats we only need to check if the properties have changed.
        has_border = re.compile(r"[^0None:]")

        for xf_format in self.dxf_formats:
            key = xf_format._get_border_key()

            if has_border.search(key):
                xf_format.has_dxf_border = True

    def _prepare_fills(self) -> None:
        # Iterate through the XF Format objects and give them an index to
        # non-default fill elements.
        # The user defined fill properties start from 2 since there are 2
        # default fills: patternType="none" and patternType="gray125".
        fills = {}
        index = 2  # Start from 2. See above.

        # Add the default fills.
        fills["0:None:None"] = 0
        fills["17:None:None"] = 1

        # Store the DXF colors separately since them may be reversed below.
        for xf_format in self.dxf_formats:
            if xf_format.pattern or xf_format.bg_color or xf_format.fg_color:
                xf_format.has_dxf_fill = True
                xf_format.dxf_bg_color = xf_format.bg_color
                xf_format.dxf_fg_color = xf_format.fg_color

        for xf_format in self.xf_formats:
            # The following logical statements jointly take care of special
            # cases in relation to cell colors and patterns:
            # 1. For a solid fill (_pattern == 1) Excel reverses the role of
            # foreground and background colors, and
            # 2. If the user specifies a foreground or background color
            # without a pattern they probably wanted a solid fill, so we fill
            # in the defaults.
            if xf_format.pattern == 1 and xf_format.bg_color and xf_format.fg_color:
                tmp = xf_format.fg_color
                xf_format.fg_color = xf_format.bg_color
                xf_format.bg_color = tmp

            if xf_format.pattern <= 1 and xf_format.bg_color and not xf_format.fg_color:
                xf_format.fg_color = xf_format.bg_color
                xf_format.bg_color = None
                xf_format.pattern = 1

            if xf_format.pattern <= 1 and not xf_format.bg_color and xf_format.fg_color:
                xf_format.pattern = 1

            key = xf_format._get_fill_key()

            if key in fills:
                # Fill has already been used.
                xf_format.fill_index = fills[key]
                xf_format.has_fill = False
            else:
                # This is a new fill.
                fills[key] = index
                xf_format.fill_index = index
                xf_format.has_fill = True
                index += 1

        self.fill_count = index

    def _has_feature_property_bags(self):
        # Check for any format properties that require a feature bag. Currently
        # this only applies to checkboxes.
        if not self.feature_property_bags:
            for xf_format in self.formats:
                if xf_format.checkbox:
                    self.feature_property_bags.add("XFComplements")

                if xf_format.dxf_index is not None and xf_format.checkbox:
                    self.feature_property_bags.add("DXFComplements")

        return self.feature_property_bags

    def _prepare_defined_names(self) -> None:
        # Iterate through the worksheets and store any defined names in
        # addition to any user defined names. Stores the defined names
        # for the Workbook.xml and the named ranges for App.xml.
        defined_names = self.defined_names

        for sheet in self.worksheets():
            # Check for Print Area settings.
            if sheet.autofilter_area:
                hidden = 1
                sheet_range = sheet.autofilter_area
                # Store the defined names.
                defined_names.append(
                    ["_xlnm._FilterDatabase", sheet.index, sheet_range, hidden]
                )

            # Check for Print Area settings.
            if sheet.print_area_range:
                hidden = 0
                sheet_range = sheet.print_area_range
                # Store the defined names.
                defined_names.append(
                    ["_xlnm.Print_Area", sheet.index, sheet_range, hidden]
                )

            # Check for repeat rows/cols referred to as Print Titles.
            if sheet.repeat_col_range or sheet.repeat_row_range:
                hidden = 0
                sheet_range = ""
                if sheet.repeat_col_range and sheet.repeat_row_range:
                    sheet_range = sheet.repeat_col_range + "," + sheet.repeat_row_range
                else:
                    sheet_range = sheet.repeat_col_range + sheet.repeat_row_range
                # Store the defined names.
                defined_names.append(
                    ["_xlnm.Print_Titles", sheet.index, sheet_range, hidden]
                )

        defined_names = self._sort_defined_names(defined_names)
        self.defined_names = defined_names
        self.named_ranges = self._extract_named_ranges(defined_names)

    def _sort_defined_names(self, names):
        # Sort the list of list of internal and user defined names in
        # the same order as used by Excel.

        # Add a normalize name string to each list for sorting.
        for name_list in names:
            defined_name, _, sheet_name, _ = name_list

            # Normalize the defined name by removing any leading '_xmln.'
            # from internal names and lowercasing the string.
            defined_name = defined_name.replace("_xlnm.", "").lower()

            # Normalize the sheetname by removing the leading quote and
            # lowercasing the string.
            sheet_name = sheet_name.lstrip("'").lower()

            name_list.append(defined_name + "::" + sheet_name)

        # Sort based on the normalized key.
        names.sort(key=operator.itemgetter(4))

        # Remove the extra key used for sorting.
        for name_list in names:
            name_list.pop()

        return names

    def _prepare_drawings(self) -> None:
        # Iterate through the worksheets and set up chart and image drawings.
        chart_ref_id = 0
        ref_id = 0
        drawing_id = 0
        image_ids = {}
        header_image_ids = {}
        background_ids = {}

        # Store the image types for any embedded images.
        for image in self.embedded_images.images:
            image_extension = image._image_extension
            self.image_types[image_extension] = True

        image_ref_id = len(self.embedded_images.images)

        for sheet in self.worksheets():
            chart_count = len(sheet.charts)
            image_count = len(sheet.images)
            shape_count = len(sheet.shapes)

            header_image_count = len(sheet.header_images)
            footer_image_count = len(sheet.footer_images)
            has_background = sheet.background_image
            has_drawing = False

            if not (
                chart_count
                or image_count
                or shape_count
                or header_image_count
                or footer_image_count
                or has_background
            ):
                continue

            # Don't increase the drawing_id header/footer images.
            if chart_count or image_count or shape_count:
                drawing_id += 1
                has_drawing = True

            # Prepare the background images.
            if sheet.background_image:
                image = sheet.background_image
                image_extension = image._image_extension
                image_digest = image._digest

                self.image_types[image_extension] = True

                if image_digest in background_ids:
                    ref_id = background_ids[image_digest]
                else:
                    image_ref_id += 1
                    ref_id = image_ref_id
                    background_ids[image_digest] = image_ref_id
                    self.images.append(image)

                sheet._prepare_background(ref_id, image_extension)

            # Prepare the worksheet images.
            for index in range(image_count):
                image = sheet.images[index]
                image_extension = image._image_extension
                image_digest = image._digest

                self.image_types[image_extension] = True

                if image_digest in image_ids:
                    ref_id = image_ids[image_digest]
                else:
                    image_ref_id += 1
                    ref_id = image_ref_id
                    image_ids[image_digest] = image_ref_id
                    self.images.append(image)

                sheet._prepare_image(
                    image,
                    ref_id,
                    drawing_id,
                )

            # Prepare the worksheet charts.
            for index in range(chart_count):
                chart_ref_id += 1
                sheet._prepare_chart(index, chart_ref_id, drawing_id)

            # Prepare the worksheet shapes.
            for index in range(shape_count):
                sheet._prepare_shape(index, drawing_id)

            # Prepare the header images.
            for image in sheet.header_images:
                image_extension = image._image_extension
                image_digest = image._digest

                self.image_types[image_extension] = True

                if image_digest in header_image_ids:
                    ref_id = header_image_ids[image_digest]
                else:
                    image_ref_id += 1
                    ref_id = image_ref_id
                    header_image_ids[image_digest] = image_ref_id
                    self.images.append(image)

                sheet._prepare_header_image(ref_id, image)

            # Prepare the footer images.
            for image in sheet.footer_images:
                image_extension = image._image_extension
                image_digest = image._digest

                self.image_types[image_extension] = True

                if image_digest in header_image_ids:
                    ref_id = header_image_ids[image_digest]
                else:
                    image_ref_id += 1
                    ref_id = image_ref_id
                    header_image_ids[image_digest] = image_ref_id
                    self.images.append(image)

                sheet._prepare_header_image(ref_id, image)

            if has_drawing:
                drawing = sheet.drawing
                self.drawings.append(drawing)

        # Remove charts that were created but not inserted into worksheets.
        for chart in self.charts[:]:
            if chart.id == -1:
                self.charts.remove(chart)

        # Sort the workbook charts references into the order that the were
        # written to the worksheets above.
        self.charts = sorted(self.charts, key=lambda chart: chart.id)

        self.drawing_count = drawing_id

    def _extract_named_ranges(self, defined_names):
        # Extract the named ranges from the sorted list of defined names.
        # These are used in the App.xml file.
        named_ranges = []

        for defined_name in defined_names:
            name = defined_name[0]
            index = defined_name[1]
            sheet_range = defined_name[2]

            # Skip autoFilter ranges.
            if name == "_xlnm._FilterDatabase":
                continue

            # We are only interested in defined names with ranges.
            if "!" in sheet_range:
                sheet_name, _ = sheet_range.split("!", 1)

                # Match Print_Area and Print_Titles xlnm types.
                if name.startswith("_xlnm."):
                    xlnm_type = name.replace("_xlnm.", "")
                    name = sheet_name + "!" + xlnm_type
                elif index != -1:
                    name = sheet_name + "!" + name

                named_ranges.append(name)

        return named_ranges

    def _get_sheet_index(self, sheetname):
        # Convert a sheet name to its index. Return None otherwise.

        # Unquote the sheet name.
        if sheetname.startswith("'") and sheetname.endswith("'"):
            sheetname = sheetname[1:-1].replace("''", "'")

        if sheetname in self.sheetnames:
            return self.sheetnames[sheetname].index

        return None

    def _prepare_vml(self) -> None:
        # Iterate through the worksheets and set up the VML objects.
        comment_id = 0
        vml_drawing_id = 0
        vml_data_id = 1
        vml_header_id = 0
        vml_shape_id = 1024
        vml_files = 0
        comment_files = 0

        for sheet in self.worksheets():
            if not sheet.has_vml and not sheet.has_header_vml:
                continue

            vml_files += 1

            if sheet.has_vml:
                if sheet.has_comments:
                    comment_files += 1
                    comment_id += 1
                    self.has_comments = True

                vml_drawing_id += 1

                count = sheet._prepare_vml_objects(
                    vml_data_id, vml_shape_id, vml_drawing_id, comment_id
                )

                # Each VML should start with a shape id incremented by 1024.
                vml_data_id += 1 * int((1024 + count) / 1024)
                vml_shape_id += 1024 * int((1024 + count) / 1024)

            if sheet.has_header_vml:
                vml_header_id += 1
                vml_drawing_id += 1
                sheet._prepare_header_vml_objects(vml_header_id, vml_drawing_id)

            self.num_vml_files = vml_files
            self.num_comment_files = comment_files

    def _prepare_tables(self) -> None:
        # Set the table ids for the worksheet tables.
        table_id = 0
        seen = {}

        for sheet in self.worksheets():
            table_count = len(sheet.tables)

            if not table_count:
                continue

            sheet._prepare_tables(table_id + 1, seen)
            table_id += table_count

    def _prepare_pivot_tables(self) -> None:
        # Set the pivot table ids and create a pivot cache for each unique
        # pivot table data source.
        pivot_table_id = 1
        cache_sources: List[Tuple[PivotTableSource, Tuple[str, ...]]] = []

        for sheet in self.worksheets():
            if sheet.pivot_tables:
                pivot_table_id = sheet._prepare_pivot_tables(
                    pivot_table_id, cache_sources
                )

        self.pivot_caches = []

        for source, field_names in cache_sources:
            sheet_name, first_row, first_col, _, last_col = source
            worksheet = self.get_worksheet_by_name(sheet_name)

            if worksheet is None:
                raise PivotTableError(
                    f"Unknown worksheet name '{sheet_name}' in pivot table "
                    f"data source."
                )

            if worksheet.is_chartsheet:
                raise PivotTableError(
                    f"Pivot table data source can't be a chartsheet "
                    f"('{sheet_name}')."
                )

            # Read the field names from the header row of the source data. The
            # header row of a constant_memory worksheet has already been
            # written to disk so the user must define the field names instead.
            if worksheet.constant_memory:
                if not field_names:
                    raise PivotTableError(
                        f"Pivot tables can't reference a constant_memory "
                        f"worksheet ('{sheet_name}') without specifying the "
                        f"headers with the 'field_names' option."
                    )

                header_names = list(field_names)
            else:
                header_names = worksheet._get_pivot_table_headers(
                    first_row, first_col, last_col
                )

                if field_names and list(field_names) != header_names:
                    raise PivotTableError(
                        f"Pivot table field names {list(field_names)} don't "
                        f"match the source data headers {header_names}."
                    )

            pivot_cache = PivotCache(source)
            pivot_cache.field_names = header_names
            pivot_cache._validate_field_names()
            self.pivot_caches.append(pivot_cache)

        # Pass the field names back to the pivot tables so that they can map
        # the field names to indices.
        for sheet in self.worksheets():
            for pivot_table in sheet.pivot_tables:
                pivot_cache = self.pivot_caches[pivot_table.cache_id - 1]
                pivot_table.field_names = pivot_cache.field_names
                pivot_table._validate_field_names()

                # Add a cell format for any value field number format so that
                # it shares the cell number format indices.
                for value_field in pivot_table.value_fields:
                    if value_field["num_format"] is not None:
                        num_format = self.add_format(
                            {"num_format": value_field["num_format"]}
                        )
                        value_field["xf_index"] = num_format._get_xf_index()

    def _prepare_metadata(self) -> None:
        # Set the metadata rel link.
        self.has_embedded_images = self.embedded_images.has_images()
        self.has_metadata = self.has_embedded_images

        for sheet in self.worksheets():
            if sheet.has_dynamic_arrays:
                self.has_metadata = True
                self.has_dynamic_functions = True

    def _add_chart_data(self) -> None:
        # Add "cached" data to charts to provide the numCache and strCache
        # data for series and title/axis ranges.
        worksheets = {}
        seen_ranges = {}
        charts = []

        # Map worksheet names to worksheet objects.
        for worksheet in self.worksheets():
            worksheets[worksheet.name] = worksheet

        # Build a list of the worksheet charts including any combined charts.
        for chart in self.charts:
            charts.append(chart)
            if chart.combined:
                charts.append(chart.combined)

        for chart in charts:
            for c_range in chart.formula_ids:
                r_id = chart.formula_ids[c_range]

                # Skip if the series has user defined data.
                if chart.formula_data[r_id] is not None:
                    if c_range not in seen_ranges or seen_ranges[c_range] is None:
                        data = chart.formula_data[r_id]
                        seen_ranges[c_range] = data
                    continue

                # Check to see if the data is already cached locally.
                if c_range in seen_ranges:
                    chart.formula_data[r_id] = seen_ranges[c_range]
                    continue

                # Convert the range formula to a sheet name and cell range.
                with warnings.catch_warnings():
                    # Ignore warning for non-cell ranges like defined names.
                    warnings.simplefilter("ignore")
                    sheetname, cells = self._get_chart_range(c_range)
                    # Skip if we couldn't parse the formula.
                    if sheetname is None:
                        continue

                # Handle non-contiguous ranges like:
                #     (Sheet1!$A$1:$A$2,Sheet1!$A$4:$A$5).
                # We don't try to parse them. We just return an empty list.
                if sheetname.startswith("("):
                    chart.formula_data[r_id] = []
                    seen_ranges[c_range] = []
                    continue

                # Warn if the name is unknown since it indicates a user error
                # in a chart series formula.
                if sheetname not in worksheets:
                    warn(
                        f"Unknown worksheet reference '{sheetname}' in range "
                        f"'{c_range}' passed to add_series()"
                    )
                    chart.formula_data[r_id] = []
                    seen_ranges[c_range] = []
                    continue

                # Find the worksheet object based on the sheet name.
                worksheet = worksheets[sheetname]

                # Get the data from the worksheet table.
                data = worksheet._get_range_data(*cells)

                # Add the data to the chart.
                chart.formula_data[r_id] = data

                # Store range data locally to avoid lookup if seen again.
                seen_ranges[c_range] = data

    def _get_chart_range(self, c_range):
        # Convert a range formula such as Sheet1!$B$1:$B$5 into a sheet name
        # and cell range such as ( 'Sheet1', 0, 1, 4, 1 ).

        # Split the range formula into sheetname and cells at the last '!'.
        pos = c_range.rfind("!")
        if pos > 0:
            sheetname = c_range[:pos]
            cells = c_range[pos + 1 :]
        else:
            return None, None

        # Split the cell range into 2 cells or else use single cell for both.
        if cells.find(":") > 0:
            cell_1, cell_2 = cells.split(":", 1)
        else:
            cell_1, cell_2 = (cells, cells)

        # Remove leading/trailing quotes and convert escaped quotes to single.
        sheetname = sheetname.strip("'")
        sheetname = sheetname.replace("''", "'")

        try:
            # Get the row, col values from the Excel ranges. We do this in a
            # try block for ranges that can't be parsed such as defined names.
            row_start, col_start = xl_cell_to_rowcol(cell_1)
            row_end, col_end = xl_cell_to_rowcol(cell_2)
        except AttributeError:
            return None, None

        # We only handle 1D ranges.
        if row_start != row_end and col_start != col_end:
            return None, None

        return sheetname, [row_start, col_start, row_end, col_end]

    def _prepare_sst_string_data(self) -> None:
        # Convert the SST string data from a dict to a list.
        self.str_table._sort_string_data()

    def _get_packager(self):
        # Get and instance of the Packager class to create the xlsx package.
        # This allows the default packager to be over-ridden.
        return Packager()

    def _set_default_format(
        self, properties: Dict[str, Any], row_height: int, col_width: int
    ) -> None:
        # Set the default cell format and the row/column dimensions that go
        # with it.
        metrics = self._default_column_metrics(col_width)
        if metrics is None:
            warn(f"Unsupported default_column_width '{col_width}'. Using 64 pixels.")
            col_width = 64
            metrics = self._default_column_metrics(col_width)

        self.max_digit_width, self.cell_padding, self.max_col_width = metrics
        self.default_col_width = col_width
        self.default_row_height = row_height

        self.default_format_properties = properties.copy()
        self.default_format = self.add_format({"xf_index": 0})

        # Store the theme font name to cell format properties.
        self.default_format_properties["theme_font_name"] = properties.get(
            "font_name", "Calibri"
        )

    def _default_column_metrics(self, width: int) -> Optional[Tuple[int, int, int]]:
        # Get default font metrics for a default column width.
        #
        # This function returns the font metrics (max_digit_width, padding,
        # max_col_width) based on the column pixel width for a default font.
        #
        # To add support for additional fonts and sizes please open a GitHub request
        # with an empty sample workbook with one worksheet.
        if width == 56:
            metrics = (6, 5, 1533)
        elif width == 64:
            metrics = (7, 5, 1790)
        elif width == 72:
            metrics = (8, 5, 2043)
        elif width == 80:
            metrics = (9, 7, 2300)
        elif width == 88:
            metrics = (10, 7, 2557)
        elif width == 96:
            metrics = (11, 7, 2810)
        elif width == 104:
            metrics = (12, 7, 3065)
        elif width == 120:
            metrics = (13, 9, 3323)
        elif width == 128:
            metrics = (14, 9, 3580)
        elif width == 136:
            metrics = (15, 9, 3830)
        else:
            metrics = None

        return metrics

    def _read_theme_from_file(self, path: Union[str, os.PathLike]) -> str:
        # Read theme XML from either a zip file (thmx/xlsx) or a text file.
        try:
            # Try to read as a thmx/xlsx zip file first.
            with zipfile.ZipFile(path, "r") as archive:
                possible_paths = [
                    "theme/theme/theme1.xml",  # thmx file.
                    "xl/theme/theme1.xml",  # xlsx file.
                ]

                for theme_path in possible_paths:
                    try:
                        with archive.open(theme_path) as theme_file:
                            theme_xml = theme_file.read().decode("utf-8")
                            return theme_xml
                    except KeyError:
                        continue

                raise ThemeFileError(f"No theme1.xml found in file: '{path}'.")

        except zipfile.BadZipFile:
            try:
                # Try reading as a text file if zipfile failed.
                with open(path, "r", encoding="utf-8") as f:
                    return f.read()
            except OSError as e:
                raise OSError(f"Could not read file '{path}': {e}.") from e

    ###########################################################################
    #
    # XML methods.
    #
    ###########################################################################

    def _write_workbook(self) -> None:
        # Write <workbook> element.

        schema = "http://schemas.openxmlformats.org"
        xmlns = schema + "/spreadsheetml/2006/main"
        xmlns_r = schema + "/officeDocument/2006/relationships"

        attributes = [
            ("xmlns", xmlns),
            ("xmlns:r", xmlns_r),
        ]

        self._xml_start_tag("workbook", attributes)

    def _write_file_version(self) -> None:
        # Write the <fileVersion> element.

        app_name = "xl"
        last_edited = 4
        lowest_edited = 4
        rup_build = 4505

        attributes = [
            ("appName", app_name),
            ("lastEdited", last_edited),
            ("lowestEdited", lowest_edited),
            ("rupBuild", rup_build),
        ]

        if self.vba_project:
            attributes.append(("codeName", "{37E998C4-C9E5-D4B9-71C8-EB1FF731991C}"))

        self._xml_empty_tag("fileVersion", attributes)

    def _write_file_sharing(self) -> None:
        # Write the <fileSharing> element.
        if self.read_only == 0:
            return

        attributes = [("readOnlyRecommended", 1)]

        self._xml_empty_tag("fileSharing", attributes)

    def _write_workbook_pr(self) -> None:
        # Write <workbookPr> element.
        attributes = []

        if self.vba_codename:
            attributes.append(("codeName", self.vba_codename))
        if self.date_1904:
            attributes.append(("date1904", 1))

        if self.default_theme_version:
            attributes.append(("defaultThemeVersion", self.default_theme_version))

        self._xml_empty_tag("workbookPr", attributes)

    def _write_book_views(self) -> None:
        # Write <bookViews> element.
        self._xml_start_tag("bookViews")
        self._write_workbook_view()
        self._xml_end_tag("bookViews")

    def _write_workbook_view(self) -> None:
        # Write <workbookView> element.
        attributes = [
            ("xWindow", self.x_window),
            ("yWindow", self.y_window),
            ("windowWidth", self.window_width),
            ("windowHeight", self.window_height),
        ]

        # Store the tabRatio attribute when it isn't the default.
        if self.tab_ratio != 600:
            attributes.append(("tabRatio", self.tab_ratio))

        # Store the firstSheet attribute when it isn't the default.
        if self.worksheet_meta.firstsheet > 0:
            attributes.append(("firstSheet", self.worksheet_meta.firstsheet))

        # Store the activeTab attribute when it isn't the first sheet.
        if self.worksheet_meta.activesheet > 0:
            attributes.append(("activeTab", self.worksheet_meta.activesheet))

        self._xml_empty_tag("workbookView", attributes)

    def _write_sheets(self) -> None:
        # Write <sheets> element.
        self._xml_start_tag("sheets")

        id_num = 1
        for worksheet in self.worksheets():
            self._write_sheet(worksheet.name, id_num, worksheet.hidden)
            id_num += 1

        self._xml_end_tag("sheets")

    def _write_sheet(self, name, sheet_id, hidden) -> None:
        # Write <sheet> element.
        attributes = [
            ("name", name),
            ("sheetId", sheet_id),
        ]

        if hidden == 1:
            attributes.append(("state", "hidden"))
        elif hidden == 2:
            attributes.append(("state", "veryHidden"))

        attributes.append(("r:id", "rId" + str(sheet_id)))

        self._xml_empty_tag("sheet", attributes)

    def _write_pivot_caches(self) -> None:
        # Write the <pivotCaches> element.
        if not self.pivot_caches:
            return

        self._xml_start_tag("pivotCaches")

        # The pivot cache rel ids follow the worksheet rel ids.
        num_sheets = len(self.worksheets())

        for index in range(1, len(self.pivot_caches) + 1):
            # Write the pivotCache element.
            attributes = [
                ("cacheId", index),
                ("r:id", f"rId{num_sheets + index}"),
            ]

            self._xml_empty_tag("pivotCache", attributes)

        self._xml_end_tag("pivotCaches")

    def _write_calc_pr(self) -> None:
        # Write the <calcPr> element.
        attributes = [("calcId", self.calc_id)]

        if self.calc_mode in ("manual", "autoNoTable"):
            attributes.append(("calcMode", self.calc_mode))

        if self.calc_on_load:
            attributes.append(("fullCalcOnLoad", "1"))

        # Excel only writes the iteration limits if they aren't the defaults.
        if self.calc_iterations:
            max_iterations, max_change = self.calc_iterations
            attributes.append(("iterate", "1"))

            if max_iterations != 100:
                attributes.append(("iterateCount", max_iterations))

            if max_change != 0.001:
                attributes.append(("iterateDelta", f"{max_change:.16g}"))

        # The calcOnSave attribute comes after the iterate attributes.
        if self.calc_mode == "manual":
            attributes.append(("calcOnSave", "0"))

        self._xml_empty_tag("calcPr", attributes)

    def _write_defined_names(self) -> None:
        # Write the <definedNames> element.
        if not self.defined_names:
            return

        self._xml_start_tag("definedNames")

        for defined_name in self.defined_names:
            self._write_defined_name(defined_name)

        self._xml_end_tag("definedNames")

    def _write_defined_name(self, defined_name) -> None:
        # Write the <definedName> element.
        name = defined_name[0]
        sheet_id = defined_name[1]
        sheet_range = defined_name[2]
        hidden = defined_name[3]

        attributes = [("name", name)]

        if sheet_id != -1:
            attributes.append(("localSheetId", sheet_id))
        if hidden:
            attributes.append(("hidden", 1))

        self._xml_data_element("definedName", sheet_range, attributes)


# A metadata class to share data between worksheets.
class WorksheetMeta:
    """
    A class to track worksheets data such as the active sheet and the
    first sheet.

    """

    def __init__(self) -> None:
        self.activesheet = 0
        self.firstsheet = 0


# The rich value data for an embedded image: the 0-based index of the image
# data, and the alt text and decorative setting of the cell.
EmbeddedImageValue = namedtuple(
    "EmbeddedImageValue", "image_index, description, decorative"
)


# A helper class to share embedded images between worksheets.
class EmbeddedImages:
    """
    A class to track duplicate embedded images between worksheets.

    Like Excel, each combination of image, alt text and decorative setting is a
    separate rich value, but the image data is only stored once.

    """

    def __init__(self) -> None:
        self.images = []
        self.image_indexes = {}
        self.values = []
        self.value_indexes = {}

    def get_image_index(self, image: Image):
        """
        Get the index of an embedded image rich value.

        Args:
            image: The image to lookup.

        Returns:
            The 1-based rich value index. This is the cell's "vm" index.

        """
        key = (image._digest, image.description, image.decorative)
        value_index = self.value_indexes.get(key)

        if value_index is not None:
            return value_index

        image_index = self.image_indexes.get(image._digest)

        if image_index is None:
            image_index = len(self.images)
            self.images.append(image)
            self.image_indexes[image._digest] = image_index

        self.values.append(
            EmbeddedImageValue(image_index, image.description, image.decorative)
        )
        value_index = len(self.values)
        self.value_indexes[key] = value_index

        return value_index

    def has_images(self):
        """
        Check if the worksheet has embedded images.

        Args:
            None.

        Returns:
            Boolean.

        """
        return len(self.images) > 0
