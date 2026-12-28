# STDlib
import logging
from copy import copy
from pathlib import Path

# Non-stdlib
from openpyxl import Workbook, load_workbook
from openpyxl.cell import Cell
from openpyxl.styles import Font, PatternFill

# My own modules
from .errors import sheetError
from .base import ReadOnlySpreadsheet
#from .mytyping import * # For type checking tools

log = logging.getLogger() # Set from main script if fancy logging is required.


def _multiline(value):
    return isinstance(value, str) and ("\n" in value or "\r" in value)


def _wrap_text(cell):
    alignment = copy(cell.alignment)
    alignment.wrap_text = True
    cell.alignment = alignment


class XLSXFile():
    FORMAT_NAME = "Excel"
    SUFFIXES = [".xlsx"]

    def __init__(self:Self):
        self._format_reset()
        if self.SUFFIXES and self.fp.suffix.lower() not in self.SUFFIXES: 
            raise sheetError(f"{self.FORMAT_NAME} inputput file name must end in {self.SUFFIXES[0]}. {self.fp} fails")

    def _format_is_empty(self:Self):
        if not self.ws: return True # Sanity check
        if self.no_data: return True
        if self.ws.max_row <2: return True # NOTE Headers do not cound!
        return False

    def _format_reset(self:Self):
        self.wb = None
        self.ws = None # ODS Table  equivalent
        self.no_data = False # Keep track if any data has been written
        self.font_index = {} # Map my styles to XLS styles
        self.pattern_index = {} # Map my styles to XLS styles
        
    def format_read_header(self:Self, filepath:Path) -> tuple:
        wb = load_workbook(filepath)
        assert wb, "wb should exist when we try to read a row in format_read_header()."
        ws = wb.active
        assert ws, "ws should exist when we try to read a row in format_read_header()."
        rv = tuple(x.value for x in ws[1:1])
        wb.close()
        return rv

    def format_open(self:Self, filepath: Path):
        if not filepath.exists(): # TODO: test for readable.
            raise sheetError(f"File {filepath} does not exist or is unavailable.")
        self.wb = load_workbook(filepath)        
        if not self.wb:
            raise sheetError(f"Could not open file {filepath}")
        self.ws = self.wb.active

    def format_create(self:Self):
        self.wb = Workbook()
        assert self.wb, "wb should exist when we try to read a row in format_create()."
        self.ws = self.wb.active

    def format_map_fields_to_columns(self:Self, fields:type_fields):
        return { k:v for k,v in zip(fields, range(len(fields))) } 
    
    def format_add_row( self:Self, values:Sequence ):
        assert self.ws, "self.ws sould exist when we try to addrow()."
        # Style multiline cells before append so we don't rescan the sheet for max_row.
        row = []
        for value in values:
            if _multiline(value):
                value = Cell(self.ws, value=value)
                _wrap_text(value)
            row.append(value)
        self.ws.append(row)
        self.no_data = False # Keep track if any data has been written

    def format_get_row_values(self:Self, nrow:int) -> tuple:
        assert self.ws, "self.ws sould exist when we try to get row values."
        return tuple(x.value for x in self.ws[nrow+1:nrow+1])

    def format_set_row_values(self:Self, nrow:int, values:Sequence) -> None:
        max_col = len(values)
        assert self.ws, "self.ws sould exist when we try to writeheader()."
        for i in range(max_col):# 1-based indexing in Excel
            cell = self.ws.cell(row= nrow+1, column = i+1, value= values[i])
            if _multiline(values[i]):
                _wrap_text(cell)
        self.no_data = False # Keep track if any data has been written
                
    def format_set_row_styles( self:Self,
                               stylerow: Sequence[type_style],
                               row:int|None = None ) -> None:
        "If nrow is not given, styles will be applied to the latest output row."
        if row is None: nrow = self.ws.max_row-1 # Correcting for 1-based indexing in OpenPyXL
        else: nrow = row        
        max_col = len(stylerow)
        assert self.ws, "self.ws sould exist when we try to writeheader()."
        for i in range(max_col):# 1-based indexing in Excel
            cell = self.ws.cell(row= nrow+1, column = i+1)
            cellstyle = stylerow[i]
            if cellstyle not in self.font_index:
                # Create a XLSX Font ... note, on reopen, does not try to find
                kwargs = {}
                kwargs["bold"] = cellstyle.bold
                kwargs["italic"] = cellstyle.italic
                if cellstyle.fontcolor:
                    kwargs["color"] = cellstyle.fontcolor
                self.font_index[cellstyle] = Font(**kwargs)
            cell.font = self.font_index[cellstyle]
            if cellstyle.bgcolor:
                if (cellstyle not in self.pattern_index):
                    self.pattern_index[cellstyle] = \
                              PatternFill(fill_type = "solid",
                                          start_color = cellstyle.bgcolor,
                                          end_color = cellstyle.bgcolor
                                          )
                cell.fill = self.pattern_index[cellstyle]
            

    def _format_save(self:Self, filepath:Path) -> None:
        # TODO: ERROR HANDLING ON BAD PATH
        if self.wb: self.wb.save(filepath)

    def format_close(self:Self, filepath:Path|None=None) -> None:
        if self.wb and filepath:
            self.format_save(filepath)
        if self.wb:
            self.wb.close()
        self._format_reset()

    def value_iterator(self:Self):
        assert self.ws, "self.ws sould exist when we try to read values from it."
        return self.ws.values


