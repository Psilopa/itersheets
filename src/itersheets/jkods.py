# STDlib
import logging
from pathlib import Path

# Non-stdlib
from odfdo import Document, Row, Table, Style

# My own modules
from .errors import sheetError
from .base import ReadOnlySpreadsheet
#from .mytyping import * # For type checking tools

log = logging.getLogger() # Set from main script if fancy logging is required.

class ODSFile():    
    FORMAT_NAME = "ODS"
    SUFFIXES = [".ods"]
#    BOLDFONT = None #Font(bold=True)

    def __init__(self:Self):
        self._format_reset()        
        if self.SUFFIXES and self.fp.suffix.lower() not in self.SUFFIXES: 
            raise sheetError(f"{self.FORMAT_NAME} inputput file name must end in {self.SUFFIXES[0]}. {self.fp} fails")

    def _format_is_empty(self:Self):
        if self.no_data or (not self.table): return True 
        else: return False

    def _format_reset(self:Self):
        self.wb = None
        self.style_index = {} # Map my styles to ODS styles
        self.table = None
        self.no_data = True # Keep track if any data has been written
        
    def format_read_header(self:Self, filepath:Path) -> tuple:
        tmpwb = Document(filepath)
        assert tmpwb, "wb should exist when we try to read a row in _read_header_values()."
        tmptable = tmpwb.body.tables[0]
        maxlen = int(tmptable.width)
        log.debug(f"ODSFile size reported as {maxlen}.")
        rv = tuple([tmptable.get_row(0).get_value(x) for x in range(0, maxlen)])
        tmpwb = None 
        return rv

    def format_open(self:Self, filepath: Path):
        if not filepath.exists():  # TODO: test for readable.
            raise sheetError(f"File {filepath} does not exist or is unavailable.")
        self.wb = Document(filepath)
        if not self.wb:
            raise sheetError(f"Could not open file {filepath}")
        self.table = self.wb.body.tables[0]
        self.table.optimize_height()
        self.table.optimize_width()

    def format_create(self:Self):
        self.wb = Document("spreadsheet")
        if not self.wb:
            raise sheetError(f"Could not create a new Excel file object.")
        self.wb.body.clear()
        self.table = Table(name="Table1")
        self.wb.body.append(self.table)

    def format_map_fields_to_columns(self:Self, fields:type_fields):
        return { k:v for k,v in zip(fields, range(len(fields))) } 

    def format_add_row(self:Self, values: Sequence):
        assert self.table, "Self.table should exist when we try to add a row."
        row = Row()
        for n in range(len(values)):
            row.set_value(n, values[n])
        self.table.append(row)
        self.no_data = False # Keep track if any data has been written

    def format_get_row_values(self:Self, nrow:int) -> tuple:
        assert self.table, "Self.table should exist when we ask for row values."
        return tuple( self.table.get_row(nrow).get_values() )

    def format_set_row_values(self:Self, nrow:int, values:Sequence) -> None:
        assert self.table, "Self.table should exist when we ask for row values."
        row = self.table.get_row(nrow)
        row.set_values(values)
        self.table.set_row(nrow, row)
        self.no_data = False # Keep track if any data has been written


    def format_set_row_styles(self:Self,
                              stylerow: Sequence[type_style],
                              nrow:int|None = None) -> None:
        "If nrow is not given, styles will be applied to the latest output row."
#        if row is None: nrow = self.ws.max_row-1 # Correcting for 1-based indexing in OpenPyXL
#        else: nrow = row        
        # TODO: DOESNT WORK
        for i, cell in enumerate(self.table.get_row(nrow).cells):
            # Convert itrsheets.style.Style to odfdo
            cellstyle = stylerow[i]
            if cellstyle not in self.style_index:
                # Create a ODS styke
                kwargs = {}
                if cellstyle.bold: 
                    kwargs["bold"] = True
                odsstyle = Style(family="table-cell", **kwargs, background_color = "red")
                style_name = self.wb.insert_style(odsstyle, automatic=True)
                self.style_index[cellstyle] = style_name
                print("ADDING STYLE", self.style_index[cellstyle] )
            ods_style = self.style_index[cellstyle] 
            cell.style = ods_style

    def _format_save(self:Self, filepath:Path) -> None:
        # TODO: ERROR HANDLING ON BAD PATH
        assert self.wb, "Workbook should exist when we try to save."
        self.wb.save(filepath)

    def format_close(self:Self, filepath:Path|None=None) -> None:
        if self.wb and filepath:
            self.format_save(filepath)
        self._format_reset()

    def value_iterator(self:Self):
        for row in self.table.iter_rows():
            vals = []
            for cell in row.iter_cells():
                vals.append( cell.get_value() )
            yield tuple(vals)
