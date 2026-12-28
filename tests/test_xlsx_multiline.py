from openpyxl import load_workbook
from openpyxl.styles import Alignment

from itersheets import itersheets


def test_multiline_cells_wrap_in_xlsx(tmp_path):
    path = tmp_path / "multiline.xlsx"
    writer = itersheets.WriterXLSX(path)
    writer.open("w", fieldnames=("two\nlines", "plain", "number"))
    writer.add_row(
        {"two\nlines": "one\ntwo", "plain": "three", "number": 42},
        on_new_field=itersheets.new_column_action.INSERT,
    )
    writer.close()

    workbook = load_workbook(path)
    try:
        sheet = workbook.active
        assert sheet["A2"].value == "one\ntwo"
        assert sheet["A2"].alignment.wrap_text
        assert sheet["A1"].alignment.wrap_text
        assert not sheet["B2"].alignment.wrap_text
        assert not sheet["C2"].alignment.wrap_text
    finally:
        workbook.close()


def test_rewriting_multiline_header_preserves_alignment(tmp_path):
    writer = itersheets.WriterXLSX(tmp_path / "header.xlsx")
    writer.open("w", fieldnames=("original",))
    writer.writeheader()
    writer.ws["A1"].alignment = Alignment(horizontal="center")
    writer.format_set_row_values(0, ("new\r\nheader",))
    assert writer.ws["A1"].alignment.wrap_text
    assert writer.ws["A1"].alignment.horizontal == "center"
    writer.close()
