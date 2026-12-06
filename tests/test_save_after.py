import json
import pytest

from itersheets import itersheets


FORMATS = [
    (".xlsx", itersheets.WriterXLSX, itersheets.ReaderXLSX),
    (".ods", itersheets.WriterODS, itersheets.ReaderODS),
    (".csv", itersheets.WriterCSV, itersheets.ReaderCSV),
]


def _read_all_rows(reader_cls, filepath):
    reader = reader_cls(filepath)
    reader.open()
    try:
        return reader.fields, list(reader.dictrows())
    finally:
        reader.close()


def _spy_saves(writer):
    calls = []
    orig = writer._format_save

    def wrapped(fp):
        calls.append(fp)
        return orig(fp)

    writer._format_save = wrapped
    return calls


@pytest.mark.parametrize(
    "ext, writer_cls, expected_default",
    [
        (".xlsx", itersheets.WriterXLSX, None),
        (".ods", itersheets.WriterODS, None),
        (".csv", itersheets.WriterCSV, 1),
    ],
)
def test_default_save_after(tmp_path, ext, writer_cls, expected_default):
    fp = tmp_path / f"default{ext}"
    writer = writer_cls(fp)
    assert writer.save_after == expected_default

    save_calls = _spy_saves(writer)
    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "1", "b": "2"}, on_new_key=itersheets.new_column_action.NEWFILE)

    if expected_default is None:
        assert len(save_calls) == 0
        assert writer.is_saved is False
    else:
        assert len(save_calls) == 1
        assert writer.is_saved is True

    writer.close()


@pytest.mark.parametrize("ext, writer_cls, reader_cls", FORMATS)
def test_save_after_none_disables_autosave(tmp_path, ext, writer_cls, reader_cls):
    fp = tmp_path / f"none{ext}"
    writer = writer_cls(fp, save_after=None)
    save_calls = _spy_saves(writer)

    writer.open("w", ["a", "b"])
    for i in range(4):
        writer.add_row_from_dict({"a": str(i), "b": str(i * 2)}, on_new_key=itersheets.new_column_action.NEWFILE)

    assert len(save_calls) == 0
    assert writer.is_saved is False

    writer.save()
    assert len(save_calls) == 1
    assert writer.is_saved is True
    writer.close()

    fields, rows = _read_all_rows(reader_cls, fp)
    assert fields == ("a", "b")
    assert len(rows) == 4


@pytest.mark.parametrize("ext, writer_cls, reader_cls", FORMATS)
def test_save_after_one(tmp_path, ext, writer_cls, reader_cls):
    fp = tmp_path / f"every_one{ext}"
    writer = writer_cls(fp, save_after=1)
    save_calls = _spy_saves(writer)

    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "r1", "b": "v1"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 1
    assert writer.is_saved is True

    fields, rows = _read_all_rows(reader_cls, fp)
    assert fields == ("a", "b")
    assert rows == [{"a": "r1", "b": "v1"}]

    writer.add_row_from_dict({"a": "r2", "b": "v2"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 2
    assert writer.is_saved is True

    # close() should not perform a redundant save when already saved
    writer.close()
    assert len(save_calls) == 2

    fields, rows = _read_all_rows(reader_cls, fp)
    assert rows == [{"a": "r1", "b": "v1"}, {"a": "r2", "b": "v2"}]


@pytest.mark.parametrize("ext, writer_cls, reader_cls", FORMATS)
def test_save_after_three_and_remainder_on_close(tmp_path, ext, writer_cls, reader_cls):
    fp = tmp_path / f"batch3{ext}"
    writer = writer_cls(fp, save_after=3)
    save_calls = _spy_saves(writer)

    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "1", "b": "x"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.add_row_from_dict({"a": "2", "b": "y"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 0
    assert writer.is_saved is False

    writer.add_row_from_dict({"a": "3", "b": "z"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 1
    assert writer.is_saved is True

    fields, rows = _read_all_rows(reader_cls, fp)
    assert fields == ("a", "b")
    assert [r["a"] for r in rows] == ["1", "2", "3"]

    # 4th row leaves 1 unsaved row, which must be persisted on close()
    writer.add_row_from_dict({"a": "4", "b": "w"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 1
    assert writer.is_saved is False

    writer.close()
    assert len(save_calls) == 2

    fields, rows = _read_all_rows(reader_cls, fp)
    assert fields == ("a", "b")
    assert [r["a"] for r in rows] == ["1", "2", "3", "4"]


@pytest.mark.parametrize("ext, writer_cls, reader_cls", FORMATS)
def test_explicit_save_resets_counter(tmp_path, ext, writer_cls, reader_cls):
    fp = tmp_path / f"reset{ext}"
    writer = writer_cls(fp, save_after=3)
    save_calls = _spy_saves(writer)

    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "1", "b": "x"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.add_row_from_dict({"a": "2", "b": "y"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 0

    writer.save()
    assert len(save_calls) == 1
    assert writer._unsaved_rows == 0

    # Counter was reset, so 2 more rows should NOT trigger autosave yet
    writer.add_row_from_dict({"a": "3", "b": "z"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.add_row_from_dict({"a": "4", "b": "w"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 1
    assert writer.is_saved is False

    # 3rd row after explicit save triggers autosave
    writer.add_row_from_dict({"a": "5", "b": "q"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 2
    assert writer._unsaved_rows == 0
    writer.close()


@pytest.mark.parametrize("ext, writer_cls, reader_cls", FORMATS)
def test_header_saved_with_first_data_row_not_independently(tmp_path, ext, writer_cls, reader_cls):
    # 1. Calling writeheader() alone must not trigger save()
    fp_hdr = tmp_path / f"hdr_only{ext}"
    hdr_writer = writer_cls(fp_hdr, save_after=1)
    hdr_save_calls = _spy_saves(hdr_writer)
    hdr_writer.open("w", ["a", "b"])
    hdr_writer.writeheader()
    assert len(hdr_save_calls) == 0
    assert hdr_writer.is_saved is False
    hdr_writer.close(save=False)

    # 2. Normal insertion flow: first data row writes header + row and saves them together
    fp = tmp_path / f"hdr{ext}"
    writer = writer_cls(fp, save_after=1)
    save_calls = _spy_saves(writer)

    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "1", "b": "2"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 1
    assert writer.is_saved is True

    fields, rows = _read_all_rows(reader_cls, fp)
    assert fields == ("a", "b")
    assert rows == [{"a": "1", "b": "2"}]
    writer.close()


@pytest.mark.parametrize("invalid_value", [0, -1, True, False, 1.5, "3"])
@pytest.mark.parametrize("ext, writer_cls, _", FORMATS)
def test_invalid_save_after_raises(tmp_path, ext, writer_cls, _, invalid_value):
    fp = tmp_path / f"invalid{ext}"
    with pytest.raises(ValueError):
        writer_cls(fp, save_after=invalid_value)


@pytest.mark.parametrize("ext, writer_cls, reader_cls", FORMATS)
def test_add_row_from_dict_and_json_both_count(tmp_path, ext, writer_cls, reader_cls):
    fp = tmp_path / f"mixed{ext}"
    writer = writer_cls(fp, save_after=2)
    save_calls = _spy_saves(writer)

    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "d1", "b": "d2"}, on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 0

    writer.add_row_from_json(json.dumps({"a": "j1", "b": "j2"}), on_new_key=itersheets.new_column_action.NEWFILE)
    assert len(save_calls) == 1
    assert writer.is_saved is True

    writer.close()
    fields, rows = _read_all_rows(reader_cls, fp)
    assert fields == ("a", "b")
    assert rows == [{"a": "d1", "b": "d2"}, {"a": "j1", "b": "j2"}]


@pytest.mark.parametrize(
    "ext, save_after, expected",
    [
        (".xlsx", 2, 2),
        (".ods", 2, 2),
        (".csv", None, None),
        (".csv", 3, 3),
    ],
)
def test_generic_writer_factory_forwards_save_after(tmp_path, ext, save_after, expected):
    fp = tmp_path / f"factory{ext}"
    writer = itersheets.Writer(fp, save_after=save_after)
    assert writer.save_after == expected
    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "1", "b": "2"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.close()


@pytest.mark.parametrize("save_after", [None, 3])
def test_csv_overwrite_existing_nonempty_file(tmp_path, save_after):
    fp = tmp_path / "existing.csv"
    fp.write_text("old1,old2\nv1,v2\n", encoding="utf8")

    writer = itersheets.WriterCSV(fp, save_after=save_after)
    writer.open("w", ["a", "b"])
    assert writer.fields == ("a", "b")
    for i in range(4):
        writer.add_row_from_dict({"a": f"new{i}", "b": f"val{i}"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.close()

    lines = fp.read_text(encoding="utf8").splitlines()
    assert lines == ["a,b", "new0,val0", "new1,val1", "new2,val2", "new3,val3"]


@pytest.mark.parametrize("save_after", [None, 3])
def test_csv_append_existing_file(tmp_path, save_after):
    fp = tmp_path / "append_existing.csv"
    fp.write_text("a,b\norig1,orig2\n", encoding="utf8")

    writer = itersheets.WriterCSV(fp, save_after=save_after)
    writer.open("a")
    for i in range(4):
        writer.add_row_from_dict({"a": f"app{i}", "b": f"val{i}"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.close()

    lines = fp.read_text(encoding="utf8").splitlines()
    assert lines == ["a,b", "orig1,orig2", "app0,val0", "app1,val1", "app2,val2", "app3,val3"]


@pytest.mark.parametrize("save_after", [None, 3])
def test_csv_append_header_only_file(tmp_path, save_after):
    fp = tmp_path / "header_only.csv"
    fp.write_text("a,b\n", encoding="utf8")

    writer = itersheets.WriterCSV(fp, save_after=save_after)
    writer.open("a")
    for i in range(4):
        writer.add_row_from_dict({"a": f"r{i}", "b": f"v{i}"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.close()

    lines = fp.read_text(encoding="utf8").splitlines()
    assert lines == ["a,b", "r0,v0", "r1,v1", "r2,v2", "r3,v3"]


@pytest.mark.parametrize("save_after", [None, 3])
@pytest.mark.parametrize("mode", ["w", "a"])
def test_csv_new_and_empty_file(tmp_path, save_after, mode):
    fp_new = tmp_path / f"new_{mode}_{save_after}.csv"
    w_new = itersheets.WriterCSV(fp_new, save_after=save_after)
    w_new.open(mode, ["a", "b"])
    for i in range(4):
        w_new.add_row_from_dict({"a": f"n{i}", "b": f"v{i}"}, on_new_key=itersheets.new_column_action.NEWFILE)
    w_new.close()
    assert fp_new.read_text(encoding="utf8").splitlines() == ["a,b", "n0,v0", "n1,v1", "n2,v2", "n3,v3"]

    fp_empty = tmp_path / f"empty_{mode}_{save_after}.csv"
    fp_empty.write_text("", encoding="utf8")
    w_empty = itersheets.WriterCSV(fp_empty, save_after=save_after)
    w_empty.open(mode, ["a", "b"])
    for i in range(4):
        w_empty.add_row_from_dict({"a": f"e{i}", "b": f"v{i}"}, on_new_key=itersheets.new_column_action.NEWFILE)
    w_empty.close()
    assert fp_empty.read_text(encoding="utf8").splitlines() == ["a,b", "e0,v0", "e1,v1", "e2,v2", "e3,v3"]


def test_csv_constructor_accepts_csv_specific_kwargs(tmp_path):
    fp = tmp_path / "dialect.csv"
    writer = itersheets.WriterCSV(fp, dialect="excel")
    assert writer.dialect == "excel"
    assert writer.save_after == 1
    writer.open("w", ["a", "b"])
    writer.add_row_from_dict({"a": "1", "b": "2"}, on_new_key=itersheets.new_column_action.NEWFILE)
    writer.close()
    assert fp.read_text(encoding="utf8").splitlines() == ["a,b", "1,2"]