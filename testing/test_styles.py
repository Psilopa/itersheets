from itersheets import itersheets, style
from pathlib import Path

def test_write_styles(writeclass, testfile, tformat, on_new_key):
    print(f"---------------TESTING  .............:")
    # Writing
    print(f"TEST Writing {tformat}.")
    t = writeclass( testfile )
    st = style.iterStyle()
    st.bold = True
    st.italic = True
    st.fontcolor = "00FF00"
    st.bgcolor = "CCCCFF"

    rowstyle = style.iterStyle()
    rowstyle.bold = True
#    rowstyle.fontcolor = "FF99FF"
#    rowstyle.bgcolor = "FFCCCC"
#    write_type =  "w" # Overwrite
    write_type =  "a" # Append
    t.open(write_type,["col_foo", "col_bar"])

    t.add_row_from_dict({"col_foo":"test1", "col_bar":"test2"}, on_new_key=on_new_key)
    t.add_row_from_dict({"col_foo":"testA", "col_bar":"testB"}, on_new_key=on_new_key)
    t.add_row_from_dict({"col_foo":"testC", "col_bar":"testC", "col_baz":"testC"}, on_new_key=on_new_key)
    rowstyles = {k:rowstyle for k in t.fields}
    t.add_style(rowstyles)
    json = '{"col_foo":"jsonD",  "col_baz":"jsonE"}'
    t.add_row_from_json(json, on_new_key=on_new_key)

    # Apply header styles just before saving
    t.hdrstyles = {k:st for k in t.fields}
    t.save()
    t.close()
    print("END OF TEST\n")
    


if __name__ == '__main__':
    # Define actions in case a new column after the first row to data was written.
    insert = itersheets.new_column_action.INSERT
    newfile = itersheets.new_column_action.NEWFILE
    test_write_styles(itersheets.WriterXLSX, "result_style.xlsx", "Excel", insert)
#    test_write_styles(itersheets.WriterODS, "result_style.ods", "ODS", insert)
#    test_write_styles(itersheets.WriterCSV, "result_style.csv", "CSV", newfile)
