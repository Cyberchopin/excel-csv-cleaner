from tempfile import TemporaryDirectory
from pathlib import Path
from openpyxl import load_workbook
from clean import clean
import json

with TemporaryDirectory() as folder:
    dest = Path(folder)/"example.xlsx"
    clean("sample.csv", dest)
    book = load_workbook(dest)
    assert book["Clean"]["B3"].data_type == "s"
    assert book["Clean"]["A2"].value == "001"
    assert list(book["Review"].values)[1:][0][:2] == (3, "Duplicate")
    report = dict(list(book["Audit"].values)[1:])
    assert report == {"Accepted":2,"Duplicate":1,"Missing value":1,"Width mismatch":1,"Total":5}
    clean(str(dest), Path(folder)/"second.xlsx")
    assert load_workbook(Path(folder)/"second.xlsx").active["A2"].value == "001"
    print(json.dumps(report))
