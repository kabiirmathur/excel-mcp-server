from pathlib import Path
import pytest
from openpyxl import Workbook, load_workbook
pytestmark = pytest.mark.anyio

async def test_through_the_server(files: Path, call) -> None:
    Workbook().save(files / "b.xlsx")
    rows = [["Region", "Amount"], ["West", 500], ["East", 100], ["West", 300], ["West", 800]]
    rows.append(["Smallest", '=AGGREGATE(15,6,B2:B5/(A2:A5="West"),1)'])
    rows.append(["2nd row", '=INDEX(B1:B5,AGGREGATE(15,6,ROW(A2:A5)/(A2:A5="West"),2))'])
    rows.append(["Text", '=TEXT(AGGREGATE(14,6,B2:B5/(A2:A5="West"),2),"0")'])
    await call("write_range", path="b.xlsx", sheet="Sheet", at="A1", rows=rows)
    print("READ", await call("read_range", path="b.xlsx", sheet="Sheet", range="A6:B8"))
    saved = load_workbook(files / "b.xlsx", data_only=True)["Sheet"]
    got = [saved["B6"].value, saved["B7"].value, saved["B8"].value]
    print("SAVED", got)
    assert got == [300, 300, "500"]
