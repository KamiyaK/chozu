"""値が黙って別の値にならないこと(桁区切り・寸法・シート外の範囲)。"""
import pytest

from chozu import core

openpyxl = pytest.importorskip("openpyxl")


@pytest.mark.parametrize("text", [
    "1,000,000", "2,222,222", "100,100", "¥1,001,001", "-1,000,000",
    "1,000,000.5", "1,000,000,000円", "$1,000,000,000 USD",
    "10,10,5", "10、10、5", "1.5,1.5", "+1,+1", "A,1,1", "１，０００，０００",
])
def test_numbers_are_never_deduped(text):
    assert core.clean_value(text) == text


@pytest.mark.parametrize("text, want", [
    ("A,A", "A"), ("A、B，A", "A,B"), ("F0012,F0012", "F0012"),
    ("SUS304、SUS304", "SUS304"), ("M3,M3", "M3")])
def test_codes_are_still_deduped(text, want):
    assert core.clean_value(text) == want


@pytest.mark.parametrize("value, fmt, want", [
    (1000000, "#,##0", "1,000,000"), (100100, "#,##0", "100,100"),
    (1001001, '"¥"#,##0', "¥1,001,001"), (-1000000, "#,##0", "-1,000,000"),
    (1000000000000, "#,##0.00", "1,000,000,000,000.00"),
])
def test_format_mode_keeps_every_digit(tmp_path, value, fmt, want):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"], ws["B2"] = "1.X", "金額", value
    ws["B2"].number_format = fmt
    book, toml = tmp_path / "a.xlsx", tmp_path / "a.toml"
    wb.save(book)
    toml.write_text(
        '[ini]\nschema_version = 4\n[A]\nsection_headers = [["1.X",1]]\n'
        'rules = [[],[{mark="金額",at=[0,1],name="金額",mode="format"}]]\n',
        encoding="utf-8")
    assert want in core.extract_workbook(book, "A", toml).rows[0]


@pytest.mark.parametrize("at, want", [
    ("[0,-3,0,-2]", None), ("[-3,0,-2,0]", None), ("[-5,-1,-4,-1]", None),
    ("[0,-5,0,-1]", "左端"),        # 一部だけ外 → 中にある分は読む
    ("[0,-1,0,-1]", "左端"),
    ("[-5,0,-1,0]", "端の行"),
])
def test_range_outside_the_sheet_is_empty(tmp_path, at, want):
    wb = openpyxl.Workbook()
    ws = wb.active
    for a1, v in {"A1": "1.X", "B1": "端の行", "A2": "左端", "B2": "項目",
                  "C2": "右"}.items():
        ws[a1] = v
    book, toml = tmp_path / "a.xlsx", tmp_path / "a.toml"
    wb.save(book)
    toml.write_text(
        '[ini]\nschema_version = 4\n[A]\nsection_headers = [["1.X",1]]\n'
        f'rules = [[],[{{mark="項目",at={at},name="x",mode="range"}}]]\n',
        encoding="utf-8")
    res = core.extract_workbook(book, "A", toml)
    ngs = [n.ng_type for n in res.ngs if n.name == "x"]
    assert ngs == ([] if want else ["NG2"])
    if want:
        assert want in res.rows[0]
