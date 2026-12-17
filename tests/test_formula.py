import random

import pytest

from docdiff.diff import formula_literals
from docdiff.formula import col_to_num, num_to_col, to_r1c1, translate

openpyxl_translate = pytest.importorskip("openpyxl.formula.translate")


@pytest.mark.parametrize("n", [1, 26, 27, 52, 53, 702, 703, 16384])
def test_column_roundtrip(n):
    assert col_to_num(num_to_col(n)) == n


CASES = [
    ("A1+B2", 1, 1, "B2+C3"),
    ("$A$1+A$1+$A1", 2, 2, "$A$1+C$1+$A3"),
    ("SUM(A1:A10)", 5, 0, "SUM(A6:A15)"),
    ("SUM(A:A)", 3, 1, "SUM(B:B)"),
    ("SUM($A:B)", 0, 1, "SUM($A:C)"),
    ("SUM(1:1)", 2, 0, "SUM(3:3)"),
    ('"A1 is text"&A1', 1, 0, '"A1 is text"&A2'),
    ('"say ""B2"""&B2', 1, 0, '"say ""B2"""&B3'),
    ("'My Sheet'!A1*2", 1, 0, "'My Sheet'!A2*2"),
    ("'It''s A1'!B1", 1, 0, "'It''s A1'!B2"),
    ("Sheet1!A1", 1, 0, "Sheet1!A2"),
    ("Q1!A1+Q1", 1, 0, "Q1!A2+Q2"),          # Q1 as sheet name, then as a cell
    ("LOG10(A1)", 1, 0, "LOG10(A2)"),         # LOG10 is a function, not a cell
    ("ATAN2(A1,B1)", 1, 0, "ATAN2(A2,B2)"),
    ("Table1[Amount]*A1", 1, 0, "Table1[Amount]*A2"),
    ("Table1[[#This Row],[A1]]+B1", 1, 0, "Table1[[#This Row],[A1]]+B2"),
    ("[1]Prices!B2", 1, 0, "[1]Prices!B3"),
    ("A1-1", -1, 0, "#REF!-1"),
    ("XFD1+A1", 0, 1, "#REF!+B1"),
    ("_xlfn.XLOOKUP(A1,B:B,C:C)", 1, 0, "_xlfn.XLOOKUP(A2,B:B,C:C)"),
    ("IF(A1>0.5,1E+3,A1)", 1, 0, "IF(A2>0.5,1E+3,A2)"),
    ("Satış!A1", 1, 0, "Satış!A2"),
]


@pytest.mark.parametrize("formula,dr,dc,expected", CASES)
def test_translate_cases(formula, dr, dc, expected):
    assert translate(formula, dr, dc) == expected


def test_translate_matches_openpyxl_on_random_formulas():
    """Differential test against openpyxl's Translator (an independent implementation)."""
    rnd = random.Random(1234)
    funcs = ["SUM", "AVERAGE", "MAX", "VLOOKUP", "INDEX", "IF"]
    for _ in range(400):
        refs = []
        for _ in range(rnd.randint(1, 4)):
            c = num_to_col(rnd.randint(1, 60))
            r = rnd.randint(1, 500)
            refs.append(f"{'$' if rnd.random() < .3 else ''}{c}{'$' if rnd.random() < .3 else ''}{r}")
        if rnd.random() < .5:
            body = f"{rnd.choice(funcs)}({refs[0]}:{refs[-1]})"
        else:
            body = "+".join(refs)
        dr, dc = rnd.randint(0, 40), rnd.randint(0, 10)
        origin = "A1"
        dest = f"{num_to_col(1 + dc)}{1 + dr}"
        expected = openpyxl_translate.Translator("=" + body, origin=origin).translate_formula(dest)[1:]
        assert translate(body, dr, dc) == expected, body


def test_r1c1_identifies_copied_formulas():
    assert to_r1c1("B2*C2", 2, 4) == to_r1c1("B3*C3", 3, 4)
    assert to_r1c1("B2*$C$1", 2, 4) == to_r1c1("B9*$C$1", 9, 4)
    assert to_r1c1("B2*C2", 2, 4) != to_r1c1("B2*C3", 2, 4)


def test_formula_literals_ignores_refs_and_strings():
    assert formula_literals('A1*1.2+B10-"5"') == {"1.2"}
    assert formula_literals("SUM(A1:A10)") == set()
    assert formula_literals("ROUND(A1,2)") == set()           # integer argument, not a fudge factor
    assert formula_literals("VLOOKUP(A1,B:C,2,0)") == set()
    assert formula_literals("MAX(0.5,A1)") == {"0.5"}
    assert formula_literals("SUM(Table1[Sales 2024])") == set()
    assert formula_literals("Table1[@[Col 5]]*3") == {"3"}
    assert formula_literals("'Q1 2024'!A1*3") == {"3"}
    assert formula_literals(None) == set()
