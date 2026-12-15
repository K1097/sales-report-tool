import sys
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import sales_report as sr  # noqa: E402

SAMPLE = Path(__file__).resolve().parent.parent / "sample" / "sales.csv"


@pytest.mark.parametrize("text", ["2026/12/1", "2026-12-01", "2026年12月1日", "２０２６／１２／１"])
def test_日付の表記ゆれ(text):
    assert sr.parse_date(text) == date(2026, 12, 1)


@pytest.mark.parametrize("text", ["", "abc", "2026/13/45", "2026/2/30"])
def test_読めない日付はNone(text):
    assert sr.parse_date(text) is None


@pytest.mark.parametrize("text", ["12000", "12,000", "¥12,000", "12000円", "１２，０００", "￥12,000円"])
def test_金額の表記ゆれ(text):
    assert sr.parse_amount(text) == 12000


@pytest.mark.parametrize("text", ["", "金額未定", "1,2x0"])
def test_読めない金額はNone(text):
    assert sr.parse_amount(text) is None


@pytest.mark.parametrize("text", ["食品", " 食品 ", "食　品", "食 品", "食品　"])
def test_カテゴリの表記ゆれ(text):
    assert sr.normalize_category(text) == "食品"


def test_英字カテゴリは全角を半角にして空白を詰める():
    assert sr.normalize_category("Ｆｏｏｄ   Box") == "Food Box"


def test_英語の列名も読める(tmp_path):
    p = tmp_path / "en.csv"
    p.write_text("Date,Category,Amount\n2026-10-01,食品,100\n", encoding="utf-8")
    good, review = sr.clean_rows(sr.read_csv(p))
    assert len(good) == 1 and review.empty


def test_必要な列がなければエラー(tmp_path):
    p = tmp_path / "bad.csv"
    p.write_text("a,b,c\n1,2,3\n", encoding="utf-8")
    with pytest.raises(ValueError):
        sr.read_csv(p)


def test_要確認への振り分け():
    good, review = sr.clean_rows(sr.read_csv(SAMPLE))
    assert len(good) == 22
    assert list(review["元の行番号"]) == [26, 27, 28, 29, 30, 31]
    reasons = dict(zip(review["元の行番号"], review["理由"]))
    assert reasons[26] == "日付が空"
    assert reasons[27] == "日付が読めない"
    assert reasons[28] == "金額が空"
    assert reasons[29] == "金額が読めない"
    assert reasons[30] == "カテゴリが空"
    assert reasons[31] == "金額が読めない"


def test_空行は要確認に入らない(tmp_path):
    p = tmp_path / "blank.csv"
    p.write_text("日付,カテゴリ,金額\n\n,,\n2026-10-01,食品,100\n", encoding="utf-8")
    good, review = sr.clean_rows(sr.read_csv(p))
    assert len(good) == 1 and review.empty


def test_集計結果():
    good, _ = sr.clean_rows(sr.read_csv(SAMPLE))
    summary = sr.summarize(good)
    got = {(r["月"], r["カテゴリ"]): (r["件数"], r["売上合計（円）"]) for _, r in summary.iterrows()}
    assert got == {
        ("2026-10", "家電"): (1, 128000),
        ("2026-10", "衣類"): (2, 7700),
        ("2026-10", "雑貨"): (2, 17000),
        ("2026-10", "食品"): (2, 24000),
        ("2026-11", "家電"): (2, 143500),
        ("2026-11", "衣類"): (2, 9200),
        ("2026-11", "雑貨"): (1, 7200),
        ("2026-11", "食品"): (2, 24800),
        ("2026-12", "家電"): (1, 152000),
        ("2026-12", "衣類"): (2, 14200),
        ("2026-12", "雑貨"): (2, 16200),
        ("2026-12", "食品"): (3, 45500),
    }
    assert len(summary) == 12
    assert summary["売上合計（円）"].sum() == 589300
    assert list(summary["月"]) == sorted(summary["月"])


def test_Excel出力(tmp_path):
    out = tmp_path / "r.xlsx"
    assert sr.build_report(SAMPLE, out) == (22, 6)
    wb = load_workbook(out)
    assert wb.sheetnames == ["月別カテゴリ別集計", "要確認"]
    ws = wb["月別カテゴリ別集計"]
    assert [c.value for c in ws[1]] == ["月", "カテゴリ", "件数", "売上合計（円）"]
    last = [c.value for c in ws[ws.max_row]]
    assert last == ["総合計", None, 22, 589300]
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:D13"
    assert ws["D2"].number_format == "#,##0"
    assert wb["要確認"].max_row == 7

    # 揃え：文字は左、数値は右、月は中央。見出しもデータに合わせる
    assert [c.alignment.horizontal for c in ws[1]] == ["center", "left", "right", "right"]
    assert [c.alignment.horizontal for c in ws[2]] == ["center", "left", "right", "right"]
    review = wb["要確認"]
    assert [c.alignment.horizontal for c in review[1]] == ["center", "left", "left", "left", "left"]
    assert review["A2"].alignment.horizontal == "center"

    # 罫線：両シートの全セルに横罫線、総合計行の上は区切り線（色が違う）
    for sheet in (ws, review):
        for row in sheet.iter_rows():
            for cell in row:
                assert cell.border.bottom.style == "thin"
    total = ws.max_row
    assert ws.cell(total, 1).border.top.color.rgb != ws.cell(total - 1, 1).border.top.color.rgb

    # 行高
    assert ws.row_dimensions[1].height > 15 and ws.row_dimensions[2].height > 15


def test_要確認が0件でもシートはある(tmp_path):
    p = tmp_path / "ok.csv"
    p.write_text("日付,カテゴリ,金額\n2026-10-01,食品,100\n", encoding="utf-8")
    out = tmp_path / "r.xlsx"
    assert sr.build_report(p, out) == (1, 0)
    wb = load_workbook(out)
    assert "要確認" in wb.sheetnames
    assert [c.value for c in wb["要確認"][1]] == ["元の行番号", "日付", "カテゴリ", "金額", "理由"]
