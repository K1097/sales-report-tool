"""売上CSVを月別・カテゴリ別に集計して、Excelレポートに書き出す。

使い方:
    python sales_report.py sample/sales.csv -o sample/report.xlsx
"""
import argparse
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SHEET_SUMMARY = "月別カテゴリ別集計"
SHEET_REVIEW = "要確認"

# 受け付ける列名（正規化後の小文字）→ 内部名
COLUMN_ALIASES = {
    "日付": "date",
    "date": "date",
    "カテゴリ": "category",
    "category": "category",
    "金額": "amount",
    "amount": "amount",
}

DATE_PATTERN = re.compile(r"^(\d{4})[/\-.年](\d{1,2})[/\-.月](\d{1,2})日?$")
AMOUNT_PATTERN = re.compile(r"^-?\d+$")

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
TOTAL_FONT = Font(bold=True)
NUMBER_FORMAT = "#,##0"
SALES_COLUMN = "売上合計（円）"

LIGHT_LINE = Side(style="thin", color="D9D9D9")
TOTAL_LINE = Side(style="thin", color="1F4E78")
CELL_BORDER = Border(left=LIGHT_LINE, right=LIGHT_LINE, top=LIGHT_LINE, bottom=LIGHT_LINE)
TOTAL_BORDER = Border(left=LIGHT_LINE, right=LIGHT_LINE, top=TOTAL_LINE, bottom=LIGHT_LINE)
HEADER_HEIGHT = 26
ROW_HEIGHT = 22

# 列ごとの横位置（文字は左、数値は右、行番号と月は中央）
SUMMARY_ALIGNS = ["center", "left", "right", "right"]
REVIEW_ALIGNS = ["center", "left", "left", "left", "left"]


def normalize_text(value):
    """NFKC正規化して、前後の空白を除き、途中の連続空白を詰める。"""
    text = unicodedata.normalize("NFKC", str(value))
    return re.sub(r"\s+", " ", text).strip()


def normalize_category(value):
    """カテゴリ名を正規化する。全角・半角の違いと余分な空白を吸収する。

    日本語の語中にある空白（「家 電」など）も表記ゆれとして除く。
    """
    text = normalize_text(value)
    # 日本語文字どうしに挟まれた空白は取り除く
    return re.sub(
        r"(?<=[^\x00-\x7f]) (?=[^\x00-\x7f])", "", text
    )


def parse_date(value):
    """日付文字列を date にする。読めなければ None。"""
    match = DATE_PATTERN.match(normalize_text(value))
    if not match:
        return None
    year, month, day = (int(g) for g in match.groups())
    try:
        return date(year, month, day)
    except ValueError:
        return None


def parse_amount(value):
    """金額文字列を整数にする。読めなければ None。

    カンマ、円記号、「円」、空白を取り除いて判定する。
    """
    text = normalize_text(value)
    text = re.sub(r"[¥,円\s]", "", text)
    if not AMOUNT_PATTERN.match(text):
        return None
    return int(text)


def read_csv(path):
    """CSVを文字列のまま読み込む。UTF-8で読めなければCP932で読み直す。"""
    options = dict(dtype=str, keep_default_na=False, skip_blank_lines=False)
    try:
        df = pd.read_csv(path, encoding="utf-8-sig", **options)
    except UnicodeDecodeError:
        df = pd.read_csv(path, encoding="cp932", **options)

    renamed = {}
    for col in df.columns:
        key = normalize_text(col).lower()
        if key in COLUMN_ALIASES:
            renamed[col] = COLUMN_ALIASES[key]
    df = df.rename(columns=renamed)
    missing = {"date", "category", "amount"} - set(df.columns)
    if missing:
        raise ValueError(
            "必要な列が見つかりません: " + "、".join(sorted(missing))
            + "（日付・カテゴリ・金額、または date・category・amount）"
        )
    return df[["date", "category", "amount"]]


def clean_rows(df):
    """各行を正規化し、(正常行のDataFrame, 要確認行のDataFrame) を返す。

    元の行番号は、見出しを1行目としたCSV上の行番号。
    """
    good, review = [], []
    for index, row in df.iterrows():
        raw_date, raw_cat, raw_amount = row["date"], row["category"], row["amount"]
        if not any(normalize_text(v) for v in (raw_date, raw_cat, raw_amount)):
            continue  # 空行
        line_no = index + 2

        parsed_date = parse_date(raw_date)
        category = normalize_category(raw_cat)
        amount = parse_amount(raw_amount)

        reasons = []
        if parsed_date is None:
            reasons.append("日付が空" if not normalize_text(raw_date) else "日付が読めない")
        if not category:
            reasons.append("カテゴリが空")
        if amount is None:
            reasons.append("金額が空" if not normalize_text(raw_amount) else "金額が読めない")

        if reasons:
            review.append({
                "元の行番号": line_no,
                "日付": raw_date,
                "カテゴリ": raw_cat,
                "金額": raw_amount,
                "理由": "、".join(reasons),
            })
        else:
            good.append({
                "date": parsed_date,
                "category": category,
                "amount": amount,
            })

    good_df = pd.DataFrame(good, columns=["date", "category", "amount"])
    review_df = pd.DataFrame(
        review, columns=["元の行番号", "日付", "カテゴリ", "金額", "理由"]
    )
    return good_df, review_df


def summarize(good_df):
    """月（YYYY-MM）とカテゴリごとに件数と売上合計（円）を集計する。"""
    columns = ["月", "カテゴリ", "件数", SALES_COLUMN]
    if good_df.empty:
        return pd.DataFrame(columns=columns)
    work = good_df.copy()
    work["月"] = work["date"].map(lambda d: d.strftime("%Y-%m"))
    summary = (
        work.groupby(["月", "category"])["amount"]
        .agg(["count", "sum"])
        .reset_index()
        .rename(columns={"category": "カテゴリ", "count": "件数", "sum": SALES_COLUMN})
        .sort_values(["月", "カテゴリ"])
        .reset_index(drop=True)
    )
    return summary[columns]


def style_header(ws, aligns):
    """見出しの色と揃え。揃えは下のデータ列に合わせる。"""
    for cell, horizontal in zip(ws[1], aligns):
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal=horizontal, vertical="center")
    ws.row_dimensions[1].height = HEADER_HEIGHT
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def style_body(ws, aligns, total_row=None):
    """データ行の揃え・罫線・行高。総合計行の上には区切り線を引く。"""
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=len(aligns)):
        for cell, horizontal in zip(row, aligns):
            cell.border = CELL_BORDER
            if cell.row == 1:
                continue
            cell.alignment = Alignment(horizontal=horizontal, vertical="center")
            if cell.row == total_row:
                cell.border = TOTAL_BORDER
        if row[0].row > 1:
            ws.row_dimensions[row[0].row].height = ROW_HEIGHT


def display_width(value):
    """全角を2、半角を1として表示幅を数える。"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(value))


def fit_columns(ws):
    for col_cells in ws.columns:
        width = max(
            (display_width(c.value) for c in col_cells if c.value is not None),
            default=8,
        )
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = width + 4


def write_report(summary, review, output_path):
    """集計結果と要確認行を、体裁を整えたExcelに書き出す。"""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name=SHEET_SUMMARY, index=False)
        review.to_excel(writer, sheet_name=SHEET_REVIEW, index=False)

        ws = writer.sheets[SHEET_SUMMARY]
        # 総合計行は見出し行からフィルター範囲を決めた後に足す
        style_header(ws, SUMMARY_ALIGNS)
        filter_ref = ws.auto_filter.ref
        total_row = ws.max_row + 1
        ws.cell(total_row, 1, "総合計")
        ws.cell(total_row, 3, int(summary["件数"].sum()))
        ws.cell(total_row, 4, int(summary[SALES_COLUMN].sum()))
        for cell in ws[total_row]:
            cell.fill = TOTAL_FILL
            cell.font = TOTAL_FONT
        for row in ws.iter_rows(min_row=2, min_col=3, max_col=4):
            for cell in row:
                cell.number_format = NUMBER_FORMAT
        ws.auto_filter.ref = filter_ref
        style_body(ws, SUMMARY_ALIGNS, total_row)
        fit_columns(ws)

        ws_review = writer.sheets[SHEET_REVIEW]
        style_header(ws_review, REVIEW_ALIGNS)
        style_body(ws_review, REVIEW_ALIGNS)
        fit_columns(ws_review)


def build_report(input_path, output_path):
    """CSVを読んでExcelを書き出し、(正常件数, 要確認件数) を返す。"""
    good, review = clean_rows(read_csv(input_path))
    write_report(summarize(good), review, output_path)
    return len(good), len(review)


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="売上CSVを月別・カテゴリ別に集計したExcelレポートに変換します。"
    )
    parser.add_argument("input", help="売上CSVのパス")
    parser.add_argument(
        "-o", "--output", default="report.xlsx", help="出力するExcelのパス（既定: report.xlsx）"
    )
    args = parser.parse_args(argv)

    try:
        ok, ng = build_report(args.input, args.output)
    except (OSError, ValueError, pd.errors.ParserError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 1
    print(f"集計 {ok} 件、要確認 {ng} 件 → {Path(args.output)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
