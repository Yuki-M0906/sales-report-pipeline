# -*- coding: utf-8 -*-
"""仕入先ごとの変換部品 (suppliers/process_*.py) から使う小さな道具。

変換部品の役目は 1 つだけ:
    load_file(path) で 1 つのファイルを読み、「標準形式」の表 (DataFrame) にして返す。

標準形式の列:
    必須 … 得意先名称、商品名称、販売本数
    任意 … 容量、入数、住所、業態、計上月   (無い列は空として扱われる)
元ファイル名・卸名・計上月 (ファイル名の先頭 6 桁) は、呼び出し側が自動で付ける。
"""

import re

import pandas as pd

REQUIRED_COLUMNS = ["得意先名称", "商品名称", "販売本数"]
OPTIONAL_COLUMNS = ["容量", "入数", "住所", "業態", "計上月"]


def read_sheet(path, sheet=0, header_row=1):
    """シートを表として読む。

    sheet      : シート名、または 0 始まりの番号
    header_row : 見出しがある行 (Excel の行番号、1 始まり)。None なら見出し無しで全行を読む。
    値の型は変えない (空のセルは NaN)。見出しは、前後の空白を取り除き、セル内の改行や連続する空白を
    空白 1 つにする ("バラ\\n(本)" という見出しは "バラ (本)" になる)。
    """
    header = None if header_row is None else header_row - 1
    df = pd.read_excel(path, sheet_name=sheet, header=header, dtype=object, keep_default_na=False, na_values=[""])
    if header is not None:
        df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]
    return df


def cell(path, sheet, address):
    """セル 1 つの値を読む (表の外に書かれた対象月などを取り出すとき)。例: cell(path, "実績", "B2")

    sheet はシート名、または 0 始まりの番号。数式のセルは、保存されている計算結果を返す。
    """
    import openpyxl
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        worksheet = book.worksheets[sheet] if isinstance(sheet, int) else book[sheet]
        return worksheet[address].value
    finally:
        book.close()


def to_number(value, blank=0):
    """セルの値を数値にする (部品の中で計算するとき。例: ケース数 × 入数 + バラ本数)。

    "1,200" や全角の数字も読む。空のセルは blank (既定は 0) を返す。
    数値として読めない文字が入っていたら、黙って 0 にせずエラーにする。
    計算に使わない列は、数値にせずそのまま返せばよい (あとの工程が数値にそろえる)。
    """
    from .steps import as_number, is_blank
    if is_blank(value):
        return blank
    number = as_number(value)
    if number is None:
        raise ValueError(f"数値として読めない値があります: {str(value).strip()!r}")
    return number


def select(df, mapping):
    """元の表から必要な列だけを取り出し、標準形式の列名に付け替える。

    mapping: {標準形式の列名: 元の表の見出し}
    元の表に見出しが無ければ、どの見出しが無いかを示してエラーにする
    (仕入先が様式を変えたことに、黙って空の列を作らずに気づけるようにするため)。
    """
    missing = [source for source in mapping.values() if source not in df.columns]
    if missing:
        raise ValueError("ファイルに次の見出しがありません: " + "、".join(str(m) for m in missing)
                         + " / 実際の見出し: " + "、".join(repr(str(c)) for c in df.columns)
                         + " (様式が変わっていないか、見出しの行の指定が合っているか確認してください)")
    out = df[list(mapping.values())].copy()
    out.columns = list(mapping.keys())
    return out


def drop_rows_containing(df, column, words):
    """指定した列に words のいずれかを含む行 (合計行・小計行など) を取り除く。"""
    text = df[column].map(lambda v: "" if pd.isna(v) else str(v))
    return df[~text.map(lambda t: any(word in t for word in words))].reset_index(drop=True)
