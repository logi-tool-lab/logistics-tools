"""受注CSV → 出荷指示書(Excel) 自動作成ツール

使い方:
    py make_shipping_instructions.py 受注.csv [-o 出力.xlsx]

受注CSVの必須列: 受注番号, 出荷日, 届け先名, 郵便番号, 住所, 商品コード, 商品名, 数量
任意列: 配送業者, 備考

処理内容:
  - 入力チェック(必須列・数量・日付・郵便番号)。エラー行は「エラー」シートに分離
  - 受注番号ごとに明細をまとめ、出荷日・配送業者別のシートに出荷指示書を作成
  - 商品別の合計数量(ピッキング集計)シートを作成
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

REQUIRED = ["受注番号", "出荷日", "届け先名", "郵便番号", "住所", "商品コード", "商品名", "数量"]
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
ERROR_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ZIP_RE = re.compile(r"^\d{3}-?\d{4}$")


def read_csv(path: Path) -> list[dict]:
    # Excel保存のCSV(cp932)とUTF-8の両方に対応
    for enc in ("utf-8-sig", "cp932"):
        try:
            with open(path, newline="", encoding=enc) as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError:
            continue
    raise ValueError("文字コードを判別できません(UTF-8 または Shift_JIS のCSVを使用してください)")


def parse_date(s: str) -> str | None:
    s = s.strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y%m%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def validate(rows: list[dict]) -> tuple[list[dict], list[tuple[int, dict, str]]]:
    ok, errors = [], []
    for i, r in enumerate(rows, start=2):  # 2行目からデータ
        r = {k: (v or "").strip() for k, v in r.items() if k}
        problems = []
        for col in REQUIRED:
            if not r.get(col):
                problems.append(f"{col}が空")
        d = parse_date(r.get("出荷日", "")) if r.get("出荷日") else None
        if r.get("出荷日") and not d:
            problems.append("出荷日の形式が不正")
        if r.get("郵便番号") and not ZIP_RE.match(r["郵便番号"]):
            problems.append("郵便番号の形式が不正")
        try:
            qty = int(r.get("数量", ""))
            if qty <= 0:
                problems.append("数量が0以下")
        except ValueError:
            qty = 0
            if r.get("数量"):
                problems.append("数量が数値でない")
        if problems:
            errors.append((i, r, " / ".join(problems)))
        else:
            r["出荷日"], r["数量"] = d, qty
            r["配送業者"] = r.get("配送業者") or "未指定"
            ok.append(r)
    return ok, errors


def style_header(ws, row: int, ncols: int):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")


def autowidth(ws):
    for col in ws.columns:
        width = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        # 全角を考慮して少し広めに
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(width * 1.6 + 2, 50)


def build_workbook(ok: list[dict], errors: list[tuple[int, dict, str]]) -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)

    # 出荷日×配送業者ごとにシート
    groups: dict[tuple[str, str], dict[str, list[dict]]] = defaultdict(lambda: defaultdict(list))
    for r in ok:
        groups[(r["出荷日"], r["配送業者"])][r["受注番号"]].append(r)

    for (date, carrier), orders in sorted(groups.items()):
        name = f"{date[5:]}_{carrier}"[:31]
        ws = wb.create_sheet(name)
        ws["A1"] = f"出荷指示書  出荷日: {date}  配送業者: {carrier}"
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"] = f"受注件数: {len(orders)}件  /  総数量: {sum(x['数量'] for v in orders.values() for x in v)}"
        row = 4
        for no, lines in sorted(orders.items()):
            head = lines[0]
            ws.cell(row=row, column=1, value=f"受注番号: {no}").font = Font(bold=True)
            ws.cell(row=row, column=3, value=f"届け先: {head['届け先名']}  〒{head['郵便番号']}  {head['住所']}")
            row += 1
            for c, h in enumerate(["商品コード", "商品名", "数量", "検品✓"], start=1):
                ws.cell(row=row, column=c, value=h)
            style_header(ws, row, 4)
            row += 1
            for ln in lines:
                for c, v in enumerate([ln["商品コード"], ln["商品名"], ln["数量"], ""], start=1):
                    cell = ws.cell(row=row, column=c, value=v)
                    cell.border = BORDER
                row += 1
            if head.get("備考"):
                ws.cell(row=row, column=1, value=f"備考: {head['備考']}")
                row += 1
            row += 1
        autowidth(ws)
        ws.page_setup.orientation = "portrait"
        ws.page_setup.fitToWidth = 1

    # ピッキング集計
    ws = wb.create_sheet("ピッキング集計")
    for c, h in enumerate(["出荷日", "商品コード", "商品名", "合計数量"], start=1):
        ws.cell(row=1, column=c, value=h)
    style_header(ws, 1, 4)
    totals: dict[tuple[str, str, str], int] = defaultdict(int)
    for r in ok:
        totals[(r["出荷日"], r["商品コード"], r["商品名"])] += r["数量"]
    for i, ((d, code, nm), q) in enumerate(sorted(totals.items()), start=2):
        for c, v in enumerate([d, code, nm, q], start=1):
            ws.cell(row=i, column=c, value=v).border = BORDER
    autowidth(ws)

    # エラー
    if errors:
        ws = wb.create_sheet("エラー")
        for c, h in enumerate(["CSV行番号", "エラー内容"] + REQUIRED, start=1):
            ws.cell(row=1, column=c, value=h)
        style_header(ws, 1, 2 + len(REQUIRED))
        for i, (ln, r, msg) in enumerate(errors, start=2):
            vals = [ln, msg] + [r.get(k, "") for k in REQUIRED]
            for c, v in enumerate(vals, start=1):
                cell = ws.cell(row=i, column=c, value=v)
                cell.fill = ERROR_FILL
                cell.border = BORDER
        autowidth(ws)
    return wb


def main() -> int:
    ap = argparse.ArgumentParser(description="受注CSVから出荷指示書(Excel)を作成")
    ap.add_argument("csv", type=Path)
    ap.add_argument("-o", "--output", type=Path, default=None)
    args = ap.parse_args()

    rows = read_csv(args.csv)
    if not rows:
        print("データがありません", file=sys.stderr)
        return 1
    missing = [c for c in REQUIRED if c not in rows[0]]
    if missing:
        print(f"必須列がありません: {', '.join(missing)}", file=sys.stderr)
        return 1

    ok, errors = validate(rows)
    out = args.output or args.csv.with_name(f"出荷指示書_{datetime.now():%Y%m%d_%H%M}.xlsx")
    build_workbook(ok, errors).save(out)
    print(f"正常 {len(ok)}行 / エラー {len(errors)}行 → {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
