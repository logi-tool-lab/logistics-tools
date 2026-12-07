"""在庫表 → 発注点チェック・発注推奨リスト(Excel)

使い方:
    py reorder_checker.py 在庫表.csv [-o 出力.xlsx]

在庫表CSVの必須列:
    商品コード, 商品名, 現在庫, 引当済, 入荷予定, 日平均出荷数, リードタイム日数
任意列:
    安全在庫日数(未指定は3日), ロット(発注単位。未指定は1), 仕入先

計算:
    有効在庫   = 現在庫 - 引当済 + 入荷予定
    発注点     = 日平均出荷数 × (リードタイム日数 + 安全在庫日数)
    在庫日数   = 有効在庫 ÷ 日平均出荷数
    発注推奨数 = 発注点を超えるまで不足分(発注点 + リードタイム分の需要 - 有効在庫)をロット単位に切上げ
    有効在庫 <= 発注点 の商品を「要発注」とする
"""
from __future__ import annotations

import argparse
import csv
import math
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

REQUIRED = ["商品コード", "商品名", "現在庫", "引当済", "入荷予定", "日平均出荷数", "リードタイム日数"]
DEFAULT_SAFETY_DAYS = 3
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
RED = PatternFill("solid", fgColor="F8CBAD")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
ERROR_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def read_csv(path: Path) -> list[dict]:
    for enc in ("utf-8-sig", "cp932"):
        try:
            with open(path, newline="", encoding=enc) as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError:
            continue
    raise ValueError("文字コードを判別できません(UTF-8 または Shift_JIS のCSVを使用してください)")


def num(r: dict, key: str, default: float | None = None) -> float:
    v = (r.get(key) or "").strip().replace(",", "")
    if v == "":
        if default is None:
            raise ValueError(f"{key}が空")
        return default
    try:
        x = float(v)
    except ValueError:
        raise ValueError(f"{key}が数値でない")
    if x < 0:
        raise ValueError(f"{key}がマイナス")
    return x


def analyze(rows: list[dict]):
    results, errors = [], []
    for i, r in enumerate(rows, start=2):
        r = {k: (v or "").strip() for k, v in r.items() if k}
        try:
            if not r.get("商品コード"):
                raise ValueError("商品コードが空")
            stock, alloc, inbound = num(r, "現在庫"), num(r, "引当済"), num(r, "入荷予定")
            daily, lead = num(r, "日平均出荷数"), num(r, "リードタイム日数")
            safety = num(r, "安全在庫日数", DEFAULT_SAFETY_DAYS)
            lot = max(int(num(r, "ロット", 1)), 1)
        except ValueError as e:
            errors.append((i, r, str(e)))
            continue

        effective = stock - alloc + inbound
        reorder_point = daily * (lead + safety)
        days_left = effective / daily if daily > 0 else None
        need = effective <= reorder_point and daily > 0
        qty = 0
        if need:
            shortage = reorder_point + daily * lead - effective
            qty = math.ceil(max(shortage, 0) / lot) * lot
        if not need:
            status = "OK"
        elif days_left is not None and days_left < lead:
            status = "緊急"  # リードタイム内に欠品する見込み
        else:
            status = "要発注"
        results.append({
            "商品コード": r["商品コード"], "商品名": r.get("商品名", ""),
            "仕入先": r.get("仕入先", ""), "現在庫": stock, "引当済": alloc, "入荷予定": inbound,
            "有効在庫": effective, "日平均出荷数": daily, "リードタイム日数": lead,
            "発注点": round(reorder_point, 1),
            "在庫日数": None if days_left is None else round(days_left, 1),
            "判定": status, "発注推奨数": qty, "ロット": lot,
        })
    order = {"緊急": 0, "要発注": 1, "OK": 2}
    results.sort(key=lambda x: (order[x["判定"]], x["在庫日数"] if x["在庫日数"] is not None else 1e9))
    return results, errors


def header(ws, row, labels):
    for c, h in enumerate(labels, start=1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")


def autowidth(ws):
    for col in ws.columns:
        w = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w * 1.6 + 2, 40)


def build(results, errors) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "発注推奨リスト"
    need = [x for x in results if x["判定"] != "OK"]
    cols = ["判定", "商品コード", "商品名", "仕入先", "有効在庫", "発注点", "在庫日数", "リードタイム日数", "ロット", "発注推奨数"]
    ws["A1"] = f"発注推奨リスト  作成日: {datetime.now():%Y-%m-%d}  要対応: {len(need)}件(うち緊急 {sum(x['判定']=='緊急' for x in need)}件)"
    ws["A1"].font = Font(bold=True, size=13)
    header(ws, 3, cols)
    for i, x in enumerate(need, start=4):
        for c, k in enumerate(cols, start=1):
            cell = ws.cell(row=i, column=c, value=x[k])
            cell.border = BORDER
            cell.fill = RED if x["判定"] == "緊急" else YELLOW
    autowidth(ws)

    ws = wb.create_sheet("全商品チェック")
    cols_all = ["判定", "商品コード", "商品名", "仕入先", "現在庫", "引当済", "入荷予定", "有効在庫",
                "日平均出荷数", "リードタイム日数", "発注点", "在庫日数", "ロット", "発注推奨数"]
    header(ws, 1, cols_all)
    for i, x in enumerate(results, start=2):
        for c, k in enumerate(cols_all, start=1):
            cell = ws.cell(row=i, column=c, value=x[k])
            cell.border = BORDER
            if x["判定"] == "緊急":
                cell.fill = RED
            elif x["判定"] == "要発注":
                cell.fill = YELLOW
    ws.freeze_panes = "A2"
    autowidth(ws)

    ws = wb.create_sheet("計算ルール")
    rules = [
        "有効在庫 = 現在庫 - 引当済 + 入荷予定",
        "発注点 = 日平均出荷数 × (リードタイム日数 + 安全在庫日数)",
        f"安全在庫日数は列で指定。未指定は {DEFAULT_SAFETY_DAYS} 日",
        "在庫日数 = 有効在庫 ÷ 日平均出荷数",
        "判定: 有効在庫 > 発注点 → OK / 以下 → 要発注 / 在庫日数 < リードタイム → 緊急",
        "発注推奨数 = (発注点 + リードタイム中の需要 - 有効在庫) をロット単位に切上げ",
    ]
    for i, t in enumerate(rules, start=1):
        ws.cell(row=i, column=1, value=t)
    ws.column_dimensions["A"].width = 90

    if errors:
        ws = wb.create_sheet("エラー")
        header(ws, 1, ["CSV行番号", "エラー内容"] + REQUIRED)
        for i, (ln, r, msg) in enumerate(errors, start=2):
            for c, v in enumerate([ln, msg] + [r.get(k, "") for k in REQUIRED], start=1):
                cell = ws.cell(row=i, column=c, value=v)
                cell.fill = ERROR_FILL
                cell.border = BORDER
        autowidth(ws)
    return wb


def main() -> int:
    ap = argparse.ArgumentParser(description="在庫表から発注推奨リストを作成")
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

    results, errors = analyze(rows)
    out = args.output or args.csv.with_name(f"発注推奨リスト_{datetime.now():%Y%m%d_%H%M}.xlsx")
    build(results, errors).save(out)
    urgent = sum(x["判定"] == "緊急" for x in results)
    need = sum(x["判定"] == "要発注" for x in results)
    print(f"全{len(results)}品目: 緊急 {urgent} / 要発注 {need} / エラー {len(errors)} → {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
