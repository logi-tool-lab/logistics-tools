"""運賃請求書 × 出荷実績 突合チェック(Excel出力)

使い方:
    py freight_reconcile.py 出荷実績.csv 請求書.csv [-o 出力.xlsx] [--tolerance 0]

出荷実績CSVの必須列: 伝票番号, 出荷日, 届け先名, 個数, 想定運賃
請求書CSVの必須列  : 伝票番号, 個数, 請求運賃
(請求書に 出荷日 / 届け先名 があれば参考として表示)

判定:
    一致      : 伝票番号・個数・運賃がすべて一致(運賃は許容差以内)
    運賃差異  : 請求運賃と想定運賃が許容差を超えて異なる
    個数差異  : 個数が異なる
    請求のみ  : 請求書にあるが出荷実績にない(身に覚えのない請求)
    請求漏れ  : 出荷実績にあるが請求書にない(未請求。翌月請求の確認用)
    重複請求  : 同じ伝票番号が請求書に複数回ある
"""
from __future__ import annotations

import argparse
import csv
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SHIP_REQ = ["伝票番号", "出荷日", "届け先名", "個数", "想定運賃"]
INV_REQ = ["伝票番号", "個数", "請求運賃"]
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILLS = {
    "一致": None,
    "運賃差異": PatternFill("solid", fgColor="F8CBAD"),
    "個数差異": PatternFill("solid", fgColor="FFE699"),
    "請求のみ": PatternFill("solid", fgColor="F4B084"),
    "請求漏れ": PatternFill("solid", fgColor="BDD7EE"),
    "重複請求": PatternFill("solid", fgColor="FF9999"),
}


def read_csv(path: Path) -> list[dict]:
    for enc in ("utf-8-sig", "cp932"):
        try:
            with open(path, newline="", encoding=enc) as f:
                rows = list(csv.DictReader(f))
            return [{k.strip(): (v or "").strip() for k, v in r.items() if k} for r in rows]
        except UnicodeDecodeError:
            continue
    raise ValueError(f"{path.name}: 文字コードを判別できません(UTF-8 または Shift_JIS)")


def to_num(s: str) -> float | None:
    try:
        return float(s.replace(",", "").replace("¥", "").replace("円", ""))
    except ValueError:
        return None


def check_columns(rows: list[dict], required: list[str], label: str):
    if not rows:
        raise ValueError(f"{label}: データがありません")
    missing = [c for c in required if c not in rows[0]]
    if missing:
        raise ValueError(f"{label}: 必須列がありません: {', '.join(missing)}")


def reconcile(ships: list[dict], invs: list[dict], tol: float):
    bad_rows = []  # 数値変換できない行
    ship_map: dict[str, dict] = {}
    for i, r in enumerate(ships, start=2):
        qty, fare = to_num(r["個数"]), to_num(r["想定運賃"])
        if not r["伝票番号"] or qty is None or fare is None:
            bad_rows.append(("出荷実績", i, r["伝票番号"], "必須項目が空、または数値でない"))
            continue
        if r["伝票番号"] in ship_map:
            bad_rows.append(("出荷実績", i, r["伝票番号"], "伝票番号が重複(後の行を無視)"))
            continue
        ship_map[r["伝票番号"]] = {**r, "_qty": qty, "_fare": fare}

    inv_map: dict[str, list[dict]] = defaultdict(list)
    for i, r in enumerate(invs, start=2):
        qty, fare = to_num(r["個数"]), to_num(r["請求運賃"])
        if not r["伝票番号"] or qty is None or fare is None:
            bad_rows.append(("請求書", i, r["伝票番号"], "必須項目が空、または数値でない"))
            continue
        inv_map[r["伝票番号"]].append({**r, "_qty": qty, "_fare": fare, "_line": i})

    out = []
    for no in sorted(set(ship_map) | set(inv_map)):
        s, lst = ship_map.get(no), inv_map.get(no, [])
        base = {"伝票番号": no, "出荷日": "", "届け先名": "", "実績個数": None, "請求個数": None,
                "想定運賃": None, "請求運賃": None, "運賃差額": None, "判定": "", "備考": ""}
        if s:
            base.update(出荷日=s["出荷日"], 届け先名=s["届け先名"], 実績個数=s["_qty"], 想定運賃=s["_fare"])
        if not lst:
            out.append({**base, "判定": "請求漏れ", "備考": "請求書に該当なし(翌月請求の確認)"})
            continue
        if len(lst) > 1:
            total = sum(x["_fare"] for x in lst)
            out.append({**base, "請求個数": lst[0]["_qty"], "請求運賃": total,
                        "運賃差額": None if not s else total - s["_fare"],
                        "判定": "重複請求", "備考": f"請求書に{len(lst)}回記載(請求書の行: {', '.join(str(x['_line']) for x in lst)})"})
            continue
        inv = lst[0]
        base.update(請求個数=inv["_qty"], 請求運賃=inv["_fare"])
        if not s:
            out.append({**base, "判定": "請求のみ", "備考": "出荷実績にない伝票"})
            continue
        diff = inv["_fare"] - s["_fare"]
        base["運賃差額"] = diff
        notes = []
        status = "一致"
        if inv["_qty"] != s["_qty"]:
            status = "個数差異"
            notes.append(f"個数 実績{s['_qty']:g} / 請求{inv['_qty']:g}")
        if abs(diff) > tol:
            status = "運賃差異" if status == "一致" else status + "+運賃差異"
            notes.append(f"運賃差 {diff:+,.0f}円")
        out.append({**base, "判定": status, "備考": " / ".join(notes)})
    return out, bad_rows


def style_header(ws, row, labels):
    for c, h in enumerate(labels, start=1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")


def autowidth(ws):
    for col in ws.columns:
        w = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w * 1.6 + 2, 50)


def build(results, bad_rows) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "サマリー"
    counts: dict[str, int] = defaultdict(int)
    amounts: dict[str, float] = defaultdict(float)
    for r in results:
        key = r["判定"].split("+")[0]
        counts[key] += 1
        if r["運賃差額"]:
            amounts[key] += r["運賃差額"]
    ws["A1"] = f"運賃突合サマリー  作成日: {datetime.now():%Y-%m-%d}"
    ws["A1"].font = Font(bold=True, size=13)
    style_header(ws, 3, ["判定", "件数", "請求-想定の差額合計(円)"])
    for i, k in enumerate(["一致", "運賃差異", "個数差異", "請求のみ", "請求漏れ", "重複請求"], start=4):
        ws.cell(row=i, column=1, value=k).border = BORDER
        ws.cell(row=i, column=2, value=counts.get(k, 0)).border = BORDER
        ws.cell(row=i, column=3, value=amounts.get(k, 0)).border = BORDER
        if FILLS[k]:
            ws.cell(row=i, column=1).fill = FILLS[k]
    ws["A11"] = "※差額が+なら過大請求の可能性、-なら過少請求です。「請求のみ」「重複請求」は金額全体の確認が必要です。"
    autowidth(ws)

    ws = wb.create_sheet("突合結果")
    cols = ["判定", "伝票番号", "出荷日", "届け先名", "実績個数", "請求個数", "想定運賃", "請求運賃", "運賃差額", "備考"]
    style_header(ws, 1, cols)
    # 要確認を上、一致を下に
    ordered = sorted(results, key=lambda r: (r["判定"] == "一致", r["判定"], r["伝票番号"]))
    for i, r in enumerate(ordered, start=2):
        fill = FILLS.get(r["判定"].split("+")[0])
        for c, k in enumerate(cols, start=1):
            cell = ws.cell(row=i, column=c, value=r[k])
            cell.border = BORDER
            if fill:
                cell.fill = fill
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autowidth(ws)

    if bad_rows:
        ws = wb.create_sheet("入力エラー")
        style_header(ws, 1, ["ファイル", "行番号", "伝票番号", "内容"])
        for i, row in enumerate(bad_rows, start=2):
            for c, v in enumerate(row, start=1):
                ws.cell(row=i, column=c, value=v).border = BORDER
        autowidth(ws)
    return wb


def main() -> int:
    ap = argparse.ArgumentParser(description="運賃請求書と出荷実績を突合")
    ap.add_argument("shipments", type=Path, help="出荷実績CSV")
    ap.add_argument("invoice", type=Path, help="請求書CSV")
    ap.add_argument("-o", "--output", type=Path, default=None)
    ap.add_argument("--tolerance", type=float, default=0, help="運賃差異とみなさない許容差(円)。既定0")
    args = ap.parse_args()

    try:
        ships, invs = read_csv(args.shipments), read_csv(args.invoice)
        check_columns(ships, SHIP_REQ, "出荷実績")
        check_columns(invs, INV_REQ, "請求書")
    except ValueError as e:
        print(e, file=sys.stderr)
        return 1

    results, bad = reconcile(ships, invs, args.tolerance)
    out = args.output or args.invoice.with_name(f"運賃突合結果_{datetime.now():%Y%m%d_%H%M}.xlsx")
    build(results, bad).save(out)
    summary = defaultdict(int)
    for r in results:
        summary[r["判定"]] += 1
    print(" / ".join(f"{k} {v}" for k, v in sorted(summary.items())) + f" / 入力エラー {len(bad)} → {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
