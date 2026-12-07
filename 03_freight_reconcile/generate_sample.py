"""公開用のダミー出荷実績・請求書を生成する(架空データ)"""
import csv
import random
from pathlib import Path

random.seed(3)
dests = ["サンプル商事", "テスト物産", "ダミー工業", "例示商店"]
base = Path(__file__).parent / "sample"
base.mkdir(exist_ok=True)

ships = []
for n in range(1, 21):
    qty = random.randint(1, 10)
    ships.append([f"T{n:05d}", random.choice(["2026-11-25", "2026-11-26", "2026-11-27"]),
                  random.choice(dests), qty, qty * random.choice([480, 520, 650])])

inv = []
for no, d, dest, qty, fare in ships:
    inv.append([no, qty, fare])
# 意図的な差異を混ぜる
inv[2][2] += 300            # 運賃差異
inv[5][1] += 2              # 個数差異
inv.append(list(inv[8]))    # 重複請求
del inv[12]                 # 請求漏れ(T00013)
inv.append(["T99999", 3, 1800])  # 請求のみ

with open(base / "shipments_sample.csv", "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["伝票番号", "出荷日", "届け先名", "個数", "想定運賃"])
    w.writerows(ships)
with open(base / "invoice_sample.csv", "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["伝票番号", "個数", "請求運賃"])
    w.writerows(inv)
print("done")
