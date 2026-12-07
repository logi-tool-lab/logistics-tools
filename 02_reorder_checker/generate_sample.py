"""公開用のダミー在庫表を生成する(架空データ)"""
import csv
import random
from pathlib import Path

random.seed(7)
names = ["段ボール箱 S", "段ボール箱 M", "段ボール箱 L", "緩衝材ロール", "OPPテープ", "ラベルシール",
         "ストレッチフィルム", "梱包紐", "ポリ袋 小", "ポリ袋 大", "パレット用シート", "養生テープ"]
suppliers = ["サンプル資材", "テスト梱包", "ダミー包装"]

rows = []
for i, nm in enumerate(names, start=1):
    daily = random.choice([5, 10, 20, 40, 80])
    lead = random.choice([2, 3, 5, 7])
    stock = int(daily * random.uniform(1, 25))
    rows.append([f"P{i:03d}", nm, stock, int(stock * random.uniform(0, 0.3)),
                 random.choice([0, 0, daily * 5]), daily, lead,
                 random.choice(["", 3, 5]), random.choice([1, 10, 50]), random.choice(suppliers)])
rows.append(["P900", "エラー例(数量が文字)", "abc", 0, 0, 10, 3, "", 1, "サンプル資材"])

out = Path(__file__).parent / "sample" / "inventory_sample.csv"
out.parent.mkdir(exist_ok=True)
with open(out, "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["商品コード", "商品名", "現在庫", "引当済", "入荷予定", "日平均出荷数", "リードタイム日数", "安全在庫日数", "ロット", "仕入先"])
    w.writerows(rows)
print(out)
