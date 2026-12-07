"""公開用のダミー受注データを生成する(実在の会社・個人情報は一切含まない)"""
import csv
import random
from pathlib import Path

random.seed(1)
products = [
    ("A-001", "段ボール箱 M"), ("A-002", "段ボール箱 L"), ("B-101", "緩衝材ロール"),
    ("B-102", "OPPテープ"), ("C-201", "ラベルシール"), ("C-202", "ストレッチフィルム"),
]
carriers = ["サンプル運輸", "テスト便", "ダミー急送"]
customers = [("サンプル商事", "100-0001", "東京都千代田区サンプル1-1"),
             ("テスト物産", "530-0001", "大阪府大阪市北区テスト2-2"),
             ("ダミー工業", "460-0001", "愛知県名古屋市中区ダミー3-3"),
             ("例示商店", "812-0011", "福岡県福岡市博多区例示4-4")]

rows = []
for n in range(1, 13):
    cust = random.choice(customers)
    date = random.choice(["2026-12-08", "2026-12-09"])
    carrier = random.choice(carriers)
    for p in random.sample(products, random.randint(1, 3)):
        rows.append([f"SO{n:05d}", date, cust[0], cust[1], cust[2], p[0], p[1],
                     random.randint(1, 20), carrier, ""])
# わざとエラー行を混ぜる
rows.append(["SO00099", "2026-12-08", "エラー例", "12345", "東京都", "A-001", "段ボール箱 M", 5, "", ""])
rows.append(["SO00100", "2026-13-40", "エラー例", "100-0001", "東京都", "A-002", "段ボール箱 L", "abc", "", ""])

out = Path(__file__).parent / "sample" / "orders_sample.csv"
out.parent.mkdir(exist_ok=True)
with open(out, "w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["受注番号", "出荷日", "届け先名", "郵便番号", "住所", "商品コード", "商品名", "数量", "配送業者", "備考"])
    w.writerows(rows)
print(out)
