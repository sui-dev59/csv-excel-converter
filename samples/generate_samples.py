"""固定の架空商品1,000件を入力サンプルとして生成する。"""

import csv
from pathlib import Path


def main() -> None:
    path = Path(__file__).with_name("input.csv")
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream, lineterminator="\n")
        writer.writerow(["商品番号", "商品", "価格", "登録日"])
        for number in range(1, 901):
            writer.writerow(
                [
                    f"{number:05d}",
                    f" 商品サンプル {number:03d} ",
                    ("1,200円", "¥500", "￥2,500", "0")[(number - 1) % 4],
                    ("2025/1/5", "2025年2月8日", "2025-03-12")[(number - 1) % 3],
                ]
            )
        for number in range(1, 61):
            writer.writerow(
                [f"{number:05d}", f"重複サンプル {number:03d}", "700", "2025-04-01"]
            )
        for number in range(901, 911):
            writer.writerow([f"{number:05d}", "", "700", "2025-04-01"])
            writer.writerow([f"{number + 10:05d}", "不正な価格", "1,20", "2025-04-01"])
            writer.writerow([f"{number + 20:05d}", "不正な日付", "700", "2025-02-30"])
            writer.writerow([f"{number + 30:05d}", "=1+1", "700", "2025-04-01"])


if __name__ == "__main__":
    main()
