"""大容量データへの配慮の確認（性能の大幅な劣化を検知する回帰テスト）。

時間の上限は CI（GitHub Actions の Windows 環境）でも安定するよう、実測値（Linux で約0.5秒）より大きく取っている。
"""

import time

from helpers import HEADER, csv_bytes

from salesapp.analytics import compute_kpis, monthly_summary, product_ranking
from salesapp.pipeline import load_dataset

N = 50_000


def test_50k_rows_csv_is_processed_quickly():
    rows = [[f"2026-{(i % 12) + 1:02d}-{(i % 28) + 1:02d}", f"商品{i % 50}", (i % 9) + 1, (i % 50 + 1) * 100, f"O{i}"] for i in range(N)]
    data = csv_bytes(HEADER + ["注文ID"], rows)
    start = time.perf_counter()
    ds = load_dataset([("big.csv", data)])
    assert ds.ok
    kpis = compute_kpis(ds.details, ds.optional_fields)
    monthly_summary(ds.details)
    product_ranking(ds.details)
    elapsed = time.perf_counter() - start
    assert kpis.row_count == N
    assert kpis.total_sales == sum(r[2] * r[3] for r in rows)
    assert elapsed < 20, f"{N:,}行の処理に {elapsed:.1f} 秒かかりました"
