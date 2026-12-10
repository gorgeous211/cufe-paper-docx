"""数据清洗与核心样本筛选脚本。

严格执行只读读取 data/raw/混合债券型二级基金.xlsx，按 5 步漏斗筛选 206 只核心样本，
输出 data/processed/funds_206.csv 及描述性统计表。
"""

from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

SEED = 42
np.random.seed(SEED)

RAW_PATH = Path("data/raw/混合债券型二级基金.xlsx")
OUT_DATA_PATH = Path("data/processed/funds_206.csv")
OUT_TABLES_DIR = Path("outputs/tables")
OUT_METRICS_PATH = Path("outputs/metrics.json")


def clean_and_filter() -> dict:
    raw = pd.read_excel(RAW_PATH, sheet_name="混合债券型二级基金")
    df = raw[
        raw["证券代码"].notna()
        & ~raw["证券代码"].astype(str).str.contains("数据来源", na=False)
    ].copy()

    df.columns = [
        "code",
        "name",
        "setup_date",
        "aum",
        "mgmt_fee",
        "cust_fee",
        "turn_2025",
        "turn_2024",
        "turn_2023",
        "stock_pct",
        "cb_pct",
        "ret_23_25",
        "mdd_23_25",
        "alpha_23_25",
        "downside_23_25",
        "sharpe_23_25",
        "calmar_23_25",
        "ret_26",
        "mdd_26",
        "sharpe_26",
    ]
    df = df.replace("--", np.nan)
    df["setup_date"] = pd.to_datetime(df["setup_date"], errors="coerce")
    for col in df.columns[3:]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    n_raw = int(len(df))

    step1 = df[df["setup_date"] <= "2022-12-31"].copy()
    n_setup = int(len(step1))

    step2 = step1[step1["aum"] >= 5e8].copy()
    n_aum = int(len(step2))

    step3 = step2.dropna(subset=["turn_2023", "turn_2024", "turn_2025"]).copy()
    n_turn = int(len(step3))

    step4 = step3.dropna(subset=["mgmt_fee"]).copy()
    n_final = int(len(step4))

    # 衍生分析变量
    step4["aum_yi"] = step4["aum"] / 1e8
    step4["total_fee"] = step4["mgmt_fee"] + step4["cust_fee"]
    step4["avg_turn"] = step4[["turn_2023", "turn_2024", "turn_2025"]].mean(axis=1)
    step4["mdd_23_25_abs"] = step4["mdd_23_25"].abs()
    step4["mdd_26_abs"] = step4["mdd_26"].abs()
    step4["stock_pct_clean"] = step4["stock_pct"].fillna(0.0)
    step4["cb_pct_clean"] = step4["cb_pct"].fillna(0.0)
    step4["eq_sum"] = step4["stock_pct_clean"] + step4["cb_pct_clean"]
    step4["eq_delta_adj"] = step4["stock_pct_clean"] + 0.5 * step4["cb_pct_clean"]
    step4["setup_date_str"] = step4["setup_date"].dt.strftime("%Y-%m-%d")

    step4 = step4.sort_values("code").reset_index(drop=True)

    OUT_DATA_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_TABLES_DIR.mkdir(parents=True, exist_ok=True)
    step4.to_csv(OUT_DATA_PATH, index=False, encoding="utf-8-sig")

    funnel_df = pd.DataFrame(
        [
            {"筛选步骤": "1. Choice 导出的全部混合债券型二级基金", "保留数量": n_raw, "剔除数量": 0},
            {"筛选步骤": "2. 成立日不晚于 2022-12-31（成立满 3 年）", "保留数量": n_setup, "剔除数量": n_raw - n_setup},
            {"筛选步骤": "3. 2025年末合并规模 >= 5亿元", "保留数量": n_aum, "剔除数量": n_setup - n_aum},
            {"筛选步骤": "4. 2023—2025年连续三年换手率完整", "保留数量": n_turn, "剔除数量": n_aum - n_turn},
            {"筛选步骤": "5. 管理费率等核心费率字段完整（最终样本）", "保留数量": n_final, "剔除数量": n_turn - n_final},
        ]
    )
    funnel_df.to_csv(OUT_TABLES_DIR / "table1_sample_funnel.csv", index=False, encoding="utf-8-sig")

    desc_cols = [
        ("aum_yi", "基金合并规模（亿元）"),
        ("total_fee", "综合运作费率（%）"),
        ("avg_turn", "年均持仓换手率（%）"),
        ("stock_pct_clean", "股票市值占比（%）"),
        ("cb_pct_clean", "可转债市值占比（%）"),
        ("eq_sum", "股票与可转债合计仓位（%）"),
        ("ret_23_25", "2023—2025年年化收益率（%）"),
        ("alpha_23_25", "2023—2025年年化Alpha（%）"),
        ("mdd_23_25_abs", "2023—2025年最大回撤（%）"),
        ("downside_23_25", "2023—2025年周下行风险（%）"),
        ("sharpe_23_25", "2023—2025年夏普比率"),
        ("calmar_23_25", "2023—2025年卡玛比率"),
        ("ret_26", "2026年1—11月年化收益率（%）"),
        ("mdd_26_abs", "2026年1—11月最大回撤（%）"),
        ("sharpe_26", "2026年1—11月夏普比率"),
    ]
    desc_rows = []
    for col, label in desc_cols:
        s = step4[col]
        desc_rows.append(
            {
                "指标名称": label,
                "均值": round(float(s.mean()), 4),
                "标准差": round(float(s.std(ddof=1)), 4),
                "最小值": round(float(s.min()), 4),
                "中位数": round(float(s.median()), 4),
                "最大值": round(float(s.max()), 4),
            }
        )
    pd.DataFrame(desc_rows).to_csv(
        OUT_TABLES_DIR / "table2_descriptive_stats.csv",
        index=False,
        encoding="utf-8-sig",
    )

    metrics = {
        "seed": SEED,
        "sample_funnel": {
            "raw_total": n_raw,
            "after_setup_3yr": n_setup,
            "after_aum_5yi": n_aum,
            "after_turnover_complete": n_turn,
            "final_n": n_final,
        },
        "data_diagnostics": {
            "neg_ret_23_25_count": int((step4["ret_23_25"] < 0).sum()),
            "neg_alpha_23_25_count": int((step4["alpha_23_25"] < 0).sum()),
            "missing_stock_raw_in_206": int(step4["stock_pct"].isna().sum()),
            "missing_cb_raw_in_206": int(step4["cb_pct"].isna().sum()),
            "corr_mdd_downside_23_25": round(
                float(step4["mdd_23_25_abs"].corr(step4["downside_23_25"])), 4
            ),
            "ret_23_25_mean": round(float(step4["ret_23_25"].mean()), 4),
            "ret_23_25_median": round(float(step4["ret_23_25"].median()), 4),
            "mdd_23_25_mean": round(float(step4["mdd_23_25_abs"].mean()), 4),
            "ret_26_mean": round(float(step4["ret_26"].mean()), 4),
            "ret_26_median": round(float(step4["ret_26"].median()), 4),
            "mdd_26_mean": round(float(step4["mdd_26_abs"].mean()), 4),
            "mdd_26_max": round(float(step4["mdd_26_abs"].max()), 4),
        },
    }
    OUT_METRICS_PATH.write_text(
        json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(f"Cleaned {n_final} funds saved to {OUT_DATA_PATH}")
    return metrics


if __name__ == "__main__":
    clean_and_filter()
