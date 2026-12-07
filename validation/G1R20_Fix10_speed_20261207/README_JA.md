# G1R20 Fix10 速度・精度検証（2026-12-07）

- `baseline_fix9rc9d/`: 同マシンで実行した `G1R20_Fix9rc9d` 対照 4 ケース（D07A, P02A, D05A, P04A）
- `candidate_fix10/`: 同マシンで実行した `G1R20_Fix10` 全 7 ケース（D07A, P02A, D05A, P04A, P10A, P05A, P02A_THIN）
- 各ケースフォルダに `result.json`、`audit_summary.json`（`audit_case.py` による独立 Python 物理監査）、`witness_lower.bin`、`witness_upper.bin` を保存しています。
- 集計表は `RESULTS.csv`、詳細説明は `versions/G1R20_Fix10/README_JA.md` を参照してください。
