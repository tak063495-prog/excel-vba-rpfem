# G1R20 Fix10（高速化候補）

`G1R20 Fix9 rc9d` をベースにした **VBA 純実装の高速化版** です。統合 DLL（`rpfem_native_x64.dll`、SHA256 `66da1a21be43cd2b3a3bfbaa9d13aad5fb1fd1960e1bf2507cc4e1cfa9ebe70b`）は変更せず、物理式・構成則・Davis 方針・q8 原物理監査・許容差・根幅条件をすべて維持しています。

## 2%標準設定の高速化（2026年12月13日）

[配布フォルダー](delivery) の xlsm と DLL を同じフォルダーに置き、64 bit Excel で設定シートの「2%標準の設定」またはマクロ `RPX_Speed2pctPreset` を実行します。ブックを開いた直後の通常設定では直接解法が無効です。

P06NのDavis等価モデルで、区間を拡大した後にも試行点を予測し、荷重固定の応力補正と上界の双対問題を使う順序を見直しました。GAP目標2%、根の許容幅、q8の物理監査は従来どおりです。[P06Nの単独実測と20分目標の検証](../../validation/G1R20_Fix10_p06n_20min_20261213/README_JA.md) を参照してください。

薄層の安全率探索では、同じメッシュの計算値から次に試す点を予測します。実際にその点で解き、符号を確認できた場合にだけ区間を更新します。メッシュ調整用の補助計算では、使用しない行列の構築も省きました。[PR #45でのP06Nの内訳と全26ケースの検証結果](../../validation/G1R20_Fix10_thin_grid_20261213/README_JA.md) を参照してください。

[前回版の検証](../../validation/G1R20_Fix10_speed_20261213/README_JA.md) では、上界の再試行、摩擦角0°の主・双対解の照合、予備ソルバーの行列構築を見直しました。

## 変更内容（変更 9 モジュール）

1. **上下界モデル組立の直接配列化（`RPX_Conic.bas`, `RPX_Upper.bas`, `RPX_Lower.bas`）**
   - `RPX_AssembleUpper` / `RPX_AssembleLower` の要素・辺ループで数万〜数十万回生成されていた `Scripting.Dictionary` / `Collection` の COM 呼出しを廃止し、CSR 形式のフラット配列へ直接書き込む `RPX_EqualDirect` / `RPX_Cone3Direct` / `RPX_CostAdd` を追加しました。
   - `RPX_Compile` もフラット配列から直接読み取る形とし、既存の `RPX_Equal` / `RPX_Cost` / `RPX_Cone3` インターフェースは剛体・テスト・外部呼出し向けにそのまま残しています。
   - 例：`P10A` の `assembly` 合計 **238.2 秒 → 2.72 秒（約 87.5 倍）**、`P05A` の `assembly` 合計 **434.5 秒 → 8.08 秒（約 53.8 倍）**。
2. **双対ガイド後のコンパイル済みモデル保持とドリフト防止（`RPX_Fs.bas`, `RPX_Upper.bas`）**
   - `FsValueCore` が `ORIGINAL_ACCURACY_DUAL_GUIDE` / `ORIGINAL_LOWER_DUAL_GUIDE` / `THIN_UPPER_BELOW_ROOT` を返した際に `RProgramKind = ""` でモデルを破棄していた処理を見直し、主変数（`xx` / `XSlack`）のみを消去してコンパイル済みモデル（`XC`/`XE`/`XQ`/`XOriginalCompiled`/因子構造）を保持しました。
   - これにより同一メッシュ上の Fs 二分探索で毎回フル再組立・再コンパイル・記号分解へ落ちるのを防ぎ、`RPX_RefreshUpper` / `RPX_RefreshLower` 経路を再利用します。
   - あわせて `RPX_RefreshUpper` の `.modelKind = 1` 係数を `RPX_P2Grad` から直接再計算して累積丸め誤差を防ぎ、`.modelKind = 2` の Bernstein 重み `bw` をループ外へ事前計算しました。
3. **精度監査の Excel COM 呼出し削減と重複エクスポート解消（`RPX_AccuracyNative.bas`）**
   - `RPX_AccuracyPrimalAudit` / `RPX_AccuracyDualAudit` / `ScaleSolverCones` / `Norm2` のホットループ内にあった `WorksheetFunction.Max`（Excel COM ラウンドトリップ）を VBA インライン比較へ置換し、Kahan 加算をループ内展開しました（非有限・NaN・オーバーフロー検査は維持）。
   - `RPX_AccuracyDirectBound` から `RPX_AccuracyRecoverDual` へ進む際に既にエクスポート済みの `original` 構造体を再利用するよう `AccuracyRecoverDualCore` を切り出しました。
4. **`RPX_ExactDouble` の 16 進テーブル化（`RPX_Guard.bas`）**
   - 256 要素の 16 進バイトテーブルを遅延初期化して `RPX_ExactModel()` の文字列連結負荷を削減しました（出力文字列は完全一致）。
5. **HSD 経路の既存 DLL 活用と診断既定値の見直し（`RPX_Solve.bas`, `RPX_HSDPrecision.bas`, `RPX_UI.bas`）**
   - `HBorder` の DD 残差ループを既存 DLL（`RPX_NativeVectors` op=18, 2, 19, 1）で実行するネイティブ経路を追加しました（DLL 不在時は既存 VBA ループへ自動復帰）。`P10A` の `border` 排他時間は **75.5 秒 → 10.4 秒**。
   - `HBuildHh` で 1 次元スカラー錐（`dimn = 1`）の未使用成分をスキップし、`HDPrepare` にゼロ値の高速経路を追加しました。
   - 診断専用であった `HBackward` について、`hTrace <= 0` のときに `HBuildMatrix`・作業配列クリアより前に即時 return するよう変更し、`HLinear` の冗長な VBA `HDValue` ループを `hTrace <= 0` かつ非キャプチャ時に省略しました（直後の `RPX_NativeVectors(5)` が C++ で同値を計算）。
   - `HSD_LINEAR_TRACE` の既定値（コード既定・設定行・プリセット）を `1` から `0` に変更しました（設定シートで `1` / `2` に戻せば従来通りの詳細トレースを取得可能）。

## 配布物（`delivery/`）

| ファイル | 内容 |
|---|---|
| `RPFEM_20261207_G1R20_Fix10.xlsm` | 配布ブック（VBA コンパイル・保存後開き直し再コンパイル PASS、64 標準モジュール + `ThisWorkbook`） |
| `rpfem_native_x64.dll` | 統合 DLL（Fix9 rc9d と同一、SHA256 `66da1a21be43cd2b3a3bfbaa9d13aad5fb1fd1960e1bf2507cc4e1cfa9ebe70b`） |
| `WORKBOOK_VALIDATION.json` | ビルド・コンパイル・開き直し検証記録 |

## 検証結果（`validation/G1R20_Fix10_speed_20261207/`）

すべて 64bit Excel（`RPX_Speed2pctPreset`、2% 標準プリセット）で実測し、全ケースで独立 Python 物理監査（`audit_case.py`）に合格しています。

### 1. 同マシン A/B 対照実測（Fix9 rc9d vs Fix10、同一 PC で交互実行）

| ケース | Fix9 rc9d（同マシン） | Fix10（同マシン） | 短縮率 / 倍率 | 下界 Fs（Fix9rc9d → Fix10） | 上界 Fs（Fix9rc9d → Fix10） | GAP | 独立監査 |
|---|---:|---:|---:|---|---|---:|---|
| D07A | 186.17 秒 | **60.11 秒** | **-67.7%（3.10倍）** | 1.264265 → 1.264386 | 1.280909 → 1.280582 | 1.308% → **1.273%** | PASS |
| P02A | 201.20 秒 | **62.92 秒** | **-68.7%（3.20倍）** | 1.30129466056824（全桁一致） | 1.32148969173431（全桁一致） | **1.540%** | PASS |
| D05A | 172.69 秒 | **66.94 秒** | **-61.2%（2.58倍）** | 1.30141904354095（全桁一致） | 1.320287213013 → 1.320287213016 | **1.439%** | PASS |
| P04A | 203.50 秒 | **53.42 秒** | **-73.7%（3.81倍）** | 2.24914094209671（全桁一致） | 2.28475052118301（全桁一致） | **1.571%** | PASS |
| **4 ケース合計** | **763.56 秒** | **243.39 秒** | **-68.1%（3.14倍）** | — | — | **4/4 PASS_TARGET** | **4/4 PASS** |

### 2. 残り 3 ケースの Fix10 実測（7 ケース全件 PASS_TARGET・独立監査 PASS）

※以下の 3 ケースは時間の都合上、同マシンでの Fix9 rc9d 対照再実行は未実施のため、参考値として `Fix9 rc9d` の Winmax2 記録（`versions/G1R20_Fix9rc9d/README_JA.md`）を区別して併記します。

| ケース | Fix10 実測 | 参考：Winmax2 Fix9 rc9d | 下界 Fs | 上界 Fs | GAP | 要素数（下界/上界） | 独立監査 |
|---|---:|---:|---|---|---:|---|---|
| P10A | **818.19 秒** | 1436 秒 | 2.006060 | 2.044585 | **1.902%** | 4018 / 790 | PASS |
| P05A | **449.89 秒** | 1023 秒 | 1.464067 | 1.493513 | **1.991%** | 656 / 656 | PASS |
| P02A_THIN（目標 0.500%） | **564.03 秒** | 1030 秒 | 1.305446 | 1.311417 | **0.456%** | 1934 / 1053 | PASS |

- `P10A` は Fix9 rc9d と同一メッシュ（4018 / 790）、Fs 差 ≤ `2.8e-13` で一致し、`assembly` は 238.2 秒 → 2.72 秒、`HBackward` は 256.6 秒 → 0 秒、`HBorder` 排他時間は 75.5 秒 → 10.4 秒に短縮しました。
- `P06N` / `P06A` および全 26 ケースの再実行は今回の検証範囲に含めていません。

## 2026-12-10: Issue #40 のHSD時間予算修正

コンパイル後の残り秒数を開始時計からの総予算へそのまま代入していた箇所を修正しました。共通・上界・下界・上界保護のクランプは、`経過時間 + 現在の残余秒数` を同じ開始時計の期限へ変換し、既存の予算とhard wallを短縮する場合だけ採用します。開始時計をリセットせず、繰返しクランプやcold retryでも期限を延ばしません。

`python versions/G1R20_Fix10/tests/check_issue40_budget_excel.py` は製品の予算処理をExcelで実行し、偽時計による176回の呼出しに合格しました。700/600/60秒の反例、コンパイル0/20/60秒、通常/floor/recovery、上界・下界・保護の変換、繰返し、grace 0/0.5/2とhard wallを確認しています。配布候補ブックも更新し、コンパイル・保存・開き直し・埋込ソルバー照合が合格しました。UTF-8/CP932ソース、manifest、ハッシュ一覧は更新済みです。統合DLLは従来と同じです。

上記の性能表は追修正前の計測です。この修正でP06A/P06Nの2%到達や26ケースの完走を確認したものではありません。

## 2026-12-13 P06薄層ケースの精度と計算時間

P06A・P06Nを含む全26ケースを、更新した配布ブックの標準プリセットで実行しました。P06A・P06Nはいずれも対称GAP 2%以下に到達し、元のq8モデルで上下界の独立監査に合格しました。ケース別結果と時間は以下の記録にまとめています。

[P06修正と全26ケースの検証](../../validation/G1R20_Fix10_p06_20261213/README_JA.md)
