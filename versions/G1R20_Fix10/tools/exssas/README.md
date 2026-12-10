# EXSSAS多層地盤の極限解析入力（検証中）

EXSSASの点・地層・全単位体積重量γt/γsat・強度・γw・水位・荷重を、元ブックを保存せず、マクロを実行せずに読む。安全率キャッシュや探索範囲を物理条件と取り違えない。第三者のブック・VBAは同梱しない。

```powershell
python -m pip install -r versions/G1R20_Fix10/tools/exssas/requirements.txt
python versions/G1R20_Fix10/tools/exssas/export_model.py EXSSAS_input.xlsm --out imported_case --mesh-area 40
python versions/G1R20_Fix10/tools/exssas/run_native.py imported_case --out trial --fs 1 --solver native
```

WindowsのデスクトップExcel・VBAプロジェクトへのアクセス・同梱DLLを使う。Excelは独立インスタンスで起動し、実行用コピーだけを操作する。計算モデルは毎回`ground.dat`と`pressure.dat`から読み込む。実行ホストのブックに残っている汎用UI入力は、この外部ケースの再入力経路ではない。

E・νは極限解析では不要。既定の`DAVIS_ZERO_PSI`はψ=0°を既存VBAのDavis等価関連流れへ換算する近似で、非関連流れの直接解ではない。`--flow ASSOCIATED`はψ=φとする感度確認。ケースに記録した政策を実行時にも明示的に設定し、元ブックの設定を引き継がない。底面XY・左右X、指定水圧を固定、外水圧は内部の指定水圧と同じ、を解析仮定とする。EXSSASの最小深度や円弧範囲は全体極限解析の運動を拘束しない。

## 水圧と重量

材料・湿潤/飽和・水位線の勾配ごとに区分する。有効応力表示で`b_eff=b_total-grad(u)`とし、内部境界には`(u_A-u_B)n`の既知力を加える。上界の外力仕事と、下界・上界の独立監査も同じ場へ対応させる。水位範囲外をゼロにした端のジャンプも消さない。

`RPX_ExssasPressureRead`は専用入力経路。材料数、有限値、非負の区分圧、参照重力、体積力と水圧勾配の対応を確認し、結果・準備済みプログラムを無効化する。通常UIや別のモデルを読むと、この専用場は解除する。細分化は入力の再エクスポートで行う。

`case_manifest.json`はモデル・水圧・形状・仮定・運動場をハッシュで結び付ける。別ケースのファイルを混ぜた実行は拒否する。

## 固定Fsの試行

各Fsで既存VBAのq8問題を組み立て、下界は既定で実荷重`λ=1`を固定した許容応力場を探す。監査を通った場合だけ`FIXED_LOAD_WITNESS`を返す。水圧を固定した問題では、許容なλの範囲が`[0,容量]`とは限らないため、容量の下界が1を超えることだけでは実荷重1の成立を証明できない。`--lower-capacity`は従来の自由なλによる容量計算を診断用として残すが、実荷重1の証明とは表示しない。

上界は容量倍率の上限を求める。λと強度低減Fsは別の値。実荷重1の下界許容場と上界、Fs幅・メッシュ検証をそろえるまで、最小Fsを確定しない。正規化残差だけでなく、元の物理単位でのVBA監査も明示的に有効にする。

`--solver clarabel`は任意の外部数値ソルバー。問題の組立と独立物理監査は同じVBAで行い、外部解の元の等式・錐残差も確認する。`AlmostSolved`でも残差とVBA監査の両方を満たす場合だけ数値候補として扱う。`PrimalInfeasible`、特異行列、停滞、未収束をそのまま物理破壊へ昇格しない。P06A/P06Nの全体的な精度回復完了は主張しない。

## 乾燥c=0表層の上界運動

下界の自由角部が粗い場合、`export_model.py --free-face-fans`でc=0の地表角部に半径0.5/0.1/0.02 m、5°刻みの点を追加できる。地形・材料・水位を変えず、点数・面積・材料境界を検査する。`run_native.py --solver clarabel --polish-equalities`は任意の最小ノルム等式補正を行い、補正後のすべての錐制約と元の物理監査を再検査する。反復上限や補正の成功だけでは証明として受け入れない。

### 今回の対象ファイルでの区間の再現

```powershell
python versions/G1R20_Fix10/tools/exssas/export_model.py EXSSAS_input.xlsm --out lower_case --mesh-area 40 --free-face-fans
python versions/G1R20_Fix10/tools/exssas/run_native.py lower_case --out lower_trial --fs .99 --mode lower --solver clarabel --polish-equalities
python versions/G1R20_Fix10/tools/exssas/free_face_witness.py EXSSAS_input.xlsm --out upper_case --layer 5 --x 32.5 37.5 --fs 1.005 --flow DAVIS_ZERO_PSI
python versions/G1R20_Fix10/tools/exssas/certify_interval.py --lower-case lower_case --solution lower_trial/lower.solution --lower-fs .99 --upper-case upper_case --upper-fs 1.005 --out interval_audit
```

`certify_interval.py`は入力ハッシュ・元の物理地盤・解析方針の一致を検査し、別のExcelコピーで下界応力場と上界運動場の両方を再監査する。数値最適化の収束履歴を証明として転用しない。監査を通った場合のDavis換算の区間は`0.99 ≤ Fs ≤ 1.005`、下界に対する幅は約1.515%である。中点を確定最小Fsとは表示しない。これは非関連流れの直接解ではなく、別地盤の自動探索や既存P06A/P06Nの全体的な精度回復も意味しない。

乾燥したc=0の自由斜面に限り、同じ物理材料内に薄い三角形領域を設け、剛体の不連続速度場を作れる。材料強度・重量・地表・領域全体を変えない。同一の材料/重量/水圧場は同じ材料IDへまとめ、切断面を人工的に結合しない。

```powershell
python versions/G1R20_Fix10/tools/exssas/free_face_witness.py EXSSAS_input.xlsm --out witness_case --layer 5 --x 32.5 37.5 --fs 1.01 --flow DAVIS_ZERO_PSI
python versions/G1R20_Fix10/tools/exssas/run_native.py witness_case --out witness_audit --fs 1.01 --solver witness
```

この数値例の区間が対象ブックの自由斜面・同一材料内にあるかは生成時に検査する。上載荷重や水が交差する場合は拒否する。元のq8監査で、速度条件・散逸ゼロ・参照仕事1・固定仕事ゼロが成立した場合にだけ`UPPER_BOUND_WITNESS`を返す。これは指定した材料政策での`Fs ≤ 指定値`の上界であり、最小値そのものや対応する下界ではない。無限に浅い極限の参考値は関連流れで`tan(phi)/tan(beta)`、Davis・ψ=0で`tan(phi)*sqrt(1/tan(beta)^2-1)`（0<beta<45°）。Davis等価化の上界を非関連流れの直接解の厳密な上界とは呼ばない。

## 検証・配布

```powershell
python -m pytest versions/G1R20_Fix10/tests/test_exssas_ground.py -q
python versions/G1R20_Fix10/tests/check_exssas_pressure_excel.py --out pressure_check
```

独立した2領域柱の既知応力場で、下界物理監査ゼロと、水圧30kPa・境界長2mの仕事60が一致することを確認する。専用取込なしの既存経路では、既知の水圧ジャンプはゼロのまま。

`rebuild_delivery.py --out build_audit`で候補ブックの64モジュールを更新し、保存・再読込・コンパイルと全モジュールの埋込比較を行う。文字列・コメントは保持し、VBAエディタによる識別子の大文字小文字だけを許容する。UTF-8/CP932、manifest、配布ハッシュを更新する。


共通メッシュ生成は追加点を20,000点で制限し、上限到達や要求最大面積の未達を拒否する。細い交差部の品質改善を無制限に継続せず、未解決のメッシュを解析へ渡さない。角度制約を外す場合も明示的な指定を必要とし、材料境界・面積の検査を継続する。
