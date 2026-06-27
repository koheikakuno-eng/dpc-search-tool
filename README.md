# DPC施設別症例数検索ツール v0.2.4（令和6年度MDC06版）

## v0.2.4 更新内容

表示形式に「施設別合計」を追加しました。施設別合計では、DPC・疾患名・手術分類を非表示にし、検索条件に該当する件数を施設ごとに合計して表示します。

## v0.2.3 更新内容

キーワード検索で複数語句に対応しました。AND検索・OR検索をサイドバーで選択できます。

## v0.2.2 更新内容

検索結果・CSV出力から以下の補助列を非表示にしました。DBには保持しています。

- 地域包括ケア病床数
- 地域包括医療病棟病床数
- 病院類型
- MDC


令和6年度のMDC06「疾患別手術別集計」、令和6年度のDPC電子点数表、令和6年度の施設概要表を使って、施設別の症例数を検索するStreamlitアプリです。

初期版はMDC06から開始していますが、SQLiteのテーブル設計は全MDCを追加できる形にしています。

## できること

- 施設名検索
- DPCコード検索
- 疾患名検索
- Kコード・K名称検索
- 複数語句検索（スペース、全角スペース、カンマ区切り）
- AND / OR検索切り替え
- 都道府県フィルター
- 件数順ランキング
- 詳細表示 / 施設別合計表示の切り替え
- CSVダウンロード
- 施設概要表由来の施設情報表示
  - 都道府県
  - DPC算定病床数
  - 病床総数
  - 病院類型
  - 地域包括ケア病床数
  - 地域包括医療病棟病床数



## 表示形式

サイドバーの「表示形式」で、以下を切り替えられます。

- 詳細表示：DPC・疾患名・手術分類ごとの件数を表示
- 施設別合計：DPC・疾患名・手術分類を非表示にし、施設ごとの件数合計を表示

Kコード・K名称検索で施設別合計を選んだ場合も、Kコード単独件数ではなく、該当KコードまたはK名称を含むDPC手術分類グループ件数の施設別合計です。

## 複数語句検索

キーワード欄には、スペース、全角スペース、カンマ区切りで複数語句を入力できます。

例：

```text
胆管 炎
膵管 ステント
K708-3 膵管
内視鏡的 胆道ステント
```

サイドバーの「複数語句の条件」で以下を選択できます。

- AND：すべての語句を含むものを検索
- OR：いずれかの語句を含むものを検索

Kコード・K名称検索では、各語句について「KコードまたはK名称」に対して検索します。

## 重要な注意点

Kコード・K名称検索の結果は、**Kコード単独の算定回数ではありません**。

電子点数表で該当KコードまたはK名称が属するDPC手術分類を引き、その分類グループの施設別件数を表示します。

例：`K688` または `内視鏡的胆道ステント留置術` を検索した場合、結果はK688単独ではなく、K688を含むDPC手術分類グループの件数です。

## 今回の更新内容

- MDC06集計ファイルを令和6年度版に差し替え
- 施設概要表を令和6年度版に差し替え
- 施設概要表の列構造を年度差に対応できるよう、列名ベースで読み取る方式に変更
- 令和6年度施設概要表の追加列「地域包括医療病棟入院料病床数」も保持
- K708-3のような年度不一致による検索ズレを改善

確認済み例：

```text
K708-3 内視鏡的膵管ステント留置術
060350 急性膵炎、被包化壊死 / 手術分類01：277施設、4,414件
060360 慢性膵炎、自己免疫性膵炎、膵石症 / 手術分類03：222施設、5,429件
```

## 取り込み済みデータ

```text
年度：2024（令和6年度）
対象MDC：06 消化器系疾患、肝臓・胆道・膵臓疾患
施設マスタ：6,369施設
都道府県あり：6,369施設
DPC算定病床数あり：6,369施設
病床総数あり：6,369施設
症例数レコード：61,571件
Kコード対応レコード：6,134件
```

## フォルダ構成

```text
dpc_search_tool/
├─ app.py
├─ dpc_search.sqlite
├─ requirements.txt
├─ README.md
├─ facility_prefecture_map.csv
├─ data/
│  ├─ mdc06_surgery.xlsx
│  ├─ electronic_fee_table.xlsx
│  └─ facility_overview.xlsx
└─ scripts/
   ├─ build_db.py
   └─ xlsx_utils.py
```

## 起動方法

1. ZIPを展開します。
2. コマンドプロンプトまたはPowerShellで展開先に移動します。
3. 必要ライブラリをインストールします。

```powershell
python -m pip install -r requirements.txt
```

4. アプリを起動します。

```powershell
python -m streamlit run app.py
```

ブラウザで検索画面が開きます。

## DBを作り直す方法

同梱済みのSQLite DBをそのまま使えます。Excelを差し替えた場合は以下で再作成できます。

```powershell
python scripts\build_db.py `
  --mdc-surgery data\mdc06_surgery.xlsx `
  --fee-table data\electronic_fee_table.xlsx `
  --facility-overview data\facility_overview.xlsx `
  --export-facility-map facility_prefecture_map.csv `
  --year 2024 `
  --mdc 06 `
  --out dpc_search.sqlite
```

1行で実行する場合は以下です。

```powershell
python scripts\build_db.py --mdc-surgery data\mdc06_surgery.xlsx --fee-table data\electronic_fee_table.xlsx --facility-overview data\facility_overview.xlsx --export-facility-map facility_prefecture_map.csv --year 2024 --mdc 06 --out dpc_search.sqlite
```

## 主なテーブル

### facilities

施設マスタです。施設概要表から都道府県・病床数を保持します。

```text
year
facility_code
facility_seq
city_code
prefecture
facility_name
hospital_type
dpc_beds
dpc_basic_fee
dpc_bed_ratio
rehab_beds
community_care_beds
community_medical_beds
psychiatric_beds
long_term_care_beds
tuberculosis_beds
total_beds
submission_months
```

### case_counts

施設別の症例数テーブルです。

```text
year
mdc_code
mdc_name
dpc_code
disease_name
facility_code
facility_name
prefecture
aggregation_type
branch_code
branch_name
case_count
source_file
source_col
```

### kcode_mapping

電子点数表から作成した、KコードとDPC手術分類の対応表です。

```text
year
mdc_code
dpc_code
disease_name
surgery_flag
mapped_branch_code
k_code
k_name
```

## 他MDCを追加する考え方

現時点ではMDC06のExcelのみを取り込んでいます。

他MDCを追加する場合は、同じ形式のMDC別「疾患別手術別集計」ファイルを `case_counts` テーブルに追加する形にします。

## 推奨する次の拡張

1. MDC01〜MDC18の疾患別手術別集計を順次追加する
2. 処置1・処置2集計ファイルも取り込む
3. 複数年度比較に対応する
4. 病床数あたり症例数、都道府県別集計に対応する
5. MKサイト用にNext.jsまたはFastAPI構成へ移植する

## v0.2.2 変更点

検索結果・CSV出力から `元Excel列` を非表示にしました。DB内部には再検証用として `source_file` / `source_col` を保持しています。

## v0.2.3 変更点

キーワード検索で複数語句に対応しました。スペース、全角スペース、カンマ区切りで語句を分け、AND / ORをサイドバーで切り替えられます。

## v0.2.4 変更点

サイドバーに表示形式を追加しました。「施設別合計」を選ぶと、DPC・疾患名・手術分類を非表示にし、施設ごとの件数合計を表示・CSV出力します。
