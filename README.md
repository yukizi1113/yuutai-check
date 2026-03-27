# 優待チェック

Kabuyutai (`https://www.kabuyutai.com/`) の月別優待ページをたどり、Excel ブックの `*_input` / `*_output` シートを使って優待条件を整理するツールです。

このリポジトリ版では、参照する入力ファイルと出力ファイルを `C:\Users\hp\Documents\Investment\優待` に置く前提に寄せています。  
また、**入力ファイルを上書きせず、必ず別名の出力ファイルを作る**ようにしています。

## 置き場所

- 入力ファイルの既定パス: `C:\Users\hp\Documents\Investment\優待\example.xlsx`
- 出力ファイルの既定パス: `C:\Users\hp\Documents\Investment\優待\example_3月_output.xlsx`

`--input-path` と `--output-path` を明示すれば、ファイル名は自由に変えられます。  
ただし、入出力は同じファイルにできません。

## ファイル構成

- `kabuyutai_excel_scraper.py`
  - 優待一覧と詳細ページを巡回し、Excel の `*_output` シートを作る本体です。
- `README.md`
  - 仕様とロジックの説明です。

## 前提

- Python 3.10 以降を推奨
- 必要パッケージ
  - `requests`
  - `beautifulsoup4`
  - `openpyxl`

例:

```bash
pip install requests beautifulsoup4 openpyxl
```

## 基本的な使い方

3月を処理する最小例:

```bash
python kabuyutai_excel_scraper.py
```

これは内部的に次と同等です。

```bash
python kabuyutai_excel_scraper.py ^
  --input-path "C:\Users\hp\Documents\Investment\優待\example.xlsx" ^
  --output-path "C:\Users\hp\Documents\Investment\優待\example_3月_output.xlsx" ^
  --month 3 ^
  --url "https://www.kabuyutai.com/yutai/march_taishaku.html"
```

12月を処理したい場合:

```bash
python kabuyutai_excel_scraper.py ^
  --input-path "C:\Users\hp\Documents\Investment\優待\example.xlsx" ^
  --output-path "C:\Users\hp\Documents\Investment\優待\example_12月_output.xlsx" ^
  --month 12 ^
  --url "https://www.kabuyutai.com/yutai/december_taishaku.html"
```

Jupyter / Notebook でも動くように、未知引数は無視する実装にしてあります。  
`ipykernel_launcher.py: error: unrecognized arguments: -f ...` は出ない想定です。

## Excel の扱い

### 1. 入力元シート

まず `3月_input` のような `*_input` シートを見ます。  
ここに A:G 列の元データが入っていれば、それを入力元として使います。

もし `*_input` が空なら、後方互換のため `*_output` 側の A:G を入力元として使います。

### 2. 出力先シート

出力はコピー先ブックの `*_output` シートに書き込みます。

列構成は次の 11 列です。

1. コード
2. 貸借
3. 上場
4. 銘柄名
5. 優待内容
6. 株価
7. 制限
8. 必要株数
9. 価値
10. 長期
11. 月

### 3. 入力ファイルは上書きしない

処理時は最初に `input` ファイルを `output` パスへコピーし、そのコピーに対して `*_output` シートを書き換えます。  
このため、元の入力ファイルはそのまま残ります。

## URL 解決ロジック

### 1. 月別一覧ページから URL を取得

まず `march_taishaku.html`, `march_taishaku2.html` のような月別一覧ページを巡回して、銘柄コードと詳細ページ URL を集めます。

### 2. 一覧で見つからないコードは sitemap で補完

実際には、詳細ページは存在するのに `*_taishaku` 一覧には出てこない銘柄があります。  
そのため、一覧だけで解決できなかったコードは `https://www.kabuyutai.com/sitemap.xml` を見て、`/kobetu/` 配下の詳細ページから補完します。

これにより、たとえば次のようなケースを拾えます。

- 一覧カード内に別名表記があり、コード抽出がブレやすい銘柄
- 詳細ページはあるが、現在の `*_taishaku` 一覧には出ていない銘柄

## 詳細ページの解析ロジック

### 1. `#yutai_detail` を対象にする

詳細ページでは `#yutai_detail > div` の中だけを見ます。  
この範囲にある `section`, `table`, `div.stit` から優待条件を抽出します。

### 2. 月の絞り込み

表の中に `＜3月＞` や `＜6月・12月＞` のような月ヘッダがある場合は、対象月だけを採用します。

### 3. 長期優待の扱い

`【株式継続保有期間1年以上】` のような見出しを見て、長期優待を判定します。

- `flag=0`
  - 長期保有条件なしでも受け取れる優待
- `flag=1`
  - 長期保有条件つきの優待

長期条件が複数ある場合は、**最長年限だけ**を `flag=1` として残します。  
ただし `flag=0` の通常優待がある場合は、それは別に残します。

例:

- 通常優待あり
- `1年以上` あり
- `3年以上` あり

この場合の出力は:

- 通常優待 -> `flag=0`
- `3年以上` -> `flag=1`

となります。

### 4. 「追加贈呈」の扱い

`上記に加えて` や `追加贈呈` と書かれている長期優待は、単独の差分ではなく、**通常優待に上乗せして長期保有者の最終受取額を作る**ようにしています。

例:

- 通常優待: `1,000株 = 7,000`
- 長期追加: `1,000株 = 700`

この場合の `flag=1` は `7,700` になります。

### 5. 「選択式」の扱い

`A～Cのうち1点を選択` や `下記から1点を選択` のような行は、候補を全部合算してはいけません。  
このツールでは、**各選択肢の合計額を求め、その最大値**を優待価値として採用します。

例:

- A: `8,000円`
- B: `5,000円 + 3,000円`
- C: `8,000円`

なら価値は `8,000` と判定します。

## 警告の意味

実行後に次のような警告が出ることがあります。

```text
Warnings:
- 1808: 詳細URLが一覧ページから見つかりませんでした。
```

これは、そのコードに対応する詳細ページ URL を一覧ページ + sitemap の両方で解決できなかったことを意味します。  
この場合、その銘柄は A:G の元データだけ残し、H:K は空欄になります。

## 注意点

- Kabuyutai 側の表記変更があると、抽出ロジックは影響を受けます。
- 一部の銘柄は詳細ページが残っていても、一覧側に掲載されていないことがあります。
- `優待価値` はサイト上の表現から機械的に推定しているため、「選択式」「抽選式」「値引率のみ」のようなケースでは解釈ルールが重要です。

## ローカル検証で確認したこと

ロジック修正時に、次のようなケースで確認しています。

- `今仙電機製作所`
  - 長期条件が複数あるときに最長年限だけを採用
- `アーレスティ`
  - 通常優待 + 長期追加贈呈の合算
- `J-オイルミルズ`
  - 選択式の価値を合算ではなく最大選択肢で評価
- `TYK (5363)`
  - 一覧カードの別名表記 `（TYK）` とコード `（5363）` の両方があるケース
- `大阪製鐵 (5449)`
  - `march_taishaku` 一覧にはいないが詳細ページは存在するケース

## ライセンス

必要なら後から追加してください。現時点では明示していません。
