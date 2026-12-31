# sales_report_tool

複数店舗から届くバラバラな CSV・Excel の売上データを一括で統合し、
グラフ付きの月次レポート（Excel）を自動出力するツールです。

「列名がファイルごとに違う」「文字コードが混在している」
「店舗名・商品名の表記がゆれている」「不正な行が混ざっている」
といった、現場でよくある状態を想定して作っています。

> これはポートフォリオ用のデモ作品です。使われているデータはすべて架空のダミーデータです。

## デモ

![デモ](demo.gif)

### サマリーシート（店舗別・日別グラフ付き）

![サマリー](screenshot_summary.png)

### error_logシート（不正行・重複行の退避ログ）

![error_log](screenshot_error_log.png)

## フォルダ構成

```text
sales_report_tool/
├── input/                    # 売上ファイル（CSV / Excel）を入れる
├── output/                   # 完成したレポートが出力される
├── config.json               # 列名・店舗名・商品名の表記ゆれ辞書
├── requirements.txt          # 必要なライブラリ
├── make_dummy_data.py        # デモ用ダミーデータ生成
├── build_monthly_report.py   # 本体（統合・クレンジング・レポート生成）
└── README.md
```

## 使い方（Windows）

PowerShell でこのフォルダを開いて、順に実行します。

```powershell
py -m pip install -r requirements.txt
py make_dummy_data.py
py build_monthly_report.py
```

- `input/` にダミーの売上ファイルが4つ（CSV×3 + Excel×1）できます。
- `output/monthly_sales_report.xlsx` が生成されます。
- コンソールに「有効明細: ○件」と表示されれば成功です。

実際のデータで使う場合は、`input/` の中身を本物の売上ファイルに
入れ替えて `py build_monthly_report.py` を実行するだけです。

## 出力レポートの中身

| シート | 内容 |
| --- | --- |
| サマリー | 売上合計・数量・件数、店舗別売上、日別売上、縦棒グラフと折れ線グラフ |
| 商品別ランキング | 商品ごとの売上・構成比・数量のランキング |
| cleaned_data | 統一・正規化済みの全明細（元ファイル名付き） |
| error_log | 除外した行とその理由（元ファイル名・元行番号付き） |

## 対応しているバラバラさ

- 列名のゆれ: 日付 / 売上日 / 取引日 / date など（`config.json` で追加可能）
- 文字コード: utf-8-sig / utf-8 / cp932（Shift_JIS系）を自動判定
- 日付形式: `2026-12-01` / `2026/12/01` / `2026.12.01` / `2026年12月1日`
- 数字のゆれ: 全角数字、`¥1,200`、`1,800円` のような表記
- 店舗名・商品名の表記ゆれ: 渋谷 / 渋谷店 / SHIBUYA など（`config.json` で追加可能）
- 空欄行はスキップ、完全重複行と不正行（数量が空、金額が数量×単価と
  合わない等）は処理を止めずに `error_log` へ退避

## 注意点

- 出力ファイル `monthly_sales_report.xlsx` を Excel で開いたまま
  再実行すると書き込みエラーになります。閉じてから実行してください。
- 旧形式の `.xls` には対応していません（`.xlsx` に変換してください）。
- 新しい店舗名・商品名の表記ゆれが出てきたら、`config.json` の
  `store_aliases` / `product_aliases` に1行追加するだけで対応できます。

## カスタマイズ例

- 列名が増えた場合: `config.json` の `column_aliases` に追加
- 出力ファイル名の変更: `config.json` の `output_file` を変更
- 集計軸の追加（カテゴリ別、担当者別など）: 本体スクリプトの拡張で対応可能
