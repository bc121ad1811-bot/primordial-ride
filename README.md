# 顧客台帳作成ツール

Sansanの名刺CSVとOutlookの連絡先CSVを統合し、Excelの顧客台帳を出力します。

> **このリポジトリは公開設定です。実際の顧客情報を登録しないでください。**
> `samples/` のデータはすべて架空です。`samples/` 以外のCSVとExcelは `.gitignore` で除外しています。

## 準備

Python 3.10以上が必要です。このフォルダーで次を実行します（Windowsでは `python3` を `py` に読み替えます）。

```
python3 -m pip install -r requirements.txt
```

## 使い方

まず、サンプルで動作を確認できます。

```
python3 -m customer_ledger --sansan samples/sansan_sample.csv --outlook samples/outlook_sample.csv --owners "担当A,担当B" --output 顧客台帳_サンプル.xlsx
```

実際のデータでは、書き出したCSVを指定します。

1. Sansan：名刺データをCSVでダウンロードします（[Sansanヘルプ](https://jp-help.sansan.com/hc/articles/206507867)）。テンプレートは「全項目出力」をお勧めします。
2. Outlook：連絡先をCSVでエクスポートします（[Microsoftサポート](https://support.microsoft.com/ja-JP/Outlook/export-contacts-from-outlook-com-or-outlook-on-the-web)）。
3. 上のコマンドの `--sansan` と `--outlook` を、書き出したファイルに変えて実行します。

| 指定 | 内容 | 省略時 |
|---|---|---|
| `--sansan` | SansanのCSV | 必須 |
| `--outlook` | OutlookのCSV | 必須 |
| `--output` | 出力するExcel | `顧客台帳.xlsx` |
| `--categories` | 顧客区分の選択肢（カンマ区切り） | 既存顧客、見込み客、休眠顧客、その他 |
| `--owners` | 担当者の選択肢（カンマ区切り） | プルダウンなし（自由入力） |
| `--force` | 既存の出力先を上書きする | 上書きせず中止 |

`--force` を付けると、台帳に記入した顧客区分や備考も失われます。記入済みの台帳へ新しいCSVを追記する機能はありません。

## 出力されるシート

- **顧客台帳**：会社名、部署、役職、氏名、フリガナ、メール、電話、携帯、住所、出典、顧客区分、担当者、最終接触日、備考。顧客区分以降は空欄です。顧客区分と担当者はプルダウンで、最終接触日は日付だけを入力できます。
- **要確認**：同一人物か判断できなかった組み合わせと、その理由。両者は顧客台帳にも別々の行で載っています。「判定」は記録用で、選んでも台帳の行は統合されません。
- **取込元データ**：2つのCSVの見出しと全データ行（空行を除く）。

## 統合の規則

自動で統合するのは、次のどちらかに当てはまる場合だけです。

1. 氏名とメールが一致する。
2. 氏名と会社名が一致し、メールと携帯に食い違いがない。

氏名、メール、携帯のいずれか、またはフリガナと会社名が一致していても、上の条件を満たさない組み合わせは「要確認」に載せます。照合では、全角と半角、空白、「株式会社」などの法人格、国番号 `+81` の違いを無視します。

値が異なる場合は、名刺交換日が新しいSansanの名刺、Outlookの順に採用します。採用しなかった値は、顧客台帳のセルのコメントに残します。部署、役職、メール、電話、住所は、採用した会社名と異なる会社の名刺からは補いません。

## CSVの列名

列名は全角と半角、空白、大文字と小文字の違いを無視して照合します。文字コードはUTF-8、UTF-16、Shift_JIS（CP932）に対応します。

| 対象 | 確認状況 |
|---|---|
| Sansan | 公式ヘルプの[インポート用テンプレートの列名](https://jp-help.sansan.com/hc/articles/206509257)に合わせました。**ダウンロードしたCSVの列名と文字コードは、公式ヘルプに記載がなく未確認です。** |
| Outlook（英語） | Microsoft公式の[サンプルCSV](https://support.microsoft.com/topic/4518d70d-8fe9-46ad-94fa-1494247193c7)で確認しました。フリガナの列（`Given Name Yomi` など）はサンプルになく、[非公式の資料](https://www.mrz-net.org/works/research/vcf2csv/outlook2people.html)によります。 |
| Outlook（日本語） | 公式の一覧は見つからず、[非公式の資料](https://www.mrz-net.org/works/research/vcf2csv/outlook2people.html)に合わせました。**未確認です。** |

必要な列が見つからない場合は、ファイルの列名を表示して中止します。メールなど一部の列だけがない場合は、注意を表示して続行します。列名の候補は `customer_ledger/readers.py` の `SANSAN_COLUMNS` と `OUTLOOK_COLUMNS` に追加できます。

## テスト

```
python3 -m pip install -r requirements-dev.txt
python3 -m pytest
```
