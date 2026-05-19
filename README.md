# office_daily_report_helper

## 概要

`office_daily_report_helper` は、日次で行う複数のExcel帳票への入力作業を補助するPythonツールです。

コマンドラインで日次件数を入力すると、指定したExcelファイルを更新し、更新前のバックアップを作成したうえで、確認用に各Excelファイルを開きます。

## 作成背景

日次業務では、同じ件数を複数のExcel帳票へ転記する作業が発生します。

手作業では、入力漏れ、転記ミス、確認漏れが起きやすいため、Pythonで入力補助ツールを作成しました。

本リポジトリでは、実務上のファイル名、フォルダパス、帳票名、業務固有情報を含めず、抽象化したサンプル実装として管理します。

## 主な機能

- コマンドラインで日次件数を入力
- 複数のExcelファイルパスとシート名を指定
- 更新前にExcelファイルをバックアップ
- 指定列から対象日の日付行を検索
- 日付行の指定列へ値を書き込み
- シート内の項目名セルを検索し、右隣のセルへ値を書き込み
- 更新後のExcelファイルを保存
- 保存後に確認用としてExcelファイルを開く

## 使用技術

- Python
- openpyxl
- pathlib
- shutil
- datetime
- os

## セットアップ

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install openpyxl