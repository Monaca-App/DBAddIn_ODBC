# 拡張サンプルガイド：DbAnalysis.ODBC

## 概要
汎用 ODBC DSN 経由 RDB 連携検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_ODBC.csv`: `DbAnalysis.ODBC` 向けシーケンス定義
* `DB_ODBC.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `15403` / プリセット `General_Orders`）

## 実行手順
1. `DbEmulator.exe` で `DB_ODBC.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `Profile_ODBC` を選択して `DB_ODBC.csv` を実行します。