# 拡張サンプルガイド：DbAnalysis.MySQL

## 概要
MySQL / MariaDB 受注・出荷データ連携検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_MySQL.csv`: `DbAnalysis.MySQL` 向けシーケンス定義
* `DB_MySQL.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `13306` / プリセット `Factory_QC`）
* `DB_MySQL_Profile_Sample.xml`: 接続プロファイルサンプル（書き込み用 `QC_MySQL_Prod` / 閲覧専用 `QC_MySQL_RO`）
* `MySQL_NativeSql_Sample.csv`: `Db_NativeSql` によるプロバイダ固有 SQL サンプル

## 実行手順
1. `DbEmulator.exe` で `DB_MySQL.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `QC_MySQL_Prod` を選択して `DB_MySQL.csv` を実行します。
