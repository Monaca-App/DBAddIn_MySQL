# 拡張サンプルガイド：DbAnalysis.MySQL

## 概要
MySQL / MariaDB 受注・出荷データ連携検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_MySQL.csv`: `DbAnalysis.MySQL` 向けシーケンス定義
* `DB_MySQL.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `13306` / プリセット `General_Orders`）

## 実行手順
1. `DbEmulator.exe` で `DB_MySQL.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `Profile_MySQL` を選択して `DB_MySQL.csv` を実行します。