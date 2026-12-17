<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn_MySQL - MySQL / MariaDB 連携アドオン

👉 [← DBAddIn 統合本体に戻る](https://github.com/Monaca-App/DBAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-DBAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v0.9.7)-brightgreen.svg)]()

## 📖 概要

**DBAddIn_MySQL** は、Excel データベース連携アドイン **[DBAddIn](https://github.com/Monaca-App/DBAddIn)** 上で動作する **MySQL / MariaDB 専用アドオン（`DbAnalysis.MySQL.dll`）** です。

中小製造業の品質管理サーバ、Web 連携ダッシュボード、組込み系検査システム等で広く利用される MySQL および MariaDB に対し、外部ドライバ動的解決（`MySqlConnector.dll` / `MySql.Data.dll` または ODBC、未導入時は `DbEmulator` フォールバック）により、標準 `.xlsx` ワークシートから VBA マクロ不要で安全に直接連携します。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは **Active (v0.9.7)** 製品です。  
> [DBAddIn 本体](https://github.com/Monaca-App/DBAddIn) 上で動作する選択購入型アドオン（対応ライセンスファイル：`DBAddIn_MySQL.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作）として提供されます。詳細マニュアルは **[MySQL 取扱説明書](./Manual/MySQL/MySQL取扱説明書.Md)** 、システム設計仕様は **DBAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **MySQL / MariaDB 両対応の外部ドライバ動的解決（＋ `DbEmulator` 自動フォールバック）**
   * 別途配置した `MySqlConnector.dll` / `MySql.Data.dll`（GAC / `Drivers\`）または MySQL ODBC ドライバを動的検出し、ドライバ未導入時はローカルの `DbEmulator` へ自動フォールバックします。SSL/TLS 暗号化接続および `utf8mb4` 文字列に対応します。
2. **`ON DUPLICATE KEY UPDATE` 自動生成 ＆ `LONGBLOB` 格納対応**
   * `Db_Upsert` は MySQL / MariaDB 標準の `ON DUPLICATE KEY UPDATE` 構文へ自動変換。オシロ波形やエビデンス画像も `LONGBLOB` カラムへ直接保存できます。
3. **3 重セキュリティガード ＆ オフライン退避キュー標準継承**
   * DPAPI 暗号化プロファイル・パラメータ化クエリ強制・Read-Only ガード・SHA-256 監査ハッシュ、および LAN 断絶時の Store & Forward 退避・自動再送を利用できます。

---

## 🔌 対応コマンド一覧（DBAddIn 共通 15 コマンド）

| コマンド群 | コマンド名 | MySQL / MariaDB における主な動作・用途 |
| :--- | :--- | :--- |
| **接続・トランザクション** | `Db_Open` / `Db_Close` / `Db_Begin` / `Db_Commit` / `Db_Rollback` | MySQL / MariaDB 非同期接続（TLS 対応）・トランザクション管理 |
| **ノーコード登録・参照** | `Db_Lookup` / `Db_InsertRow` / `Db_Upsert` | 規格マスタ取得、1 行登録、`ON DUPLICATE KEY UPDATE` による更新 |
| **抽出・統計・汎用 SQL** | `Db_SelectToRange` / `Db_Query` / `Db_Execute` / `Db_Scalar` | `LIMIT` 制限付き高速抽出・2 次元配列展開、統計値取得 |
| **バイナリ・同期** | `Db_InsertBlob` / `Db_SyncQueue` | `LONGBLOB` への画像・波形保存、オフライン退避キュー再送 |
| **拡張方言 SQL** | `Db_NativeSql` | 当該 DB 固有の方言 SQL（ストアド・固有構文等）の直接実行 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [DBAddIn](https://github.com/Monaca-App/DBAddIn)（または `TermAddIn` シーケンス統合環境） |
| **接続インタフェース / 必要ドライバ（別途導入）** | **外部 ODBC ドライバ**: **`MySQL ODBC 8.0 Unicode Driver`**（MySQL Connector/ODBC、Excel と同一ビット数：32bit / 64bit）<br>**正規 .NET ドライバ（優先・任意）**: `MySqlConnector.dll` または `MySql.Data.dll`（GAC または `Drivers\` フォルダへ配置時は自動優先接続）<br>**ドライバ未導入時**: ローカル起動中の `DbEmulator` がドライバを自動シミュレート |
| **対応ライセンス** | `DBAddIn_MySQL.License`（未配置時は 10 分間試用モード） |

---

## 🔗 DBAddIn データベース別アドオン・ラインナップ

| フェーズ | アドオン名 | 対象データベース | ページ |
| :---: | :--- | :--- | :---: |
| **Phase 1** | **`DBAddIn_SQLite`** | SQLite（WAL モード） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SQLite) |
| **Phase 1** | **`DBAddIn_SqlServer`** | SQL Server / Express / LocalDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SqlServer) |
| **Phase 1** | **`DBAddIn_PostgreSQL`** | PostgreSQL（＋ TimescaleDB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_PostgreSQL) |
| **Phase 1** | **`DBAddIn_ODBC`** | 汎用 ODBC（Db2 / HANA / 独自 DB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_ODBC) |
| **Phase 2** | **`DBAddIn_MySQL`** *(本ページ)* | MySQL / MariaDB | 本ページ |
| **Phase 2** | **`DBAddIn_Oracle`** | Oracle Database（マネージド単体） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Oracle) |
| **Phase 2** | **`DBAddIn_Access`** | Microsoft Access（`.accdb` / `.mdb`） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Access) |
| **Phase 3** | **`DBAddIn_DuckDB`** | DuckDB（大量波形・Parquet 高速集計） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_DuckDB) |
| **Phase 3** | **`DBAddIn_InfluxDB`** | InfluxDB（時系列ロギング・Grafana 連携） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_InfluxDB) |

---

## 🚀 インストール・セットアップ手順

<a href="https://github.com/Monaca-App/DBAddIn_MySQL/raw/main/Setup/DBAddIn_MySQL_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`DBAddIn_MySQL_Setup.zip`](https://github.com/Monaca-App/DBAddIn_MySQL/raw/main/Setup/DBAddIn_MySQL_Setup.zip)）が直接ダウンロードされます。展開後、`DbAnalysis.MySQL\setup.exe`（または `DbAnalysis.MySQL.Setup.msi`）を実行してください。

> [!IMPORTANT]
> **導入前提**  
> 本エクステンションを利用するには、事前に **[DBAddIn 本体](https://github.com/Monaca-App/DBAddIn)** （`DB.Setup` および `DBAddIn.Setup`）をインストールしておく必要があります。

### 配布アーカイブ（本リポジトリ `Setup/` 配下）

* **アーカイブ**: [`Setup/DBAddIn_MySQL_Setup.zip`](https://github.com/Monaca-App/DBAddIn_MySQL/raw/main/Setup/DBAddIn_MySQL_Setup.zip)（収録内容: `DbAnalysis.MySQL/setup.exe`, `DbAnalysis.MySQL/DbAnalysis.MySQL.Setup.msi`）

### 導入ステップ

1. **Microsoft Excel** および **DB** をすべて終了します。
2. ダウンロードした **`DBAddIn_MySQL_Setup.zip`** を展開し、 **`DbAnalysis.MySQL/`** フォルダ内の **`setup.exe`** （または **`DbAnalysis.MySQL.Setup.msi`** ）を実行します。
   * ※ 管理者権限（UAC 承認）が必要です。Windows SmartScreen の警告が表示された場合は、「詳細情報」→「実行」をクリックして続行してください。
   * ※ 拡張 DLL は `C:\Program Files (x86)\Monaca_App_Store\Monaca Common\` へ、サンプル資材は `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\DBAddIn\RDB\MySQL\` へ配置されます。
3. インストール完了後、Excel（または `DB.exe`）を起動し、接続先 DB 種別から **MySQL / MariaDB** が選択できることを確認します。

### アンインストール手順
* Windows の「設定」>「アプリ」>「インストールされているアプリ」から **`Monaca DbAnalysis.MySQL`** を選択してアンインストールしてください。

---

## 💳 ライセンス・購入プラン（DBAddIn_MySQL）

> [!NOTE]
> **試用動作およびオンライン決済について**  
> ライセンス未配置・無効時は、Excel アドイン（`DBAddIn`）・`DB.exe` 単体起動ともに 10 分間の期間限定版として動作します（10 分超過後は未保有機能のみスルー／ロック）。  
> 用途や利用期間に合わせて、一括購入（買い切り）またはサブスクリプション（月額・週額）からお選びいただけます。メールアドレスの誤入力によるライセンス不着を防ぐため、 **事前のメールアドレス確認** を行った上で、 **Stripe** による安全なオンライン決済へご案内いたします（表記価格はすべて税別です）。

| プラン | 価格（税別） | お支払い・お申込み |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥32,000** | [👉 一括購入手続きへ](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_mysql) |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。中長期のプロジェクトにおすすめです。 | **¥3,000** / 月 | [👉 月額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_mysql) |
| **週額サブスクリプション**<br>週単位で手軽に利用できるプランです。短期評価や単発テストにおすすめです。 | **¥1,000** / 週 | [👉 週額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_mysql) |

* ※ **ライセンスファイル名**: `DBAddIn_MySQL.License`
* ※ **推奨配置先**: `%USERPROFILE%\Desktop\Monaca\License\DBAddIn_MySQL.License`（または `%USERPROFILE%\Desktop\Monaca\DBAddIn_MySQL.License`、`DbEmulator` と共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ。ご購入前の `whoami` 確認手順は [DBAddIn 本体 README](https://github.com/Monaca-App/DBAddIn) をご参照ください）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [DBAddIn - Excel データベース連携・トレーサビリティアドイン](https://github.com/Monaca-App/DBAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
