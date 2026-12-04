<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn_Oracle - Oracle Database 連携アドオン

👉 [← DBAddIn 統合本体に戻る](https://github.com/Monaca-App/DBAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-DBAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Planned%20(Phase%202)-yellow.svg)]()

## 📖 概要

**DBAddIn_Oracle** は、Excel データベース連携アドイン **[DBAddIn](https://github.com/Monaca-App/DBAddIn)** 上で動作する **Oracle Database 専用アドオン（`DbAnalysis.Oracle.dll`）** です。

大手製造業や半導体・自動車部品工場の基幹 MES データベースで採用される Oracle Database に対し、 **Oracle Instant Client の事前インストールを一切不要とするマネージド単体ドライバ（`Oracle.ManagedDataAccess`）** により、標準 `.xlsx` ワークシートから VBA マクロ不要で安全に直接連携できます。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは現在設計・開発中（Phase 2 予定）の公開予定製品です。  
> [DBAddIn 本体](https://github.com/Monaca-App/DBAddIn) 上で動作する選択購入型アドオン（対応ライセンスファイル：`DBAddIn_Oracle.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作予定）として提供されます。詳細マニュアルは **[Oracle 取扱説明書](./Manual/Oracle/Oracle取扱説明書.Md)** 、システム設計仕様は **DBAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **Oracle Client 導入不要の完全マネージド接続（`Oracle.ManagedDataAccess`）**
   * 32bit / 64bit のネイティブ Oracle Client や環境変数 `ORACLE_HOME` の設定・競合に悩まされることなく、Easy Connect 形式（`host:port/service_name`）等で即座に接続できます。
2. **Oracle 固有方言（`MERGE INTO` Upsert・`FETCH FIRST N ROWS ONLY`・`BLOB`）自動対応**
   * `Db_Upsert` は Oracle 標準の `MERGE INTO` 文へ自動変換。検査成績書 PDF や波形バイナリも `BLOB` カラムへ直接格納できます。
3. **厳格セキュリティ ＆ 監査証跡・オフライン退避キュー継承**
   * DPAPI 暗号化プロファイル・パラメータ化クエリ強制・Read-Only ガード・SHA-256 監査ハッシュ、および LAN 瞬断時の Store & Forward 退避・自動再送により、基幹 MES 連携の要件を満たします。

---

## 🔌 対応コマンド一覧（DBAddIn 共通 14 コマンド）

| コマンド群 | コマンド名 | Oracle Database における主な動作・用途 |
| :--- | :--- | :--- |
| **接続・トランザクション** | `Db_Open` / `Db_Close` / `Db_Begin` / `Db_Commit` / `Db_Rollback` | Oracle Easy Connect / TNS 接続・トランザクション管理 |
| **ノーコード登録・参照** | `Db_Lookup` / `Db_InsertRow` / `Db_Upsert` | 規格マスタ取得、1 行登録、`MERGE INTO` によるシリアル／ロット更新 |
| **抽出・統計・汎用 SQL** | `Db_SelectToRange` / `Db_Query` / `Db_Execute` / `Db_Scalar` | 行数制限付き高速抽出・2 次元配列展開、Read-Only ガード付き参照 |
| **バイナリ・同期** | `Db_InsertBlob` / `Db_SyncQueue` | `BLOB` への画像・波形・PDF 保存、オフライン退避キュー再送 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [DBAddIn](https://github.com/Monaca-App/DBAddIn)（または `TermAddIn` シーケンス統合環境） |
| **同梱プロバイダ** | `Oracle.ManagedDataAccess`（.NET Framework 4.8 対応・Oracle Client 導入不要） |
| **対応ライセンス** | `DBAddIn_Oracle.License`（未配置時は 10 分間試用モード予定） |

---

## 🔗 DBAddIn データベース別アドオン・ラインナップ

| フェーズ | アドオン名 | 対象データベース | ページ |
| :---: | :--- | :--- | :---: |
| **Phase 1** | **`DBAddIn_SQLite`** | SQLite（WAL モード） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SQLite) |
| **Phase 1** | **`DBAddIn_SqlServer`** | SQL Server / Express / LocalDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SqlServer) |
| **Phase 1** | **`DBAddIn_PostgreSQL`** | PostgreSQL（＋ TimescaleDB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_PostgreSQL) |
| **Phase 1** | **`DBAddIn_ODBC`** | 汎用 ODBC（Db2 / HANA / 独自 DB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_ODBC) |
| **Phase 2** | **`DBAddIn_MySQL`** | MySQL / MariaDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_MySQL) |
| **Phase 2** | **`DBAddIn_Oracle`** *(本ページ)* | Oracle Database（マネージド単体） | 本ページ |
| **Phase 2** | **`DBAddIn_Access`** | Microsoft Access（`.accdb` / `.mdb`） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Access) |
| **Phase 3** | **`DBAddIn_DuckDB`** | DuckDB（大量波形・Parquet 高速集計） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_DuckDB) |
| **Phase 3** | **`DBAddIn_InfluxDB`** | InfluxDB（時系列ロギング・Grafana 連携） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_InfluxDB) |

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [DBAddIn - Excel データベース連携・トレーサビリティアドイン](https://github.com/Monaca-App/DBAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
