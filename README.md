<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn_Oracle - Oracle Database 連携アドオン

👉 [← DBAddIn 統合本体に戻る](https://github.com/Monaca-App/DBAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-DBAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v0.9.7)-brightgreen.svg)]()

## 📖 概要

**DBAddIn_Oracle** は、Excel データベース連携アドイン **[DBAddIn](https://github.com/Monaca-App/DBAddIn)** 上で動作する **Oracle Database 専用アドオン（`DbAnalysis.Oracle.dll`）** です。

大手製造業や半導体・自動車部品工場の基幹 MES データベースで採用される Oracle Database に対し、 **外部ドライバ動的解決（`Oracle.ManagedDataAccess.dll` 優先／Oracle ODBC 対応、未導入時は `DbEmulator` フォールバック）** により、標準 `.xlsx` ワークシートから VBA マクロ不要で安全に直接連携できます。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは **Active (v0.9.7)** 製品です。  
> [DBAddIn 本体](https://github.com/Monaca-App/DBAddIn) 上で動作する選択購入型アドオン（対応ライセンスファイル：`DBAddIn_Oracle.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作）として提供されます。詳細マニュアルは **[Oracle 取扱説明書](./Manual/Oracle/Oracle取扱説明書.Md)** 、システム設計仕様は **DBAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **外部ドライバ動的解決（`Oracle.ManagedDataAccess` / Oracle ODBC ＋ `DbEmulator` 自動フォールバック）**
   * `Oracle.ManagedDataAccess.dll`（GAC / `Drivers\` 配置時は優先利用）または Oracle ODBC ドライバを動的検出し、未導入時はローカルの `DbEmulator` へ自動フォールバックします。Easy Connect 形式（`host:port/service_name`）等で接続できます。
2. **Oracle 固有方言（`MERGE INTO` Upsert・`FETCH FIRST N ROWS ONLY`・`BLOB`）自動対応**
   * `Db_Upsert` は Oracle 標準の `MERGE INTO` 文へ自動変換。検査成績書 PDF や波形バイナリも `BLOB` カラムへ直接格納できます。
3. **厳格セキュリティ ＆ 監査証跡・オフライン退避キュー継承**
   * DPAPI 暗号化プロファイル・パラメータ化クエリ強制・Read-Only ガード・SHA-256 監査ハッシュ、および LAN 瞬断時の Store & Forward 退避・自動再送により、基幹 MES 連携の要件を満たします。

---

## 🔌 対応コマンド一覧（DBAddIn 共通 15 コマンド）

| コマンド群 | コマンド名 | Oracle Database における主な動作・用途 |
| :--- | :--- | :--- |
| **接続・トランザクション** | `Db_Open` / `Db_Close` / `Db_Begin` / `Db_Commit` / `Db_Rollback` | Oracle Easy Connect / TNS 接続・トランザクション管理 |
| **ノーコード登録・参照** | `Db_Lookup` / `Db_InsertRow` / `Db_Upsert` | 規格マスタ取得、1 行登録、`MERGE INTO` によるシリアル／ロット更新 |
| **抽出・統計・汎用 SQL** | `Db_SelectToRange` / `Db_Query` / `Db_Execute` / `Db_Scalar` | 行数制限付き高速抽出・2 次元配列展開、Read-Only ガード付き参照 |
| **バイナリ・同期** | `Db_InsertBlob` / `Db_SyncQueue` | `BLOB` への画像・波形・PDF 保存、オフライン退避キュー再送 |
| **拡張方言 SQL** | `Db_NativeSql` | 当該 DB 固有の方言 SQL（ストアド・固有構文等）の直接実行 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [DBAddIn](https://github.com/Monaca-App/DBAddIn)（または `TermAddIn` シーケンス統合環境） |
| **接続インタフェース / 必要ドライバ（別途導入）** | **外部 ODBC ドライバ**: **`Oracle in OraClient19Home1`**（Oracle ODBC Driver / Instant Client ODBC パッケージ、Excel と同一ビット数：32bit / 64bit）<br>**正規 .NET ドライバ（優先・任意）**: `Oracle.ManagedDataAccess.dll`（GAC または `Drivers\` フォルダへ配置時は Oracle Client 不要で自動優先接続）<br>**ドライバ未導入時**: ローカル起動中の `DbEmulator` がドライバを自動シミュレート |
| **対応ライセンス** | `DBAddIn_Oracle.License`（未配置時は 10 分間試用モード） |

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
