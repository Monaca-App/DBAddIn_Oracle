# 拡張サンプルガイド：DbAnalysis.Oracle

> **生成AI**: Antigravity (Gemini 4 Carbon (Medium))

## 概要
Oracle Database 基幹系 MES 参照・MERGE 連携検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_Oracle.csv`: `DbAnalysis.Oracle` 向けシーケンス定義
* `DB_Oracle.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `11521` / プリセット `Factory_QC`）
* `DB_Oracle_Profile_Sample.xml`: 接続プロファイルサンプル（書き込み用 `MES_Oracle_Prod` / 閲覧専用 `MES_Oracle_RO`）
* `Oracle_NativeSql_Sample.csv`: `Db_NativeSql` によるプロバイダ固有 SQL サンプル

## 実行手順
1. `DbEmulator.exe` で `DB_Oracle.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `MES_Oracle_Prod` を選択して `DB_Oracle.csv` を実行します。

## 参照ドキュメント・準拠規格

* **最優先参照**: Manual/Apr/DBAddIn/マクロスクリプト取扱説明書.Md
* **個別コマンドリファレンス**: Manual/Apr/DBAddIn/Commands/*.Md（Db_Open, Db_Lookup, Db_Begin, Db_InsertRow, Db_Commit, Db_SyncQueue, Db_SelectToRange, Db_NativeSql, Db_Close）
* **規約マスター**: Apr/rule/サンプル生成規約.md

## システム絶対制約（全製品共通）

* 日本語標準、.csv は **Shift-JIS（CP932・BOM なし）＋ CRLF**、.md / .xml は **UTF-8 with BOM ＋ CRLF** で保存すること。
* PARAM 6 大鉄則、PARAM 行と SEQUENCE 行の **空行 1 行区切り**、独立行コメント原則、正式コマンド名（Db_*）厳守、相対パス厳守。
* 平文パスワード・実トークンの記載は厳禁とし、_Profile_Sample.xml は必ず EncryptedSecret="" で配布すること。

## 対象仕様および接続条件・COMMAND 設計仕様

* **接続・プロファイル前提**: 接続プロファイルひな形 `DB_Oracle_Profile_Sample.xml`（書込用・閲覧専用 `IsReadOnly="true"` の 2 プロファイル対構成、`EncryptedSecret=""` 空文字配布）
* **主要スクリプト**: DB_Oracle.csv（標準トランザクション・退避同期・集計展開フロー）および DB_Oracle.demu.xml（DbEmulator 定義）
* **再現・検証手順**: 上記「実行手順」および Excel サンプルブックの 使い方 シートに準拠。

## 出力チェックリスト・検証要件

* SeqAnalyzer check エラー 0 件、.csv Shift-JIS+CRLF、.demu.xml / _Profile_Sample.xml XML パースエラー 0 件・BackendProfileName 一致、DbEmulator 疎通合格を確認すること。
