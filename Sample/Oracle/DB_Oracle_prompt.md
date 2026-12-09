# 拡張サンプルガイド：DbAnalysis.Oracle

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
