# 拡張サンプルガイド：DbAnalysis.Oracle

## 概要
Oracle Database 基幹系 MES 参照・MERGE 連携検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_Oracle.csv`: `DbAnalysis.Oracle` 向けシーケンス定義
* `DB_Oracle.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `11521` / プリセット `MES_LotTracking`）

## 実行手順
1. `DbEmulator.exe` で `DB_Oracle.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `Profile_Oracle` を選択して `DB_Oracle.csv` を実行します。