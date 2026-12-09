# 拡張サンプルガイド：DbAnalysis.Access

## 概要
Microsoft Access (.accdb/.mdb) 32/64bit ワーカー連携検証 を行うための専用サンプルです。

## 同梱ファイル
* `DB_Access.csv`: `DbAnalysis.Access` 向けシーケンス定義
* `DB_Access.demu.xml`: `DbEmulator` 読込用チャネル定義（ポート `15402` / プリセット `Factory_QC`）
* `DB_Access_Profile_Sample.xml`: 接続プロファイルサンプル（書き込み用 `Access_Line_Log` / 閲覧専用 `Access_Line_Log_RO`）
* `Access_NativeSql_Sample.csv`: `Db_NativeSql` によるプロバイダ固有 SQL サンプル

## 実行手順
1. `DbEmulator.exe` で `DB_Access.demu.xml` を読み込み、チャネルを開始します。
2. `DB.exe` または Excel の `DBAddIn` からプロファイル `Access_Line_Log` を選択して `DB_Access.csv` を実行します。
