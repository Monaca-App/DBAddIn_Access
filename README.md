<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# DBAddIn_Access - Microsoft Access（`.accdb` / `.mdb`）連携アドオン

👉 [← DBAddIn 統合本体に戻る](https://github.com/Monaca-App/DBAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-DBAddIn%20Addon-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Active%20(v0.9.7)-brightgreen.svg)]()

## 📖 概要

**DBAddIn_Access** は、Excel データベース連携アドイン **[DBAddIn](https://github.com/Monaca-App/DBAddIn)** 上で動作する **Microsoft Access（`.accdb` / `.mdb`）専用アドオン（`DbAnalysis.Access.dll`）** です。

既存製造現場で長年運用されてきた Microsoft Access データベース資産（規格台帳・検査実績 DB 等）に対し、標準 `.xlsx` ワークシートから VBA マクロ不要で安全に読み書きできます。既存 Access 運用を継続しながら、将来的に SQL Server や PostgreSQL へ段階移行する際の共通シーケンス基盤としても最適です。

> [!NOTE]
> **公開ステータスおよび利用前提**  
> 本アドオンは **Active (v0.9.7)** 製品です。  
> [DBAddIn 本体](https://github.com/Monaca-App/DBAddIn) 上で動作する選択購入型アドオン（対応ライセンスファイル：`DBAddIn_Access.License`、ライセンス未配置時は 10 分間の期間限定試用モードで動作）として提供されます。詳細マニュアルは **[Access 取扱説明書](./Manual/Access/Access取扱説明書.Md)** 、システム設計仕様は **DBAddIn設計仕様書.md** をご参照ください。

---

## ✨ 主な機能・特徴

1. **既存 `.accdb` / `.mdb` 資産をそのまま自動化ラインへ統合**
   * 現場の共有フォルダやローカル PC 上の Access データベースへ、VBA コーディングなしで規格参照・測定値登録・過去データ抽出を行えます。
2. **将来の基幹 RDB 移行を見据えた共通コマンド設計**
   * 他の `DBAddIn_*` アドオンと完全に同一の 15 コマンド書式で記述できるため、将来 SQL Server / PostgreSQL へ移行する際も接続プロファイルを切り替えるだけでシーケンス資産をそのまま引き継げます。
3. **DPAPI パスワード保護 ＆ Read-Only ガード継承**
   * パスワード付き Access ファイルの認証情報も Windows DPAPI で保護。規格マスタ参照専用プロファイルには Read-Only ガードを設定して誤更新を防止できます。

---

## 🔌 対応コマンド一覧（DBAddIn 共通 15 コマンド）

| コマンド群 | コマンド名 | Microsoft Access における主な動作・用途 |
| :--- | :--- | :--- |
| **接続・トランザクション** | `Db_Open` / `Db_Close` / `Db_Begin` / `Db_Commit` / `Db_Rollback` | ACE OLE DB 経由の `.accdb` / `.mdb` 接続・トランザクション管理 |
| **ノーコード登録・参照** | `Db_Lookup` / `Db_InsertRow` / `Db_Upsert` | 規格マスタ取得、1 行登録、キー一致時の更新／新規登録 |
| **抽出・統計・汎用 SQL** | `Db_SelectToRange` / `Db_Query` / `Db_Execute` / `Db_Scalar` | 抽出結果の 2 次元配列展開、パラメータ化クエリ実行 |
| **バイナリ・同期** | `Db_InsertBlob` / `Db_SyncQueue` | OLE オブジェクト列へのバイナリ保存、退避キュー同期 |
| **拡張方言 SQL** | `Db_NativeSql` | 当該 DB 固有の方言 SQL（ストアド・固有構文等）の直接実行 |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須本体** | [DBAddIn](https://github.com/Monaca-App/DBAddIn)（または `TermAddIn` シーケンス統合環境） |
| **接続インタフェース / 必要ドライバ（別途導入）** | **必要ドライバ（OLE DB）**: **`Microsoft Access Database Engine (ACE OLEDB)`**（`Microsoft.ACE.OLEDB.12.0` / `16.0`、Excel と同一ビット数：32bit / 64bit）<br>**外部 ODBC ドライバ（ODBC 経由時）**: **`Microsoft Access Driver (*.mdb, *.accdb)`**（Excel と同一ビット数）<br>**ドライバ未導入・ビット数不一致時**: ローカル起動中の `DbEmulator` がドライバを自動シミュレート |
| **対応ライセンス** | `DBAddIn_Access.License`（未配置時は 10 分間試用モード） |

---

## 🔗 DBAddIn データベース別アドオン・ラインナップ

| フェーズ | アドオン名 | 対象データベース | ページ |
| :---: | :--- | :--- | :---: |
| **Phase 1** | **`DBAddIn_SQLite`** | SQLite（WAL モード） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SQLite) |
| **Phase 1** | **`DBAddIn_SqlServer`** | SQL Server / Express / LocalDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SqlServer) |
| **Phase 1** | **`DBAddIn_PostgreSQL`** | PostgreSQL（＋ TimescaleDB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_PostgreSQL) |
| **Phase 1** | **`DBAddIn_ODBC`** | 汎用 ODBC（Db2 / HANA / 独自 DB） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_ODBC) |
| **Phase 2** | **`DBAddIn_MySQL`** | MySQL / MariaDB | [詳細を見る](https://github.com/Monaca-App/DBAddIn_MySQL) |
| **Phase 2** | **`DBAddIn_Oracle`** | Oracle Database（マネージド単体） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Oracle) |
| **Phase 2** | **`DBAddIn_Access`** *(本ページ)* | Microsoft Access（`.accdb` / `.mdb`） | 本ページ |
| **Phase 3** | **`DBAddIn_DuckDB`** | DuckDB（大量波形・Parquet 高速集計） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_DuckDB) |
| **Phase 3** | **`DBAddIn_InfluxDB`** | InfluxDB（時系列ロギング・Grafana 連携） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_InfluxDB) |

---

## 🚀 インストール・セットアップ手順

<a href="https://github.com/Monaca-App/DBAddIn_Access/raw/main/Setup/DBAddIn_Access_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`DBAddIn_Access_Setup.zip`](https://github.com/Monaca-App/DBAddIn_Access/raw/main/Setup/DBAddIn_Access_Setup.zip)）が直接ダウンロードされます。展開後、`DbAnalysis.Access\setup.exe`（または `DbAnalysis.Access.Setup.msi`）を実行してください。

> [!IMPORTANT]
> **導入前提**  
> 本エクステンションを利用するには、事前に **[DBAddIn 本体](https://github.com/Monaca-App/DBAddIn)** （`DB.Setup` および `DBAddIn.Setup`）をインストールしておく必要があります。

### 配布アーカイブ（本リポジトリ `Setup/` 配下）

* **アーカイブ**: [`Setup/DBAddIn_Access_Setup.zip`](https://github.com/Monaca-App/DBAddIn_Access/raw/main/Setup/DBAddIn_Access_Setup.zip)（収録内容: `DbAnalysis.Access/setup.exe`, `DbAnalysis.Access/DbAnalysis.Access.Setup.msi`）

### 導入ステップ

1. **Microsoft Excel** および **DB** をすべて終了します。
2. ダウンロードした **`DBAddIn_Access_Setup.zip`** を展開し、 **`DbAnalysis.Access/`** フォルダ内の **`setup.exe`** （または **`DbAnalysis.Access.Setup.msi`** ）を実行します。
   * ※ 管理者権限（UAC 承認）が必要です。Windows SmartScreen の警告が表示された場合は、「詳細情報」→「実行」をクリックして続行してください。
   * ※ 拡張 DLL は `C:\Program Files (x86)\Monaca_App_Store\Monaca Common\` へ、サンプル資材は `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\DBAddIn\Local\Access\` へ配置されます。
3. インストール完了後、Excel（または `DB.exe`）を起動し、接続先 DB 種別から **Microsoft Access** が選択できることを確認します。

### アンインストール手順
* Windows の「設定」>「アプリ」>「インストールされているアプリ」から **`Monaca DbAnalysis.Access`** を選択してアンインストールしてください。

---

## 💳 ライセンス・購入プラン（DBAddIn_Access）

> [!NOTE]
> **試用動作およびオンライン決済について**  
> ライセンス未配置・無効時は、Excel アドイン（`DBAddIn`）・`DB.exe` 単体起動ともに 10 分間の期間限定版として動作します（10 分超過後は未保有機能のみスルー／ロック）。  
> 用途や利用期間に合わせて、一括購入（買い切り）またはサブスクリプション（月額・週額）からお選びいただけます。メールアドレスの誤入力によるライセンス不着を防ぐため、 **事前のメールアドレス確認** を行った上で、 **Stripe** による安全なオンライン決済へご案内いたします（表記価格はすべて税別です）。

| プラン | 価格（税別） | お支払い・お申込み |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥32,000** | [👉 一括購入手続きへ](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_access) |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。中長期のプロジェクトにおすすめです。 | **¥3,000** / 月 | [👉 月額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_access) |
| **週額サブスクリプション**<br>週単位で手軽に利用できるプランです。短期評価や単発テストにおすすめです。 | **¥1,000** / 週 | [👉 週額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=db_access) |

* ※ **ライセンスファイル名**: `DBAddIn_Access.License`
* ※ **推奨配置先**: `%USERPROFILE%\Desktop\Monaca\License\DBAddIn_Access.License`（または `%USERPROFILE%\Desktop\Monaca\DBAddIn_Access.License`、`DbEmulator` と共用可能）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ。ご購入前の `whoami` 確認手順は [DBAddIn 本体 README](https://github.com/Monaca-App/DBAddIn) をご参照ください）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **本体製品ページ**: [DBAddIn - Excel データベース連携・トレーサビリティアドイン](https://github.com/Monaca-App/DBAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: ご要望やお問い合わせは GitHub の Issue までお気軽にご連絡ください。
