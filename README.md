<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# TermAddIn_USBTMC - USB 計測器（USBTMC / USB488）通信エクステンション

👉 [← TermAddIn 統合本体に戻る](https://github.com/Monaca-App/TermAddIn)  
👉 [← Monaca アプリ工房（トップ）に戻る](https://github.com/Monaca-App/store)

---

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-TermAddIn%20Extension-orange.svg)]()
[![Status](https://img.shields.io/badge/Status-Released-brightgreen.svg)]()

## 📖 概要

**TermAddIn_USBTMC** は、Excel 総合通信アドイン **TermAddIn** 上で動作する **USB 接続計測器向け USBTMC（USB Test & Measurement Class Rev 1.0 / USB488）通信専用エクステンション（`TermAnalysis.Usbtmc`）** です。

NI-VISA や Keysight IO Libraries などの巨大な外部 VISA ドライバ・ランタイムを一切インストールすることなく、Windows 標準の **WinUSB（`winusb.dll` / `setupapi.dll`）直接制御** だけで USB 接続のデジタルマルチメータ（DMM）、オシロスコープ、直流電源、ファンクションジェネレータ等を Excel ワークシート上から直接自動制御できます。

VBA マクロを一切記述することなく、 **標準の `.xlsx`（マクロ無効ブック）形式のまま SCPI コマンド送受信・測定値のセル自動展開・IEEE 488.2 バイナリブロック波形取得・SRQ / STB 監視** を実現します。また、 **[GpibAddIn](https://github.com/Monaca-App/GpibAddIn)** の `TermVisaSessionProvider` から `USB0::0xVID::0xPID::SERIAL::INSTR` 形式で透過的に呼び出すことも可能です。

> [!NOTE]
> **利用前提およびライセンス体系**  
> 本エクステンションは [TermAddIn 本体](https://github.com/Monaca-App/TermAddIn) 上で動作する選択購入型の独立エクステンションとして提供しています。  
> ライセンスは **`TermAddIn_Usbtmc` 個別ライセンス（一括 ¥32,000 / 月額 ¥3,000 / 週額 ¥1,000・税別）** です（ライセンス未配置時は 10 分間の期間限定試用モードで動作します）。

---

## ✨ 主な機能・特徴

1. **NI-VISA・外部 IO ライブラリ一切不要（Windows 標準 WinUSB 直接制御）**
   * `setupapi.dll` / `winusb.dll` を用いた USBTMC Rev 1.0 / USB488 バルク転送（12 バイトヘッダ・`bTag` 管理・4 バイト境界パディング・EOM 制御）をマネージド C# 内で完結させ、Excel 32bit / 64bit 双方で安定稼働します。
2. **VISA リソース文字列自動スキャン ＆ エイリアス別マルチセッション管理**
   * `Usb_Scan` で接続中の USBTMC 計測器を自動列挙し、`USB0::0x2A8D::0x1301::MY59001234::INSTR` 形式の標準 VISA リソース文字列で識別。複数台の USB 計測器をエイリアス名で同時管理できます。
3. **USB488 制御（STB 読取・SRQ 待機・Trigger・Clear・Local）＆ IEEE 488.2 バイナリブロック取得**
   * `Usb_ReadStb` / `Usb_WaitSrq` / `Usb_Trigger` / `Usb_Clear` / `Usb_Local` により GPIB 相当の計測制御を実現。さらに `Usb_ReadBlock` でオシロスコープ波形・画面キャプチャ（`#<d><len><data>`）をファイル保存または HEX 格納できます。
4. **オフライン模擬モード標準搭載（実機なしで即座に検証可能）**
   * 仮想 USBTMC 計測器（Keysight `34461A` DMM・Tektronix `MSO2024` オシロスコープ）を標準内蔵。実機が手元にないノート PC 環境でも、SCPI 応答・模擬波形ブロック・SRQ/STB 制御を 100% 検証できます。
5. **`GpibAddIn` からの `USB0::...::INSTR` 透過連携対応**
   * [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) のバックエンドとして「TermAddIn 経由（VISA レス）」を選択すると、`USB0::...::INSTR` リソースを自動的に本エクステンションへ橋渡しし、既存 GPIB/VISA シーケンス資産から USB 計測器をシームレスに制御できます。

---

## 🖥️ GUI 画面の構成と操作方法

TermAddIn メイン画面の **[通信モード(M)]** で **USBTMC (USB 計測器)** を選択し、 **[通信ポート(C)] ➔ [プロパティ(P)]** を開くと、本エクステンション専用の **「USBTMC」タブ** が表示されます。

* **USB 計測器スキャン・接続設定**: 接続中の USBTMC デバイス自動検出、VISA リソース文字列（`USB0::0xVID::0xPID::SERIAL::INSTR`）選択、タイムアウト設定（既定 `5000` ms）、終端文字（`LF` / `CRLF`）設定、およびオフライン模擬モード切替を行えます。
* **1 クリック `*IDN?` 疎通テスト**: 設定画面上から直接 `*IDN?` を送信して応答を確認できます。
* **詳細マニュアル**: 各設定項目および全 12 コマンドの詳細は、 **[USBTMC アドイン取扱説明書](./Manual/USBTMC/USBTMC取扱説明書.Md)** を参照してください。

---

## 🔌 提供コマンド一覧（`Usb_*` 全 12 コマンド）

※ SCPI 固有の命令（`*OPC?` 完了待機や `SYST:ERR?` チェック等）は [GpibAddIn](https://github.com/Monaca-App/GpibAddIn) や LXI 拡張と同様に CSV マクロスクリプト（ミニシーケンス）側で柔軟に構成する言語非依存設計です。

| コマンド名 | 主な役割・用途 |
| :--- | :--- |
| **`Usb_Scan`** | 接続中の USBTMC 計測器（およびオフライン模擬機器）を列挙し、VISA リソース文字列一覧を取得 |
| **`Usb_Open`** | ライセンス検証後、指定 VISA リソース文字列またはデバイスインデックスへ接続しエイリアス登録 |
| **`Usb_Close`** | 指定エイリアス（または既定セッション）の USBTMC 接続を安全に切断・解放 |
| **`Usb_Send`** | SCPI / ASCII コマンド文字列を USBTMC Bulk-OUT で送信（応答待機なし） |
| **`Usb_Receive`** | 送信を伴わず USBTMC Bulk-IN で 1 メッセージ受信し、結果セルおよび共通ワークバッファへ格納 |
| **`Usb_Query`** | コマンド送信＋応答受信を一括実行し、結果セル・共通ワークバッファ・指定変数へ格納 |
| **`Usb_ReadBlock`** | IEEE 488.2 Definite-Length Block（オシロ波形・画面データ等）を受信しファイル保存または HEX 格納 |
| **`Usb_ReadStb`** | USB488 `READ_STATUS_BYTE`（または `*STB?`）でステータスバイト（STB）を取得 |
| **`Usb_WaitSrq`** | サービスリクエスト（SRQ / RQS ビット）の発生を指定タイムアウトまで待機 |
| **`Usb_Clear`** | デバイスクリア（`INITIATE_CLEAR` / `*CLS`）を送出し、入出力バッファとエラーキューを初期化 |
| **`Usb_Trigger`** | USB488 `TRIGGER`（または `*TRG`）を送出し、計測トリガを発火 |
| **`Usb_Local`** | リモートロック解除（`REN_CONTROL` / `GO_TO_LOCAL`）を行い、フロントパネル操作へ復帰 |

---

## 📦 同梱サンプル資材（`Sample/USBTMC/`）

実機なし（オフライン模擬モード）でも即座に動作確認できるサンプル CSV マクロおよび計測器仕様書 PDF からのコマンド定義自動生成 AI プロンプトを同梱しています（インストール時は `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\TermAddIn\USB\USBTMC\` へ配置されます）。

| 対象機種 | サンプルマクロ（CSV） | AI 自動生成プロンプト |
| :--- | :--- | :--- |
| **Keysight 34461A** （Truevolt DMM / USBTMC） | [`Keysight_34461A_USBTMC.csv`](./Sample/USBTMC/Keysight_34461A_USBTMC.csv) | [`Keysight_34461A_USBTMC_prompt.md`](./Sample/USBTMC/Keysight_34461A_USBTMC_prompt.md) |

---

## 💻 動作環境・システム要件

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須アドイン** | [TermAddIn](https://github.com/Monaca-App/TermAddIn) (Excel VSTO アドイン) |
| **ランタイム** | .NET Framework 4.8 / Visual Studio 2010 Tools for Office Runtime（※ NI-VISA 不要） |
| **インターフェース** | USB 2.0 / 3.0（Windows 標準 WinUSB ドライバ対応 USBTMC / USB488 計測器、または内蔵オフライン模擬） |
| **対応規格** | USBTMC Rev 1.0 / USB488 Subclass / IEEE 488.2 Definite-Length Block / VISA リソース書式 `USB0::...::INSTR` |

---

## 🚀 インストール・セットアップ手順

<a href="https://github.com/Monaca-App/TermAddIn_USBTMC/raw/main/Setup/TermAddIn_USBTMC_Setup.zip" title="クリックするとセットアッププログラム一式をダウンロードします">
  <img src="images/Monaca_app_get.jpg" width="140" alt="プログラム（入手）" />
</a>

> 上記の **「プログラム（入手）」アイコン** をクリックすると、セットアッププログラム一式（[`TermAddIn_USBTMC_Setup.zip`](https://github.com/Monaca-App/TermAddIn_USBTMC/raw/main/Setup/TermAddIn_USBTMC_Setup.zip)）が直接ダウンロードされます。展開後、`TermAnalysis.Usbtmc\setup.exe`（または `TermAnalysis.Usbtmc.Setup.msi`）を実行してください。

> [!IMPORTANT]
> **導入前提**  
> 本エクステンションを利用するには、事前に **[TermAddIn 本体](https://github.com/Monaca-App/TermAddIn)** （`Term.Setup` および `TermAddIn.Setup`）をインストールしておく必要があります。

### 配布アーカイブ（本リポジトリ `Setup/` 配下）

* **アーカイブ**: [`Setup/TermAddIn_USBTMC_Setup.zip`](https://github.com/Monaca-App/TermAddIn_USBTMC/raw/main/Setup/TermAddIn_USBTMC_Setup.zip)（収録内容: `TermAnalysis.Usbtmc/setup.exe`, `TermAnalysis.Usbtmc/TermAnalysis.Usbtmc.Setup.msi`）

### 導入ステップ

1. **Microsoft Excel** および **Term** をすべて終了します。
2. ダウンロードした **`TermAddIn_USBTMC_Setup.zip`** を展開し、 **`TermAnalysis.Usbtmc/`** フォルダ内の **`setup.exe`** （または **`TermAnalysis.Usbtmc.Setup.msi`** ）を実行します。
   * ※ 管理者権限（UAC 承認）が必要です。Windows SmartScreen の警告が表示された場合は、「詳細情報」→「実行」をクリックして続行してください。
   * ※ 拡張 DLL は共通インストール先（`C:\Program Files (x86)\Monaca_App_Store\Monaca Common\`）へ配置され、サンプル資材が `C:\Program Files (x86)\Monaca_App_Store\Monaca Sample\TermAddIn\USB\USBTMC\` へ導入されます。
3. インストール完了後、Excel（または `Term.exe`）を起動し、メイン画面の **`[通信モード]`** メニューから **`USBTMC`** が選択できることを確認します。

### アンインストール手順
* Windows の「設定」>「アプリ」>「インストールされているアプリ」（または「コントロールパネル」の「プログラムと機能」）から **`Monaca TermAnalysis.Usbtmc`** を選択してアンインストールしてください。

---

## 💳 ライセンス・購入プラン（TermAddIn_USBTMC）

> [!NOTE]
> **試用動作およびオンライン決済について**  
> ライセンス未配置・無効時は、Excel アドイン（`TermAddIn`）・`Term.exe` 単体起動ともに 10 分間の期間限定版として動作します（10 分超過後は未保有機能のみスルー／ロック）。  
> 用途や利用期間に合わせて、一括購入（買い切り）またはサブスクリプション（月額・週額）からお選びいただけます。メールアドレスの誤入力によるライセンス不着を防ぐため、 **事前のメールアドレス確認** を行った上で、 **Stripe** による安全なオンライン決済へご案内いたします（表記価格はすべて税別です）。

| プラン | 価格（税別） | お支払い・お申込み |
| :--- | :---: | :---: |
| **一括購入（買い切りライセンス）**<br>無期限で永続利用できるライセンスです。 | **¥32,000** | [👉 一括購入手続きへ](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=usbtmc) |
| **月額サブスクリプション**<br>月単位で利用できる定期プランです。中長期のプロジェクトにおすすめです。 | **¥3,000** / 月 | [👉 月額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=usbtmc) |
| **週額サブスクリプション**<br>週単位で手軽に利用できるプランです。短期評価や単発テストにおすすめです。 | **¥1,000** / 週 | [👉 週額プランに申し込む](https://stripe-license-generator.y-nakai-5a3.workers.dev/?target=usbtmc) |

* ※ **ライセンスファイル名**: `TermAddIn_Usbtmc.License`
* ※ **推奨配置先**: `%USERPROFILE%\Desktop\Monaca\License\TermAddIn_Usbtmc.License`（または `%USERPROFILE%\Desktop\Monaca\TermAddIn_Usbtmc.License`）
* ※ **ライセンス形態**: 1 ユーザー / 1 PC（ノードロック方式：`PC名` および `ログインユーザー名` に紐づけ。ご購入前の `whoami` 確認手順は [TermAddIn 本体 README](https://github.com/Monaca-App/TermAddIn) をご参照ください）

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](https://github.com/Monaca-App/store)
* **親プロジェクト**: [TermAddIn](https://github.com/Monaca-App/TermAddIn)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: 不具合報告や機能要望は、GitHub の Issue までお気軽にお寄せください。
