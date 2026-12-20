# Keysight 34461A USBTMC マクロスクリプト AI 生成プロンプト

## 目的
Monaca TermAddIn（`TermAddIn_USBTMC` 拡張）向けに、NI-VISA 不要の WinUSB 直接制御で USBTMC / USB488 計測器を制御する CSV マクロスクリプトを生成します。

## 使用可能な USBTMC コマンド（全 12 種）
- `Usb_Scan, <出力先変数>`
- `Usb_Open, <USB VISA リソース>, <タイムアウトms>, [エイリアス]`
- `Usb_Close, [エイリアス]`
- `Usb_Send, <SCPIコマンド>, [タイムアウトms], [エイリアス]`
- `Usb_Receive, <出力先変数>, [タイムアウトms], [エイリアス]`
- `Usb_Query, <SCPIクエリ>, <出力先変数>, [タイムアウトms], [エイリアス]`
- `Usb_ReadBlock, <波形クエリ>, <出力先変数>, [タイムアウトms], [エイリアス]`
- `Usb_ReadStb, <出力先変数>, [タイムアウトms], [エイリアス]`
- `Usb_WaitSrq, <タイムアウトms>, <出力先変数>, [エイリアス]`
- `Usb_Clear, [タイムアウトms], [エイリアス]`
- `Usb_Trigger, [タイムアウトms], [エイリアス]`
- `Usb_Local, [タイムアウトms], [エイリアス]`

## 模擬検証用デフォルトアドレス
- DMM（Keysight 34461A 模擬）: `USB0::0x2A8D::0x0101::MY12345678::INSTR`
- オシロ（Tektronix MSO2024 模擬）: `USB0::0x0699::0x0368::C012345::INSTR`
