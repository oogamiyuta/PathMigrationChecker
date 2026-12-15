# 移行パス点検 (無料版)

NASやHDDへフォルダを移す前に、移行後のフルパスで「長すぎるパス」と
「衝突する名前」を点検するWindowsツールです。点検は読み取り専用で、
ファイルは一切変更しません。

- 言語/環境: VB.NET、.NET 10(net10.0-windows)WinForms、日本語UIのみ
- このリポジトリは無料版です。ライセンスはGPL-3.0です([LICENSE](LICENSE)参照)。
  有料版は別ライセンス(EULA)でBOOTHで販売されます。

## できること

移行元フォルダと移行先パス(未作成の予定パスでも可)を指定すると、
移行後のフルパスで次を基準別に判定して一覧化します。

- Windowsの260文字超過
- Excelの218文字超過(Excelファイルが開けなくなる目安)
- Synologyの名前255バイト(UTF-8)超過(日本語は1文字3バイト)
- 予約名(CON、PRN、AUX、NUL、COM1-9、LPT1-9等)
- 末尾の空白・ピリオド、Windowsで使えない文字
- 全角半角、Unicode正規化(NFC/NFD等)、大文字小文字、末尾の空白/ピリオドの
  違いだけで衝突する名前
- 深すぎる階層(目安の段数は変更可)
- どのフォルダ名を何文字短くすれば、260文字超過が何件直るかの試算
  (短縮後の名前の例付き)
- 問題一覧と短縮試算のCSV書き出し(UTF-8 BOM付き)

## 無料版/有料版の違い

| 機能 | 無料版 | 有料版 |
| --- | --- | --- |
| 1フォルダの点検と一覧 | ○ | ○ |
| CSV書き出し | ○ | ○ |
| 複数移行先の同時試算 | - | ○ |
| 短縮候補の一括適用(プレビュー・元に戻す付き) | - | ○ |
| robocopyログ取り込み | - | ○ |
| 定期再点検(履歴比較) | - | ○ |

無料版では短縮の適用はできません(試算の表示まで)。
名前の変更は、内容を確認したうえで手作業か有料版で行ってください。

## 使い方

1. 移行元フォルダを選びます。
2. 移行先パスを入力します。まだ存在しないパスや、
   `\\server\share\archive\2026` のようなUNCの予定パスでもかまいません。
3. 「点検する」を押すと、問題一覧と短縮試算が出ます。
4. 必要ならCSVに書き出して、移行計画に使ってください。

## 動作環境

- Windows 10 / 11 (64bit)
- .NET 10 Desktop Runtime (x64)

## ビルド手順

.NET 10 SDK が必要です。

```powershell
dotnet build PathMigrationChecker.vbproj -c Release
.\bin\Release\net10.0-windows\PathMigrationChecker.exe --selftest selftest-output
```

`--selftest` は260/218文字の境界、255バイト境界、予約名、衝突判定、
短縮試算、CSV書き出し、実フォルダ点検(読み取り専用)を検証し、
全合格で終了コード0を返します。

## インストーラー

1. `Installer\build.ps1` を実行する(publishとselftest)。
2. Inno Setupで `Installer\PathMigrationChecker.iss` をコンパイルする
   (`Installer\Output\PathMigrationChecker-Setup.exe` ができます)。

## ライセンス

無料版はGPL-3.0です。詳細は [LICENSE](LICENSE) を参照してください。
有料版は別ライセンス(EULA)で提供されます。

外部からのコントリビューション(プルリクエストなど)を取り込む場合は、
有料版への組み込み可否を含め、権利関係の確認が必要になります。
