# generate-excel-flowcharts

Excel標準の図形とコネクタを使い、編集可能な業務フローチャートを自動生成するCodexスキルです。

J-SOX、FLO/DOC、内部統制などの業務フローを、画像ではなくExcelネイティブのオブジェクトとして作成します。矢印は図形に接続されたコネクタとして生成されます。

## 主な機能

- 業務プロセス、帳票、判断、システム、複数帳票などをExcel標準図形で生成
- 直線・折れ線コネクタによるフロー接続
- 部門別スイムレーンと内部統制マーカーの配置
- A3横・1ページ幅を基本とした印刷設定
- JSON仕様から再現性のあるExcelファイルを生成

## 必要環境

- Windows
- Microsoft Excelデスクトップ版
- Windows PowerShell 5.1以降
- Codexでスキルとして利用する場合はCodexのスキルディレクトリ

## インストール

```powershell
git clone https://github.com/nishijima-a/generate-excel-flowcharts.git `
  "$env:USERPROFILE\.codex\skills\generate-excel-flowcharts"
```

Codexを再起動または新しいタスクを開き、次のように依頼します。

```text
$generate-excel-flowcharts を使って、販売プロセスの業務フローチャートをExcelで作って
```

## スクリプトを直接実行する

JSON仕様を用意し、次のコマンドを実行します。

```powershell
powershell -ExecutionPolicy Bypass `
  -File .\scripts\generate_excel_flowchart.ps1 `
  -SpecPath .\examples\minimal-sales-flow.json `
  -OutputPath .\sales-flow.xlsx
```

仕様の詳細は [references/spec-format.md](references/spec-format.md) を参照してください。

## 公開データについて

このリポジトリには、設計の参考にした業務記述書や実在企業のExcelファイルは含まれていません。サンプルは架空の一般的な販売プロセスです。

## License

[MIT License](LICENSE)
