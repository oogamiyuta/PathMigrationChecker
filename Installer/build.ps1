# 移行パス点検 (無料版) publish手順
# 実行後、Inno Setupで PathMigrationChecker.iss をコンパイルするとインストーラーができる。
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot

Push-Location $root
try {
    dotnet publish PathMigrationChecker.vbproj -c Release -r win-x64 --self-contained false `
        -p:PublishSingleFile=false -p:DebugType=None -p:DebugSymbols=false -o publish
    if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed" }

    # 自動検証も一緒に回す(全合格で終了コード0)
    $proc = Start-Process -FilePath ".\publish\PathMigrationChecker.exe" -ArgumentList "--selftest", "selftest-output" -Wait -PassThru -WorkingDirectory $root
    if ($proc.ExitCode -ne 0) { throw "selftest failed (exit=$($proc.ExitCode))" }

    Write-Host "publish完了: $root\publish"
    Write-Host "次に Inno Setup で Installer\PathMigrationChecker.iss をコンパイルしてください。"
}
finally {
    Pop-Location
}
