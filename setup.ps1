$ErrorActionPreference = "Stop"
$revision = "ebebaba2cd7d8eae108b6712a59a28b5a0f1f9d0"
$downloads = Join-Path $HOME "Downloads"
$qip = Join-Path $downloads "QIP-$revision"
if (!(Test-Path "$qip/alpha_research/src/alpha_research/cli.py")) {
    $archive = Join-Path $env:TEMP ("qip-" + [guid]::NewGuid() + ".zip")
    try {
        Invoke-WebRequest -UseBasicParsing "https://github.com/Gunin-Midha/QIP/archive/$revision.zip" -OutFile $archive
        Expand-Archive -LiteralPath $archive -DestinationPath $downloads -Force
    } finally {
        if (Test-Path $archive) { Remove-Item -LiteralPath $archive }
    }
}
py -m pip install requests openpyxl keyring pandas numpy scipy pyyaml
if ($LASTEXITCODE -ne 0) { throw "Python dependency installation failed." }
Write-Host "Ready. Run: py .\run_pipeline.py --parallel 24"
