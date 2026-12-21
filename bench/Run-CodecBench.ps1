# Codec benchmark: times the wire-format encode/decode of large payloads on both sides, outside
# Excel, as an identity JuliaCall would exercise them:
#   C# encode -> bytes -> Julia String + decode -> Julia encode -> bytes -> C# String + decode
# Payloads (rows x cols each): doubles ("V" format today), table (col 1 text, rest doubles: "*"),
# text and text_unicode (short words; "*").
#
#   .\bench\Run-CodecBench.ps1 [-Rows 1000000] [-Cols 10] [-Runs 5] [-Dir <folder>] [-Channel 1.13]
#
# Wire files (hundreds of MB) and results.csv go in -Dir (default %TEMP%\CallFromExcelBench);
# each run also keeps a timestamped copy of results.csv there. Times are medians of -Runs runs
# after a warm-up, each preceded by a full GC.

param(
    [int]$Rows = 1000000,
    [int]$Cols = 10,
    [int]$Runs = 5,
    [string]$Dir = (Join-Path $env:TEMP "CallFromExcelBench"),
    [string]$Channel = ""
)

$ErrorActionPreference = "Stop"
$repo = Split-Path $PSScriptRoot -Parent
$benchProj = Join-Path $repo "dotnet-addin\CallFromExcel.AddIn.Bench"
$exe = Join-Path $benchProj "bin\Release\net48\CallFromExcel.AddIn.Bench.exe"

New-Item -ItemType Directory -Force $Dir | Out-Null
Get-ChildItem $Dir -Filter *.wire | Remove-Item
$csv = Join-Path $Dir "results.csv"
if (Test-Path $csv) { Remove-Item $csv }

Write-Host "Building the C# bench (Release)..."
Push-Location (Join-Path $repo "dotnet-addin")   # for global.json's SDK pin
try {
    dotnet build $benchProj -c Release --nologo -v quiet | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "dotnet build failed" }
} finally { Pop-Location }

Write-Host "`n--- C# encode ($Rows x $Cols) ---"
& $exe encode $Dir $Rows $Cols $Runs
if ($LASTEXITCODE -ne 0) { throw "C# encode step failed" }

Write-Host "`n--- Julia decode + encode ---"
$juliaArgs = @()
if ($Channel) { $juliaArgs += "+$Channel" }
$juliaArgs += @("--startup-file=no", "--threads=auto", "--project=$repo", (Join-Path $PSScriptRoot "codec_bench.jl"), $Dir, $Runs)
& julia @juliaArgs
if ($LASTEXITCODE -ne 0) { throw "Julia step failed" }

Write-Host "`n--- C# decode ---"
& $exe decode $Dir $Rows $Cols $Runs
if ($LASTEXITCODE -ne 0) { throw "C# decode step failed (or a result was wrong)" }

# Summary: median ms per stage, one row per payload and format.
$results = Import-Csv $csv
$stages = "cs_encode", "cs_to_bytes", "jl_from_bytes", "jl_decode", "jl_encode", "cs_from_bytes", "cs_decode"
$table = $results | Group-Object payload, format | ForEach-Object {
    $row = [ordered]@{ payload = $_.Group[0].payload; format = $_.Group[0].format }
    $total = 0.0
    foreach ($s in $stages) {
        $m = ($_.Group | Where-Object stage -eq $s).median_ms
        $row[$s] = $m
        if ($m) { $total += [double]$m }
    }
    $row["total"] = "{0:0.0}" -f $total
    $row["MB_out"] = "{0:0.0}" -f ([double](($_.Group | Where-Object stage -eq "cs_encode").wire_bytes) / 1MB)
    $row["MB_back"] = "{0:0.0}" -f ([double](($_.Group | Where-Object stage -eq "jl_encode").wire_bytes) / 1MB)
    [pscustomobject]$row
}
Write-Host "`n--- Summary: median ms ($Rows x $Cols, $Runs runs) ---"
$table | Format-Table -Property * -AutoSize | Out-String -Width 250 | Out-Host   # -Property *: else only 10 columns

$stamp = Get-Date -Format "yyyyMMdd-HHmm"
Copy-Item $csv (Join-Path $Dir "results-$stamp-$env:COMPUTERNAME.csv")
Write-Host "Results: $csv (copy kept as results-$stamp-$env:COMPUTERNAME.csv)"
