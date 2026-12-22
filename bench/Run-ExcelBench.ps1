# Excel end-to-end benchmark: times JuliaCall on large ranges in a hidden Excel, split into stages
# by diagnostic functions (dotnet-addin\CallFromExcel.AddIn\src\JuliaCallDiag.cs).
#
#   .\bench\Run-ExcelBench.ps1 [-Rows 1000000] [-Cols 10] [-Runs 3] [-Function identity]
#                              [-Payloads doubles,table,text,text_unicode] [-Formats text,binary]
#                              [-Dir <folder>]
#
# For each payload, a rows x cols range of values is built on a sheet (by formulas, then converted to
# values), and each of these formulas is entered in an empty sheet and timed by Range.Calculate():
#   input     =JuliaDiagInputOnly(range)      Excel reading the range into XLOPERs + Excel-DNA's
#                                             conversion to object[,] (the argument side only)
#   ref       =range                          a plain spilled reference, no add-in: Excel reading the
#                                             source cells + writing the spill
#   seq       =SEQUENCE(rows,cols)            Excel writing a spill of numbers, reading nothing
#   echo      =JuliaDiagEcho(range)           input + output conversion + spill, no encoding, no Julia
#   replay    =JuliaDiagReplay()              Excel-DNA's object[,] -> XLOPER conversion + spill, no
#                                             input (the array is kept beforehand by JuliaDiagStore)
#   diag_<variant>      (one per -Formats entry: a wire format, picked by JuliaDiagSetWireFormat,
#                        then optionally -fullgc or -nogc: Julia's collection after big calls,
#                        young by default; and -encgc: collections allowed during Julia's binary
#                        encode - e.g. -Formats text,binary,binary-fullgc,binary-encgc)
#             =JuliaCallDiagTimed(f, range)   input + JuliaCall's encode/HTTP/decode, which it reports
#                                             (encode, http, decode), then Julia's own timing (_jl_body,
#                                             _jl_decode, _jl_call, _jl_encode, _jl_gc, _jl_handler) and
#                                             _transfer = http - handler; no output conversion or spill
#   juliacall_<format>  =JuliaCall(f, range)  the real thing
# Derived:
#   read    = ref - seq      Excel reading the source cells (exact for numbers)
#   dna_out = replay - seq   Excel-DNA's output conversion (exact for numbers; for text an
#                            overestimate, as a spill of strings costs Excel more than one of numbers)
#   ours_<format> = juliacall_<format> - input - replay   encode + HTTP (incl. Julia) + decode
# Times are medians of -Runs runs after the first calculation (on entry), which is not counted.
#
# Uses the add-in in dotnet-addin\dist (build the add-in in Release first) and the Julia code of
# this working copy (--project=<repo>). Starts and ends its own Excel; any other Excel is untouched.
# Results go to <Dir>\excel-results-<timestamp>-<computer>.csv (default %TEMP%\CallFromExcelBench).

param(
    [int]$Rows = 1000000,
    [int]$Cols = 10,
    [int]$Runs = 3,
    [string]$Function = "identity",
    [string[]]$Payloads = @("doubles", "table", "text", "text_unicode"),
    [string[]]$Formats = @("text", "binary"),
    [string]$Dir = (Join-Path $env:TEMP "CallFromExcelBench")
)

$ErrorActionPreference = "Stop"
$scriptStart = Get-Date
# Via powershell -File, -Payloads a,b arrives as one string "a,b".
$Payloads = @($Payloads | ForEach-Object { $_ -split "," })
$Formats = @($Formats | ForEach-Object { $_ -split "," })
if ($Cols -gt 26) { throw "-Cols must be at most 26" }
$repo = Split-Path $PSScriptRoot -Parent
$xll = Join-Path $repo "dotnet-addin\dist\CallFromExcel.AddIn64-packed.xll"
if (-not (Test-Path $xll)) { throw "Add-in not found: $xll" }
New-Item -ItemType Directory -Force $Dir | Out-Null

Add-Type -Namespace Win32 -Name User32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint processId);'
# Keep the PC from sleeping while this runs (a run takes 20+ minutes; an idle sleep once froze one
# for an hour). Only for this process, and only while it runs: no power setting is changed.
Add-Type -Namespace Win32 -Name Power -MemberDefinition '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint esFlags);'
[void][Win32.Power]::SetThreadExecutionState([uint32]"0x80000001")   # ES_CONTINUOUS | ES_SYSTEM_REQUIRED
$failed = $true

# Excel rejects COM calls while busy (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER): retry.
function Retry([scriptblock]$Call) {
    for ($i = 0; $i -lt 300; $i++) {
        try { return & $Call }
        catch {
            if ($_.Exception.Message -notmatch "0x80010001|0x8001010A|rejected") { throw }
            Start-Sleep -Milliseconds 200
        }
    }
    throw "Excel stayed busy"
}

$clock = [Diagnostics.Stopwatch]::StartNew()
function Step([string]$msg) { Write-Host ("[{0,6:0.0}s] {1}" -f $clock.Elapsed.TotalSeconds, $msg) }

# A formula making the payload's values, spilling rows x cols from A1 (table: two formulas).
function Get-PayloadFormulas([string]$name) {
    $r = $Rows; $c = $Cols
    $letters = (1..12 | ForEach-Object { "CHAR(96+RANDARRAY($r,$c,1,26,TRUE))" }) -join "&"
    $words = "LEFT($letters,RANDARRAY($r,$c,3,12,TRUE))"
    switch ($name) {
        "doubles" { return @{ A1 = "=RANDARRAY($r,$c)" } }
        "table" { return @{ A1 = "=""Item""&TEXT(SEQUENCE($r),""0000000"")"; B1 = "=RANDARRAY($r,$($c - 1))" } }
        "text" { return @{ A1 = "=$words" } }
        # About a quarter of the words contain a q, so get an e-acute (non-ASCII) instead.
        "text_unicode" { return @{ A1 = "=SUBSTITUTE($words,""q"",UNICHAR(233))" } }
        default { throw "unknown payload $name" }
    }
}

function Measure-Formula($ws, [string]$formula, [int]$runs) {
    $cell = Retry { $ws.Range("A1") }
    Retry { [void]$ws.Cells.Clear() }
    Retry { $cell.Formula2 = $formula }          # first calculation, not counted
    $times = @()
    $values = @()
    for ($i = 0; $i -lt $runs; $i++) {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        Retry { $cell.Calculate() }
        $times += $sw.Elapsed.TotalMilliseconds
        $values += [string](Retry { $cell.Text })
    }
    $sorted = $times | Sort-Object
    $spill = $cell.SpillingToRange
    $size = if ($spill) { "{0}x{1}" -f $spill.Rows.Count, $spill.Columns.Count } else { "1x1" }
    $cornerValue = Retry { $cell.Value2 }
    return [pscustomobject]@{ median = $sorted[[int][math]::Floor($sorted.Count / 2)]; values = $values; size = $size; text = $values[-1]; corner = $cornerValue }
}

function Get-Median([double[]]$v) { if (-not $v) { return $null }; $s = $v | Sort-Object; return $s[[int][math]::Floor($s.Count / 2)] }

$excel = New-Object -ComObject Excel.Application
$excelPid = [uint32]0
[void][Win32.User32]::GetWindowThreadProcessId([System.IntPtr]$excel.Hwnd, [ref]$excelPid)
$excel.Visible = $false
$excel.DisplayAlerts = $false
$results = @()
$juliaPid = 0
try {
    Step "RegisterXLL"
    if (-not (Retry { $excel.RegisterXLL($xll) })) { throw "RegisterXLL failed: $xll" }
    Step "Workbooks.Add"
    $wb = Retry { $excel.Workbooks.Add() }
    $out = Retry { $wb.Worksheets.Item(1) }
    Retry { $out.Name = "Out" }
    Retry { $excel.Calculation = -4135 }         # manual: only the timed cell calculates

    Step "Launching Julia (--project=$repo)"
    $launch = Retry { $out.Range("A1") }
    Retry { $launch.Formula2 = "=JuliaLaunch(FALSE,TRUE,""--project=$repo"",,,120)" }
    $launchText = Retry { $launch.Text }
    Step "JuliaLaunch returned: $launchText"
    if ($launchText -match "^#|rror") { throw "JuliaLaunch failed: $launchText" }
    $ver = Retry { $excel.Evaluate('JuliaEval("string(VERSION)")') }
    $threads = Retry { $excel.Evaluate('JuliaEval("Threads.nthreads()")') }
    # Julia does not exit when its Excel does: the finally block ends it.
    $juliaPid = [int](Retry { $excel.Evaluate('JuliaEval("getpid()")') })
    Step "Julia $ver, $threads threads, PID $juliaPid"
    Retry { [void]$out.Cells.Clear() }

    foreach ($p in $Payloads) {
        Write-Host "`n--- $p ($Rows x $Cols) ---"
        $data = Retry { $wb.Worksheets.Add() }
        Retry { $data.Name = "Data" }
        $formulas = Get-PayloadFormulas $p
        Step "building payload"
        foreach ($k in $formulas.Keys) { $f = $formulas[$k]; $c = Retry { $data.Range($k) }; Retry { $c.Formula2 = $f } }
        $address = "A1:" + [char](64 + $Cols) + $Rows
        $block = $data.Range($address)   # not via Retry: its output would enumerate the Range into cells
        # Formulas -> values. Not by Copy + PasteSpecial: the clipboard hangs in a hidden Excel.
        Step "converting to values"
        $values = $block.Value2
        Retry { [void]$block.Clear() }
        $block.Value2 = $values
        $values = $null
        Step "payload ready"
        $ref = "Data!$address"
        $corner = Retry { $data.Range("A1").Value2 }

        $row = [ordered]@{ payload = $p; rows = $Rows; cols = $Cols; func = $Function }
        $tests = [ordered]@{
            input     = "=JuliaDiagInputOnly($ref)"
            ref       = "=$ref"
            seq       = "=SEQUENCE($Rows,$Cols)"
            echo      = "=JuliaDiagEcho($ref)"
            replay    = "=JuliaDiagReplay()"
        }
        # diag and juliacall once per wire format, e.g. diag_text, juliacall_binary.
        foreach ($f in $Formats) {
            $tests["diag_$f"] = "=JuliaCallDiagTimed(""$Function"",$ref)"
            $tests["juliacall_$f"] = "=JuliaCall(""$Function"",$ref)"
        }
        $bottomRight = Retry { $data.Range("$([char](64 + $Cols))$Rows").Value2 }
        foreach ($t in $tests.Keys) {
            Step "$t"
            if ($t -match "^(diag|juliacall)_(.+)$") {
                # A variant: a wire format, then optionally -fullgc or -nogc for Julia's collection
                # after big calls (CallFromExcel._idle_gc_mode; young by default).
                $variant = $matches[2]
                $f = $variant.Split("-")[0]
                $gc = if ($variant -match "-fullgc") { "full" } elseif ($variant -match "-nogc") { "off" } else { "young" }
                $set = Retry { $excel.Evaluate("JuliaDiagSetWireFormat(""$f"")") }
                if ($set -ne $f) { throw "JuliaDiagSetWireFormat(""$f"") returned $set" }
                $setGc = Retry { $excel.Evaluate("JuliaEval(""begin CallFromExcel._idle_gc_mode[] = :$gc; string(CallFromExcel._idle_gc_mode[]) end"")") }
                if ($setGc -ne $gc) { throw "setting CallFromExcel._idle_gc_mode to :$gc returned $setGc" }
                # -encgc: collections allowed during the binary encode (CallFromExcel._encode_gc_off).
                $encOff = if ($variant -match "-encgc") { "false" } else { "true" }
                $setEnc = Retry { $excel.Evaluate("JuliaEval(""begin CallFromExcel._encode_gc_off[] = $encOff; string(CallFromExcel._encode_gc_off[]) end"")") }
                if ($setEnc -ne $encOff) { throw "setting CallFromExcel._encode_gc_off to $encOff returned $setEnc" }
            }
            if ($t -eq "replay") {
                # Setup, not timed: JuliaDiagStore keeps the converted argument for JuliaDiagReplay.
                $s = Retry { $out.Range("A1") }
                Retry { [void]$out.Cells.Clear() }
                Retry { $s.Formula2 = "=JuliaDiagStore($ref)" }
            }
            $m = Measure-Formula $out $tests[$t] $Runs
            $row[$t] = [math]::Round($m.median, 1)
            Write-Host ("  {0,-10} {1,9:0.0} ms   {2,-12} {3}" -f $t, $m.median, $m.size, ($m.text -replace "^(.{60}).*", '$1...'))
            if ($t -like "diag_*" -and $m.text -notmatch "encode=") { throw "$t failed: $($m.text)" }
            if ($t -like "diag_*") {
                foreach ($part in "encode", "http", "decode") {
                    $ms = $m.values | ForEach-Object { if ($_ -match "$part=([0-9.]+)ms") { [double]$matches[1] } }
                    $row["$($t)_$part"] = Get-Median $ms
                }
                # Julia's own timing of the request (X-CallFromExcel-Timing), after "julia:".
                foreach ($part in "body", "decode", "call", "encode", "gc", "count", "alloc", "write", "handler") {
                    $ms = $m.values | ForEach-Object { if ($_ -match "julia:[^|]*\b$part=([0-9.]+)") { [double]$matches[1] } }
                    $row["$($t)_jl_$part"] = Get-Median $ms
                }
                # The add-in's side of the request (JuliaHttpClient.LastClientTiming), after "client:".
                foreach ($part in "write", "wait", "read") {
                    $ms = $m.values | ForEach-Object { if ($_ -match "client:.*\b$part=([0-9.]+)") { [double]$matches[1] } }
                    $row["$($t)_cl_$part"] = Get-Median $ms
                }
                # HTTP time not spent in Julia's handler: transfer both ways + HTTP.jl's own work.
                $tr = $m.values | ForEach-Object {
                    if ($_ -match "http=([0-9.]+)ms" ) { $h = [double]$matches[1]; if ($_ -match "handler=([0-9.]+)") { $h - [double]$matches[1] } }
                }
                $row["$($t)_transfer"] = Get-Median $tr
            }
            if ($t -notlike "input" -and $t -notlike "diag_*") {
                if ($m.size -ne "${Rows}x${Cols}") { throw "$t returned $($m.size) ($($m.text)), expected ${Rows}x${Cols}" }
                if ($t -ne "seq") {
                    if ($m.corner -ne $corner) { throw "$t top-left is '$($m.corner)', expected '$corner'" }
                    $br = Retry { $out.Range("$([char](64 + $Cols))$Rows").Value2 }
                    if ($br -ne $bottomRight) { throw "$t bottom-right is '$br', expected '$bottomRight'" }
                }
            }
        }
        $row["read"] = [math]::Round($row.ref - $row.seq, 1)
        $row["dna_out"] = [math]::Round($row.replay - $row.seq, 1)
        foreach ($f in $Formats) { $row["ours_$f"] = [math]::Round($row["juliacall_$f"] - $row.input - $row.replay, 1) }
        # Let go of the array JuliaDiagStore kept.
        $s = Retry { $out.Range("A1") }
        Retry { [void]$out.Cells.Clear() }
        Retry { $s.Formula2 = "=JuliaDiagStore(0)" }
        $results += [pscustomobject]$row
        Retry { [void]$out.Cells.Clear() }
        Retry { [void]$data.Delete() }
    }
    $failed = $false
} finally {
    try { $excel.Quit() } catch {}
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    # An automation-started Excel with ExcelDna.IntelliSense 1.9 loaded does not exit after Quit()
    # (and would keep dist's XLL locked): end it. Only ever the Excel started above.
    if ($excelPid -ne 0) {
        $process = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($process -and -not $process.WaitForExit(5000)) { Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue }
    }
    # After a failure, say whether Julia was still running, and leave it so its window shows why.
    $juliaRoots = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | Where-Object {
        $_.CreationDate -ge $scriptStart -and $_.CommandLine -match "@CallFromExcel[\\/]+StartUp_" })
    if ($failed) {
        Write-Host ("Failed. Julia processes from this run still running: " + $(if ($juliaRoots) { "yes (left running: see its window)" } else { "none" }))
        $juliaRoots = @()
    }
    # The Julia that JuliaLaunch started: every process created since this script started whose
    # command line runs JuliaLaunch's startup script (StartUp_<n>.jl - with juliaup, its
    # julialauncher.exe), and their child processes. (Julia's own getpid(), via JuliaEval, was
    # not always the process left running.)
    $roots = $juliaRoots
    $all = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue)
    $doomed = @($roots | ForEach-Object { $_.ProcessId })
    do {
        $more = @($all | Where-Object { $_.ParentProcessId -in $doomed -and $_.ProcessId -notin $doomed -and $_.CreationDate -ge $scriptStart } | ForEach-Object { $_.ProcessId })
        $doomed += $more
    } while ($more.Count -gt 0)
    foreach ($id in $doomed) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
}

Write-Host "`n--- Summary: median ms ($Runs runs; read = ref - seq, dna_out = replay - seq, ours_<format> = juliacall_<format> - input - replay) ---"
$results | Format-Table -Property * -AutoSize | Out-String -Width 250 | Out-Host
$stamp = Get-Date -Format "yyyyMMdd-HHmm"
$csv = Join-Path $Dir "excel-results-$stamp-$env:COMPUTERNAME.csv"
$results | Export-Csv $csv -NoTypeInformation
Write-Host "Results: $csv"
