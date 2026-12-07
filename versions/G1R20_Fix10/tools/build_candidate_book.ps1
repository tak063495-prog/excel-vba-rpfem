param(
    [string]$VersionRoot = "C:\Users\link_\.gemini\antigravity\scratch\excel-vba-rpfem\versions\G1R20_Fix10"
)
$ErrorActionPreference = "Stop"

$repoRoot = Split-Path (Split-Path $VersionRoot -Parent) -Parent
$baseDir = Join-Path (Split-Path $VersionRoot -Parent) "G1R20_Fix4"
$deliveryDir = Join-Path $VersionRoot "delivery"
New-Item -ItemType Directory -Force -Path $deliveryDir | Out-Null

$xlsmPath = Join-Path $deliveryDir "RPFEM_20261207_G1R20_Fix10.xlsm"
$dllPath = Join-Path $deliveryDir "rpfem_native_x64.dll"
$baseXlsm = Join-Path $baseDir "delivery\RPFEM_20261017_G1R20_Fix4.xlsm"
$baseDll = Join-Path $baseDir "delivery\rpfem_native_x64.dll"

Copy-Item -LiteralPath $baseXlsm -Destination $xlsmPath -Force
Copy-Item -LiteralPath $baseDll -Destination $dllPath -Force

$priorExcel = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
if ($priorExcel.Count -gt 0) { throw "Another EXCEL process is running: $($priorExcel -join ',')" }

$basFiles = @(Get-ChildItem (Join-Path $VersionRoot "src\vba\*.bas") | Sort-Object Name)
if ($basFiles.Count -ne 64) { throw "Expected 64 .bas modules, got $($basFiles.Count)" }
$wbCodePath = Join-Path $VersionRoot "src\workbook\ThisWorkbook.code.txt"

function StripAttributes([string]$path) {
    $lines = Get-Content -Encoding UTF8 -LiteralPath $path | Where-Object { $_ -notlike "Attribute VB_*" }
    return ($lines -join "`r`n")
}

$app = $null
$book = $null
$valRec = [ordered]@{
    state = "PREPARING"
    candidate_only = $true
    baseline_workbook_sha256 = (Get-FileHash $baseXlsm -Algorithm SHA256).Hash.ToLowerInvariant()
    dll_sha256 = (Get-FileHash $dllPath -Algorithm SHA256).Hash.ToLowerInvariant()
    standard_modules = 64
    workbook_module_count = 1
    runtime_dll_count = 1
}

try {
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.EnableEvents = $false
    $app.MultiThreadedCalculation.Enabled = $false

    function CompileBook($wb) {
        $wb.Activate()
        $wb.VBProject.VBComponents.Item("RPX_AccuracyNative").CodeModule.CodePane.Show()
        $ctrl = $app.VBE.CommandBars.FindControl(1, 578)
        if ($ctrl.Enabled) { $ctrl.Execute(); Start-Sleep -Milliseconds 300 }
        if ($ctrl.Enabled) { throw "VBA compile failed" }
        $app.VBE.MainWindow.Visible = $false
    }

    function RunMacro($wb, [string]$name, [object[]]$macroArgs = @()) {
        $full = "'" + $wb.Name + "'!" + $name
        switch ($macroArgs.Count) {
            0 { return $app.Run($full) }
            1 { return $app.Run($full, $macroArgs[0]) }
            2 { return $app.Run($full, $macroArgs[0], $macroArgs[1]) }
            default { throw "Too many args" }
        }
    }

    $book = $app.Workbooks.Open($xlsmPath, 0)
    $existing = @()
    foreach ($c in $book.VBProject.VBComponents) {
        if ($c.Type -eq 1) { $existing += $c.Name }
    }
    foreach ($n in $existing) {
        $book.VBProject.VBComponents.Remove($book.VBProject.VBComponents.Item($n))
    }
    foreach ($f in $basFiles) {
        $comp = $book.VBProject.VBComponents.Add(1)
        $comp.Name = $f.BaseName
        $comp.CodeModule.AddFromString((StripAttributes $f.FullName)) | Out-Null
    }
    $wbComp = $book.VBProject.VBComponents.Item("ThisWorkbook")
    if ($wbComp.CodeModule.CountOfLines -gt 0) {
        $wbComp.CodeModule.DeleteLines(1, $wbComp.CodeModule.CountOfLines)
    }
    $wbComp.CodeModule.AddFromString((StripAttributes $wbCodePath)) | Out-Null

    CompileBook $book
    $valRec["compile"] = "PASS"

    RunMacro $book "RPX_Setup" | Out-Null
    $valRec["ordinary_defaults"] = [ordered]@{
        DIRECT_DLL = (RunMacro $book "RPX_Setting" @("DIRECT_DLL", -1))
        ADAPT_PRECISION_FROM_START = (RunMacro $book "RPX_Setting" @("ADAPT_PRECISION_FROM_START", -1))
        ADAPT_C0_WEDGE_AUTO = (RunMacro $book "RPX_Setting" @("ADAPT_C0_WEDGE_AUTO", -1))
        GAP = (RunMacro $book "RPX_Setting" @("GAP", -1))
    }
    if ($valRec["ordinary_defaults"]["DIRECT_DLL"] -ne 0 -or $valRec["ordinary_defaults"]["GAP"] -ne 0.02) {
        throw "Ordinary defaults mismatch"
    }

    RunMacro $book "RPX_Speed2pctPreset" | Out-Null
    $valRec["speed_preset"] = [ordered]@{
        GAP = (RunMacro $book "RPX_Setting" @("GAP", -1))
        QUADRATURE = (RunMacro $book "RPX_Setting" @("QUADRATURE", -1))
        FS_TOL = (RunMacro $book "RPX_Setting" @("FS_TOL", -1))
        DIRECT_DLL = (RunMacro $book "RPX_Setting" @("DIRECT_DLL", -1))
        ADAPT_C0_WEDGE_AUTO = (RunMacro $book "RPX_Setting" @("ADAPT_C0_WEDGE_AUTO", -1))
        ADAPT_PRECISION_FROM_START = (RunMacro $book "RPX_Setting" @("ADAPT_PRECISION_FROM_START", -1))
        ACCURACY_DLL_RECOVERY = (RunMacro $book "RPX_Setting" @("ACCURACY_DLL_RECOVERY", -1))
        LOWER_MODEL_CACHE = (RunMacro $book "RPX_Setting" @("LOWER_MODEL_CACHE", -1))
        TARGET = (RunMacro $book "RPX_Setting" @("TARGET", -1))
        HSD_LINEAR_TRACE = (RunMacro $book "RPX_Setting" @("HSD_LINEAR_TRACE", -1))
        ACCURACY_DLL_UPPER_EQUILIBRATE = (RunMacro $book "RPX_Setting" @("ACCURACY_DLL_UPPER_EQUILIBRATE", -1))
    }
    if ($valRec["speed_preset"]["HSD_LINEAR_TRACE"] -ne 0) { throw "Expected HSD_LINEAR_TRACE=0" }

    RunMacro $book "RPX_G20ImprovementPreset" | Out-Null
    RunMacro $book "RPX_Speed2pctPreset" | Out-Null

    $nativeOk = [bool](RunMacro $book "RPX_NativeAvailable")
    $valRec["runtime_available"] = $nativeOk
    if (-not $nativeOk) { throw "Unified runtime unavailable" }

    $guide = $book.Worksheets.Item("実行案内")
    $guide.Cells.Item(1, 1).Value2 = "G1R20 Fix10 高速化候補（同マシンA/B検証済み）"
    $guide.Cells.Item(4, 1).Value2 = "GAPの標準・合格基準は2%です。2%標準の設定（q8・直接DLL・精度回復）を選択済み。Fix10（Fix9 rc9d ベース、DLL不変更）: (1) 上下界モデル組立のScripting.Dictionaryを廃した直接配列組立（RPX_Conic/RPX_Upper/RPX_Lower）、(2) 双対ガイド後もコンパイル済みモデルを保持し再組立を回避（RPX_Fs・RPX_RefreshUpperドリフト防止）、(3) 精度監査ループのWorksheetFunction.Max COM呼出し廃止と重複エクスポート解消（RPX_AccuracyNative）、(4) RPX_ExactDoubleの16進テーブル化（RPX_Guard）、(5) 既存DLLベクトル演算を用いたHBorderネイティブ化・スカラー錐HBuildHh/ゼロHDPrepare高速化・HSD_LINEAR_TRACE既定0化と非トレース時HBackward省略（RPX_Solve/RPX_HSDPrecision/RPX_UI）。物理式・Davis方針・q8原監査・許容差・根幅条件は不変更。"
    $book.Worksheets.Item("解析結果").Range("A1").Value2 = "G1R20 Fix10 未解析"

    $book.Save()
    $book.Close($false)
    $book = $null

    # Reopen and recompile check
    $book = $app.Workbooks.Open($xlsmPath, 0)
    CompileBook $book
    $valRec["reopen_compile"] = "PASS"
    $reopenedMods = @()
    foreach ($c in $book.VBProject.VBComponents) {
        if ($c.Type -eq 1) { $reopenedMods += $c.Name }
    }
    if ($reopenedMods.Count -ne 64) { throw "Unexpected reopened module count: $($reopenedMods.Count)" }
    $valRec["reopened_hsd_linear_trace"] = (RunMacro $book "RPX_Setting" @("HSD_LINEAR_TRACE", -1))
    $book.Close($false)
    $book = $null
    $valRec["state"] = "PASS"
} catch {
    $valRec["state"] = "FAIL"
    $valRec["error"] = $_.Exception.Message
    throw
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $app) { try { $app.Quit() } catch {}; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }
    Start-Sleep -Milliseconds 500
    $valRec["workbook_sha256"] = (Get-FileHash $xlsmPath -Algorithm SHA256).Hash.ToLowerInvariant()
    $valRec | ConvertTo-Json -Depth 6 | Set-Content -Encoding UTF8 (Join-Path $deliveryDir "WORKBOOK_VALIDATION.json")
}
Write-Host ("BUILD PASS: {0} sha256={1}" -f $xlsmPath, $valRec["workbook_sha256"])
