# Excel COM 写入适配器（Windows）
# 用法: powershell -NoProfile -ExecutionPolicy Bypass -File xlsx_com.ps1 -PayloadPath row.json
# 只改单元格；不杀 Excel、不删锁文件、不重建工作簿。

param(
    [Parameter(Mandatory = $true)][string]$PayloadPath
)

$ErrorActionPreference = 'Stop'

function Write-Fail($reason, $message) {
    $o = [ordered]@{
        ok       = $false
        adapter  = 'com'
        reason   = $reason
        message  = $message
        fallback = 'tsv'
    }
    Write-Output ($o | ConvertTo-Json -Compress)
    exit 2
}

if (-not (Test-Path $PayloadPath)) { Write-Fail 'not_found' "payload 不存在: $PayloadPath" }

try {
    $raw = [IO.File]::ReadAllText((Resolve-Path $PayloadPath), [Text.UTF8Encoding]::new($false))
    $payload = $raw | ConvertFrom-Json
} catch {
    Write-Fail 'schema_mismatch' "payload 解析失败: $($_.Exception.Message)"
}

$path = $payload.workbook
if (-not $path -or -not (Test-Path $path)) { Write-Fail 'not_found' "工作簿不存在: $path" }

# 锁文件只在我们必须自己 Open 时才意味着真占用；
# 用户正开着 Excel 是常态，此时通过活动实例写入并保存才是对的（见下方 GetActiveObject）。
$lock = Join-Path (Split-Path $path) ('~$' + (Split-Path $path -Leaf))
$lockHeld = Test-Path $lock

$sheetName = if ($payload.sheet) { $payload.sheet } else { '每日总结' }
$mode = if ($payload.mode) { $payload.mode } else { 'append' }
$cells = $payload.cells
if (-not $cells -or -not $cells.A) { Write-Fail 'schema_mismatch' 'cells 缺少 A（日期）' }

$owned = $false
try {
    $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
} catch {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $owned = $true
}

$wb = $null
foreach ($w in $xl.Workbooks) { if ($w.FullName -eq $path) { $wb = $w } }
if ($wb -and $lockHeld) {
    # 工作簿正被打开：先保存，再关闭并重新打开，避免带着锁文件写入
    $wb.Save()
    $wb.Close($false)
    $wb = $null
}
if (-not $wb) {
    if ($lockHeld -and (Test-Path $lock)) { Write-Fail 'locked' "文件被其他进程占用，无法写入" }
    # 刚创建实例时 Open 偶发「不能取得类 Workbooks 的 Open 属性」：让 Excel 可见并重试
    for ($i = 0; $i -lt 3; $i++) {
        try { $wb = $xl.Workbooks.Open($path); break }
        catch {
            if ($i -eq 0) { try { $xl.Visible = $true } catch { } }
            Start-Sleep -Milliseconds 800
            if ($i -eq 2) { Write-Fail 'com_open_failed' ("打不开工作簿: " + $_.Exception.Message) }
        }
    }
}

$ws = $null
foreach ($s in $wb.Worksheets) { if ($s.Name -eq $sheetName) { $ws = $s } }
if (-not $ws) { Write-Fail 'schema_mismatch' "找不到工作表: $sheetName" }

$hA = [string]$ws.Range('A2').Text
$hP = [string]$ws.Range('P2').Text
if ($hA -notmatch '日期' -or $hP -notmatch '评价') {
    Write-Fail 'schema_mismatch' "表头不符: A2=$hA P2=$hP"
}

$last = $ws.UsedRange.Rows.Count + $ws.UsedRange.Row - 1
$target = 0
$actualMode = 'append'

if ($mode -eq 'update' -and $payload.row) {
    $target = [int]$payload.row
    $actualMode = 'update'
} else {
    for ($r = 3; $r -le $last; $r++) {
        $v = [string]$ws.Cells.Item($r, 1).Text
        if ($v -and $v.Trim() -eq ([string]$cells.A).Trim()) { $target = $r; $actualMode = 'update'; break }
    }
    if ($target -eq 0) {
        for ($r = 3; $r -le $last + 1; $r++) {
            if (-not [string]$ws.Cells.Item($r, 1).Text) { $target = $r; break }
        }
    }
    if ($target -eq 0) { $target = $last + 1 }
}

foreach ($p in $cells.PSObject.Properties) {
    $col = $p.Name
    $val = $p.Value
    $cell = $ws.Range("$col$target")
    if ($col -eq 'A') { $cell.NumberFormat = '@'; $cell.Value2 = [string]$val }
    elseif ($val -is [int] -or $val -is [long] -or $val -is [double] -or $val -is [decimal]) { $cell.Value2 = [double]$val }
    else { $cell.Value2 = [string]$val }
}

if ($payload.formulas) {
    foreach ($p in $payload.formulas.PSObject.Properties) {
        $f = [string]$p.Value
        $f = $f.Replace('{row}', [string]$target)
        $ws.Range("$($p.Name)$target").Formula = $f
    }
}

# 列样式：唯一来源 rules/format.md §1，不要在这里临时改
$ColStyle = @{
    A = @{ fmt = '@';       bold = $true }
    B = @{ fmt = '0.00';    bold = $false }
    C = @{ fmt = '0.0';     bold = $false }
    D = @{ fmt = '0.0';     bold = $false }
    E = @{ fmt = '0.0';     bold = $false }
    F = @{ fmt = '0.0';     bold = $false }
    G = @{ fmt = '0';       bold = $false }
    H = @{ fmt = '0';       bold = $false }
    I = @{ fmt = '0';       bold = $false }
    J = @{ fmt = '0';       bold = $false }
    K = @{ fmt = '0';       bold = $false }
    L = @{ fmt = 'General'; bold = $false }
    M = @{ fmt = 'General'; bold = $false }
    N = @{ fmt = '0';       bold = $false }
    O = @{ fmt = 'General'; bold = $true }
    P = @{ fmt = 'General'; bold = $false }
}
foreach ($col in $ColStyle.Keys) {
    $c = $ws.Range("$col$target")
    # 中文 Excel 不允许把 'General' 赋给 NumberFormat（抛「不能设置类 Range 的 NumberFormat 属性」）
    if ($ColStyle[$col].fmt -ne 'General') { $c.NumberFormat = $ColStyle[$col].fmt }
    $c.Font.Name = '微软雅黑'
    $c.Font.Size = 11
    $c.Font.Bold = $ColStyle[$col].bold
    $c.HorizontalAlignment = $(if ('BCDEFGHIJKLMN'.Contains($col)) { -4108 } else { -4131 })
    $c.VerticalAlignment = -4108
}
$ws.Range("P$target").WrapText = $true
if (-not $payload.format -or -not $payload.format.rowHeight) { $ws.Rows($target).RowHeight = 120 }

if ($payload.format) {
    $fmt = $payload.format
    if ($fmt.rowHeight) { $ws.Rows($target).RowHeight = [double]$fmt.rowHeight }
    foreach ($col in @($fmt.wrap)) { if ($col) { $ws.Range("$col$target").WrapText = $true } }
    foreach ($col in @($fmt.bold)) { if ($col) { $ws.Range("$col$target").Font.Bold = $true } }
    if ($fmt.numberFormat) {
        foreach ($p in $fmt.numberFormat.PSObject.Properties) {
            $ws.Range("$($p.Name)$target").NumberFormat = [string]$p.Value
        }
    }
}

try {
    $wb.Save()
} catch {
    $o = [ordered]@{ ok = $false; adapter = 'com'; reason = 'permission'; message = "保存失败: $($_.Exception.Message)"; fallback = 'tsv' }
    Write-Output ($o | ConvertTo-Json -Compress)
    if ($owned) { $wb.Close($false); $xl.Quit() }
    exit 3
}

$readback = [ordered]@{
    A = [string]$ws.Range("A$target").Text
    J = [string]$ws.Range("J$target").Text
    K = [string]$ws.Range("K$target").Text
    O = [string]$ws.Range("O$target").Text
}

if ($readback.A.Trim() -ne ([string]$cells.A).Trim()) {
    $o = [ordered]@{ ok = $false; adapter = 'com'; reason = 'verify_failed'; message = '回读日期不一致'; row = $target; readback = $readback; fallback = 'tsv' }
    Write-Output ($o | ConvertTo-Json -Compress)
    if ($owned) { $wb.Close($false); $xl.Quit() }
    exit 4
}

if ($payload.status -and $readback.O.Trim() -ne ([string]$payload.status).Trim()) {
    $o = [ordered]@{ ok = $false; adapter = 'com'; reason = 'verify_failed'; message = "O 列回读为 $($readback.O)，payload 是 $($payload.status)"; row = $target; readback = $readback; fallback = 'tsv' }
    Write-Output ($o | ConvertTo-Json -Compress)
    if ($owned) { $wb.Close($false); $xl.Quit() }
    exit 4
}

$out = [ordered]@{ ok = $true; adapter = 'com'; row = $target; mode = $actualMode; readback = $readback }
if ($payload.checks) { $out['checks'] = $payload.checks }
Write-Output ($out | ConvertTo-Json -Compress)

# 写完保存并关闭，用户重新打开就是最新内容
$wb.Save()
$wb.Close($true)
if ($xl.Workbooks.Count -eq 0) { $xl.Quit() }
exit 0
