# ==============================================================================
# Zero-Dependency Windows PowerShell Tool (No Python Required!)
# Organizes D:\投标人员资料库 into <社保缴纳地>\<姓名>\ based on an Excel (.xlsx/.csv)
# ==============================================================================
[Console]::InputEncoding  = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$NameHeaders = @("姓名", "员工姓名", "人员姓名", "参保人", "参保人姓名", "持证人")
$LocHeaders  = @("社保缴纳地", "参保地", "社保所在地", "社保城市", "参保城市", "缴纳地", "缴费地", "社保地区", "所属地区", "地区", "所属分公司", "分公司")
$Reserved    = @(".system", "_项目工作区", "_upload_staging", "__pycache__", "99_历史归档")

function Clean-Header([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return "" }
    return ($s -replace "[\s*（）()_\-\r\n\t:：]+", "")
}

function Safe-Name([string]$s) {
    if ([string]::IsNullOrWhiteSpace($s)) { return "未命名" }
    $c = ($s.Trim() -replace "[\\/:*?""<>|\r\n\t]+", "_")
    if ([string]::IsNullOrWhiteSpace($c)) { return "未命名" }
    return $c
}

function Get-ColIndex([string]$cellRef) {
    $letters = ($cellRef -replace "[^A-Za-z]", "").ToUpper()
    $idx = 0
    foreach ($ch in $letters.ToCharArray()) {
        $idx = $idx * 26 + ([int]$ch - [int][char]"A" + 1)
    }
    return ($idx - 1)
}

function Read-XlsxRows([string]$xlsxPath) {
    $fs = New-Object System.IO.FileStream($xlsxPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false)
    try {
        # 1. Load sharedStrings.xml if present
        $sharedStrings = New-Object System.Collections.Generic.List[string]
        $ssEntry = $zip.GetEntry("xl/sharedStrings.xml")
        if ($ssEntry) {
            $sr = New-Object System.IO.StreamReader($ssEntry.Open(), [System.Text.Encoding]::UTF8)
            [xml]$ssXml = $sr.ReadToEnd()
            $sr.Close()
            $nsm = New-Object System.Xml.XmlNamespaceManager($ssXml.NameTable)
            $nsm.AddNamespace("x", $ssXml.DocumentElement.NamespaceURI)
            foreach ($si in $ssXml.SelectNodes("//x:si", $nsm)) {
                $tNodes = $si.SelectNodes(".//x:t", $nsm)
                $sb = New-Object System.Text.StringBuilder
                foreach ($tn in $tNodes) { [void]$sb.Append($tn.InnerText) }
                $sharedStrings.Add($sb.ToString())
            }
        }

        # 2. Iterate worksheet XMLs (sheet1.xml, sheet2.xml, ...)
        $sheetEntries = $zip.Entries | Where-Object { $_.FullName -match "^xl/worksheets/sheet\d+\.xml$" } | Sort-Object FullName
        $allSheets = @()
        foreach ($se in $sheetEntries) {
            $sr = New-Object System.IO.StreamReader($se.Open(), [System.Text.Encoding]::UTF8)
            [xml]$shXml = $sr.ReadToEnd()
            $sr.Close()
            $nsm = New-Object System.Xml.XmlNamespaceManager($shXml.NameTable)
            $nsm.AddNamespace("x", $shXml.DocumentElement.NamespaceURI)

            $rowsList = New-Object System.Collections.Generic.List[object]
            foreach ($rowNode in $shXml.SelectNodes("//x:sheetData/x:row", $nsm)) {
                $rowArr = @{}
                $maxCol = -1
                foreach ($c in $rowNode.SelectNodes("x:c", $nsm)) {
                    $cIdx = Get-ColIndex $c.GetAttribute("r")
                    if ($cIdx -gt $maxCol) { $maxCol = $cIdx }
                    $cType = $c.GetAttribute("t")
                    $val = ""
                    if ($cType -eq "s") {
                        $vNode = $c.SelectSingleNode("x:v", $nsm)
                        if ($vNode -and $vNode.InnerText -match "^\d+$") {
                            $siIdx = [int]$vNode.InnerText
                            if ($siIdx -ge 0 -and $siIdx -lt $sharedStrings.Count) {
                                $val = $sharedStrings[$siIdx]
                            }
                        }
                    } elseif ($cType -eq "inlineStr") {
                        $val = $c.InnerText
                    } else {
                        $vNode = $c.SelectSingleNode("x:v", $nsm)
                        if ($vNode) { $val = $vNode.InnerText }
                    }
                    $rowArr[$cIdx] = $val
                }
                if ($maxCol -ge 0) {
                    $arr = New-Object string[] ($maxCol + 1)
                    for ($i = 0; $i -le $maxCol; $i++) {
                        if ($rowArr.ContainsKey($i)) { $arr[$i] = $rowArr[$i] } else { $arr[$i] = "" }
                    }
                    $rowsList.Add($arr)
                }
            }
            $allSheets += ,@($se.Name, $rowsList)
        }
        return ,$allSheets
    } finally {
        $zip.Dispose(); if ($fs) { $fs.Dispose() }
    }
}

function Find-HeaderCol([string[]]$headers, [string[]]$candidates) {
    for ($i = 0; $i -lt $headers.Length; $i++) {
        foreach ($cand in $candidates) {
            if ($headers[$i] -eq (Clean-Header $cand)) { return $i }
        }
    }
    for ($i = 0; $i -lt $headers.Length; $i++) {
        foreach ($cand in $candidates) {
            $cc = Clean-Header $cand
            if ($cc.Length -gt 0 -and $headers[$i].Contains($cc)) { return $i }
        }
    }
    return -1
}

Write-Host "========================================================================" -ForegroundColor Cyan
Write-Host "  历史投标人员资料库 — 按 Excel【社保缴纳地】一键分地区整理工具" -ForegroundColor Cyan
Write-Host "  (免安装 Python · 100% 纯离线运行 · 先预检不移动 · 支持一键撤销回滚)" -ForegroundColor Gray
Write-Host "========================================================================" -ForegroundColor Cyan
Write-Host ""

$defaultDir = "D:\投标人员资料库"
$rawDir = Read-Host "1. 请输入待整理的资料库路径 [直接回车默认 $defaultDir]"
$targetRoot = if ([string]::IsNullOrWhiteSpace($rawDir)) { $defaultDir } else { $rawDir.Trim().Trim("`"") }

if (-not (Test-Path -LiteralPath $targetRoot -PathType Container)) {
    Write-Host "[错误] 找不到目录：$targetRoot" -ForegroundColor Red
    exit 1
}

# Check rollback log
$logDir = Join-Path $targetRoot ".system\migration_logs"
if (Test-Path -LiteralPath $logDir) {
    $latestLog = Get-ChildItem -LiteralPath $logDir -Filter "migration_rollback_*.json" | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    if ($latestLog) {
        $undoAns = Read-Host "   检测到上次归类记录 ($($latestLog.Name))，输入 R 撤销上次归类，或直接回车继续新整理"
        if ($undoAns.Trim().ToUpper() -eq "R") {
            $logData = Get-Content -LiteralPath $latestLog.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
            $restored = 0
            $moves = @($logData.moves)
            [Array]::Reverse($moves)
            foreach ($mv in $moves) {
                if ((Test-Path -LiteralPath $mv.to) -and (-not (Test-Path -LiteralPath $mv.from))) {
                    $parent = Split-Path -Path $mv.from -Parent
                    if (-not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
                    Move-Item -LiteralPath $mv.to -Destination $mv.from
                    $restored++
                }
            }
            Write-Host "`n[已回滚] 成功无损恢复 $restored 项文件夹/简历至原位置！" -ForegroundColor Green
            exit 0
        }
    }
}

$autoExcel = Get-ChildItem -LiteralPath $targetRoot -File | Where-Object { $_.Extension -in @(".xlsx", ".xlsm") -and -not $_.Name.StartsWith("~$") } | Select-Object -First 1
$hint = if ($autoExcel) { " [直接回车自动使用 $($autoExcel.Name)]" } else { "" }
$rawExcel = Read-Host "2. 请把含【社保缴纳地】的 Excel (.xlsx) 拖入此窗口后回车$hint"
$excelPath = if ([string]::IsNullOrWhiteSpace($rawExcel) -and $autoExcel) { $autoExcel.FullName } else { $rawExcel.Trim().Trim("`"") }

if ([string]::IsNullOrWhiteSpace($excelPath) -or -not (Test-Path -LiteralPath $excelPath -PathType Leaf)) {
    Write-Host "[错误] 未找到有效的 Excel 文件：$excelPath" -ForegroundColor Red
    exit 1
}
if ([System.IO.Path]::GetExtension($excelPath).ToLower() -eq ".xls") {
    Write-Host "[提示] 检测到旧版 .xls 文件，请先用 Excel/WPS 将其另存为 .xlsx 格式后再运行本工具。" -ForegroundColor Yellow
    exit 1
}

$sheets = Read-XlsxRows $excelPath
$byName = @{}
$knownLocs = New-Object System.Collections.Generic.HashSet[string]
[void]$knownLocs.Add("待确认地区")
$matchedColDesc = ""

foreach ($shPair in $sheets) {
    $rows = $shPair[1]
    if ($rows.Count -eq 0) { continue }
    $hIdx = -1; $nc = -1; $lc = -1
    $scanLimit = [Math]::Min(10, $rows.Count)
    for ($r = 0; $r -lt $scanLimit; $r++) {
        $cleaned = @($rows[$r] | ForEach-Object { Clean-Header $_ })
        $ni = Find-HeaderCol $cleaned $NameHeaders
        $li = Find-HeaderCol $cleaned $LocHeaders
        if ($ni -ge 0 -and $li -ge 0 -and $ni -ne $li) {
            $hIdx = $r; $nc = $ni; $lc = $li
            $matchedColDesc = "姓名列=[$($rows[$r][$nc])], 社保缴纳地列=[$($rows[$r][$lc])]"
            break
        }
    }
    if ($hIdx -lt 0) { continue }
    for ($r = $hIdx + 1; $r -lt $rows.Count; $r++) {
        $row = $rows[$r]
        if ($nc -ge $row.Length -or $lc -ge $row.Length) { continue }
        $nm = ($row[$nc] -replace "\s+", "").Trim()
        $loc = Safe-Name $row[$lc]
        if ([string]::IsNullOrWhiteSpace($nm) -or $nm -in @("姓名", "合计", "总计")) { continue }
        if ([string]::IsNullOrWhiteSpace($loc) -or $loc -in @("未命名", "-", "/")) { continue }
        $byName[$nm] = $loc
        [void]$knownLocs.Add($loc)
    }
    if ($byName.Count -gt 0) { break }
}

if ($byName.Count -eq 0) {
    Write-Host "[错误] 未能在 Excel 中识别到【姓名】与【社保缴纳地/参保地/地区】列，请检查表头！" -ForegroundColor Red
    exit 1
}

Write-Host "`n[已读取 Excel] $matchedColDesc，共加载 $($byName.Count) 名员工的社保缴纳地。" -ForegroundColor Green

$sortedNames = $byName.Keys | Sort-Object Length -Descending
$plan = New-Object System.Collections.Generic.List[object]
$excelFullLower = $excelPath.ToLower()

foreach ($entry in (Get-ChildItem -LiteralPath $targetRoot | Sort-Object Name)) {
    if ($entry.Name.StartsWith(".") -or $entry.Name.StartsWith("_") -or $entry.Name.StartsWith("~$") -or ($Reserved -contains $entry.Name)) { continue }
    if ($entry.FullName.ToLower() -eq $excelFullLower) { continue }
    if (-not $entry.PSIsContainer -and $entry.Extension.ToLower() -in @(".xlsx", ".xlsm", ".xls", ".csv")) { continue }
    if ($entry.PSIsContainer -and ($knownLocs.Contains($entry.Name) -or $entry.Name -match "(分公司|总部|办事处|片区)$")) { continue }

    $rawLabel = if ($entry.PSIsContainer) { $entry.Name } else { [System.IO.Path]::GetFileNameWithoutExtension($entry.Name) }
    $cleanLabel = ($rawLabel -replace "[（(].*?[)）]", "" -replace "^\d+[_\-.\s]*", "").Trim()

    $matchedNm = ""
    $targetLoc = ""
    $tag = ""

    if ($byName.ContainsKey($cleanLabel)) {
        $matchedNm = $cleanLabel
        $targetLoc = $byName[$cleanLabel]
        $tag = "Excel精准匹配"
    } else {
        foreach ($enm in $sortedNames) {
            if ($enm.Length -ge 2 -and $rawLabel.Contains($enm)) {
                $matchedNm = $enm
                $targetLoc = $byName[$enm]
                $tag = "Excel精准匹配"
                break
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($targetLoc)) {
        $targetLoc = "待确认地区"
        $matchedNm = Safe-Name ($cleanLabel -replace "[_\-\s]*(个人简历|投标简历|简历表|简历)+$", "")
        $tag = "Excel未查到(归入待确认)"
    }

    $plan.Add([PSCustomObject]@{
        IsDir = $entry.PSIsContainer
        Src   = $entry.FullName
        SName = $entry.Name
        PName = Safe-Name $matchedNm
        Loc   = $targetLoc
        Tag   = $tag
    })
}

if ($plan.Count -eq 0) {
    Write-Host "`n[完成] 当前目录中没有发现未分地区的散装人员文件夹或简历。" -ForegroundColor Yellow
    exit 0
}

Write-Host "`n------------------------------------------------------------------------"
Write-Host "  归类预检清单（共 $($plan.Count) 项待移动，此时尚未改动任何文件）：" -ForegroundColor Yellow
Write-Host "------------------------------------------------------------------------"
$summary = @{}
$idx = 1
foreach ($it in $plan) {
    if (-not $summary.ContainsKey($it.Loc)) { $summary[$it.Loc] = 0 }
    $summary[$it.Loc]++
    $kind = if ($it.IsDir) { "文件夹" } else { "单文件" }
    Write-Host ("  {0:D3}. [{1}] {2}  -->  {3}\{4}\   ({5})" -f $idx, $kind, $it.SName, $it.Loc, $it.PName, $it.Tag)
    $idx++
}
Write-Host "------------------------------------------------------------------------"
$sumText = ($summary.Keys | Sort-Object | ForEach-Object { "$($_): $($summary[$_])人" }) -join "，"
Write-Host "  各地区人数汇总：$sumText" -ForegroundColor Cyan

$confirm = Read-Host "`n3. 确认按上述清单执行物理文件夹移动吗？请输入 Y 后回车（其他键取消）"
if ($confirm.Trim().ToUpper() -ne "Y") {
    Write-Host "`n已取消，未移动任何文件。" -ForegroundColor Yellow
    exit 0
}

$moves = New-Object System.Collections.Generic.List[object]
foreach ($it in $plan) {
    $regDir = Join-Path $targetRoot $it.Loc
    if (-not (Test-Path -LiteralPath $regDir)) { New-Item -ItemType Directory -Path $regDir -Force | Out-Null }
    $destPerson = Join-Path $regDir $it.PName

    if ($it.IsDir) {
        $n = 2
        while (Test-Path -LiteralPath $destPerson) {
            $destPerson = Join-Path $regDir ("{0}_{1}" -f $it.PName, $n)
            $n++
        }
        Move-Item -LiteralPath $it.Src -Destination $destPerson
        $moves.Add([PSCustomObject]@{ from = $it.Src; to = $destPerson })
    } else {
        if (-not (Test-Path -LiteralPath $destPerson)) { New-Item -ItemType Directory -Path $destPerson -Force | Out-Null }
        $destFile = Join-Path $destPerson $it.SName
        $n = 2
        while (Test-Path -LiteralPath $destFile) {
            $base = [System.IO.Path]::GetFileNameWithoutExtension($it.SName)
            $ext  = [System.IO.Path]::GetExtension($it.SName)
            $destFile = Join-Path $destPerson ("{0}_{1}{2}" -f $base, $n, $ext)
            $n++
        }
        Move-Item -LiteralPath $it.Src -Destination $destFile
        $moves.Add([PSCustomObject]@{ from = $it.Src; to = $destFile })
    }
}

if (-not (Test-Path -LiteralPath $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$stamp = Get-Date -Format "yyyyMMdd_HHmmss"
$logFile = Join-Path $logDir "migration_rollback_$stamp.json"
@{ executed_at = $stamp; moves = $moves } | ConvertTo-Json -Depth 4 | Out-File -LiteralPath $logFile -Encoding UTF8

Write-Host "`n[整理成功] 已将 $($moves.Count) 项资料按 Excel 社保缴纳地分类完成！" -ForegroundColor Green
Write-Host "[安全备份] 回滚日志已保存至：$logFile（再次双击本工具输入 R 可随时还原）" -ForegroundColor Gray
