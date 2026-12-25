[Console]::InputEncoding  = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$AppRoot = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location -LiteralPath $AppRoot

Write-Host "========================================================================" -ForegroundColor Cyan
Write-Host "  投标人员资料离线核验、地区建库与标书套打系统" -ForegroundColor Cyan
Write-Host "  运行模式：100% 本机纯离线运行 (仅监听 127.0.0.1:18765，绝不外传文件)" -ForegroundColor Gray
Write-Host "========================================================================" -ForegroundColor Cyan
Write-Host ""

function Test-RealPython([string]$exePath) {
    if ([string]::IsNullOrWhiteSpace($exePath)) { return $false }
    if ($exePath -like "*WindowsApps*") { return $false }
    try {
        $out = & $exePath -c "import sys; print(sys.version_info[0]*100 + sys.version_info[1])" 2>$null
        if ($LASTEXITCODE -eq 0 -and $out -match "^\d+$" -and [int]$out -ge 310) {
            return $true
        }
    } catch {}
    return $false
}

function Find-SystemPython() {
    $candidates = New-Object System.Collections.Generic.List[string]
    $cmdPy = Get-Command python -ErrorAction SilentlyContinue
    if ($cmdPy -and $cmdPy.Source) { $candidates.Add($cmdPy.Source) }

    $localProgs = Join-Path $env:LOCALAPPDATA "Programs\Python"
    if (Test-Path -LiteralPath $localProgs) {
        Get-ChildItem -LiteralPath $localProgs -Directory -Filter "Python3*" | Sort-Object Name -Descending | ForEach-Object {
            $candidates.Add((Join-Path $_.FullName "python.exe"))
        }
    }
    foreach ($pf in @($env:ProgramFiles, ${env:ProgramFiles(x86)}, "C:\Python312", "C:\Python311")) {
        if ($pf -and (Test-Path -LiteralPath $pf)) {
            if (Test-Path -LiteralPath (Join-Path $pf "python.exe")) {
                $candidates.Add((Join-Path $pf "python.exe"))
            }
            Get-ChildItem -LiteralPath $pf -Directory -Filter "Python3*" -ErrorAction SilentlyContinue | Sort-Object Name -Descending | ForEach-Object {
                $candidates.Add((Join-Path $_.FullName "python.exe"))
            }
        }
    }

    foreach ($c in $candidates) {
        if ((Test-Path -LiteralPath $c) -and (Test-RealPython $c)) {
            return $c
        }
    }
    return $null
}

try {
    $runtimeDir = Join-Path $AppRoot "runtime"
    $runtimePy  = Join-Path $runtimeDir "python.exe"
    $venvPy     = Join-Path $AppRoot ".venv\Scripts\python.exe"
    $runPy      = $null

    if (Test-Path -LiteralPath $runtimePy) {
        $runPy = $runtimePy
    } elseif (Test-Path -LiteralPath $venvPy) {
        $runPy = $venvPy
    } else {
        $sysPy = Find-SystemPython
        if ($sysPy) {
            Write-Host "[检测到系统 Python] $sysPy" -ForegroundColor Green
            Write-Host "[首次初始化] 正在创建本地虚拟环境 .venv ..." -ForegroundColor Yellow
            & $sysPy -m venv (Join-Path $AppRoot ".venv")
            if (-not (Test-Path -LiteralPath $venvPy)) {
                throw "创建 .venv 虚拟环境失败。"
            }
            $runPy = $venvPy
        } else {
            Write-Host "[首次免安装配置] 检测到本机尚未安装 Python，正在为您自动下载绿色便携版 Python 3.12 (~11MB，免管理员权限、不改系统环境)..." -ForegroundColor Yellow
            New-Item -ItemType Directory -Path $runtimeDir -Force | Out-Null
            $pyZip = Join-Path $runtimeDir "python-embed.zip"

            $pyUrls = @(
                "https://registry.npmmirror.com/-/binary/python/3.12.8/python-3.12.8-embed-amd64.zip",
                "https://mirrors.huaweicloud.com/python/3.12.8/python-3.12.8-embed-amd64.zip",
                "https://www.python.org/ftp/python/3.12.8/python-3.12.8-embed-amd64.zip"
            )
            $downloaded = $false
            foreach ($u in $pyUrls) {
                try {
                    Write-Host "  -> 正在下载: $u" -ForegroundColor Gray
                    Invoke-WebRequest -Uri $u -OutFile $pyZip -UseBasicParsing -TimeoutSec 90
                    if ((Test-Path -LiteralPath $pyZip) -and ((Get-Item $pyZip).Length -gt 5000000)) {
                        $downloaded = $true
                        break
                    }
                } catch {
                    Write-Host "     镜像连接超时，自动尝试下一个源..." -ForegroundColor DarkYellow
                }
            }
            if (-not $downloaded) {
                throw "便携版 Python 下载失败，请检查当前电脑是否可访问互联网（仅首次初始化需要联网下载运行库，配置完成后即可永久断网离线使用）。"
            }

            Write-Host "  -> 正在解压便携版 Python 运行时..." -ForegroundColor Gray
            Expand-Archive -LiteralPath $pyZip -DestinationPath $runtimeDir -Force
            Remove-Item -LiteralPath $pyZip -Force -ErrorAction SilentlyContinue

            # Enable site-packages and parent project path in python312._pth
            $pthContent = @(
                "python312.zip",
                ".",
                "..",
                "Lib\site-packages",
                "import site"
            ) -join "`r`n"
            [System.IO.File]::WriteAllText((Join-Path $runtimeDir "python312._pth"), $pthContent, [System.Text.Encoding]::ASCII)

            # Bootstrap pip inside portable runtime
            $getPip = Join-Path $runtimeDir "get-pip.py"
            $pipUrls = @(
                "https://mirrors.aliyun.com/pypi/get-pip.py",
                "https://bootstrap.pypa.io/get-pip.py"
            )
            $pipOk = $false
            foreach ($pu in $pipUrls) {
                try {
                    Write-Host "  -> 正在初始化包管理器: $pu" -ForegroundColor Gray
                    Invoke-WebRequest -Uri $pu -OutFile $getPip -UseBasicParsing -TimeoutSec 60
                    if ((Test-Path -LiteralPath $getPip) -and ((Get-Item $getPip).Length -gt 100000)) {
                        $pipOk = $true
                        break
                    }
                } catch {}
            }
            if (-not $pipOk) {
                throw "get-pip.py 下载失败，请检查网络连接。"
            }

            & $runtimePy $getPip --no-warn-script-location -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn
            $runPy = $runtimePy
        }
    }

    # Verify whether core packages (fastapi + rapidocr + docx) are already installed
    & $runPy -c "import fastapi, uvicorn, docx, openpyxl, fitz, cv2, rapidocr_onnxruntime" 2>$null
    if ($LASTEXITCODE -ne 0) {
        Write-Host ""
        Write-Host "[首次安装组件] 正在下载并配置离线 OCR、PDF 与 Word 套打组件（约需 1~2 分钟，仅首次执行一次）..." -ForegroundColor Yellow
        $reqFile = Join-Path $AppRoot "requirements.txt"
        & $runPy -m pip install --no-warn-script-location -r $reqFile -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn
        if ($LASTEXITCODE -ne 0) {
            Write-Host "  -> 清华源部分包重试官方源..." -ForegroundColor DarkYellow
            & $runPy -m pip install --no-warn-script-location -r $reqFile
        }
        & $runPy -c "import fastapi, uvicorn, docx, openpyxl" 2>$null
        if ($LASTEXITCODE -ne 0) {
            throw "组件安装未完成，请截图当前提示反馈。"
        }
        Write-Host "[初始化完成] 本地离线引擎已就绪（后续即使完全断网也可双击秒开）！" -ForegroundColor Green
    }

    Write-Host ""
    Write-Host "[启动成功] 正在自动打开浏览器访问 http://127.0.0.1:18765 ..." -ForegroundColor Green
    Write-Host "（使用期间请保持本窗口开启；用完后直接关闭本窗口即可停止服务）" -ForegroundColor Gray
    Write-Host ""

    Start-Process "http://127.0.0.1:18765"
    & $runPy -m uvicorn app.main:app --host 127.0.0.1 --port 18765
} catch {
    Write-Host ""
    Write-Host "[启动遇到问题] $($_.Exception.Message)" -ForegroundColor Red
    Write-Host ""
    Write-Host "提示：若您现在只需按 Excel 社保缴纳地整理 D:\投标人员资料库，可直接双击【一键按Excel社保缴纳地整理D盘资料库.bat】（零网络、零依赖秒开）。" -ForegroundColor Yellow
}
