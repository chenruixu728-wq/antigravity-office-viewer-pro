param(
  [string]$AntigravityDir = ""
)

$ErrorActionPreference = "Stop"

# 1. Check Node.js >= 22
$nodeCmd = Get-Command node.exe -ErrorAction SilentlyContinue
if (-not $nodeCmd) {
  Write-Error "未检测到 Node.js，请先安装 Node.js 22 或更高版本。"
  exit 1
}
$nodeMajor = [int]((& node.exe -p "process.versions.node.split('.')[0]").Trim())
if ($nodeMajor -lt 22) {
  Write-Error "当前 Node.js 主版本为 $nodeMajor，需要 Node.js 22+。"
  exit 1
}

# 2. Locate Antigravity install directory
if (-not $AntigravityDir) {
  $proc = Get-Process -Name Antigravity -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($proc -and $proc.Path) {
    $AntigravityDir = Split-Path -Parent $proc.Path
  }
}
if (-not $AntigravityDir) {
  $candidates = @(
    (Join-Path $env:LOCALAPPDATA "Programs\antigravity"),
    "D:\Antigravity",
    "C:\Program Files\Antigravity"
  )
  foreach ($c in $candidates) {
    if (Test-Path (Join-Path $c "Antigravity.exe")) {
      $AntigravityDir = $c
      break
    }
  }
}
if (-not $AntigravityDir -or -not (Test-Path (Join-Path $AntigravityDir "Antigravity.exe"))) {
  $AntigravityDir = Read-Host "未自动找到 Antigravity 安装目录，请输入包含 Antigravity.exe 的文件夹路径"
  $AntigravityDir = $AntigravityDir.Trim('"').Trim("'")
  if (-not (Test-Path (Join-Path $AntigravityDir "Antigravity.exe"))) {
    Write-Error "目录无效，未找到 Antigravity.exe：$AntigravityDir"
    exit 1
  }
}

Write-Host "[1/4] 目标 Antigravity 目录: $AntigravityDir" -ForegroundColor Cyan
$dst = Join-Path $AntigravityDir "office-viewer"

# Stop existing daemon if running
if (Test-Path (Join-Path $dst "index.js")) {
  & node.exe (Join-Path $dst "index.js") --stop 2>$null | Out-Null
  Start-Sleep -Milliseconds 600
}

# 3. Copy files (DLL-free)
Write-Host "[2/4] 复制插件文件到 $dst (免 DLL 注入)..." -ForegroundColor Cyan
New-Item -ItemType Directory -Force -Path $dst | Out-Null
Copy-Item -Path (Join-Path $PSScriptRoot "index.js"), (Join-Path $PSScriptRoot "package.json"), (Join-Path $PSScriptRoot "manage.bat") -Destination $dst -Force
Copy-Item -Path (Join-Path $PSScriptRoot "lib") -Destination (Join-Path $dst "lib") -Recurse -Force
Copy-Item -Path (Join-Path $PSScriptRoot "webview") -Destination (Join-Path $dst "webview") -Recurse -Force

# 4. Wire into Start-Antigravity.vbs
$vbsPath = Join-Path $AntigravityDir "Start-Antigravity.vbs"
$daemonLine = "agShell.Run ""node """"$dst\index.js"""" --daemon"", 0, False"
if (Test-Path $vbsPath) {
  $content = Get-Content -Path $vbsPath -Raw
  if ($content -notmatch "office-viewer\\index\.js") {
    Add-Content -Path $vbsPath -Value "`r`n$daemonLine"
    Write-Host "[3/4] 已向 $vbsPath 写入后台自启项" -ForegroundColor Green
  } else {
    Write-Host "[3/4] $vbsPath 已包含自启项，跳过" -ForegroundColor Yellow
  }
} else {
  $vbsContent = @"
Option Explicit
Dim agShell
Set agShell = CreateObject("WScript.Shell")
agShell.CurrentDirectory = "$AntigravityDir"
agShell.Run """$AntigravityDir\Antigravity.exe"" --remote-debugging-port=0 --remote-debugging-address=127.0.0.1", 1, False
$daemonLine
"@
  Set-Content -Path $vbsPath -Value $vbsContent -Encoding ASCII
  Write-Host "[3/4] 已创建免 DLL 启动脚本: $vbsPath（以后请用它启动 Antigravity）" -ForegroundColor Green
}

# 5. Start detached daemon now
Write-Host "[4/4] 正在启动独立后台预览服务..." -ForegroundColor Cyan
$startup = New-CimInstance -ClassName Win32_ProcessStartup -ClientOnly -Property @{ ShowWindow = [uint16]0 }
Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{
  CommandLine = "`"$($nodeCmd.Source)`" `"$dst\index.js`" --daemon"
  CurrentDirectory = $dst
  ProcessStartupInformation = $startup
} | Out-Null

Start-Sleep -Seconds 3
& node.exe (Join-Path $dst "index.js") --status
Write-Host "`n安装完成！请确保 Antigravity 通过 Start-Antigravity.vbs 启动，点击 Word / PPT / Excel 即可在右侧预览。" -ForegroundColor Green
