<#
.SYNOPSIS
  Course Objective Attainment Report Skill - Windows 一键安装脚本
.DESCRIPTION
  自动将该技能安装到 AI Agent 全局技能目录（兼容 Antigravity / WorkBuddy / Cursor / Codex / Trae / Claude Code），
  并自动安装所需的 Python 依赖库。
#>
param(
    [ValidateSet("Global", "Workspace", "Claude", "WorkBuddy")]
    [string]$Scope = "Global",
    [string]$RepoUrl = "https://github.com/hanyu19951207/Course-Objective-Attainment-Report-Skill.git"
)

$ErrorActionPreference = "Stop"
$SkillName = "course-attainment-report"

# 判断当前是从本地克隆目录运行，还是通过 irm | iex 远程运行
$LocalRoot = if ($PSScriptRoot -and (Test-Path (Join-Path $PSScriptRoot "SKILL.md"))) {
    $PSScriptRoot
} else {
    $null
}

switch ($Scope) {
    "Global"    { $TargetDir = Join-Path $HOME ".agents\skills\$SkillName" }
    "WorkBuddy" { $TargetDir = Join-Path $HOME ".workbuddy\skills\$SkillName" }
    "Claude"    { $TargetDir = Join-Path $HOME ".claude\skills\$SkillName" }
    "Workspace" { $TargetDir = Join-Path (Get-Location).Path ".agents\skills\$SkillName" }
}

Write-Host "==> 正在安装 [$SkillName] 到: $TargetDir" -ForegroundColor Cyan

if ($LocalRoot) {
    if ((Resolve-Path $LocalRoot).Path -ne (New-Item -ItemType Directory -Force -Path $TargetDir).FullName) {
        Copy-Item -Path (Join-Path $LocalRoot "*") -Destination $TargetDir -Recurse -Force -Exclude ".git"
    }
} else {
    if (-not $RepoUrl) {
        throw "远程执行 install.ps1 时请传入 -RepoUrl 参数，或先 git clone 仓库后运行 .\install.ps1"
    }
    if (Test-Path $TargetDir) {
        Remove-Item -Path $TargetDir -Recurse -Force
    }
    New-Item -ItemType Directory -Force -Path (Split-Path $TargetDir -Parent) | Out-Null
    git clone $RepoUrl $TargetDir
}

# 安装 Python 依赖
$ReqFile = Join-Path $TargetDir "requirements.txt"
if (Get-Command python -ErrorAction SilentlyContinue) {
    Write-Host "==> 正在检查并安装 Python 依赖 (python-docx, openpyxl, xlrd, matplotlib, numpy)..." -ForegroundColor Cyan
    python -m pip install -r $ReqFile --quiet
    Write-Host "==> Python 依赖安装完成！" -ForegroundColor Green
} else {
    Write-Warning "未检测到 python 命令，请确保已安装 Python 3.8+ (或 Anaconda)，并手动运行: pip install -r `"$ReqFile`""
}

Write-Host ""
Write-Host "✅ 安装成功！技能路径: $TargetDir" -ForegroundColor Green
Write-Host "现在您可以在 AI Agent 中直接发送成绩登记表 (.xls/.xlsx)，说：" -ForegroundColor Yellow
Write-Host "  “帮我根据这份成绩单生成《课程名》课程目标达成情况分析及持续改进报告”" -ForegroundColor White
