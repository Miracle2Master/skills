# export_preview.ps1 — 将 PPTX 全部或指定页导出为 PNG，并可选做文字溢出检测
#
# 用法:
#   powershell -NoProfile -ExecutionPolicy Bypass -File export_preview.ps1 `
#       -Path "C:\path\deck.pptx" -OutDir "C:\Temp\preview" [-Slides "1,3,5-7"] [-Width 1600] [-CheckOverflow]
#
# 输出（stdout，纯 ASCII）:
#   PREVIEW_OK png=12 dir=<dir> overflow=0
#   PREVIEW_FAIL reason=...
#
# 安全约定:
#   * 若 PowerPoint 已在运行，只关闭本次打开的演示文稿，绝不 Quit 用户进程。
#   * 以只读方式打开，不修改源文件。

param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [string]$Slides = "all",
    [int]$Width = 1600,
    [switch]$CheckOverflow
)

$ErrorActionPreference = 'Stop'

function Fail($msg) {
    Write-Output "PREVIEW_FAIL reason=$msg"
    exit 1
}

if (-not (Test-Path -LiteralPath $Path)) { Fail "missing_file" }
$Path = (Resolve-Path -LiteralPath $Path).Path
if (-not (Test-Path -LiteralPath $OutDir)) {
    New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
}
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path

# 关键：优先附着到已运行的 PowerPoint，避免新起进程后把用户的实例一起退出
$attached = $true
try {
    $pp = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
} catch {
    $attached = $false
    $pp = New-Object -ComObject PowerPoint.Application
}

$pres = $null
try {
    # Open(FileName, ReadOnly, Untitled, WithWindow)
    $pres = $pp.Presentations.Open($Path, -1, 0, 0)
}
catch {
    if (-not $attached) { try { $pp.Quit() } catch {} }
    Fail "open_failed: $($_.Exception.Message -replace '\s+', '_')"
}

$overflow = 0
$overflowLines = @()
$pngCount = 0
$total = $pres.Slides.Count

try {
    $want = @()
    if ($Slides -eq 'all' -or $Slides -eq '') {
        $want = 1..$total
    }
    else {
        foreach ($part in $Slides.Split(',')) {
            $p = $part.Trim()
            if ($p -match '^(\d+)-(\d+)$') {
                $want += [int]$Matches[1]..[int]$Matches[2]
            }
            elseif ($p -match '^\d+$') {
                $want += [int]$p
            }
        }
    }
    $want = $want | Where-Object { $_ -ge 1 -and $_ -le $total } | Sort-Object -Unique

    $height = [int]([math]::Round($Width * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth))

    foreach ($i in $want) {
        $slide = $pres.Slides.Item($i)
        $png = Join-Path $OutDir ("slide_{0:D3}.png" -f $i)
        $slide.Export($png, "PNG", $Width, $height)
        if (Test-Path -LiteralPath $png) { $pngCount++ }

        if ($CheckOverflow) {
            foreach ($sh in $slide.Shapes) {
                try {
                    $hasTF = ($sh.HasTextFrame -eq -1) -and ($sh.TextFrame.HasText -eq -1)
                } catch { $hasTF = $false }
                if (-not $hasTF) { continue }
                $tf = $sh.TextFrame
                if ($tf.AutoSize -ne 0) { continue }   # 自动缩放的不算溢出
                $bh = $tf.TextRange.BoundHeight
                $bw = $tf.TextRange.BoundWidth
                $oh = ($bh -gt ($sh.Height + 2))
                $ow = ($bw -gt ($sh.Width + 2))
                if ($oh -or $ow) {
                    $overflow++
                    $overflowLines += ("slide={0} shape_id={1} name={2} box={3}x{4} text={5}x{6}" -f `
                            $i, $sh.Id, $sh.Name, [int]$sh.Width, [int]$sh.Height, [int]$bw, [int]$bh)
                }
            }
        }
    }
}
catch {
    try { $pres.Close() } catch {}
    if (-not $attached) { try { $pp.Quit() } catch {} }
    Fail "export_failed: $($_.Exception.Message -replace '\s+', '_')"
}

try { $pres.Close() } catch {}
if (-not $attached) {
    try { $pp.Quit() } catch {}
}

if ($CheckOverflow -and $overflow -gt 0) {
    $logPath = Join-Path $OutDir 'overflow.txt'
    $overflowLines | Out-File -FilePath $logPath -Encoding utf8
    Write-Output "PREVIEW_OK png=$pngCount dir=$OutDir overflow=$overflow detail=$logPath"
}
else {
    Write-Output "PREVIEW_OK png=$pngCount dir=$OutDir overflow=$overflow"
}
