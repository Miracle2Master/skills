# render_check.ps1 — 把 PPTX 导出为 PNG，可选并排生成原 HTML 截图作为对照
#
# 用法:
#   powershell -NoProfile -Command "& '<SKILL_DIR>\scripts\render_check.ps1' `
#       -Path 'out.pptx' -OutDir "$env:TEMP\h2p" [-Html 'src.html'] [-Width 1920] [-CheckOverflow]"
#
# 输出（stdout，纯 ASCII）:
#   RENDER_OK png=11 dir=<dir> overflow=0
#   RENDER_FAIL reason=...
#
# 约定:
#   * 若 PowerPoint 已在运行，只关闭本次打开的演示文稿，绝不 Quit 用户进程。
#   * 只读打开，不改源文件。
#   * 中文路径会触发 COM「系统找不到指定文件」，脚本内先复制到 TEMP 的 ASCII 路径。

param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [string]$Html = "",
    [int]$Width = 1920,
    [switch]$CheckOverflow
)

$ErrorActionPreference = 'Stop'

function Fail($msg) {
    Write-Output "RENDER_FAIL reason=$msg"
    exit 1
}

if (-not (Test-Path -LiteralPath $Path)) { Fail "missing_pptx" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path

# 中文路径规避：复制到纯 ASCII 临时路径
$asciiDir = Join-Path $env:TEMP ("h2p_ascii_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Force -Path $asciiDir | Out-Null
$src = Join-Path $asciiDir "deck.pptx"
Copy-Item -LiteralPath $Path -Destination $src -Force

$attached = $true
try {
    $pp = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
} catch {
    $attached = $false
    $pp = New-Object -ComObject PowerPoint.Application
}

$pres = $null
try {
    $pres = $pp.Presentations.Open($src, -1, 0, 0)
} catch {
    if (-not $attached) { try { $pp.Quit() } catch {} }
    Remove-Item -Recurse -Force $asciiDir -ErrorAction SilentlyContinue
    Fail "open_failed"
}

$overflow = 0
$lines = @()
$png = 0

try {
    $h = [int]([math]::Round($Width * $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth))
    for ($i = 1; $i -le $pres.Slides.Count; $i++) {
        $slide = $pres.Slides.Item($i)
        $out = Join-Path $OutDir ("slide_{0:D3}.png" -f $i)
        $slide.Export($out, "PNG", $Width, $h)
        if (Test-Path -LiteralPath $out) { $png++ }

        if ($CheckOverflow) {
            foreach ($sh in $slide.Shapes) {
                $has = $false
                try { $has = ($sh.HasTextFrame -eq -1) -and ($sh.TextFrame.HasText -eq -1) } catch {}
                if (-not $has) { continue }
                if ($sh.TextFrame.AutoSize -ne 0) { continue }
                $bh = $sh.TextFrame.TextRange.BoundHeight
                $bw = $sh.TextFrame.TextRange.BoundWidth
                if (($bh -gt $sh.Height + 2) -or ($bw -gt $sh.Width + 2)) {
                    $overflow++
                    $lines += ("slide={0} id={1} box={2}x{3} text={4}x{5}" -f $i, $sh.Id, [int]$sh.Width, [int]$sh.Height, [int]$bw, [int]$bh)
                }
            }
        }
    }
} catch {
    try { $pres.Close() } catch {}
    if (-not $attached) { try { $pp.Quit() } catch {} }
    Remove-Item -Recurse -Force $asciiDir -ErrorAction SilentlyContinue
    Fail "export_failed"
}

try { $pres.Close() } catch {}
if (-not $attached) { try { $pp.Quit() } catch {} }
Remove-Item -Recurse -Force $asciiDir -ErrorAction SilentlyContinue

# 可选：原 HTML 逐页截图，方便并排比对
if ($Html -and (Test-Path -LiteralPath $Html)) {
    $edge = "C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
    if (Test-Path -LiteralPath $edge) {
        $refDir = Join-Path $OutDir "ref"
        New-Item -ItemType Directory -Force -Path $refDir | Out-Null
        # 用 [Uri] 生成绝对 URI：自带 盘符处理与非 ASCII 百分号编码，
        # 手动拼 "file:///" + EscapeUriString 在中文路径下会漏编码，Edge 报 path not found
        $full = (Resolve-Path -LiteralPath $Html).Path
        $url = ([System.Uri]$full).AbsoluteUri
        for ($i = 1; $i -le $png; $i++) {
            $dst = Join-Path $refDir ("ref_{0:D3}.png" -f $i)
            # 必须显式拼接：PowerShell 里 "$url?shot" 会把 ? 当成变量名的一部分，查询串丢失
            $target = $url + '?shot#' + $i
            $args2 = @("--headless=new", "--disable-gpu", "--hide-scrollbars", "--force-device-scale-factor=2", "--window-size=960,540", "--screenshot=$dst", $target)
            # Edge 在无头模式也会往 stderr 写日志；$ErrorActionPreference='Stop' 下
            # 原生程序写 stderr 会被当异常中断，所以这里临时放宽
            $prev = $ErrorActionPreference
            $ErrorActionPreference = 'Continue'
            try { & $edge @args2 2>$null | Out-Null } catch { }
            $ErrorActionPreference = $prev
        }
        Write-Output "RENDER_REF dir=$refDir"
    }
}

if ($CheckOverflow -and $overflow -gt 0) {
    $log = Join-Path $OutDir 'overflow.txt'
    $lines | Out-File -FilePath $log -Encoding utf8
    Write-Output "RENDER_OK png=$png dir=$OutDir overflow=$overflow detail=$log"
}
else {
    Write-Output "RENDER_OK png=$png dir=$OutDir overflow=$overflow"
}
