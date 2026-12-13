---
name: html-to-pptx
description: |
  把「HTML 幻灯片」还原成**可编辑**的 PowerPoint（.pptx）。适用于单文件 HTML 演示稿：
  每页是一个绝对定位的 section/div，样式写在 <style> 或 inline style 里。
  覆盖：按原坐标 1:1 落位、CSS 层叠与选择器匹配、背景色/圆角/边框/阴影、
  图片嵌入、原生表格、按实测字宽预断行（避免标点跑行首、句号独占一行）、
  伪元素项目符号、上下标、原生 PowerPoint 公式（OMML，双击可编辑）。
  当用户提到或触发以下情形时使用：HTML 转 PPT、网页转 PPT、把 html 幻灯片转成 pptx、
  html 汇报转 ppt、HTML slides 转 PowerPoint、复刻网页版幻灯片、html to pptx、
  把浏览器里那套幻灯片做成 PPT、保留排版转成可编辑 PPT。
  不适用于：把 PPT 转成 HTML/图片、截长图、改已有的 .pptx（用 ppt-edit）。
license: MIT
metadata:
  author: user
  version: "1.0.0"
---

# html-to-pptx — HTML 幻灯片转可编辑 PPTX

## 核心思路

HTML 幻灯片里的每个元素都已经有精确的 CSS 坐标。**不要重新设计版式**，把
`left/top/width/height/background-color/font-size/color` 逐条翻译成 EMU 和 `Pt`
写进 pptx，形状就能和浏览器里一模一样，而且全部是原生可编辑对象。

像素换算：`1 px = 9525 EMU`（96 dpi），字号 `Pt = px * 0.75`。
幻灯片尺寸取 `#viewport` 的 `width/height`（常见 960×540）。

## 环境（本机实测）

| 项 | 值 |
|----|----|
| Python | `C:\Users\lenovo\.workbuddy\binaries\python\versions\3.13.12\python.exe` |
| 已装库 | python-pptx 1.0.2、lxml、Pillow |
| PowerPoint | Office16，COM 可用（导出预览、校验渲染） |
| 未装 | pywin32（用 PowerShell + COM，不要 `import win32com`） |

> `python` / `python3` 是商店占位别名，直接执行会 exit 49。用上表绝对路径。
> 一律加 `-I` 隔离模式。

## 流程

> **交付节奏（重要）**：默认走「转换 → 交付」，就一步。
> **不要每次都做结构校验，不要每次都导出渲染图，更不要问用户"要不要检查"。**
> 用户要看效果、要核对排版时会自己说。没说的，直接给文件。

### 第 1 步：先看 HTML，别急着跑

用 Read 打开源文件，确认三件事：

1. **每页是不是 `section.slide` 或同类容器** —— 数清页数，和 `hud` 里的页码对上
2. **`#viewport` 的宽高** —— 决定幻灯片尺寸
3. **有没有 `<script>` 生成内容** —— 纯静态的才能转；依赖 JS 渲染的要先 `?shot` 截图核对

同时确认图片资源目录（通常 `assets/`），检查每张图的真实宽高比，
**HTML 里写死的 `width/height` 可能和图片实际比例不符**，以 CSS 为准但记下差异。

### 第 2 步：转换

```bash
"$PY" -I "<SKILL_DIR>/scripts/html2pptx.py" "源.html" \
    -o "输出.pptx" --report "$TEMP/h2p_report.txt"
```

输出 `HTML2PPTX_OK slides=11 shapes=60 texts=56 pics=13 tables=4 out=...`，明细写 report。
**看到 `HTML2PPTX_OK` 且 `slides=` 与页数对得上就交付**，不必再往下跑任何检查。

常用参数：

| 参数 | 作用 |
|------|------|
| `--viewport 960x540` | 强制指定画布尺寸（默认读 `#viewport`） |
| `--select ".slide"` | 页面容器选择器（默认 `.slide, section.slide, .page`） |
| `--skip "#hud"` | 额外跳过的元素（默认已跳过 `script/style/#hud/.no-print`） |
| `--no-omit-background` | 不给页面容器填背景（默认会填 `#viewport` 背景色） |
| `--auto-wrap` | 交给 PowerPoint 自动折行。默认是预断行（排版贴近原图，但改字后不自动重排） |
| `--no-backup` | 不备份已存在的同名输出文件 |
| `--pages 1,6,17` | 只转换指定页，支持 `3-5` 区间混写。调单页时快得多 |
| `--dump-geometry` | 导出每个形状的期望坐标到 `.geometry.json`，供结构校验 |
| `--inline-math` | 把 `<sub>` / `<sup>` 转成原生 OMML 公式。写法见 §9.3 |

### 第 3 步：汇报，结束

按 `file-change-report` 技能汇报：生成了几页、原生对象与图片各多少、
哪些页是纯图片、输出路径。**不要写"已核对渲染"或"已校验"，因为你没做。**

## 按需检查（用户要求时才做）

用户说「检查一下」「看看有没有错位」「渲染对不对」时才跑，跑完如实报结果。

```bash
"$PY" -I "<SKILL_DIR>/scripts/roundtrip.py" "源.html" -o "输出.pptx"   # 预检 + 转换 + 结构校验
```

```
LINT_OK issues=62 pages=23 critical=0 warn=0
HTML2PPTX_OK slides=23 shapes=86 texts=70 pics=28 tables=20
GEOM_OK shapes=204 mismatch=0 tol=1.0px
ROUNDTRIP_OK slides=23 mismatch=0 overflow=skip
```

`GEOM_FAIL` 会逐条列出哪个形状偏了多少像素。

要看渲染图才加 `--render`，或直接调 COM 导出：

```powershell
powershell -NoProfile -Command "& '<SKILL_DIR>\scripts\render_check.ps1' -Path '输出.pptx' -OutDir \"$env:TEMP\h2p_preview\" -Html '源.html' -CheckOverflow"
```

注意：`-Command` 里**不能**用反引号换行，必须写成一行。
`-CheckOverflow` 用 COM 比较文字实际高度与形状高度，输出 `overflow=N`。

看图时只挑这几页，不要全部 23 页都看：

- `overflow` 非零的页
- 封面、封底（大字最容易溢出）
- 改动过的那几页
- 表格页、公式页（结构最容易出问题）

用户说「直接给我文件」时，立刻停止，不要再导出、不要再检查。

## 按页调试

调整某一页时不必重跑全量：

```bash
"$PY" -I html2pptx.py 源.html -o 单页.pptx --pages 6 --dump-geometry
"$PY" -I verify_geometry.py 单页.pptx
```

`--pages` 支持 `1,6,17` 与 `3-5` 混写，页码从 1 开始，对应 HTML 里
`.slide` 的出现顺序。产物只含被挑出的页，几何文件里仍记原始页码，
`verify_geometry.py` 会按出现顺序对齐，不受页码跳号影响。

注意：按页产出的 pptx **不能**替代全量产物，因为目录页码、页脚这类
跨页元素是各自独立生成的，合并仍需整份重新转换。

## 结构校验 vs 像素比对

| | 结构校验 `verify_geometry.py` | 像素比对（已废弃） |
|---|---|---|
| 判据 | 每个形状的 left/top/w/h，转换时就已算定 | 灰度差像素占比 |
| 阈值 | 1px，确定 | 无法设定，字体渲染差异就能淹没信号 |
| 能发现 | 元素丢失、错位、尺寸错、数量不符、越界 | 理论上能发现一切，实际噪声太大 |
| 发现不了 | 字体字形、抗锯齿、少量文字溢出 | — |

结论：**用结构校验做回归，用目视看图做最终确认。** 像素比对不作为判据。

`verify_geometry.py` 的用法：

```bash
# 转换时带上这个开关，才会写出期望几何
"$PY" -I html2pptx.py 源.html -o 输出.pptx --dump-geometry
# 然后校验
"$PY" -I verify_geometry.py 输出.pptx [--tol 1]
```

它比对的四件事：形状数量、left、top、宽高；另外检查是否超出画布。

## 已知陷阱与对策

### 1. 断行：必须自己算，不能交给 PowerPoint

PowerPoint 的自动换行和浏览器不一致，直接 `word_wrap=True` 会出现：
- 标点跑到行首（`，` `。` `）` 另起一行）
- 句号独占最后一行
- 和原图行数对不上

对策：脚本已内置 `layout_lines()`，用 PIL 读真实字体文件逐字测量宽度预先断行，
再在段落里插入 `<a:br/>`。禁则规则：行首禁 `，。、；：？！）】》”’`，行尾禁 `（【《“‘`，
ASCII 单词内部不拆行。

**测宽必须按混排算**：中日韩字符用 SimHei 宽度，ASCII 用 Times New Roman 宽度。
只用一种字体会算错 20% 以上。

### 2. 中文字体要同时写 latin 和 ea

`run.font.name` 只写 `<a:latin>`，中文回落成默认字体。脚本已同时写
`<a:ea>` 和 `<a:cs>`。手工补时要照做。

### 3. 断行的最后一道保险：宁可关掉自动换行

预断行之后如果留着 `word_wrap = True`，PowerPoint 会再折一次，出现
"GRN" 被拆成 "G"/"RN"、孤字独占一行。脚本默认把 `word_wrap` 设为
`False`，靠预断行控制排版。代价是用户大幅增删文字后不会自动重排，
需要 `--auto-wrap` 重新生成或手动整理。这个取舍要在汇报时讲清楚。

### 4. 公式：用 OMML，不要用文字拼

文本框里拼 `X` + 下标 `reco` + 上标 `(1)` 会在 PowerPoint 里被拉成一行
`Xreco(1)`，上下标完全不生效。

**HTML 侧怎么写**，见 §9.3：基字放 `<i>`，上下标用 `<sub>` / `<sup>`，
中文作为公式边界，转换时加 `--inline-math`。

要注入真正的公式，结构必须是（a14 直接包 oMathPara，**不要**套 `mc:AlternateContent`）：

```xml
<a14:m>
  <m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>
    <m:oMath>
      <m:sSub><m:e><m:r><m:t>ℒ</m:t></m:r></m:e>
             <m:sub><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>reco</m:t></m:r></m:sub>
      </m:sSub>
      ...
```

每个 `m:r` 里要带 `a:rPr`（`sz`/`solidFill`）才会按设定字号颜色渲染。
脚本的 `scripts/omml.py` 已封装 `msub / msup / msubsup / mfrac / add_math`。

### 5. 表格边框要写六遍

PowerPoint 表格没有「表格级」边框。`a:lnL/lnR/lnT/lnB` 必须逐单元格写进
`tcPr`，`w="0"` + `a:noFill` 才表示无边框。脚本的 `cell_borders()` 已处理。

另外 `firstRow/bandRow` 主题样式会覆盖你设的填充，必须全部设为 `0`：

```python
for a in ("firstRow","bandRow","firstCol","lastRow","lastCol","bandCol"):
    tblPr.set(a, "0")
```

### 6. 中文路径 + PowerShell

`-ExecutionPolicy Bypass` 会被安全检查拦，**不要用**。直接：

```powershell
powershell -NoProfile -Command "\$ErrorActionPreference='Stop'; ..."
```

中文文件名在 `New-Object -ComObject PowerPoint.Application` 后
`Presentations.Open()` 会报「系统找不到指定文件」。绕法：先把文件
`cp` 到纯 ASCII 路径再打开，或让用户手工打开后 `GetActiveObject()` 附着。

### 7. 图片比例

HTML 里 `width` 和 `height` 都写死时优先按 CSS 放；只写一个时按图片真实比例算另一个。
缩放变形是最容易被一眼看出的瑕疵。

### 8. 页面容器自身的背景（同层，不继承）

`#viewport` 上的背景色（如 `#F2F2F2`）要填到每页 slide 的 background，
否则 PPT 显示为白色，和原图不一致。

### 9. 验收清单

转换完逐页看 PNG，重点核这几项，都是实际踩过的：

- [ ] 页面背景色是否填上（不是纯白）
- [ ] 大标题有没有溢出或被多折一行
- [ ] 正文里英文串（GRN、scRNA-seq）有没有被拆成两行
- [ ] 标点有没有出现在行首
- [ ] 表格列宽是否平均/合理（`None` 宽被当成 0 是常见 bug）
- [ ] 表格隔行底色是否还原（CSS 常写在 `tbody tr:nth-child(odd)`）
- [ ] 项目符号（`::before` 的 `content`）有没有出现
- [ ] 图片有没有拉伸变形

## 什么时候必须退化成截图

以下情况**不要硬重建**，直接嵌入图片更靠谱：

- 复杂矢量图、架构图、流程图（原 HTML 本身就是 `<img>`）
- 含大量数学符号的公式块，且用户不需要编辑
- 元素数量超过 200、层级超过 6 层
- 依赖 canvas / SVG 动画渲染的页

判断标准：**重建成本 > 用户后续编辑收益**时用图片。

## 脚本清单

| 文件 | 用途 |
|------|------|
| `scripts/html2pptx.py` | 主转换器，CSS 解析 + 坐标翻译 + 断行 + 表格 |
| `scripts/omml.py` | OMML 公式构造工具 |
| `scripts/lint_html.py` | 转换前预检，按 CRIT/WARN/INFO 列出不支持的写法 |
| `scripts/verify_geometry.py` | 结构校验，比对形状位置尺寸与 HTML 期望值 |
| `scripts/roundtrip.py` | 一键串联预检、转换、结构校验、导出预览 |
| `scripts/render_check.ps1` | 导出 PNG 预览，可选并排对比原 HTML |

### 9.1 项目符号的 inline-block 占位不能丢

HTML 里项目符号常写成 `<span class="mk">•</span>`，CSS 给 `.mk` 设
`display:inline-block; width:26px`，浏览器靠这 26px 把符号和正文隔开。

转换器里这类元素会产出 `("gap", "", {...})` 记录，**必须保留**。早期版本
在段落收集时把 gap 过滤掉了，结果是符号紧贴正文，和 HTML 观感差很远。
保留后按"占位宽度 ÷ 字号"折算成相应数量的全角空格补进 run 里。

排查方法：打开 pptx 看首个段落的 run 列表，正常应是
`['➢', '　', '正文...']`，缺中间那个全角空格就是 gap 被吞了。

### 9.2 图片的 object-fit 与透明留白

`object-fit:contain` 现在已支持：按原始比例缩放并在框内居中。
但更稳的做法是把素材本身裁干净——画布四周的透明留白会让宽高比
失真，CSS 的 `width/height` 一写死就变形。`lint_html.py` 会报
`img-padding`（填充率低于 60%）和 `img-ratio`（CSS 比例与画布比例差超 3%）。

### 9.3 上下标与公式：HTML 怎么写

转换器只认 HTML 的语义标签判断数学结构，**不认 Unicode 上标字符**。
写成 `μ²`、`X₁` 之类会被当普通文字，进了公式区就是怪符号。

**基本写法**

```html
<!-- 下标 -->
<i>L</i><sub>reco</sub>
<!-- 上标 -->
<i>μ</i><sup>2</sup>
<!-- 同一个基字上既有上下标 -->
<i>X</i><sub>reco</sub><sup>(1)</sup>
```

三条约定：

1. **基字单独放在一个标签里**，紧跟 `<sub>` / `<sup>`。转换器取上下标前一个 run
   末尾的标识符片段当基字，`MSE(<i>X</i><sub>reco</sub>` 里的 `X` 会自动切出来。
2. **变量用 `<i>`**，转换器映射成 OMML 的斜体 `m:sty=i`；函数名与文字说明用
   普通文字或 `<strong>`，映射成正体 `m:sty=p`。`Var`、`MSE` 不必包 `<i>`。
3. **中文与全角标点是公式的边界**。转换器在中文处断开，一段里可以有多条公式，
   每条各自成为独立的 `m:oMath`。所以 `，取 <i>λ</i><sub>re</sub> = 0.1` 会正确
   拆成「文字 + 公式」。

**会转成原生公式的条件**

加 `--inline-math` 开关后，含 `<sub>` 或 `<sup>` 的片段一律转成 `m:oMath`，
不再按长度或等号筛选。短公式如 `ℝ^{N×M}`、`μ_g` 同样转换。

不加该开关时全部走 baseline 偏移：字号乘 0.7，下标 `baseline=-250`，
上标 `baseline=330`。这是 PowerPoint 原生文字属性，双击仍是普通文本，
渲染一定正确，但不是公式对象。

**不要用 Unicode 上下标字符**

| 错误写法 | 正确写法 |
|---|---|
| `μ²` | `<i>μ</i><sup>2</sup>` |
| `X_reco` | `<i>X</i><sub>reco</sub>` |
| `ℝᴺˣᴹ` | `ℝ<sup>N×M</sup>` |

Unicode 上下标字符在 Cambria Math 里覆盖不全，且转换器不识别，必须用标签。

**分数与根号**

目前只支持上下标，`m:f` 与 `m:rad` 需要 Python 端调用 `scripts/omml.py` 的
`mfrac`、`mrad` 手工构造，HTML 侧没有对应标签。斜杠写法 `μ²/θ` 会原样保留，
不会排成堆叠分数。

### 9.4 line-height 撑高实现的垂直居中

CSS 常见写法 `height:60.6px; line-height:60.6px` 靠行高等于高度做垂直居中，
浏览器把多余行距上下均分。PowerPoint 的固定行距只往上堆，会让文字整体下沉
约半个行距。

识别条件：单段落 + `|height - line-height| ≤ 2px` + 高度 ≤ 90px。
命中则改用 `anchor=middle`，并把行距还原为字号 × 1.15。

### 10. flex 布局必须在转换前改成绝对定位

`display:flex` 的横向排布在 pptx 里没有对应概念，脚本会把子元素逐个按
`left/top` 落位，flex 子项全部塌到 `left:0` 叠在一起。转换前把这类容器
改成 `position:absolute` + 固定 `left/width`，逐块写死坐标。

### 11. SVG 图标不会被渲染

HTML 里用 `<svg>` 画的图标在 pptx 里完全丢失，只剩一个白块。
需要图标时先用 PIL 生成 PNG 内联到 `assets/`，再用 `<img>` 引用。

### 12. clip-path 图形（六边形徽章等）

`clip-path` 不在脚本支持范围内。这类装饰要在 PIL 里画好带阴影的 PNG，
用 `<img>` 引用，而不是靠 CSS `clip-path` + `filter`。

### 13. 页脚贴底要留够高度

`top + height` 超过画布高度会让底部被裁掉。1280×720 画布下，
41.6px 高的页脚 `top` 最大只能到 678.4px。
