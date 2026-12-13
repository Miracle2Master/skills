---
name: ppt-edit
description: |
  修改 PowerPoint（.pptx）文件的标准流程与工具箱：先只读探明结构，再按 JSON 计划做最小改动，最后校验 + 渲染预览。
  覆盖文字替换（逐 run 保留字号/颜色/加粗，自动补中文字体 a:ea）、图表数据与内嵌工作簿、表格单元格、
  SmartArt 节点、版式配色批处理、增删页/复制页/重排、图片替换、备注修改。
  当用户提到或触发以下情形时使用：修改 ppt、改 PPT、编辑 pptx、更新汇报 ppt、替换幻灯片文字、
  改图表数据、改表格、改 SmartArt、统一 PPT 字体配色、加页删页、换图、重排幻灯片、
  修改前先看 PPT 结构、PPT 改完检查排版溢出、powerpoint edit、pptx edit、slide deck。
  纯读取/提取文本或转成 PDF、图片时不写入文件，只需用其中的 inspect 脚本，不必走完整编辑流程。
license: MIT
metadata:
  author: user
  version: "1.0.0"
---

# ppt-edit — PPTX 安全修改流程

## 为什么需要固定流程

python-pptx 保存时是**整个文件重写**，不是局部补丁。它保留了大部分未知 XML，但有四类东西会被静默破坏或丢失，且不会报错：

1. **中文字体**：`run.font.name` 只写 `<a:latin>`，中文实际走 `<a:ea>`。只设 name 会导致中文回落到默认字体，视觉上突然变样。
2. **格式被抹平**：`text_frame.text = "新文字"` 会把整段所有 run 合并成一个，字号、颜色、加粗、超链接全部丢失。
3. **复制页共享部件**：复制幻灯片后，新页与原页**指向同一个图表部件**，改一处两页一起变。
4. **SmartArt 文本**：不在 `slide.xml` 里，而在 `ppt/diagrams/dataN.xml`，且 `drawingN.xml` 存了渲染缓存，只改一处不生效。

因此本技能强制六步，不得跳步。

## 环境（本机实测）

| 项 | 值 |
|----|----|
| Python | `C:\Users\lenovo\.workbuddy\binaries\python\versions\3.13.12\python.exe` |
| 已装库 | python-pptx 1.0.2、lxml、Pillow、xlsxwriter |
| 未装 | pywin32、openpyxl（不要依赖） |
| PowerPoint | Office16 已装，COM 可用（用于导出预览与溢出检测） |
| 无 LibreOffice | 不要写 soffice 兜底逻辑 |

> `python` / `python3` 是微软商店占位别名，直接执行会 exit 49。**必须用上表的绝对路径。**
> 调用一律加 `-I` 隔离模式，避免当前目录的 `json.py` 之类被误导入。

## 六步流程（强制）

### 第 1 步：确认目标与占用

定位文件的绝对路径。用户只说"改那个汇报 PPT"时先确认路径，不得猜测。
然后检查是否被 PowerPoint 打开——`edit_pptx.py` 会自动检查 `~$xxx.pptx` 所有者文件、只读属性和写锁，返回 `EDIT_FAIL file_locked=...`。被占用时**不得擅自结束用户的 PowerPoint 进程**，先告知用户关闭。

### 第 2 步：只读探明结构

```powershell
& $PY -I "<SKILL_DIR>\scripts\inspect_pptx.py" "目标.pptx" --out "$env:TEMP\ppt_insp"
```

拿到两个文件，**用 Read 工具读 `structure.txt`**（stdout 只有一行 ASCII 摘要，因为控制台是 GBK）：

- `structure.txt` — 人读清单：每页每个形状的 `#shape_id 名称 [类型]`、文字、字号、字体、表格内容、图表系列、SmartArt 节点
- `structure.json` — 完整结构，脚本化定位时用

**禁止盲改。** 先看清单，按 `shape_id`（页内唯一且稳定）或精确 `name` 定位，不要用"第几个段落"这种脆弱方式。

### 第 3 步：写 JSON 计划

所有改动写进一个 JSON，`ops` 顺序执行。见下方「编辑操作」。
先跑 `--dry-run` 看命中数，确认无误再去掉。

### 第 4 步：执行

```powershell
& $PY -I "<SKILL_DIR>\scripts\edit_pptx.py" "plan.json" [--dry-run]
```

- 默认输出到计划的 `out` 字段；`out` 与源相同且 `backup=true`（默认）时，先备份到源目录的 `pptx_backup\` 子目录（带时间戳）
- 结果写入 `<out>.edit_report.json`：每个操作的命中数、错误列表、处理日志
- stdout：`EDIT_OK dry_run=False slides=4->5 shapes=5->7 errors=0 report=...`
- 退出码：0 成功；1 部分操作失败；2 文件不存在；3 文件被占用

**`errors` 非空时不得假装成功**，把错误原文报给用户。

### 第 5 步：校验 + 预览

部件完整性：

```powershell
& $PY -I "<SKILL_DIR>\scripts\verify_pptx.py" "源.pptx" "结果.pptx" --json "结果.edit_report.json"
```

检查 zip 部件是否有媒体/图表/SmartArt/母版丢失、是否异常缩水、`replace_text` 是否有 0 命中的操作。

渲染预览（必须做，文字溢出只有看图才发现）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File "<SKILL_DIR>\scripts\export_preview.ps1" `
    -Path "结果.pptx" -OutDir "$env:TEMP\ppt_preview" [-Slides "1,3,5-7"] -Width 1600 -CheckOverflow
```

然后用 **Read 工具读 PNG** 目视检查。`-CheckOverflow` 用 COM 比较 `TextRange.BoundHeight` 与形状高度，输出 `overflow=N`，明细写 `overflow.txt`。

只导改动页即可，但**首页、改动最密集的页、含表格/图表的页必须看**。

### 第 6 步：汇报

按 `file-change-report` 技能汇报，另需说明：改了几页、每个操作的命中数、校验结论（部件是否完整、有无溢出）、备份路径。

## 编辑操作

计划格式：

```json
{
  "file": "C:\\path\\deck.pptx",
  "out": "C:\\path\\deck.pptx",
  "backup": true,
  "ops": [ { "op": "...", ... } ]
}
```

`slides` 支持 `"all"`、`3`、`"1-5,8"`。

### replace_text — 文字替换（最常用）

```json
{"op":"replace_text","slides":"all","find":"2024年","replace":"2025年","scope":"text"}
```

可选：`regex:true`（支持 `\1` 反向引用）、`limit:1`、`shape_ids:[2,5]`、`names:["标题 1"]`、`scope:"notes"|"all"`。

- **按 run 替换**，格式化跟随首个命中 run，不会抹平格式
- **跨 run 命中也能处理**（一个词被拆在多个 run 里，常见于手动改过格式的标题）
- 表格单元格、组合内文字、备注都在遍历范围内
- 报告里 `count` 为 0 说明没找到，`verify_pptx.py` 会把它标成 WARN

### set_font — 局部改字体

```json
{"op":"set_font","slides":"1-3","match":"研究背景","ea":"微软雅黑","latin":"Times New Roman","size":24,"bold":true,"color":"C00000"}
```

`match` 是段落级过滤：只有包含该文字的段落会被改，同框其它段落不受影响。支持 `regex`。
**改中文字体必须给 `ea`**，只给 `latin` 中文不会变。

### restyle — 按角色批量统一风格

```json
{"op":"restyle","slides":"all","roles":["body"],"style":{"ea":"微软雅黑","latin":"Segoe UI","size":18}}
```

`roles`：`title`（标题占位符或名称含"标题"/"Title"）、`body`（其余有文字的形状）。
适合"全篇正文统一字体字号"这类需求。改配色同理用 `color`。

### set_table_cell / replace_table — 表格

```json
{"op":"set_table_cell","slide":2,"name":"表格 3","cells":[{"row":0,"col":0,"text":"方法"}]}
{"op":"replace_table","slide":2,"name":"表格 3","rows":[["A","B"],["1","2"]]}
```

`set_table_cell` 保留单元格原有字体格式；`replace_table` 逐格写 `text`（会走 python-pptx 默认行为，格式按原单元格保留）。

### set_chart_data — 图表数据

```json
{"op":"set_chart_data","slide":3,"name":"图表 1",
 "categories":["精确率","召回率","F1"],
 "series":[{"name":"Ours","values":[0.92,0.88,0.90]}],
 "title":"对比结果"}
```

- 自动改写内嵌 xlsx（`ppt/embeddings/*.xlsx`），PowerPoint 里"编辑数据"能看到新值
- **自动检测共享部件并解耦**：复制过的页会各自独立，不会改一页带动两页
- 系列数量变化会导致颜色重排，尽量保持系列数不变

### set_smartart — SmartArt 节点

```json
{"op":"set_smartart","slide":3,"name":"图示 3","nodes":[{"index":1,"text":"新的根节点"}]}
```
或 `{"op":"set_smartart","slide":3,"name":"图示 3","find":"旧","replace":"新"}`

同时改 `dataN.xml` 与 `drawingN.xml` 缓存。`index` 是节点顺序（1 基），先用 inspect 看 `smartart ... : 节点1 | 节点2` 这行确认。

### 结构操作

```json
{"op":"duplicate_slide","slide":3,"move_to":4}
{"op":"delete_slide","slides":"5,7-8"}
{"op":"move_slide","from":1,"to":2}
{"op":"add_textbox","slide":1,"left":1,"top":5,"width":6,"height":1,"text":"说明","size":14,"ea":"等线"}
{"op":"set_notes","slide":4,"text":"讲到这里停下来"}
```

- `duplicate_slide` 沿用源页版式，深拷贝所有形状，重映射 rId，复制备注，**并克隆图表部件**
- `delete_slide` 同时 drop 关系；`slides` 支持区间
- `add_textbox` 坐标单位英寸（`unit:"pt"` 可切换）

### replace_image — 换图

```json
{"op":"replace_image","slide":1,"name":"图片 4","path":"C:\\new.png","fit":true}
```

替换 blip 的 embed 关系。`fit:true` 按新图宽高比缩放并居中，不变形。
注意：旧媒体文件会残留在包里（不影响显示），文件体积不会变小。

## 高频坑（实测）

1. **`tf.text = "..."` 会毁掉格式**。永远用 `replace_text` 或逐 run 赋值。
2. **中文变字体**：只设 `font.name` 不够，必须写 `a:ea`。本技能的 `set_font`/`restyle`/`add_textbox` 已自动处理。
3. **复制页共享图表**：`duplicate_slide` 已自动克隆；若用户手动复制过页，`set_chart_data` 也会检测引用数并解耦。
4. **SmartArt 改不动**：文本在 `ppt/diagrams/data1.xml`，不在 slide xml；只改数据不改 `drawing1.xml` 缓存，PowerPoint 显示旧字。
5. **文件被占用**：PowerPoint 打开时未必持有独占写锁，**必须靠同目录的 `~$xxx.pptx` 所有者文件判断**。以只读方式打开（`Open(path, -1, 0, 0)`）时不会生成该文件，此时可能误判——若保存报 `PermissionError`，提示用户关闭。
6. **只读属性**：从微信/邮件拿到的 pptx 常带只读属性（`IsReadOnly=True`），写入会 `PermissionError`。脚本会报 `readonly_attribute`，需用户确认后去掉只读。**不得擅自 attrib -R。**
7. **控制台 GBK**：脚本绝不向 stdout 打印中文正文，一律写 UTF-8 文件后用 Read 读。自己写临时脚本时同样遵守，否则 `UnicodeEncodeError`。
8. **形状名可能是中文**（"图片 1"、"图示 3"）。JSON 计划里写中文名时确保文件是 UTF-8 无 BOM；更稳妥的做法是用 inspect 得到的 `shape_id`。**实测坑：** python-pptx 新建的文件里形状名是英文（`Picture 1`、`Table 1`），而 PowerPoint 界面显示中文；用 PowerShell here-string 生成含中文的 JSON 时，内容会按 GBK 写入导致名称对不上。**结论：优先用 `shape_id`；写 JSON 计划一律用 Python 的 `json.dump(..., ensure_ascii=False)` 生成，或直接用 Write 工具写 UTF-8 文件。**
9. **别用 COM 生成 SmartArt 做测试**：`SmartArtLayouts` 在无界面实例里可能为 0，`SaveCopyAs` 还可能存成 `.ppt`。
10. **预览用 COM 时不要 `Quit()` 用户的实例**：先 `GetActiveObject` 尝试附着，只有自己新建的实例才 Quit。`export_preview.ps1` 已按此实现。

## 失败处理

| 现象 | 应对 |
|------|------|
| `EDIT_FAIL file_locked` | 告知用户关闭 PowerPoint，不擅自 kill 进程 |
| `EDIT_FAIL readonly_attribute` | 说明原因，征得同意后再去只读 |
| `errors` 里有 `shape not found` | 名称写错或该页形状变了，回第 2 步重新 inspect |
| `count: 0`（replace_text） | 文字不在该页/被拆分成多段且含换行，检查 `slides` 范围和原文 |
| `VERIFY_WARN critical=N` | 有部件丢失，**停止交付**，用备份回滚并排查 |
| `overflow=N` | 读 `overflow.txt` 找具体形状，缩小字号或加宽框，重跑 |
| PowerPoint 打不开结果文件 | 用备份回滚；记录失效的操作，最小化复现 |

**任何一步失败都不许"另存为新文件名"绕过，也不许把失败当成功汇报。**

## 与其他技能的关系

- 汇报改动走 `file-change-report`
- 文件被占用需要关文档时，可参考 `word-edit-discrete` 的关闭策略（只关目标文档，不 Quit）
- 改 PPT 之前若需要先改 Word 底稿，走 `word-edit-discrete`
