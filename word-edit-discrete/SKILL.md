---
name: word-edit-discrete
description: |
  修改 Word（.docx）文件时的安全流程：先关闭 Word 进程与占用该文件的文档，在无占用状态下完成修改，改完后重新打开文件。
  当用户提到或触发以下情形时使用：修改 word、改 word、编辑 docx、更新 docx、写入 word、替换 word 内容、在 word 里加内容、改稿、word 被占用、文件正在使用中、无法保存 docx、close word then edit、关闭 word 再改。
  仅当需要写入 .docx 文件时调用；纯读取、查看、转换不改动文件时不要调用。
license: MIT
metadata:
  author: user
  version: "1.0.0"
---

# word-edit-discrete — Word 文件离散式修改流程

## 技能概述

本 Skill 规定修改 `.docx` 文件的标准动作序列：**先释放占用 → 再修改 → 改完重开**。核心目的是避免两件事：一是文件被 Word 占用导致写入失败或半途中断，二是在 Word 打开状态下修改导致用户已做的改动被覆盖丢失。

## 一、执行前提

任何写入 `.docx` 的操作，都必须按以下顺序执行，不得跳步。

第一，定位目标文件的绝对路径。用户可能只说「改那个 word」，此时先确认路径，不得猜测。

第二，检查占用状态。检查方式为两层：先看是否有 WINWORD 进程，再看目标文件能否以独占方式打开。两层都要查，因为 Word 可能在运行但没有打开该文件，也可能存在残留的锁文件。

第三，若目标文件正被打开，必须先征得用户同意再关闭。**不得擅自结束其他 Word 文档**，因为用户可能同时打开了多份带未保存改动的文件。

## 二、关闭阶段

关闭的目标是**释放目标文件的占用**，不是关闭整个 Word 应用。优先采用只关闭目标文档的方式：

```powershell
$w = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
for ($i = 1; $i -le $w.Documents.Count; $i++) {
  $d = $w.Documents.Item($i)
  if ($d.FullName -like '*TARGET_FILE_NAME.docx') {
    $d.Close(0)
  }
}
```

关闭前必须逐份列出所有已打开文档及其保存状态，向用户展示，并确认目标文档的 `Saved` 状态。若目标文档 `Saved=False`，先保存或明确告知用户存在未保存改动，由用户决定是否放弃。

只有在没有任何其他文档打开时，才允许执行 `$w.Quit()` 结束进程。**严禁在用户有其他文档未保存时调用 Quit**。

## 三、修改阶段

关闭成功后，先验证文件已解锁，再执行写入。

验证方式：以 `Open` / `ReadWrite` / 无共享方式尝试打开文件句柄，成功则立即关闭句柄并进入修改流程，失败则回到关闭阶段排查。

修改方式按文件生成来源选择：

若该 docx 由脚本或 pandoc 从源文件生成，**修改源文件后整体重新生成**，不要直接改 docx 的 XML 片段。这样样式、编号、交叉引用才不会错位。

若该 docx 是手工维护的成品，则解开 docx 包，定位 `word/document.xml` 中目标段落的 `<w:p>` 节点，按段落整体替换，替换后重新打包，并校验 XML 结构完整。

无论哪种方式，都不得在修改中途让 Word 占用文件。

## 四、重开阶段

修改完成后，用 Word 重新打开文件，使改动立即可见。打开时使用可见模式：

```powershell
$w = New-Object -ComObject Word.Application
$w.Visible = $true
$doc = $w.Documents.Open('ABSOLUTE_PATH.docx')
```

打开后做基本校验：核对页数与词数是否变化合理，确认关键段落存在，确认没有打开报错。

## 五、禁止事项

1. 不得在未检查占用的情况下直接写文件。
2. 不得擅自对用户其他已打开的 Word 文档执行关闭或保存。
3. 不得用另存新文件名的方式绕过占用问题。
4. 不得在 Word 打开状态下修改源文件并期待改动生效。
5. 不得直接编辑 docx 内的 XML 而不重新打包，否则文件会损坏。

## 六、汇报要求

按 `file-change-report` 技能汇报，另需额外说明三件事：关闭了哪些文档、修改落盘的具体路径、修改后重新打开的校验结果。
