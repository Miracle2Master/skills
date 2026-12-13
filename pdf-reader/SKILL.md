---
name: pdf-reader
description: |
  读取 PDF 文件内容。两种模式：(1) 仅读取正文文本，(2) 读取正文 + 审阅批注（高亮、删除线、Popup 注释等）。
  当用户提到：读取 PDF、查看 PDF、PDF 内容、PDF 批注、PDF 审阅意见、PDF 标注、审稿人批注、读取论文修改意见时使用。
license: MIT
metadata:
  author: user
  version: "1.1.0"
---

# PDF Reader Skill — PDF 读取与批注提取

## 技能概述

本 Skill 提供两种 PDF 读取模式：

| 模式 | 说明 | 适用场景 |
|------|------|----------|
| **📖 模式 A：仅读正文** | 逐页提取 PDF 文字内容 | 阅读论文、查看文档、提取文字 |
| **📝 模式 B：正文 + 批注** | 除正文外，还提取高亮/删除线/审阅意见 | 读取修改意见、整理审稿批注 |

**依赖**：Node.js + `pdfjs-dist`（脚本自带自动安装逻辑）

---

## 使用方法

### 📖 模式 A：仅读正文（默认，用于普通 PDF）

当 PDF **没有批注**或**只需看内容**时使用此模式：

```bash
node -e "
const fs = require('fs');
try { require.resolve('pdfjs-dist/legacy/build/pdf.mjs'); }
catch(e) { require('child_process').execSync('npm install pdfjs-dist', {stdio:'inherit', cwd: process.env.HOME || process.env.USERPROFILE}); }
const pdfjsLib = require('pdfjs-dist/legacy/build/pdf.mjs');

(async () => {
    const data = new Uint8Array(fs.readFileSync('{PDF_PATH}'));
    const doc = await pdfjsLib.getDocument({ data }).promise;
    console.log('Total pages:', doc.numPages, '\n');

    for (let i = 1; i <= doc.numPages; i++) {
        const page = await doc.getPage(i);
        const textContent = await page.getTextContent();
        const pageText = textContent.items.map(it => it.str).join(' ');
        console.log('=== PAGE ' + i + ' ===');
        console.log(pageText);
        console.log('');
    }
})().catch(e => console.error(e.message));
"
```

### 📝 模式 B：正文 + 批注（用于有审阅标记的 PDF）

当 PDF 含有审阅人的**高亮、删除线、批注弹窗**时使用此模式：

```bash
node -e "
const fs = require('fs');
try { require.resolve('pdfjs-dist/legacy/build/pdf.mjs'); }
catch(e) { require('child_process').execSync('npm install pdfjs-dist', {stdio:'inherit', cwd: process.env.HOME || process.env.USERPROFILE}); }
const pdfjsLib = require('pdfjs-dist/legacy/build/pdf.mjs');

(async () => {
    const data = new Uint8Array(fs.readFileSync('{PDF_PATH}'));
    const doc = await pdfjsLib.getDocument({ data }).promise;
    console.log('Total pages:', doc.numPages, '\n');

    for (let i = 1; i <= doc.numPages; i++) {
        const page = await doc.getPage(i);
        const textContent = await page.getTextContent();
        const annotations = await page.getAnnotations();

        const pageText = textContent.items.map(it => it.str).join(' ');
        console.log('=== PAGE ' + i + ' ===');
        console.log(pageText);
        console.log('');

        if (annotations.length > 0) {
            let count = 0;
            for (const ann of annotations) {
                const contents = ann.contentsObj?.str || ann.contents || '';
                const overlaid = ann.overlaidText || '';
                if (ann.subtype === 'Popup') continue;
                count++;

                const marker = ann.subtype === 'Highlight' ? '🔴' : ann.subtype === 'StrikeOut' ? '🟠' : '📌';
                console.log(marker + ' [' + ann.subtype + ']');
                if (overlaid) console.log('  原文: ' + overlaid.replace(/\n/g, ' '));
                if (contents) console.log('  意见: ' + contents);
                console.log('');
            }
            if (count > 0) console.log('(本页 ' + count + ' 条批注)\n');
        } else {
            console.log('(本页无批注)\n');
        }
    }
})().catch(e => console.error(e.message));
"
```

---

## 如何选择模式？

**判断逻辑**：先运行模式 A 快速扫描，如果输出中看到 `annotations` 或用户明确说"读取批注/修改意见"，再切换到模式 B。

如果无法预判 PDF 是否有批注，**直接使用模式 B**——它同时输出正文和批注，没有批注的页面会标注 `(本页无批注)`。

---

## 批注类型说明

| Subtype | 含义 | overlaidText | contents |
|---------|------|-------------|----------|
| **Highlight** | 高亮标记 | 被高亮的原文文字 | 审阅人的替换建议/批注 |
| **StrikeOut** | 删除线标记 | 被删除线划掉的原文 | 审阅人的替换建议（为空则表示直接删除） |
| **Popup** | 弹窗注释 | 无 | 与父注释相同（可忽略） |

### 注意事项

1. **中文批注**：contents 可能包含中文修改指令（如"前边加逗号""冒号后空格""放在句首"等）
2. **无建议高亮**：部分高亮仅有标记无替换文本，需与审阅人确认
3. **open 字段**：Popup 的 `open: true` 表示批注弹窗默认展开，`open: false` 表示折叠
4. **修改日期**：`creationDate` 和 `modificationDate` 记录批注的创建和修改时间

---

## 输出解读（模式 B）

运行脚本后，每处批注会输出：
```
🔴 [Highlight]
  原文: "original text"
  意见: "suggested replacement"

🟠 [StrikeOut]
  原文: "deleted text"
  意见: "replacement text" (为空则直接删除)
```

根据批注类型和内容判断操作意图：
- **Highlight + contents 有值** → 替换原文为建议文本
- **StrikeOut + contents 有值** → 替换原文为建议文本
- **StrikeOut + contents 为空** → 直接删除原文
- **Highlight + contents 为空** → 仅标记注意，需与审阅人确认
- **contents 为中文** → 格式/排版修改指令

---

## 技术原理

1. 使用 Mozilla `pdfjs-dist` (legacy build) 在 Node.js 环境解析 PDF
2. `page.getTextContent()` 提取页面正文文本
3. `page.getAnnotations()` 提取所有标注对象
4. 标注的 `overlaidText` 字段包含被标记的原文，`contents` 字段包含审阅人批注
5. Popup 标注的 `contents` 与其父标注相同，输出时过滤以避免重复
