# AI Document Tools Design Specification

## read_doc_structure & edit_doc_content & insert_cloned_elements

> 三个面向 AI Agent 的 Word 文档操作工具，基于 **Aspose.Words** 实现对 .docx 文件的结构化读取与精准编辑。

---

## 1. 设计目标

AI Agent 需要操作 Word 文档（如根据模板生成投标书、填写报告表格等），但 Word 文档是富格式二进制文件，AI 无法直接理解其内部结构。我们需要解决三个核心问题：

1. **让 AI "看懂" Word 文档** — 将复杂的 Word 结构转译为 AI 可理解的文本索引格式
2. **让 AI "精准编辑" Word 文档** — 通过索引定位 + 操作指令实现无损编辑，保留原始格式
3. **让 AI "扩展文档结构"** — 通过克隆已有 TABLE 元素实现文档结构的增量扩展

### 1.1 设计约束

- 编辑后生成新文件，**不修改源文件**（不可变性）
- 所有编辑操作必须**保留原始格式**（字体、样式、合并单元格等）
- 工具输出面向 AI 消费，需要**紧凑且结构化**，减少 token 开销
- 支持大文档的**分段读取**，避免一次性输出超出上下文窗口
- AI 始终使用**原始文档坐标**，工具内部自动完成索引转换

### 1.2 工具总览

| 工具 | 职责 | 典型场景 |
|------|------|----------|
| `read_doc_structure` | 读取文档结构 | 了解文档骨架、查看表格内容 |
| `edit_doc_content` | 范围提取 + 数据填充 | 填写表格、替换文本、提取章节 |
| `insert_cloned_elements` | TABLE 元素增量克隆 | 复制表格结构以填写多份数据 |

---

## 2. 核心概念：Body Children 扁平索引

### 2.1 Word 文档的内部结构

Word 文档由多个 Section 组成，每个 Section 包含一个 Body，Body 下的直接子节点只有两种类型：

```
Document
  └── Section[]
        └── Body
              ├── Paragraph  (段落)
              └── Table      (表格)
```

### 2.2 扁平化索引设计

我们将所有 Section 的 Body Children 收集到一个**扁平列表**中，每个元素分配一个全局索引 `[index]`。这个索引是三个工具之间的桥梁——`read_doc_structure` 输出索引，`edit_doc_content` 和 `insert_cloned_elements` 通过索引定位操作目标。

```pseudocode
function collectAllBodyChildren(document):
    allChildren = []
    for each section in document.sections:
        body = section.body
        for each child in body.directChildren:
            if child is Paragraph or child is Table:
                allChildren.append(child)
    return allChildren
```

**示例**：一个包含标题、正文、表格的文档被展平为：

```
[0]  Paragraph  "第一章 项目概述"    (Heading1)
[1]  Paragraph  "本项目旨在..."       (Normal)
[2]  Paragraph  ""                    (空段落)
[3]  Table      5×4                   (表格)
[4]  Paragraph  "第二章 技术方案"    (Heading1)
[5]  Paragraph  "采用微服务架构..."   (Normal)
```

AI 看到 `[3]` 是一个 5 行 4 列的表格，就可以通过 `elementIndex=3` 精确定位到它进行编辑。

---

## 3. Tool 1: read_doc_structure

### 3.1 职责

将 Word 文档的物理结构转译为 AI 可理解的带索引文本，支持两种模式：

| 模式 | 用途 | 输出特点 |
|------|------|----------|
| **overview** | 快速了解文档全貌 | 标题完整、正文截断、表格仅显示尺寸、空段落折叠 |
| **detail** | 查看指定区间的完整内容 | 段落全文、表格逐单元格输出、含合并标记 |

### 3.2 参数设计

```
read_doc_structure({
    fileId:     string  (required)  // 文件唯一标识
    mode:       enum    (optional)  // "overview" | "detail", 默认 "overview"
    startIndex: int     (optional)  // detail 模式的起始索引（含）
    endIndex:   int     (optional)  // detail 模式的结束索引（不含）
})
```

### 3.3 返回结构

```
{
    fileId:        string   // 文件ID
    fileName:      string   // 原始文件名
    totalElements: int      // Body Children 总数
    content:       string   // 格式化后的结构文本
}
```

### 3.4 Overview 模式格式化逻辑

**设计原则**：用最少的 token 让 AI 掌握文档骨架。

```pseudocode
function formatOverview(bodyChildren):
    output = ""
    i = 0
    while i < bodyChildren.length:
        node = bodyChildren[i]

        if node is Paragraph:
            text = cleanControlChars(node.text)

            if isHeading(node):
                // 标题段落：完整保留，带样式标注
                output += "[{i}] P({styleName}) \"{text}\"\n"
                i++

            else if text is not empty:
                // 普通段落：截断到 50 字符
                preview = text.length > 50 ? text[0:50] + "..." : text
                output += "[{i}] P \"{preview}\"\n"
                i++

            else:
                // 连续空段落：折叠为一行
                start = i
                while i < length AND isEmptyParagraph(bodyChildren[i]):
                    i++
                if i - start == 1:
                    output += "[{start}] P \"\"\n"
                else:
                    output += "[{start}-{i-1}] {i-start}个空段落\n"

        else if node is Table:
            rows = node.rowCount
            cols = maxColumnCount(node)
            tableName = findPrecedingParagraphText(bodyChildren, i)
            output += "[{i}] TABLE {rows}×{cols} \"{tableName}\"\n"
            i++

    return output
```

**输出示例**：

```
[0] P(Heading1) "第一章 项目概述"
[1] P "本项目旨在构建一个智能化的文档处理平台，支持多种..."
[2-4] 3个空段落
[5] TABLE 8×4 "项目基本信息表"
[6] P(Heading1) "第二章 技术方案"
[7] P "采用微服务架构，核心技术栈包括..."
[8] TABLE 12×6 "技术选型对比表"
```

### 3.5 Detail 模式格式化逻辑

**设计原则**：完整暴露内容，为编辑操作提供精确的行列坐标。

```pseudocode
function formatDetail(bodyChildren, start, end):
    output = ""
    for i from start to end:
        node = bodyChildren[i]

        if node is Paragraph:
            style = getStyleName(node)
            text = cleanControlChars(node.text)
            styleStr = (style == "Normal") ? "" : "({style}) "
            output += "[{i}] P {styleStr}\"{text}\"\n"

        else if node is Table:
            output += "[{i}] TABLE {rows}×{cols} \"{tableName}\"\n"

            for r in 0..rowCount:
                output += "  r{r}: "
                for c in 0..cellCount:
                    cell = table[r][c]

                    if cell.verticalMerge == PREVIOUS:
                        output += "(merged)"
                    else:
                        cellText = cleanControlChars(cell.text)
                        if cellText is empty:
                            output += "{r{r},c{c}}"  // 空单元格用坐标占位
                        else:
                            output += "\"{cellText}\""

                        // 标注合并信息
                        if colSpan > 1:  output += "(colspan={colSpan})"
                        if rowSpan > 1:  output += "(rowspan={rowSpan})"

                    output += " | "  // 列分隔符
                output += "\n"

    return output
```

**输出示例**：

```
[5] TABLE 4×3 "项目基本信息表"
  r0: "项目名称" | "XXX智慧平台建设项目"(colspan=2)
  r1: "建设单位" | "XX市信息中心" | "联系人"
  r2: "项目预算" | {r2,c1} | {r2,c2}
  r3: "建设周期" | {r3,c1} | {r3,c2}
```

AI 看到 `r2,c1` 是空的，就知道该往 `elementIndex=5, rowIndex=2, colIndex=1` 写入内容。

### 3.6 关键细节

**表格命名**：向前回溯找最近的非空段落文本作为表格名称，遇到另一个表格则停止。这让 AI 能通过名称而非纯索引识别表格。

```pseudocode
function findTableName(bodyChildren, tableIndex):
    for i from tableIndex-1 down to 0:
        if bodyChildren[i] is Paragraph:
            text = cleanText(bodyChildren[i].text)
            if text is not empty:
                return truncate(text, 30)
        if bodyChildren[i] is Table:
            break  // 遇到另一个表格就停止
    return null
```

**合并单元格处理**：
- 横向合并（colspan）：检测 `HorizontalMerge.FIRST`，向右计数连续的 `PREVIOUS`
- 纵向合并（rowspan）：检测 `VerticalMerge.FIRST`，向下计数连续的 `PREVIOUS`
- 被合并的单元格显示 `(merged)` 标记

---

## 4. Tool 2: edit_doc_content

### 4.1 职责

基于 `read_doc_structure` 返回的索引，对 Word 文档执行**范围提取**和**数据填充**操作。结果保存为新文件，并自动返回新文档的结构概览。

**注意**：结构变更（克隆 TABLE 元素）由独立工具 `insert_cloned_elements` 负责，本工具仅处理数据填充。

### 4.2 执行管道

```
extractRange → operations
```

两个阶段均为可选，但至少需要提供其中之一。

| 组合 | 典型场景 |
|------|----------|
| extractRange | 仅提取章节为独立文件 |
| operations | 直接编辑文档 |
| extractRange + operations | 提取章节后填充数据 |

### 4.3 参数设计

```
edit_doc_content({
    sourceFileId: string  (required)  // 源文件ID

    extractRange: {                   // 可选：提取子区间为独立文档
        startIndex: int               // 起始元素索引（含）
        endIndex:   int               // 结束元素索引（不含）
    }

    operations: [                     // 可选：编辑操作列表
        {
            type:         enum        // "set_cell" | "fill_table_rows" | "fill_kv_table" | "replace_text"
            elementIndex: int         // 目标元素的 body child 索引
            // ... 各操作类型的专属参数（见第 6 节）
        }
    ]
})
```

**关键约束**：
- 至少需要提供 `extractRange` 或 `operations` 之一
- 所有操作批量提交，减少调用次数

### 4.4 索引坐标体系 — AI 始终使用原始文档坐标

**这是一个重要的易用性设计。**

AI 通过 `read_doc_structure` 获得的索引是原始文档的坐标。当 `extractRange` 指定后，文档会被裁剪，内部索引会归零。如果要求 AI 自行计算偏移量（`新索引 = 原索引 - extractRange.startIndex`），容易出错。

**解决方案**：工具内部自动转换。AI 传入的所有索引始终基于原始文档，工具层计算偏移量并转换。

```pseudocode
// 在工具层（Tool 层，非 Service 层）完成索引转换
offset = extractRange.startIndex ?? 0
endIndex = extractRange.endIndex

if offset > 0:
    for each op in operations:
        if op.elementIndex < offset OR op.elementIndex >= endIndex:
            return error("elementIndex {op.elementIndex} 不在 extractRange [{offset},{endIndex}) 范围内")
        op.elementIndex -= offset
```

**索引边界校验**：转换前验证 elementIndex 是否落在 extractRange 范围内。如果超出范围，错误信息使用 AI 传入的原始坐标，避免转换后的负数索引导致困惑。

### 4.5 返回结构

```
{
    fileId:           string    // 新生成文件的ID
    fileName:         string    // 输出文件名（原名_edited.docx）
    successCount:     int       // 成功操作数
    failCount:        int       // 失败操作数
    totalElements:    int       // 新文档的元素总数
    structure:        string    // 新文档的结构概览（自动调用 read_doc_structure overview）
    failedOperations: string[]  // 失败操作的描述（仅在有失败时出现）
}
```

**自动返回结构概览**：编辑完成后，工具自动对新文件调用 `read_doc_structure(mode="overview")`，将结果附在返回值中。这样 AI 无需额外调用即可了解编辑后的文档结构。

```pseudocode
// 编辑完成后自动读取新文档结构
newFileId = saveAndUpload(document)

try:
    structureOverview = readDocStructure(newFileId, mode="overview")
catch error:
    structureOverview = "(结构读取失败，请手动调用 read_doc_structure)"

return {
    fileId: newFileId,
    successCount, failCount,
    totalElements: structureOverview.totalElements,
    structure: structureOverview.content,
    failedOperations
}
```

---

## 5. Tool 3: insert_cloned_elements

### 5.1 设计背景

许多文档包含**重复结构的表格**。例如一份简历模板中有一个"项目经历"表格，需要根据实际项目数量复制多份后分别填写。`edit_doc_content` 的 `operations` 无法实现元素级的结构增删，因此由独立工具 `insert_cloned_elements` 负责。

**工具分离的原因**：克隆操作会改变文档结构（插入新元素），导致元素索引发生不可预测的变化。如果与 `operations` 放在同一次调用中，AI 需要"预测"克隆后的索引，而这在调用前不可能知道。拆分为两次调用：先克隆 → 获得新索引 → 再填充，逻辑更清晰。

### 5.2 参数设计

```
insert_cloned_elements({
    sourceFileId: string  (required)  // 当前最新文件ID

    cloneInserts: [                   // 必选：克隆插入定义列表
        {
            templateFileId:     string  // 模板来源文件ID（通常与 sourceFileId 相同）
            templateStartIndex: int     // 模板片段起始索引（含，必须指向 TABLE）
            templateEndIndex:   int     // 模板片段结束索引（不含，TABLE 索引 + 1）
            insertAfterIndex:   int     // 插入到目标文档该索引之后（-1 = 插入到开头）
            count:              int     // 额外副本数（默认 1，原件已存在，需要 3 个总共 → count: 2）
        }
    ]
})
```

### 5.3 关键设计决策

**仅克隆 TABLE 元素**：`templateStartIndex` 必须指向 TABLE，`templateEndIndex = TABLE 索引 + 1`。不要将标题段落包含在克隆范围内（endIndex 是不含的）。

**count 是额外副本数**：原件已存在于文档中，count 表示需要额外克隆几份。需要 3 个相同表格 → count: 2。

**相邻 TABLE 自动分隔**：当克隆的 TABLE 插入位置的前一个元素也是 TABLE 时，自动插入空段落作为分隔符，防止 Word 将两个相邻表格合并为一个。

**支持跨文件克隆**：`templateFileId` 可以指向不同的文件，支持从模板文件中提取 TABLE 插入到目标文件。模板文件使用内部缓存，同一文件只加载一次。

**降序执行**：多个 cloneInserts 按 `insertAfterIndex` 从大到小执行，防止前面的插入导致后面的索引漂移。每次插入后刷新目标文档的索引列表。

### 5.4 执行逻辑

```pseudocode
function executeCloneInserts(targetDocument, cloneInserts):
    targetChildren = collectAllBodyChildren(targetDocument)
    templateDocCache = {}

    // 按 insertAfterIndex 降序排列
    sorted = cloneInserts.sortDescendingBy(insertAfterIndex)

    for each cloneInsert in sorted:
        validate(cloneInsert, targetChildren.size)

        // 加载模板文档（带缓存）
        templateDoc = loadOrCache(cloneInsert.templateFileId, templateDocCache)
        templateChildren = collectAllBodyChildren(templateDoc)

        // 深拷贝模板片段
        segment = []
        for i from templateStartIndex to templateEndIndex:
            segment.append(deepClone(templateChildren[i]))

        // 执行插入
        insertClonedSegment(targetDocument, targetChildren, segment, cloneInsert)

        // 刷新目标索引
        targetChildren = collectAllBodyChildren(targetDocument)

function insertClonedSegment(targetDocument, targetChildren, segment, cloneInsert):
    count = cloneInsert.count ?? 1
    anchor = targetChildren[cloneInsert.insertAfterIndex]  // -1 时插入到开头
    parent = anchor.parent

    for copy from 0 to count:
        for each node in segment:
            imported = importNode(deepClone(node))

            // 相邻 TABLE 自动插入空段落分隔符
            if anchor is TABLE and imported is TABLE:
                separator = new Paragraph()
                parent.insertAfter(separator, anchor)
                anchor = separator

            parent.insertAfter(imported, anchor)
            anchor = imported
```

### 5.5 返回结构

与 `edit_doc_content` 相同格式，自动返回新文件ID和结构概览。

```
{
    fileId:           string    // 新生成文件的ID
    fileName:         string    // 输出文件名
    successCount:     int       // 成功的 cloneInsert 数
    failCount:        int       // 失败数
    totalElements:    int       // 新文档的元素总数
    structure:        string    // 新文档的结构概览
    failedOperations: string[]  // 失败描述（仅在有失败时出现）
}
```

### 5.6 使用示例

文档中 `[25]` 是一个"项目经历"表格，需要复制成 3 个：

```
insert_cloned_elements({
    sourceFileId: "file-abc",
    cloneInserts: [{
        templateFileId: "file-abc",       // 从自身克隆
        templateStartIndex: 25,           // TABLE 索引
        templateEndIndex: 26,             // TABLE 索引 + 1
        insertAfterIndex: 25,             // 插入到原表格之后
        count: 2                          // 额外 2 份，加上原件共 3 个
    }]
})
```

克隆后的文档结构：
```
[25] TABLE 5×4 "项目经历表"     ← 原件
[26] P ""                        ← 自动分隔符
[27] TABLE 5×4                   ← 克隆 1
[28] P ""                        ← 自动分隔符
[29] TABLE 5×4                   ← 克隆 2
```

---

## 6. operations — 编辑操作详解

### 6.1 set_cell — 填充单个表格单元格

**用途**：向指定表格的指定单元格写入文本值。

```
{
    type:         "set_cell"
    elementIndex: int       // 表格在 body children 中的索引
    rowIndex:     int       // 行号（从 0 开始）
    colIndex:     int       // 列号（从 0 开始）
    value:        string    // 要写入的文本
}
```

```pseudocode
function executeSetCell(bodyChildren, operation):
    table = bodyChildren[operation.elementIndex]  // 必须是 Table
    row   = table.rows[operation.rowIndex]
    cell  = row.cells[operation.colIndex]

    writeCellValue(cell, operation.value)
```

### 6.2 fill_table_rows — 批量填充横向数据表

**用途**：克隆模板行并批量填充数据，适合填写**横向数据表**（如人员清单、设备列表——每行是一条数据记录）。

```
{
    type:             "fill_table_rows"
    elementIndex:     int            // 表格索引
    templateRowIndex: int            // 模板行号（将被克隆后删除）
    rows:             string[][]     // 数据行，每行是一个字符串数组
}
```

```pseudocode
function executeFillTableRows(bodyChildren, operation):
    table       = bodyChildren[operation.elementIndex]
    templateRow = table.rows[operation.templateRowIndex]

    // 校验列数匹配
    for each rowData in operation.rows:
        if rowData.length != templateRow.cellCount:
            error("数据列数与表格列数不匹配，如果是纵向键值对表格请使用 fill_kv_table")

    // 收集模板行后方的占位行（填 N 行数据删 N-1 个占位行）
    extraToRemove = min(rows.length - 1, remainingRowsAfterTemplate)
    placeholderRows = table.rows[templateRowIndex+1 .. templateRowIndex+1+extraToRemove]

    insertAfter = templateRow

    for each rowData in operation.rows:
        // 深拷贝模板行（继承全部格式：边框、底色、字体等）
        newRow = deepClone(templateRow)

        // 重置纵向合并属性，避免与模板行错误关联
        for each cell in newRow.cells:
            cell.verticalMerge = NONE

        // 按列填入数据
        for c in 0..min(rowData.length, newRow.cellCount):
            writeCellValue(newRow.cells[c], rowData[c])

        // 插入到模板行之后
        table.insertAfter(newRow, insertAfter)
        insertAfter = newRow

    // 删除模板行
    templateRow.remove()

    // 删除占位行
    for each row in placeholderRows:
        row.remove()
```

**关键设计决策**：
- 克隆而非新建行，确保继承模板行的全部格式
- 必须重置 `verticalMerge`，否则克隆出的行会与原模板行产生错误的纵向合并
- 模板行最终被删除，结果文件中只保留数据行
- **列数校验**：数据列数必须与模板行列数匹配，不匹配时提示 AI 区分横向表和纵向表
- **占位行移除**：文档模板中通常有多行空占位行，填充数据后自动移除多余的占位行

### 6.3 fill_kv_table — 填充纵向键值对表格

**用途**：批量填充**纵向键值对表格**的值列。这类表格每行是一个固定标签 + 值的对，例如"项目名称: ___"、"建设单位: ___"。

与 `fill_table_rows`（横向数据表，新增数据行）互补。

```
{
    type:          "fill_kv_table"
    elementIndex:  int        // 表格索引
    values:        string[]   // 值列表，按行顺序填入
    valueColIndex: int        // 可选：值列索引，默认最后一列
    startRowIndex: int        // 可选：起始行索引，默认 0
}
```

```pseudocode
function executeFillKvTable(bodyChildren, operation):
    table    = bodyChildren[operation.elementIndex]  // 必须是 Table
    startRow = operation.startRowIndex ?? 0
    valueCol = operation.valueColIndex ?? (maxColCount(table) - 1)

    // 校验行数
    if startRow + values.length > table.rowCount:
        error("values 数量 + startRowIndex 超出表格行数")

    for i in 0..values.length:
        row  = table.rows[startRow + i]
        cell = row.cells[valueCol]
        writeCellValue(cell, values[i])
```

**选择 fill_table_rows 还是 fill_kv_table？**
- 横向数据表（每行一条记录，需要新增行）→ `fill_table_rows`
- 纵向键值对表格（每行一个标签+值，行数固定）→ `fill_kv_table`

### 6.4 replace_text — 替换段落文本

**用途**：替换或设置段落中的文本内容。

```
{
    type:         "replace_text"
    elementIndex: int       // 段落索引
    oldText:      string    // 要替换的文本（空字符串 = 整段替换）
    newText:      string    // 新文本（支持 \n 创建多段落）
}
```

```pseudocode
function executeReplaceText(document, bodyChildren, operation):
    paragraph = bodyChildren[operation.elementIndex]  // 必须是 Paragraph

    if operation.oldText is empty:
        // 模式A：整段替换
        setParaText(paragraph, operation.newText)
    else:
        // 模式B：局部文本替换
        // 先合并碎片化的 Run，再执行查找替换
        mergeAdjacentRuns(paragraph)
        paragraph.range.replace(operation.oldText, operation.newText, matchCase=true)
```

**为什么需要合并 Run？**

Word 内部将一个段落的文本拆分为多个 Run（文本片段），即使连续文本格式相同也可能被拆成多个 Run（编辑历史导致）。例如 "项目名称" 可能被存储为 `["项", "目名", "称"]` 三个 Run。直接对单个 Run 做文本替换会匹配失败，因此需要先合并相邻同格式 Run。

```pseudocode
function mergeAdjacentRuns(paragraph):
    runs = paragraph.runs
    for i from runs.length-1 down to 1:
        current  = runs[i]
        previous = runs[i-1]
        if isSameFormat(current.font, previous.font):
            previous.text = previous.text + current.text
            current.remove()
```

**多段落支持**：当 `newText` 包含 `\n` 时，会在当前段落后插入新段落：

```pseudocode
function setParaText(paragraph, text):
    referenceFont = paragraph.runs[0].font  // 保存格式参考

    if text contains "\n":
        parts = text.split("\n")

        // 第一段写入当前段落
        paragraph.runs.clear()
        paragraph.runs.add(new Run(parts[0], referenceFont))

        // 后续段落逐个插入（包括空段落）
        insertAfter = paragraph
        for i from 1 to parts.length:
            newPara = shallowClone(paragraph)  // 继承段落格式（对齐、缩进等）
            if parts[i] is not empty:
                newPara.runs.add(new Run(parts[i], referenceFont))
            // 空 parts[i] → 创建无 Run 的空段落（保留换行语义）
            paragraph.parent.insertAfter(newPara, insertAfter)
            insertAfter = newPara
    else:
        paragraph.runs.clear()
        paragraph.runs.add(new Run(text, referenceFont))
```

**空行处理**：`"第一行\n\n第三行"` 会产生 3 个段落——第一行、空段落、第三行。空段落始终创建，不会被跳过，保证 `\n` 的语义与 AI 预期一致。

### 6.5 操作执行顺序 — 逆序排列防索引漂移

**这是一个关键的设计决策。**

`fill_table_rows` 会插入新行，`replace_text` 的 `\n` 会插入新段落——这些操作会改变后续元素的实际位置。如果按正序执行，后面的 `elementIndex` 就不再准确。

**解决方案**：按 `elementIndex` 从大到小排序后执行，确保前面的元素不受影响。

---

## 7. 编辑主流程

```pseudocode
function editDocument(request):
    document = loadDocument(request.sourceFileId)

    // ========== Phase 1: extractRange ==========
    if request.extractRange is not null:
        document = extractRange(document, request.extractRange)

    // ========== Phase 2: cloneInserts ==========
    if request.cloneInserts is not empty:
        successCount += executeCloneInserts(document, request.cloneInserts)

    // ========== Phase 3: operations ==========
    if request.operations is not empty:
        // 重新收集 body children（cloneInserts 可能已改变文档结构）
        bodyChildren = collectAllBodyChildren(document)

        sortedOps = request.operations.sortDescendingBy(elementIndex)
        for each op in sortedOps:
            try:
                executeOperation(document, bodyChildren, op)
                successCount++
            catch error:
                failCount++
                failedOperations.add(describe(op) + " -> " + error.message)

    // ========== 保存 & 返回 ==========
    outputBytes = document.save(DOCX)
    newFileId = fileService.upload(outputBytes, buildOutputFileName(originalName))

    // 自动读取新文档结构概览
    structureOverview = readDocStructure(newFileId, mode="overview")

    return {
        fileId: newFileId,
        successCount, failCount, failedOperations,
        totalElements: structureOverview.totalElements,
        structure: structureOverview.content
    }
```

---

## 8. 范围提取 — extractRange

**用途**：从大文档中提取指定区间作为独立子文档，再对子文档执行编辑。典型场景：从完整模板中提取某一章节生成独立文件。

```pseudocode
function extractRange(sourceDocument, range):
    bodyChildren = collectAllBodyChildren(sourceDocument)
    start = range.startIndex
    end   = range.endIndex

    newDocument = createEmptyDocument()
    currentSourceSection = bodyChildren[start].parentSection
    currentTargetSection = newDocument.firstSection

    // 复制页面设置（纸张大小、边距、方向等）
    copyPageSetup(currentSourceSection, currentTargetSection)
    // 复制页眉页脚
    copyHeadersFooters(currentSourceSection, currentTargetSection, newDocument)

    for i from start to end:
        elementSection = bodyChildren[i].parentSection

        // 检测 Section 边界变化，创建新 Section 保留分页
        if elementSection != currentSourceSection:
            currentSourceSection = elementSection
            newSection = createSection(newDocument)
            copyPageSetup(currentSourceSection, newSection)
            copyHeadersFooters(currentSourceSection, newSection, newDocument)
            currentTargetSection = newSection

        // 深拷贝节点到目标文档
        importedNode = newDocument.importNode(bodyChildren[i], deep=true)
        currentTargetSection.body.append(importedNode)

    return newDocument
```

提取后文档的索引从 0 开始，但 AI 不需要关心这个——工具层自动完成坐标转换（见 4.4 节）。

---

## 9. 格式保留策略

这是工具设计中最关键的部分之一——编辑后的文档必须与原文档视觉一致。

### 9.1 单元格写入的格式继承

写入单元格时，需要继承原有字体格式。查找策略按优先级：

```pseudocode
function writeCellValue(cell, value):
    firstParagraph = cell.firstParagraph ?? createParagraph()

    // 三级字体查找策略
    referenceFont = findReferenceFont(cell)

    // 清空内容但保留段落格式（对齐方式、缩进等）
    firstParagraph.runs.clear()
    removeExtraParagraphs(cell)  // 只保留第一个段落

    // 用参考字体创建新 Run
    newRun = new Run(value)
    if referenceFont is not null:
        copyFontProperties(referenceFont, newRun.font)
    firstParagraph.runs.add(newRun)

    // 垂直居中
    cell.verticalAlignment = CENTER

function findReferenceFont(cell):
    // 优先级 1：当前单元格内已有的 Run
    run = findFirstRun(cell)
    if run: return run.font

    // 优先级 2：同行其他单元格的 Run
    for each siblingCell in cell.parentRow.cells:
        run = findFirstRun(siblingCell)
        if run: return run.font

    // 优先级 3：表格第一行（表头）的 Run
    headerRow = cell.parentTable.rows[0]
    for each headerCell in headerRow.cells:
        run = findFirstRun(headerCell)
        if run: return run.font

    return null  // 使用默认字体
```

### 9.2 行克隆的格式继承

`fill_table_rows` 通过深拷贝模板行实现，自动继承：
- 单元格边框样式
- 背景色 / 底纹
- 字体格式
- 单元格宽度
- 对齐方式

唯一需要重置的是 `verticalMerge` 属性，防止新行与模板行产生意外的纵向合并。

### 9.3 字体属性复制

所有写入操作（writeCellValue、setParaText）统一使用 `copyFontProperties` 复制字体格式：

```pseudocode
function copyFontProperties(source, target):
    target.name           = source.name            // 西文字体
    target.nameFarEast    = source.nameFarEast     // 中文字体
    target.size           = source.size            // 字号
    target.bold           = source.bold            // 加粗
    target.italic         = source.italic          // 斜体
    target.color          = source.color           // 颜色
    target.underline      = source.underline       // 下划线
    target.strikethrough  = source.strikethrough   // 删除线
    target.highlightColor = source.highlightColor  // 高亮
```

共 9 个属性，覆盖正式文档中的常见格式需求（尤其是 `underline`，招标文件中的空白填写处 `_____` 依赖此属性）。

### 9.4 段落替换的格式继承

`replace_text` 和 `setParaText` 通过以下方式保持格式：
- 保存第一个 Run 的字体作为参考
- 新创建的 Run 通过 `copyFontProperties` 复制该字体属性
- 新插入的段落通过 `shallowClone(false)` 继承原段落的段落格式（对齐、缩进、行距等）

### 9.5 元素克隆的格式继承

`insert_cloned_elements` 通过 `deepClone(true)` + `importNode` 实现，自动继承原始节点的全部格式。相邻 TABLE 之间自动插入空段落作为视觉分隔，防止 Word 合并相邻表格。

---

## 10. 协作工作流

三个工具设计为配合使用。

### 10.1 简单场景 — 直接编辑

```
Step 1: 概览 → 了解文档结构
   read_doc_structure(fileId, mode="overview")
   → 获得文档骨架，识别关键元素位置

Step 2: 详情 → 查看目标区域
   read_doc_structure(fileId, mode="detail", startIndex=5, endIndex=10)
   → 获得表格的完整单元格内容，确认哪些需要填写

Step 3: 编辑 → 精确写入（返回值自动包含新文档结构概览）
   edit_doc_content(sourceFileId, operations=[
       { type: "replace_text", elementIndex: 1, oldText: "", newText: "..." },
       { type: "set_cell", elementIndex: 5, rowIndex: 2, colIndex: 1, value: "100万元" },
       { type: "fill_table_rows", elementIndex: 8, templateRowIndex: 1, rows: [...] },
       { type: "fill_kv_table", elementIndex: 10, values: ["张三", "2024-01-01", "100万"] }
   ])
   → 获得新文件ID + 新文档结构概览
```

### 10.2 复杂场景 — 提取 + 克隆 + 编辑

```
Step 1: 概览 → 了解完整模板结构
   read_doc_structure(templateFileId, mode="overview")
   → 发现 [20-35] 是"项目经历"章节，[25] 是需要复制的表格

Step 2: 提取 → 将章节提取为独立文件
   edit_doc_content(
       sourceFileId: templateFileId,
       extractRange: { startIndex: 20, endIndex: 35 }
   )
   → 获得 extractedFileId + 提取后的结构概览
   → 原 [25] 表格在新文件中变为 [5]

Step 3: 克隆 → 复制表格结构
   insert_cloned_elements(
       sourceFileId: extractedFileId,
       cloneInserts: [{
           templateFileId: extractedFileId,
           templateStartIndex: 5,
           templateEndIndex: 6,
           insertAfterIndex: 5,
           count: 2
       }]
   )
   → 获得 clonedFileId + 克隆后的新结构概览
   → 现在有 3 个相同的表格（[5], [7], [9]，中间被空段落分隔）

Step 4: 填充数据 → 根据新结构概览中的索引编辑
   edit_doc_content(
       sourceFileId: clonedFileId,
       operations: [
           { type: "set_cell", elementIndex: 5, rowIndex: 1, colIndex: 0, value: "项目A" },
           { type: "set_cell", elementIndex: 7, rowIndex: 1, colIndex: 0, value: "项目B" },
           { type: "set_cell", elementIndex: 9, rowIndex: 1, colIndex: 0, value: "项目C" },
       ]
   )
   → 最终文件
```

---

## 11. 技术实现：Aspose.Words

底层文档操作完全基于 **Aspose.Words** 库，选择它的理由：

| 能力 | 说明 |
|------|------|
| 无需 Office 环境 | 服务端纯代码操作，不依赖 Microsoft Office 安装 |
| 完整的 DOM 模型 | Document → Section → Body → Paragraph/Table → Run/Cell 的完整对象模型 |
| 格式保真度 | 合并单元格、嵌套表格、复杂样式、页眉页脚等均能准确处理 |
| 跨 Section 操作 | 支持 `importNode` 在文档间迁移节点并保留格式 |
| 查找替换 | 内置 `Range.replace()` 支持精确文本替换 |
| 深拷贝 | `deepClone(true)` 可完整复制节点及其所有子节点和格式 |

### 11.1 关键 API 映射

| 本文伪代码 | Aspose.Words 实际 API |
|------------|----------------------|
| `new Document(stream)` | `com.aspose.words.Document(InputStream)` |
| `document.save(DOCX)` | `Document.save(OutputStream, SaveFormat.DOCX)` |
| `node.getNodeType()` | `Node.getNodeType()` → `NodeType.PARAGRAPH` / `NodeType.TABLE` |
| `body.directChildren` | `Body.getChildNodes(NodeType.ANY, false)` |
| `paragraph.runs` | `Paragraph.getRuns()` → `RunCollection` |
| `cell.verticalMerge` | `Cell.getCellFormat().getVerticalMerge()` → `CellMerge.FIRST/PREVIOUS/NONE` |
| `cell.horizontalMerge` | `Cell.getCellFormat().getHorizontalMerge()` → `CellMerge.FIRST/PREVIOUS/NONE` |
| `cell.verticalAlignment` | `Cell.getCellFormat().setVerticalAlignment(CellVerticalAlignment.CENTER)` |
| `isHeading(para)` | `para.getParagraphFormat().getStyleIdentifier()` in `HEADING_1..HEADING_9` |
| `deepClone(node)` | `Node.deepClone(true)` |
| `document.importNode(node, true)` | `Document.importNode(Node, boolean isImportChildren)` |
| `parent.insertBefore(node, ref)` | `CompositeNode.insertBefore(Node, Node)` |
| `parent.insertAfter(node, ref)` | `CompositeNode.insertAfter(Node, Node)` |
| `range.replace(old, new)` | `Range.replace(String, String, FindReplaceOptions)` |
| `node.remove()` | `Node.remove()` |
| `node.parentSection` | `Node.getAncestor(NodeType.SECTION)` |

### 11.2 移植说明

如需移植到其他平台，核心操作可替换为其他 Word 处理库：

| 替代方案 | 语言 | 说明 |
|---------|------|------|
| Apache POI (XWPF) | Java | 开源免费，但合并单元格处理和格式保真度较弱 |
| python-docx | Python | 轻量，适合简单场景，复杂表格合并支持有限 |
| Aspose.Words for .NET | C# | .NET 版本，API 几乎一致 |
| Aspose.Words for Python | Python | Python 版本，API 风格与 Java 版类似 |
| OpenXML SDK | C# | 微软官方，底层操作，需要自行处理高层抽象 |

**移植时需重点关注**：
1. 合并单元格的检测方式（不同库的 API 差异较大）
2. 深拷贝节点时的格式保留（尤其是跨文档导入）
3. Run 碎片化问题的处理
4. `insertBefore` / `insertAfter` 的节点操作能力（cloneInserts 强依赖）

---

## 12. 控制字符清理

Word 文档内部的文本包含各种控制字符，必须在输出给 AI 之前清理：

```pseudocode
function cleanText(text):
    if text is null: return ""
    // 移除末尾控制字符（段落标记等）
    text = removeTrailing(text, range 0x00-0x1F)
    // 移除内嵌控制字符
    text = remove(text, [0x07, 0x0B, 0x0C, 0x0D])  // BEL, VT, FF, CR
    return trim(text)
```

| 字符 | 含义 | 处理 |
|------|------|------|
| `0x07` (BEL) | Aspose 表格单元格结束标记 | 移除 |
| `0x0B` (VT) | 垂直制表符 / 软换行 | 移除 |
| `0x0C` (FF) | 分页符 | 移除 |
| `0x0D` (CR) | 段落标记 | 移除 |

---

## 13. 错误处理设计

### 13.1 部分成功机制

`edit_doc_content` 的 `operations` 采用"尽可能执行"策略——单个操作失败不阻断后续操作：

```pseudocode
for each operation in sortedOperations:
    try:
        execute(operation)
        successCount++
    catch error:
        failCount++
        failedOperations.add(describe(operation) + " -> " + error.message)

// 即使有失败，仍然保存并返回结果
save(document)
return { successCount, failCount, failedOperations }
```

AI Agent 可以根据 `failedOperations` 决定是否重试或调整策略。

### 13.2 工具层校验（Tool 层，在调用 Service 之前）

**edit_doc_content**：

| 校验项 | 触发条件 | 错误信息 |
|--------|---------|---------|
| 索引越界 | elementIndex 不在 extractRange 范围内 | "elementIndex N 不在 extractRange [S,E) 范围内" |
| 无有效操作 | extractRange 和 operations 均为空 | "至少需要提供 extractRange 或 operations 之一" |

**insert_cloned_elements**：

| 校验项 | 触发条件 | 错误信息 |
|--------|---------|---------|
| 空列表 | cloneInserts 为空 | "cloneInserts 不能为空" |

### 13.3 Service 层校验

| 校验项 | 触发条件 | 错误信息 |
|--------|---------|---------|
| 文件不存在 | fileId 无效 | "文件不存在" |
| 类型不匹配 | set_cell 指向段落 | "elementIndex N 不是表格" |
| 索引越界 | rowIndex 超出行数 | "rowIndex N 超出表格行数 M" |
| 缺少参数 | set_cell 缺少 value | "set_cell 需要 value" |
| 范围无效 | startIndex >= endIndex | "endIndex 超出范围" |
| 列数不匹配 | fill_table_rows 数据列数错误 | "数据列数与表格列数不匹配" |
| 值数量越界 | fill_kv_table values 超出行数 | "values 数量 + startRowIndex 超出表格行数" |
| 模板索引无效 | cloneInsert 模板索引越界 | "templateStartIndex N 超出模板范围" |
| 插入位置无效 | insertAfterIndex 越界 | "insertAfterIndex N 超出目标范围" |
