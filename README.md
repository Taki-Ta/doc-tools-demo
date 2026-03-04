# AI Document Tools

三个面向 AI Agent 的 Word 文档操作工具，基于 Aspose.Words 实现对 .docx 文件的结构化读取与精准编辑。

## 工具设计

完整设计文档见 [doc-tools-design.md](doc-tools-design.md)，核心思路：

1. **让 AI "看懂" Word 文档** — 将复杂的 Word 结构转译为扁平索引格式
2. **让 AI "精准编辑" Word 文档** — 通过索引定位 + 操作指令实现无损编辑
3. **让 AI "扩展文档结构"** — 通过克隆 TABLE 元素实现结构增量扩展

### 工具总览

| 工具 | 职责 | 典型场景 |
|------|------|----------|
| `read_doc_structure` | 读取文档结构（overview / detail） | 了解文档骨架、查看表格内容 |
| `edit_doc_content` | 范围提取 + 数据填充 | 填写表格、替换文本、提取章节 |
| `insert_cloned_elements` | TABLE 元素增量克隆 | 复制表格结构以填写多份数据 |

### 编辑操作

| 操作类型 | 说明 | 适用场景 |
|---------|------|---------|
| `set_cell` | 写入单个表格单元格 | 单个值填写 |
| `fill_kv_table` | 按行填充纵向键值表的值列 | 项目信息表、评分表等 |
| `fill_table_rows` | 克隆模板行并填充数据行 | 人员清单、明细表等 |
| `replace_text` | 替换段落文本（全量或部分） | 占位符替换 |

### 核心概念：Body Children 扁平索引

所有 Section 的 Body Children（Paragraph / Table）收集为扁平列表，每个元素分配全局索引 `[index]`。三个工具通过这个索引互通——`read_doc_structure` 输出索引，`edit_doc_content` 和 `insert_cloned_elements` 通过索引定位操作目标。

```
[0]  Paragraph  "第一章 项目概述"    (Heading1)
[1]  Paragraph  "本项目旨在..."       (Normal)
[2]  Table      5×4                   (项目信息表)
[3]  Paragraph  "第二章 技术方案"    (Heading1)
```

---

## Python 验证 Demo

本仓库包含一个 Python + Aspose.Words 的 CLI Demo，用于验证上述工具设计的正确性。

### 环境要求

- **Python**: 3.9 ~ 3.13（Aspose.Words 不支持 3.14+）
- **依赖**: `aspose-words`（评估版即可运行，输出文件会带水印段落）

### 快速开始

```bash
# 创建虚拟环境并安装依赖
uv venv --python 3.13 .venv
uv pip install aspose-words

# 运行自动化测试
.venv/Scripts/python.exe run_tests.py

# 或启动交互式 REPL
.venv/Scripts/python.exe main.py
```

### 项目结构

```
doc-tools-demo/
├── doc-tools-design.md   # 工具设计文档
├── requirements.txt      # 依赖
├── doc_service.py        # 核心文档操作（移植自 Java DocStructureServiceImpl）
├── main.py               # REPL 交互入口
├── create_test_doc.py    # 生成空模板 template.docx
└── run_tests.py          # 自动化测试
```

### 自动化测试流程

`run_tests.py` 执行完整的 **生成模板 → 填充 → 验证** 流程：

**Step 1-3: 生成并验证空模板**

生成 `template.docx`，包含三张空表和占位段落：

| 元素 | 内容 | 模板状态 |
|------|------|---------|
| TABLE 4×2 | 1.1 项目信息表 | 标签列有值，**值列全空** |
| TABLE 2×4 | 1.2 人员清单 | 表头有值，**模板行全空** |
| TABLE 4×3 | 2.1 评分表（含合并表头） | 分类列有值，**分值列全空** |
| P | `{{项目概述}}` / `XXX技术规范` | 占位文本，待替换 |

**Step 4-5: 批量填充并验证**

一次 `edit_document` 调用执行 5 个操作，覆盖全部操作类型：

| 操作 | 目标 | 数据 |
|------|------|------|
| `fill_kv_table` | 项目信息表 | 项目名称、编号、负责人、日期 |
| `fill_table_rows` | 人员清单 | 3 行人员数据（王五/赵六/钱七） |
| `fill_kv_table` | 评分表 | 分值 30、20、50 |
| `replace_text` | `{{项目概述}}` | 整段替换 |
| `replace_text` | `XXX技术规范` | 部分替换为 `GB/T 12345-2026` |

填充后读取输出文件，12 项断言逐一校验每个值。

**Step 6-7: Clone + Extract**

- Clone: 克隆人员清单 TABLE 2 份，验证 TABLE 总数 3 → 5
- Extract: 提取指定范围为独立文档，验证结构完整

### 预期输出

```
=== Step 4: Batch fill all tables + paragraphs ===
Output: ...\template_edited.docx
Success: 5, Failed: 0
  >>> ALL 12 checks passed
  >>> Clone verified
  >>> Extract verified
============================================================
ALL TESTS PASSED
============================================================
```

填充后可用 Word 打开 `template_edited.docx` 确认格式保留。
