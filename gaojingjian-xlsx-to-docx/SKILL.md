---
name: gaojingjian-xlsx-to-docx
description: 将xlsx表格内容提取到docx文档。每一行数据作为大标题(Heading 2)，每个字段作为子标题(Heading 3)，字段内容作为正文。适用于需要将Excel表格转换为结构化Word文档的场景，如项目汇报、任务列表、成果汇总等。触发条件：用户提到"xlsx转docx"、"表格提取到文档"、"Excel转Word"、或需要将表格数据以标题形式呈现。
---

# 高精尖 Xlsx 提取到 Docx

将xlsx表格内容转换为结构化的docx文档，每行记录作为大标题，字段作为子标题。

## 使用方式

### 单文件转换

```bash
python scripts/xlsx_to_docx.py /path/to/file.xlsx
```

### 批量转换目录

```bash
python scripts/xlsx_to_docx.py /path/to/xlsx_directory/
```

## 转换规则

### 文档结构

1. **文档标题（Title样式）**：表格主题或文件名
2. **大标题（Heading 2）**：每行数据，标题名为"任务X"或"记录X"
3. **子标题（Heading 3）**：字段名称
4. **正文（Normal）**：字段内容

### 智能识别

- 自动识别"序号"列，生成"任务X"格式标题
- 无序号时自动生成"记录X"格式标题
- 自动跳过空行和空字段
- 支持多行内容（按换行符分割为多段落）
- 支持多sheet工作簿（每个sheet独立处理）

### 依赖

```bash
pip install pandas python-docx openpyxl
```

## 输出示例

输入xlsx：
| 序号 | 任务名称 | 负责人 | 进度 |
|------|----------|--------|------|
| 1 | 系统开发 | 张三 | 已完成 |
| 2 | 测试部署 | 李四 | 进行中 |

输出docx结构：
```
[Title] 项目进度表
[Heading 2] 任务1
  [Heading 3] 任务名称
  [Normal] 系统开发
  [Heading 3] 负责人
  [Normal] 张三
  [Heading 3] 进度
  [Normal] 已完成
[Heading 2] 任务2
  [Heading 3] 任务名称
  [Normal] 测试部署
  ...
```
