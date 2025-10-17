# XLS String to PDF

[Русский](README.md) | [English](README.en.md) | **简体中文**

---

## 描述

**XLS String to PDF** 是一个强大的工具，用于将 Excel 文件（XLS/XLSX）中的数据转换为格式化的 DOCX 或 PDF 文档。该脚本会自动将数据按指定的记录数拆分为单独的文件，创建结构化任务，完全支持西里尔字母和 Unicode。

### 主要功能

- 📊 **读取 Excel 文件** — 支持 XLS 和 XLSX 格式
- 📝 **多种输出格式** — 创建 DOCX 或 PDF 文档
- 🔤 **完全支持西里尔字母** — 正确显示俄语文本
- ✂️ **拆分为多个部分** — 自动将数据分割成多个文件
- 🧹 **文本清理** — 删除 HTML 和 Markdown 标记，同时保留链接
- 📄 **格式化** — 每个任务单独一页，结构清晰
- 🏷️ **智能标题** — 从第一列自动生成任务标题
- 🚫 **排除重复** — 第一列仅用于标题

---

## 系统要求

### 必需组件

- **Python** 版本 3.6 或更高
- **pip** — Python 包管理器

### 检查 Python 版本

```powershell
python --version
```

应显示 Python 版本 3.6+

---

## 安装

### 1. 安装必需的依赖项

用于处理 DOCX 格式：

```powershell
pip install pandas openpyxl python-docx xlrd
```

### 2. 为 PDF 安装附加依赖项

如果需要导出 PDF：

```powershell
pip install reportlab
```

### 3. 完整安装（所有格式）

一次性安装所有依赖项：

```powershell
pip install pandas openpyxl python-docx xlrd reportlab
```

### 依赖项列表

| 库 | 版本 | 用途 |
|---------|---------|---------|
| `pandas` | >= 1.0.0 | 处理 Excel 文件 |
| `openpyxl` | >= 3.0.0 | 读取 XLSX 文件 |
| `python-docx` | >= 0.8.0 | 创建 DOCX 文档 |
| `xlrd` | >= 1.0.0 | 读取旧版 XLS 文件 |
| `reportlab` | >= 3.5.0 | 创建 PDF 文档（可选）|

---

## 使用方法

### 交互模式

最简单的使用方式 — 不带参数运行脚本：

```powershell
python xls_string_to_pdf.py
```

脚本会询问您：
1. **XLS 文件路径** — 完整或相对路径
2. **每个文件的行数** — 一个文档中有多少任务（默认：10）
3. **文件格式** — `docx` 或 `pdf`（默认：docx）
4. **清理描述** — 是否删除 HTML/Markdown 标签（y/N）

#### 交互会话示例

```
=== 支持西里尔字母和清理的 XLS 到 DOCX/PDF 转换器 ===

📋 标题将自动从文件的第一行获取
🏷️ 任务标题将从第一列生成
🚫 第一列不会在任务正文中重复
🔤 完全支持西里尔字母和 Unicode
🧹 可选清理"描述"列

输入 XLS 文件路径：tasks.xlsx
每个文件的行数（默认 10）：5
文件格式（docx/pdf，默认 docx）：docx
启用"描述"列的 HTML/Markdown 清理？（y/N）：y
```

### 命令行模式

用于自动化和在脚本中使用：

```powershell
python xls_string_to_pdf.py <文件路径> [选项]
```

#### 位置参数

- `input_file` — **必需** — 输入 Excel 文件的路径

#### 可选参数

| 参数 | 简写 | 默认值 | 描述 |
|-----------|------------|---------------|-------------|
| `--chunk-size` | - | 10 | 一个文件中的任务数 |
| `--format` | - | docx | 输出文件格式（`docx` 或 `pdf`）|
| `--clean-description` | - | 禁用 | 启用"描述"列的清理 |

### 使用示例

#### 示例 1：基本使用（DOCX，每个文件 10 个任务）

```powershell
python xls_string_to_pdf.py tasks.xlsx
```

#### 示例 2：创建 PDF，每个文件 20 个任务

```powershell
python xls_string_to_pdf.py tasks.xlsx --format pdf --chunk-size 20
```

#### 示例 3：清理描述中的 HTML/Markdown

```powershell
python xls_string_to_pdf.py tasks.xlsx --clean-description
```

#### 示例 4：完整配置

```powershell
python xls_string_to_pdf.py "C:\Data\tasks.xlsx" --chunk-size 15 --format pdf --clean-description
```

#### 示例 5：使用包含空格的路径

```powershell
python xls_string_to_pdf.py "G:\项目\我的任务\tasks.xlsx" --chunk-size 5
```

---

## Excel 文件结构

### 输入文件要求

1. **第一行** — 列标题
2. **第一列** — 用于创建任务标题
3. **其他列** — 任务字段（包含在文档正文中）

### Excel 文件结构示例

| 任务编号 | 标题 | 描述 | 状态 | 优先级 | 负责人 |
|-------------|-------|-------------|--------|----------|----------|
| 1 | 开发表单 | 创建带验证的登录表单 | 进行中 | 高 | 张三 |
| 2 | 配置数据库 | 设置 PostgreSQL 连接 | 完成 | 中 | 李四 |
| 3 | 编写测试 | 认证模块的单元测试 | 新建 | 低 | 王五 |

### 处理结果

为每一行创建一个任务：

```
任务 1

标题：开发表单
描述：创建带验证的登录表单
状态：进行中
优先级：高
负责人：张三

════════════════════════════════════════
[下一页]

任务 2

标题：配置数据库
描述：设置 PostgreSQL 连接
状态：完成
优先级：中
负责人：李四
```

---

## 文本清理功能

### 用途

`--clean-description` 标志激活**"描述"**列的 HTML 和 Markdown 标记清理，同时保留有用的信息。

### 删除的内容

- ✅ HTML 标签：`<div>`、`<span>`、`<p>`、`<br>` 等
- ✅ Markdown 格式：`**粗体**`、`*斜体*`、`# 标题`
- ✅ 代码块：`` `代码` ``、` ```块``` `
- ✅ Markdown 列表：`- 项目`、`* 项目`
- ✅ 引用：`> 引用`
- ✅ 多余的空格和换行符

### 保留的内容

- ✅ **普通链接**：`http://example.com`
- ✅ **Markdown 链接**：`[文本](url)` → 转换为 `文本 (url)`
- ✅ **HTML 链接**：`<a href="url">文本</a>` → 转换为 `文本 (url)`
- ✅ **括号中的链接**：`<http://example.com>` → 保持原样
- ✅ **带西里尔字母的标签**：`<注意>` — 不被视为 HTML 标签
- ✅ **换行符**：保留段落结构
- ✅ **任务文本**：主要内容保持不变

### 清理示例

#### 清理前：

```html
<div>
  <p>需要**实现**登录功能。</p>
  <p>链接：[文档](http://docs.example.com)</p>
  <p>API：<a href="http://api.example.com">API 链接</a></p>
  <p><重要说明> 不要删除！</p>
</div>
```

#### 清理后：

```
需要实现登录功能。
链接：文档 (http://docs.example.com)
API：API 链接 (http://api.example.com)
<重要说明> 不要删除！
```

---

## 字体配置

### DOCX

脚本自动使用支持西里尔字母的 **Times New Roman** 字体：

- **普通文本**：Times New Roman，11pt
- **任务标题**：Times New Roman，16pt，粗体
- **字段名称**：Times New Roman，11pt，粗体

### PDF

脚本自动尝试查找和使用支持西里尔字母的系统字体：

#### Windows：
- `Times New Roman`（times.ttf、timesbd.ttf）
- `Arial`（arial.ttf、arialbd.ttf）

#### macOS：
- `Times New Roman`
- `Times`（系统）

#### Linux：
- `Liberation Serif`
- `DejaVu Serif`

如果未找到系统字体，则使用标准 `Times-Roman`。

---

## 输出文件

### 输出文件夹结构

脚本执行后，将创建结果文件夹：

```
output_docx_files/        # 用于 DOCX
  ├── tasks_part_0001.docx
  ├── tasks_part_0002.docx
  └── tasks_part_0003.docx

output_pdf_files/         # 用于 PDF
  ├── tasks_part_0001.pdf
  ├── tasks_part_0002.pdf
  └── tasks_part_0003.pdf
```

### 文件命名

名称格式：`tasks_part_XXXX.{docx|pdf}`

- `XXXX` — 四位数的部分编号（0001、0002、0003 等）
- 文件从 0001 开始按顺序编号

### 文档格式

#### 每个文档的结构：

1. **任务 N** — 一级标题
2. **字段 1**：值 1
3. **字段 2**：值 2
4. ...
5. **页面分隔符**
6. **任务 N+1** — 下一个任务

#### 特点：

- 每个任务从新页面开始
- 字段名称为**粗体**
- 空值替换为"**—**"
- 多行值保留带换行符的结构
- 第一列仅用于标题，不在正文中重复

---

## 错误处理

### 常见问题和解决方案

#### 1. 文件未找到

**错误：**
```
❌ 文件 tasks.xlsx 未找到！
```

**解决方案：**
- 检查文件路径是否正确
- 使用绝对路径：`C:\Users\...\tasks.xlsx`
- 确保文件存在

#### 2. 缺少依赖项

**错误：**
```
ModuleNotFoundError: No module named 'pandas'
```

**解决方案：**
```powershell
pip install pandas openpyxl python-docx xlrd
```

#### 3. PDF 不可用

**消息：**
```
❌ 要创建 PDF 文件，请安装：pip install reportlab
✓ 已切换到 DOCX 格式
```

**解决方案：**
```powershell
pip install reportlab
```

#### 4. 编码问题

**错误：**乱码而不是俄语文本

**解决方案：**
- 确保 Excel 文件以 Unicode (UTF-8) 格式保存
- 对于 PDF，检查西里尔字体的可用性

#### 5. Excel 读取错误

**错误：**
```
❌ 错误：无法确定 Excel 文件格式
```

**解决方案：**
- 检查文件是否确实是 Excel 文档
- 尝试将文件重新保存为 XLSX 格式
- 安装其他引擎：`pip install openpyxl xlrd`

---

## 高级使用

### 批处理

#### 处理多个文件（PowerShell）：

```powershell
Get-ChildItem *.xlsx | ForEach-Object {
    python xls_string_to_pdf.py $_.FullName --chunk-size 10
}
```

#### 使用不同设置处理：

```powershell
# 小文件（5 个任务）
python xls_string_to_pdf.py small_tasks.xlsx --chunk-size 5

# 大文件（50 个任务）
python xls_string_to_pdf.py large_tasks.xlsx --chunk-size 50 --format pdf

# 清理描述
python xls_string_to_pdf.py messy_tasks.xlsx --clean-description
```

### 脚本集成

#### 用于自动化的 Python 脚本：

```python
import subprocess
import os

files = ['tasks1.xlsx', 'tasks2.xlsx', 'tasks3.xlsx']

for file in files:
    if os.path.exists(file):
        subprocess.run([
            'python', 
            'xls_string_to_pdf.py',
            file,
            '--chunk-size', '15',
            '--format', 'docx',
            '--clean-description'
        ])
```

### 任务调度（任务计划程序）

创建批处理文件 `convert_tasks.bat`：

```batch
@echo off
cd /d "G:\path\to\script"
python xls_string_to_pdf.py "G:\path\to\tasks.xlsx" --chunk-size 10 --format docx
pause
```

将任务添加到 Windows 任务计划程序以自动执行。

---

## 日志和调试

### 输出级别

脚本输出有关过程的详细信息：

- 📖 **读取文件** — 使用的引擎信息
- 📋 **数据结构** — 找到的列和标题
- 📝 **任务示例** — 用于验证结构的第一个任务
- 📊 **统计** — 行数和文件数
- ⚙️ **进度** — 处理每个块
- ✓ **结果** — 创建的文件列表
- 🎉 **完成** — 摘要信息

### 输出示例

```
📖 读取文件：tasks.xlsx
✓ 使用引擎读取文件：openpyxl
📋 找到的列：6
📋 标题：['编号', '标题', '描述', '状态', '优先级', '负责人']
📋 第一列"编号"将用于任务标题
🧹 启用清理列：描述
✓ 数据行：47

📝 任务结构示例：

🏷️ 标题："任务 1"
📋 任务字段（不包括第一列）：
  标题：开发登录表单
  描述：创建带验证的表单...
    🧹 [已应用 HTML/Markdown 清理]
  状态：进行中
  优先级：高
  ... 以及 1 个更多字段

📊 将创建 5 个 DOCX 格式文件
📊 每个文件 10 条记录
🔤 支持西里尔字母
🚫 任务正文中不重复第一列
🧹 清理"描述"列的 HTML/Markdown

⚙️ 处理块 1/5（第 1-10 行）
✓ 已创建：tasks_part_0001.docx
⚙️ 处理块 2/5（第 11-20 行）
✓ 已创建：tasks_part_0002.docx
...

🎉 处理完成！
📁 已创建文件：5
📂 文件保存在文件夹：output_docx_files
```

---

## 常见问题解答

### 问：是否支持旧的 XLS 格式？

**答：**是的，脚本会自动检测格式并使用适当的引擎（xlrd 用于 XLS，openpyxl 用于 XLSX）。

### 问：可以更改每个文件的任务数吗？

**答：**可以，使用 `--chunk-size N` 参数，其中 N 是所需的任务数。

### 问：如何处理超过 1000 行的文件？

**答：**脚本将自动将数据分割成多个部分。例如，对于 1000 行，使用 `--chunk-size 50` 将创建 20 个文件。

### 问：如果我不想清理描述怎么办？

**答：**只需不使用 `--clean-description` 标志。默认情况下清理功能是禁用的。

### 问：可以更改文件编号格式吗？

**答：**编号以 `tasks_part_XXXX` 格式硬编码。更改它需要修改源代码。

### 问：是否支持描述中的图像？

**答：**不，脚本仅处理文本数据。不处理图像和附件。

### 问：可以只导出特定列吗？

**答：**当前版本导出所有列。对于选择性导出，您需要预先准备 Excel 文件。

### 问：如何更改文档中的字体？

**答：**要更改字体，您需要修改源代码中的 `setup_docx_fonts()` 和 `setup_pdf_fonts()` 方法。

### 问：脚本在 Linux/macOS 上工作吗？

**答：**是的，脚本是跨平台的，可在具有 Python 3.6+ 的 Windows、Linux 和 macOS 上工作。

---

## 技术细节

### 架构

脚本基于面向对象架构，使用 `TaskProcessor` 类：

```
TaskProcessor
├── __init__()              # 初始化参数
├── read_excel_file()       # 读取 Excel 并自动检测格式
├── get_task_title()        # 生成任务标题
├── process_field_value()   # 处理字段值
├── clean_description_text()# 清理 HTML/Markdown
├── create_docx_file()      # 创建 DOCX 文档
├── create_pdf_file()       # 创建 PDF 文档
├── setup_docx_fonts()      # 为 DOCX 配置字体
├── setup_pdf_fonts()       # 为 PDF 配置字体
├── add_multiline_paragraph() # 添加多行文本
└── process()               # 主处理方法
```

### 支持的格式

| 格式 | 扩展名 | 库 | 状态 |
|--------|-----------|---------|--------|
| Excel 97-2003 | .xls | xlrd | ✅ 支持 |
| Excel 2007+ | .xlsx | openpyxl | ✅ 支持 |
| Word 2007+ | .docx | python-docx | ✅ 支持 |
| PDF | .pdf | reportlab | ✅ 可选 |

### 特殊字符处理

- **Unicode** — 完全支持（西里尔字母、拉丁字母、特殊字符）
- **Emoji** — 自动替换 `✅` 为 `:完成:`
- **换行符** — 在输出文档中保留
- **HTML 实体** — 转义以正确显示

---

## 许可和作者

脚本按"原样"提供，不提供任何保证。可免费用于商业和非商业项目。

---

## 支持

如果您在使用脚本时遇到问题：

1. 检查**"错误处理"**部分
2. 确保正确安装了依赖项
3. 检查输入 Excel 文件格式
4. 使用小型示例文件运行脚本进行测试

---

## 版本

**当前版本**：1.0  
**更新日期**：2024 年 10 月  
**兼容性**：Python 3.6+

---

## 实际场景示例

### 场景 1：从跟踪器导出任务

```powershell
# 将任务从 Jira/Trello 导出到 Excel
# 运行带描述清理的转换器
python xls_string_to_pdf.py jira_export.xlsx --clean-description --chunk-size 20
```

### 场景 2：准备打印文档

```powershell
# 创建每页 5 个任务的 PDF 用于打印
python xls_string_to_pdf.py tasks.xlsx --format pdf --chunk-size 5
```

### 场景 3：在员工之间分配任务

```powershell
# 为每个员工创建包含 10 个任务的单独文件
python xls_string_to_pdf.py employee_tasks.xlsx --chunk-size 10
```

---

## 致谢

该脚本使用以下开源库：
- **pandas** — 数据分析和处理
- **openpyxl** — 处理 Excel
- **python-docx** — 创建 Word 文档
- **reportlab** — 生成 PDF

感谢开发者社区创建这些出色的工具！🙏

---

**祝工作顺利！🚀**
