# Dwarf Fortress Translation Excel

将矮人要塞（Dwarf Fortress）灰机 wiki 格式的译名表从 Word 文档转换为多工作表的 Excel 文件。

## 功能特性

- 自动解析灰机 wiki 表格格式（`== 主类 ==` / `=== 子类 ===` / `| 英文 || 中文 |`）
- 按主类别生成独立的 Excel 文件
- 每个子类别对应一个工作表（Sheet）
- 支持没有子类别的主类别（直接使用主类别名作为工作表名）
- 跳过空类别，避免生成无效文件

## 环境要求

- Python 3.12+ （推荐）或 Python 3.8+
- Windows 操作系统（使用 PowerShell）

## 安装步骤

### 1. 克隆或下载项目

```powershell
cd "D:\code\python\Dwarf Fortress Translation Excel"
```

### 2. 创建虚拟环境

使用 Python launcher（推荐）：

```powershell
py -m venv .venv
```

或使用 python 命令：

```powershell
python -m venv .venv
```

### 3. 激活虚拟环境

```powershell
.\.venv\Scripts\Activate.ps1
```

> **注意**：如果遇到 PowerShell 执行策略限制，运行：
> ```powershell
> Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
> ```

### 4. 安装依赖

```powershell
pip install -r requirements.txt
```

或手动安装：

```powershell
pip install pandas python-docx openpyxl
```

## 使用方法

### 基本用法

将 `.docx` 文件放在项目目录下，然后运行：

```powershell
# 使用默认文件名（译名表.docx）
python fromWordToExcel.py

# 指定文件名
python fromWordToExcel.py "矮人要塞翻译规范和译名表.docx"
```

### 指定输出目录

```powershell
python fromWordToExcel.py "矮人要塞翻译规范和译名表.docx" -o "custom_output"
```

### 查看帮助

```powershell
python fromWordToExcel.py --help
```

## 输出结果

运行成功后，会在 `output_excels` 目录（或指定的输出目录）下生成多个 Excel 文件：

```
output_excels/
├── 世界.xlsx
├── 人物.xlsx
├── 产业.xlsx
├── 农业.xlsx
├── 采矿.xlsx
├── 物品.xlsx
├── 生物.xlsx
├── 军事.xlsx
└── 杂项.xlsx
```

每个 Excel 文件包含多个工作表，对应不同的子类别。例如：
- `世界.xlsx` → `时间`、`环境`、`图例`、`文明` 等工作表
- `人物.xlsx` → `劳动`、`技能`、`贵族`、`经验` 等工作表

## 文档格式要求

输入的 `.docx` 文件应遵循以下灰机 wiki 格式：

```
== 世界 ==

=== 时间 ===
{|
| Season || 季节
| Spring || 春季
| Summer || 夏季
|}

=== 环境 ===
{|
| Biome || 生物群系
| Forest || 森林
|}

== 杂项 ==
{|
| Menu || 菜单
| Save || 保存
|}
```

**格式说明：**
- `== 主类别 ==`：一级标题（两端各两个等号）
- `=== 子类别 ===`：二级标题（两端各三个等号，可选）
- `{|` 和 `|}`：表格起止标记
- `| 英文 || 中文`：表格数据行

## 常见问题

### Q: 提示 "Python was not found"
**A:** 使用 `py` 命令代替 `python`：
```powershell
py -m venv .venv
```

### Q: Excel 文件打开报错或显示空白
**A:** 检查 Word 文档格式是否正确，确保表格使用 `| 英文 || 中文` 格式。

### Q: 某些类别没有生成 Excel 文件
**A:** 这是正常的。如果某个主类别下没有任何数据，脚本会跳过它以避免生成空文件。

### Q: 工作表名称被截断
**A:** Excel 工作表名称最长 31 个字符，超出部分会被自动截断。

## 项目结构

```
.
├── fromWordToExcel.py          # 主程序
├── requirements.txt            # 依赖清单
├── readme.md                   # 本文档
├── .gitignore                  # Git 忽略规则
├── .venv/                      # 虚拟环境（不提交到 Git）
├── output_excels/              # 输出目录（不提交到 Git）
└── 矮人要塞翻译规范和译名表.docx  # 源文档（不提交到 Git）
```

## 技术说明

- **解析器**：使用正则表达式识别灰机 wiki 标题和表格
- **文档处理**：`python-docx` 读取 Word 文档
- **Excel 生成**：`pandas` + `openpyxl` 写入多工作表 Excel
- **编码支持**：完全支持中文文件名和内容

## 许可证

本项目为个人工具，可自由使用和修改。