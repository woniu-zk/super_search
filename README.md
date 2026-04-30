# 批量搜索替换工具

一个支持纯文本及 Office 文档的批量搜索替换工具，提供命令行和图形界面两种使用方式。

## 功能特性

- **多格式支持**：纯文本、`.docx`、`.xlsx`、`.doc`
- **双模式运行**：命令行批量处理 / GUI 可视化操作
- **精准替换**：支持逐文件、逐匹配项选择性替换
- **格式保留**：Word 替换时可设置粗体、斜体、字体颜色
- **安全处理**：自动跳过二进制文件，操作前确认提示
- **实时预览**：GUI 模式可高亮查看匹配上下文

## 文件说明

| 文件 | 说明 |
|------|------|
| `batch_replace.py` | 命令行版本，适合脚本化批量处理 |
| `batch_replace_gui.py` | GUI 版本（Tkinter），支持 Office 文档和可视化操作 |
| `BatchReplaceTool.spec` | PyInstaller 打包配置 |
| `rthook_tcl.py` | Tcl/Tk 运行时钩子 |

## 命令行使用

```bash
python batch_replace.py <目录> <查找内容> <替换内容> [选项]
```

### 示例

```bash
# 替换全部文本文件
python batch_replace.py ./docs "旧文本" "新文本"

# 只处理 .py 和 .md 文件
python batch_replace.py ./project "TODO" "DONE" -e .py .md

# 指定 GBK 编码
python batch_replace.py ./legacy "关键字" "替换字" --encoding gbk
```

### 参数

| 参数 | 说明 |
|------|------|
| `directory` | 目标目录 |
| `target` | 要查找的字符串 |
| `replacement` | 替换后的字符串 |
| `-e, --extensions` | 文件后缀过滤，如 `.txt .md .py` |
| `--encoding` | 文件编码，默认 `utf-8` |

## GUI 使用

```bash
python batch_replace_gui.py
```

### 操作步骤

1. 选择目标目录
2. 输入查找内容和替换内容
3. （可选）设置后缀过滤、文件编码、Word 格式
4. 点击 **搜索（预览）** 查看匹配结果
5. 勾选需要替换的文件或具体匹配项
6. 点击 **替换选中文件** 或 **替换全部**

### GUI 特性

- **左侧文件列表**：显示匹配文件及匹配数量，可勾选
- **右侧预览区**：高亮显示匹配上下文，支持逐项勾选和单点替换
- **日志区**：记录操作结果和错误信息
- **Word 格式面板**：替换 `.docx` 时可设置粗体、斜体、颜色

## 依赖

- Python 3.8+
- `python-docx`（处理 .docx）
- `openpyxl`（处理 .xlsx）
- `pywin32`（处理 .doc，仅限 Windows）

```bash
pip install python-docx openpyxl pywin32
```

## 打包

使用 PyInstaller 生成独立可执行文件：

```bash
pyinstaller BatchReplaceTool.spec
```

输出位于 `dist/` 目录。

## 注意事项

- `.doc` 文件需要安装 Microsoft Word 且仅支持全文件替换
- 替换操作不可撤销，建议提前备份重要文件
- 二进制文件会被自动跳过
