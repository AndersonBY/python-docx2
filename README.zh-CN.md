# python-docx2

[English](README.md) | 简体中文

`python-docx2` 是面向 Python 3.12+ 持续维护的 `python-docx` 分支，用于读取、创建和修改 Microsoft Word 2007+（`.docx`）文档。

本包保留 `docx` 导入命名空间，修复上游缺陷、补充常用 Open XML 能力，并降低大文档与合并表格场景下的运行开销。

- **在线文档**：https://andersonby.github.io/python-docx2/zh/ （[English Docs](https://andersonby.github.io/python-docx2/)）
- **PyPI 包主页**：https://pypi.org/project/python-docx2/
- **源码与问题反馈**：https://github.com/AndersonBY/python-docx2

## 安装

需要 Python 3.12 及以上版本（在 Python 3.12、3.13、3.14 上持续测试）。

```console
pip install python-docx2
```

或使用 `uv`：

```console
uv add python-docx2
```

> 请勿在同一虚拟环境中同时安装 `python-docx` 与 `python-docx2`，两者共用顶层 `docx` 模块命名空间。

## 快速上手

```python
from docx import Document
from docx.shared import Inches

document = Document()
document.add_heading("季度报告", level=1)

paragraph = document.add_paragraph("项目文档入口：")
paragraph.add_hyperlink("https://andersonby.github.io/python-docx2/", "在线文档")

section = document.sections[0]
section.column_count = 2
section.column_spacing = Inches(0.4)

document.save("report.docx")
```

生成包含数万段纯文本的文档时，可使用 `BulkDocumentBuilder` 直接构建段落与 Run XML，避免逐段分配代理对象（使用默认段落样式时省略 `style` 参数）：

```python
from docx.bulk import BulkDocumentBuilder

builder = BulkDocumentBuilder.new()
builder.add_paragraphs(
    (f"第 {i} 条：适用标准合同条款。" for i in range(1, 50_001)),
    style="Body Text",
)
builder.document.save("large-contract.docx")
```

## 相较上游 `python-docx` 的主要变更

- **Python 3.12+ 与静态类型检查**：面向 Python 3.12–3.14 与 `lxml >= 6.2.1`，`src/docx` 与 `tests` 全量通过 `ty` 类型检查与 `ruff` 代码检查。
- **Open XML 能力补充**：
  - 通过 `Paragraph.add_hyperlink()` 创建外部或书签超链接，通过 `Hyperlink.address`、`Hyperlink.text`、`Hyperlink.add_run()` 修改目标地址与文本片段，并通过只读属性 `Hyperlink.fragment`、`Hyperlink.url` 读取链接信息。
  - 支持节（Section）多栏布局读写（`Section.column_count`、`Section.column_spacing`、`Section.column_separator`）。
  - 读取 Run、段落与单元格文本时支持提取 `w:sym` 符号字符。
  - 提供面向大批量纯文本段落生成的 `docx.bulk.BulkDocumentBuilder`。
- **大文档与合并表格性能改进**：
  - 统一 XML 层单遍文本扫描器，供 Run、超链接、段落和单元格文本读取共用。
  - 将纵向合并单元格（`w:vMerge`）解析改为非递归迭代实现，消除深层纵向合并导致的 `RecursionError`，并在行、列与整表单元格遍历中复用合并起点缓存。
  - 优化正文尾部段落与表格插入路径，直接检查末尾子节点而非线性遍历全部既有正文节点。
  - 为 `CT_Styles` 建立带变更自动失效的弱引用样式索引，减少重复样式查询与带样式写入开销。
- **语义修正与错误诊断**：
  - 文件路径不存在时抛出 `FileNotFoundError`，仅在文件存在但非有效 ZIP 归档时抛出 `PackageNotFoundError`（若旧代码仅捕获 `PackageNotFoundError` 处理缺失路径，需同步捕获 `FileNotFoundError`）。
  - 按 ECMA-376 规范统一处理省略 `w:style/@w:type` 属性的默认段落样式识别与保存往返行为。
  - 支持使用 `bytes` 路径读取 ZIP 文件和解压目录形式的 OPC 包，以及将文档保存为 ZIP 文件。

## 本地开发与验证

```console
uv sync --group dev
uv run pytest -q
uv run behave --format progress --stop --tags=-wip
uv run ruff check src tests
uv run ty check src/docx tests
uv run sphinx-build -W -b html -d docs/_build/doctrees-en docs docs/_build/html
uv run sphinx-build -W -b html -D language=zh_CN -d docs/_build/doctrees-zh docs docs/_build/html/zh
```

## 许可证

MIT License。原作者为 Steve Canny，本分支由 AndersonBY 及贡献者维护。
