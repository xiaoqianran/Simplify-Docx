# Simplify-Docx

Simplify-Docx 用于将复杂的 `.docx` 文档转换为结构清晰、便于阅读的 JSON 数据，从而简化文档内容的匹配、提取和后续处理。

DOCX 文档包含段落、表格、文本片段、特殊字段等多种结构。为了便于程序处理，本项目重点保留具有实际语义的文档结构和文本内容，而通常忽略字体、字重等纯视觉样式。段落缩进和编号是例外：它们经常用于表达列表、引用和层级关系，因此默认予以保留。

项目提供了若干可配置选项，用于调整哪些内容需要保留、合并或忽略。具体说明见下文。

## 使用方法

```python
import docx
from simplify_docx import simplify

# 读取 DOCX 文档
my_doc = docx.Document("/path/to/document.docx")

# 使用默认选项转换为 JSON
my_doc_as_json = simplify(my_doc)

# 使用自定义选项转换
my_doc_as_json = simplify(
    my_doc,
    {"remove-leading-white-space": False},
)
```

`simplify()` 接收 `python-docx` 的 Document 对象，并返回由文档结构组成的 Python 字典，可进一步序列化为 JSON。

## 安装与环境

支持的 Python 版本：**3.10、3.11 和 3.12**。项目默认使用 **Python 3.11**。

本项目以源码形式使用，不作为 PyPI 安装包发布。建议使用 `uv` 创建虚拟环境并安装依赖：

```bash
# 创建 Python 3.11 虚拟环境
uv venv --python 3.11 .venv

# Linux / macOS
source .venv/bin/activate

# Windows PowerShell
# .venv\Scripts\Activate.ps1

# 安装项目依赖
uv pip install -r requirements.txt
```

直接依赖：

- `python-docx`：读取 DOCX 文档及其 OOXML 结构。
- `more-itertools`：提供迭代器辅助功能。

`lxml` 等传递依赖由 `python-docx` 自动安装，无需在 `requirements.txt` 中重复声明。

传统表单字段（复选框、下拉列表、文本输入）可直接使用官方 `python-docx` 解析。内容控件提取其中的正文。对于 `altChunk`、`subDoc` 和 `contentPart`，仅保留关系 ID 和可用的内容类型，`VALUE` 为 `null`。解析器不会访问外部链接，也不会展开嵌入文件。

## 回归测试

安装依赖后，在仓库根目录执行以下命令。测试在内存中生成 DOCX，无需提供业务文件。

```bash
python -W error -m unittest discover -s tests
```

## 配置选项

调用 `simplify()` 时，可以通过第二个参数传入字典，覆盖默认配置。以下选项名称需要保持原样。

### 通用选项

- **`friendly-name`**（默认：`True`）：使用便于阅读的元素名称，例如 `table-cell`，而不是 `CT_Tc` 等底层类型名称。
- **`merge-consecutive-text`**（默认：`True`）：将连续的文本元素合并。Word 中一个句子甚至一个单词都可能被拆分成多个文本片段；启用后会将相邻文本片段合并。

### 忽略不可见或无实际意义的内容

- **`ignore-empty-paragraphs`**（默认：`True`）：忽略空段落。空段落通常仅用于排版，对文档语义很少有影响。
- **`ignore-empty-text`**（默认：`True`）：忽略空文本 Run，避免空 Run 让本来没有内容的段落看起来包含数据。
- **`remove-leading-white-space`**（默认：`True`）：移除段落开头的空白字符。开头空白有时仅用于排版，通常不影响内容含义。
- **`remove-trailing-white-space`**（默认：`True`）：移除段落末尾的空白字符。
- **`flatten-inner-spaces`**（默认：`False`）：将单词之间连续的多个空格压缩为一个普通空格。
- **`ignore-joiners`**（默认：`False`）：忽略零宽连接符和零宽非连接符。这些字符用于控制显示时的字形连接，在部分文字体系中通常不承载独立语义。

### 特殊符号

- **`dumb-quotes`**（默认：`True`）：将弯引号等智能引号替换为普通直引号。
- **`dumb-hyphens`**（默认：`True`）：将短横线、长横线、数字连接号、水平线及不换行连字符等统一替换为普通连字符 `-`。
- **`dumb-spaces`**（默认：`True`）：将零宽空格、细空格、窄空格、标点空格、数字空格、全角空格及其他特殊空格统一替换为普通空格。
- **`special-characters-as-text`**（默认：`True`）：将特殊 XML 字符转换为对应的文本表示：

  | 特殊字符 | 文本表示 |
  | --- | --- |
  | CarriageReturn | `\n` |
  | Break | `\r` |
  | TabChar | `\t` |
  | PositionalTab | `\t` |
  | NoBreakHyphen | `-` |
  | SoftHyphen | `-` |

- **`symbol-as-text`**（默认：`True`）：将特殊字体中的符号作为普通文本处理。例如，`Wingdings` 等符号字体中的字符可能具有独立含义；启用后会保留其文本表示，但不保留字体信息。
- **`empty-as-text`**（默认：`False`）：将部分空元素转换为文本。例如，`w:yearLong` 会被表示为 `[w:yearLong]`。
- **`ignore-left-to-right-mark`**（默认：`False`）：忽略从左到右标记（LRM）。
- **`ignore-right-to-left-mark`**（默认：`False`）：忽略从右到左标记（RLM）。

### 段落样式

段落样式是内容结构与视觉样式之间的一个例外。例如，引用可能通过段落缩进表达；有序列表、无序列表及其嵌套层级也常用于组织文档内容。

- **`include-paragraph-indent`**（默认：`True`）：在段落（`CT_P`）元素中保留缩进信息。缩进值以 twips（缇）为单位。
- **`include-paragraph-numbering`**（默认：`True`）：保留段落编号信息，对应 `CT_P.pPr.numPr`。其中 `ilvl` 表示列表嵌套层级（从 0 开始），`numId` 引用文档内部样式表中的具体编号定义。

### 表单字段

- **`simplify-dropdown`**（默认：`True`）：简化下拉列表字段，仅保留当前选中值、默认值、可选项、名称和标签属性。
- **`simplify-textinput`**（默认：`True`）：简化文本输入字段，仅保留当前值、默认值、名称和标签属性。
- **`greedy-text-input`**（默认：`True`）：当文本输入字段在段落末尾尚未结束，且下一个块级元素仍是段落时，继续读取后续 Run。用户在编辑文本输入字段时按下回车，可能产生这种结构。
- **`simplify-checkbox`**（默认：`True`）：简化复选框字段，仅保留当前值、默认值、名称和标签属性。
- **`use-checkbox-default`**（默认：`True`）：当复选框没有 `value` 属性（通常表示用户尚未操作该复选框）时，将默认值作为复选框的值。
- **`checkbox-as-text`**（默认：`False`）：将复选框值转换为文本，格式为 `[Checkbox:True]` 或 `[Checkbox:False]`。
- **`textinput-as-text`**（默认：`False`）：将文本输入字段转换为 `[TextInput:内容]`。
- **`dropdown-as-text`**（默认：`False`）：将下拉列表值转换为文本，格式为 `[DropDown:<selected value>]`。
- **`trim-dropdown-options`**（默认：`True`）：移除下拉列表各选项首尾的空白字符。
- **`flatten-generic-field`**（默认：`True`）：通用字段是未标记为下拉列表、文本输入或复选框的 `CT_FldChar` Run，可能包含超链接等特殊格式指令。启用后，会将其内容合并到正常文本流中。

### 特殊内容

以下选项用于控制是否将特定 Word XML 元素展平，并将其内部内容并入正常内容流：

- **`flatten-hyperlink`**（默认：`True`）：展平超链接，并将链接文本并入正常文本流。
- **`flatten-smartTag`**（默认：`True`）：展平 SmartTag 元素，并将其内容并入正常文本流。
- **`flatten-customXml`**（默认：`True`）：展平 Custom XML 元素，并将其内容并入正常文本流。
- **`flatten-simpleField`**（默认：`True`）：展平简单域（Simple Field）元素，并将其内容并入正常文本流。

## 贡献

欢迎提交代码贡献和改进建议。大多数贡献需要先签署贡献者许可协议（Contributor License Agreement，CLA），以确认你有权授予项目使用相关贡献的许可。详情请参阅：[Microsoft CLA](https://cla.microsoft.com)。

提交 Pull Request 后，CLA Bot 会自动判断是否需要签署 CLA，并在 Pull Request 中提示后续操作。同一份 CLA 可用于采用该协议的多个仓库。

本项目遵循 [Microsoft 开源行为准则](https://opensource.microsoft.com/codeofconduct/)。更多信息请参阅[行为准则常见问题](https://opensource.microsoft.com/codeofconduct/faq/)，也可以通过 [opencode@microsoft.com](mailto:opencode@microsoft.com) 联系项目维护方。
