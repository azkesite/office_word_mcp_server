# Office-Word-MCP-Server API 参考

## 1. 文档管理 API

### create_document

创建新的 Word 文档。

```python
@mcp.tool()
def create_document(filename: str, title: str = None, author: str = None) -> str:
    """Create a new Word document with optional metadata."""
```

**参数**：
| 名称 | 类型 | 必填 | 默认值 | 描述 |
|------|------|------|--------|------|
| filename | str | ✅ | - | 文档路径（自动添加 .docx 后缀） |
| title | str | ❌ | None | 文档标题 |
| author | str | ❌ | None | 文档作者 |

**返回**：`str` - 操作结果消息

---

### get_document_info

获取文档元数据和统计信息。

```python
@mcp.tool()
def get_document_info(filename: str) -> str:
    """Get information about a Word document."""
```

**返回示例**：
```json
{
  "title": "年度报告",
  "author": "张三",
  "created": "2024-01-01",
  "modified": "2024-01-15",
  "paragraph_count": 45,
  "table_count": 3,
  "word_count": 3500
}
```

---

### get_document_text

提取文档中的所有文本。

```python
@mcp.tool()
def get_document_text(filename: str) -> str:
    """Extract all text from a Word document."""
```

---

### get_document_outline

获取文档结构大纲。

```python
@mcp.tool()
def get_document_outline(filename: str) -> str:
    """Get the structure of a Word document."""
```

**返回示例**：
```json
{
  "paragraphs": [
    {"index": 0, "text": "年度报告", "style": "Heading 1"},
    {"index": 1, "text": "本报告总结了...", "style": "Normal"}
  ],
  "tables": [
    {"index": 0, "rows": 5, "columns": 3}
  ]
}
```

---

### list_available_documents

列出目录中的 Word 文档。

```python
@mcp.tool()
def list_available_documents(directory: str = ".") -> str:
    """List all .docx files in the specified directory."""
```

---

### copy_document

复制文档。

```python
@mcp.tool()
def copy_document(source_filename: str, destination_filename: str = None) -> str:
    """Create a copy of a Word document."""
```

---

### get_document_xml

获取文档原始 XML 结构。

```python
@mcp.tool()
def get_document_xml(filename: str) -> str:
    """Get the raw XML structure of a Word document."""
```

---

## 2. 内容添加 API

### add_heading

添加标题。

```python
@mcp.tool()
def add_heading(
    filename: str,
    text: str,
    level: int = 1,
    font_name: str = None,
    font_size: int = None,
    bold: bool = None,
    italic: bool = None,
    border_bottom: bool = False
) -> str:
    """Add a heading to a Word document with optional formatting."""
```

**参数说明**：
| 参数 | 说明 |
|------|------|
| level | 标题级别 (1-9)，1 为最高级 |
| border_bottom | 是否添加底部边框（用于章节分隔） |

---

### add_paragraph

添加段落。

```python
@mcp.tool()
def add_paragraph(
    filename: str,
    text: str,
    style: str = None,
    font_name: str = None,
    font_size: int = None,
    bold: bool = None,
    italic: bool = None,
    color: str = None
) -> str:
    """Add a paragraph to a Word document with optional formatting."""
```

---

### add_table

添加表格。

```python
@mcp.tool()
def add_table(
    filename: str,
    rows: int,
    cols: int,
    data: list[list[str]] = None
) -> str:
    """Add a table to a Word document."""
```

**示例**：
```python
add_table("report.docx", rows=3, cols=2, data=[
    ["姓名", "分数"],
    ["张三", "95"],
    ["李四", "88"]
])
```

---

### add_picture

添加图片。

```python
@mcp.tool()
def add_picture(
    filename: str,
    image_path: str,
    width: float = None
) -> str:
    """Add an image to a Word document."""
```

**参数**：
| 参数 | 说明 |
|------|------|
| image_path | 图片文件路径（支持 JPEG, PNG） |
| width | 图片宽度（英寸），高度自动等比缩放 |

---

### add_page_break

添加分页符。

```python
@mcp.tool()
def add_page_break(filename: str) -> str:
    """Add a page break to the document."""
```

---

### delete_paragraph

删除段落。

```python
@mcp.tool()
def delete_paragraph(filename: str, paragraph_index: int) -> str:
    """Delete a paragraph from a document."""
```

---

### search_and_replace

搜索并替换文本。

```python
@mcp.tool()
def search_and_replace(
    filename: str,
    find_text: str,
    replace_text: str
) -> str:
    """Search for text and replace all occurrences."""
```

---

## 3. 文本格式化 API

### format_text

格式化指定范围的文本。

```python
@mcp.tool()
def format_text(
    filename: str,
    paragraph_index: int,
    start_pos: int,
    end_pos: int,
    bold: bool = None,
    italic: bool = None,
    underline: bool = None,
    color: str = None,
    font_size: int = None,
    font_name: str = None
) -> str:
    """Format a specific range of text within a paragraph."""
```

**示例**：
```python
# 将第 2 段落中第 0-5 个字符设为红色加粗
format_text("report.docx", 
            paragraph_index=1, 
            start_pos=0, 
            end_pos=5, 
            bold=True, 
            color="FF0000")
```

---

### create_custom_style

创建自定义样式。

```python
@mcp.tool()
def create_custom_style(
    filename: str,
    style_name: str,
    bold: bool = None,
    italic: bool = None,
    font_size: int = None,
    font_name: str = None,
    color: str = None,
    base_style: str = None
) -> str:
    """Create a custom style in the document."""
```

---

## 4. 表格格式化 API

### format_table

应用表格样式。

```python
@mcp.tool()
def format_table(
    filename: str,
    table_index: int,
    has_header_row: bool = None,
    border_style: str = None,
    shading: list[str] = None
) -> str:
    """Format a table with borders, shading, and structure."""
```

**border_style 可选值**：`none`, `single`, `double`, `thick`

---

### set_table_cell_shading

设置单元格背景色。

```python
@mcp.tool()
def set_table_cell_shading(
    filename: str,
    table_index: int,
    row_index: int,
    col_index: int,
    fill_color: str,
    pattern: str = "clear"
) -> str:
    """Apply shading/filling to a specific table cell."""
```

---

### apply_table_alternating_rows

应用交替行颜色。

```python
@mcp.tool()
def apply_table_alternating_rows(
    filename: str,
    table_index: int,
    color1: str = "FFFFFF",
    color2: str = "F2F2F2"
) -> str:
    """Apply alternating row colors to a table for better readability."""
```

---

### highlight_table_header

高亮表格标题行。

```python
@mcp.tool()
def highlight_table_header(
    filename: str,
    table_index: int,
    header_color: str = "4472C4",
    text_color: str = "FFFFFF"
) -> str:
    """Apply special highlighting to table header row."""
```

---

### merge_table_cells

合并单元格。

```python
# 矩形区域合并
@mcp.tool()
def merge_table_cells(
    filename: str,
    table_index: int,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int
) -> str:
    """Merge cells in a rectangular area of a table."""

# 水平合并
@mcp.tool()
def merge_table_cells_horizontal(
    filename: str,
    table_index: int,
    row_index: int,
    start_col: int,
    end_col: int
) -> str:
    """Merge cells horizontally in a single row."""

# 垂直合并
@mcp.tool()
def merge_table_cells_vertical(
    filename: str,
    table_index: int,
    col_index: int,
    start_row: int,
    end_row: int
) -> str:
    """Merge cells vertically in a single column."""
```

---

### set_table_cell_alignment

设置单元格对齐。

```python
@mcp.tool()
def set_table_cell_alignment(
    filename: str,
    table_index: int,
    row_index: int,
    col_index: int,
    horizontal: str = "left",
    vertical: str = "top"
) -> str:
    """Set text alignment for a specific table cell."""
```

**对齐选项**：
| 参数 | 可选值 |
|------|--------|
| horizontal | `left`, `center`, `right` |
| vertical | `top`, `center`, `bottom` |

---

### set_table_column_width

设置列宽。

```python
@mcp.tool()
def set_table_column_width(
    filename: str,
    table_index: int,
    col_index: int,
    width: float,
    width_type: str = "points"
) -> str:
    """Set the width of a specific table column."""
```

**width_type 可选值**：`points`, `percent`, `auto`

---

### format_table_cell_text

格式化单元格文本。

```python
@mcp.tool()
def format_table_cell_text(
    filename: str,
    table_index: int,
    row_index: int,
    col_index: int,
    text_content: str = None,
    bold: bool = None,
    italic: bool = None,
    underline: bool = None,
    color: str = None,
    font_size: int = None,
    font_name: str = None
) -> str:
    """Format text within a specific table cell."""
```

---

### set_table_cell_padding

设置单元格内边距。

```python
@mcp.tool()
def set_table_cell_padding(
    filename: str,
    table_index: int,
    row_index: int,
    col_index: int,
    top: float = None,
    bottom: float = None,
    left: float = None,
    right: float = None,
    unit: str = "points"
) -> str:
    """Set padding/margins for a specific table cell."""
```

---

## 5. 脚注 API

### add_footnote_to_document

添加脚注。

```python
@mcp.tool()
def add_footnote_to_document(
    filename: str,
    paragraph_index: int,
    footnote_text: str
) -> str:
    """Add a footnote to a specific paragraph in a Word document."""
```

---

### add_footnote_after_text

在指定文本后添加脚注。

```python
@mcp.tool()
def add_footnote_after_text(
    filename: str,
    search_text: str,
    footnote_text: str,
    output_filename: str = None
) -> str:
    """Add a footnote after specific text with proper superscript formatting."""
```

---

### add_footnote_robust

生产级脚注添加（推荐）。

```python
@mcp.tool()
def add_footnote_robust(
    filename: str,
    search_text: str = None,
    paragraph_index: int = None,
    footnote_text: str = "",
    validate_location: bool = True,
    auto_repair: bool = False
) -> str:
    """Add footnote with robust validation and Word compliance."""
```

---

### validate_document_footnotes

验证脚注一致性。

```python
@mcp.tool()
def validate_document_footnotes(filename: str) -> str:
    """Validate all footnotes in document for coherence and compliance."""
```

---

### customize_footnote_style

自定义脚注样式。

```python
@mcp.tool()
def customize_footnote_style(
    filename: str,
    numbering_format: str = "1, 2, 3",
    start_number: int = 1,
    font_name: str = None,
    font_size: int = None
) -> str:
    """Customize footnote numbering and formatting in a Word document."""
```

**numbering_format 可选值**：
- `"1, 2, 3"` - 阿拉伯数字
- `"i, ii, iii"` - 小写罗马数字
- `"a, b, c"` - 小写字母
- `"*, †, ‡"` - 特殊符号

---

## 6. 批注 API

### get_all_comments

提取所有批注。

```python
@mcp.tool()
def get_all_comments(filename: str) -> str:
    """Extract all comments from a Word document."""
```

**返回示例**：
```json
[
  {
    "id": "1",
    "author": "张三",
    "date": "2024-01-15",
    "text": "此处需要修改",
    "paragraph_index": 5
  }
]
```

---

### get_comments_by_author

按作者提取批注。

```python
@mcp.tool()
def get_comments_by_author(filename: str, author: str) -> str:
    """Extract comments from a specific author in a Word document."""
```

---

### get_comments_for_paragraph

提取特定段落的批注。

```python
@mcp.tool()
def get_comments_for_paragraph(filename: str, paragraph_index: int) -> str:
    """Extract comments for a specific paragraph in a Word document."""
```

---

## 7. 文档保护 API

### protect_document

添加密码保护。

```python
@mcp.tool()
def protect_document(filename: str, password: str) -> str:
    """Add password protection to a Word document."""
```

---

### unprotect_document

解除密码保护。

```python
@mcp.tool()
def unprotect_document(filename: str, password: str) -> str:
    """Remove password protection from a Word document."""
```

---

## 8. 高级功能 API

### convert_to_pdf

转换为 PDF。

```python
@mcp.tool()
def convert_to_pdf(
    filename: str,
    output_filename: str = None
) -> str:
    """Convert a Word document to PDF format."""
```

---

### find_text_in_document

查找文本位置。

```python
@mcp.tool()
def find_text_in_document(
    filename: str,
    text_to_find: str,
    match_case: bool = True,
    whole_word: bool = False
) -> str:
    """Find occurrences of specific text in a Word document."""
```

---

### insert_header_near_text

在指定位置插入标题。

```python
@mcp.tool()
def insert_header_near_text(
    filename: str,
    target_text: str = None,
    header_title: str = "",
    position: str = 'after',
    header_style: str = 'Heading 1',
    target_paragraph_index: int = None
) -> str:
    """Insert a header before or after the target paragraph."""
```

---

### insert_numbered_list_near_text

插入列表。

```python
@mcp.tool()
def insert_numbered_list_near_text(
    filename: str,
    target_text: str = None,
    list_items: list[str] = None,
    position: str = 'after',
    target_paragraph_index: int = None,
    bullet_type: str = 'bullet'
) -> str:
    """Insert a bulleted or numbered list before or after the target paragraph."""
```

**bullet_type 可选值**：
- `bullet` - 项目符号（•）
- `number` - 数字编号（1, 2, 3）

---

## 9. 错误码参考

| 错误信息 | 说明 |
|---------|------|
| `Document {filename} does not exist` | 文档不存在 |
| `Cannot modify document: {error}` | 无写入权限 |
| `Invalid paragraph index` | 段落索引越界 |
| `Invalid table index` | 表格索引越界 |
| `Invalid heading level` | 标题级别无效 (必须 1-9) |
| `Invalid text positions` | 文本位置无效 |
| `Failed to ...: {error}` | 操作失败详情 |

---

## 10. 索引规则

### 段落索引

- 从 `0` 开始
- 包括所有段落（标题、正文、表格内段落）

### 表格索引

- 从 `0` 开始
- 按文档中表格出现顺序

### 单元格索引

- 行、列均从 `0` 开始
- `table.cell(row_index, col_index)`

---

## 11. 颜色格式

### 命名颜色
```
red, blue, green, yellow, black, gray, white, purple, orange
```

### 十六进制颜色
```
格式: RRGGBB（不带 # 前缀）
示例: FF0000 (红), 00FF00 (绿), 0000FF (蓝)
```
