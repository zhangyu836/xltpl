
# xltpl  
使用 xls/x 文件作为模板来生成 xls/x 文件。 [English](README_EN.md) | [日本語](README_JA.md)

## 实现方法

xls/x 文件的每个工作表会被转换为一棵树。  
树会被转换为带有自定义 tag 的 jinja2 模板。  
渲染模板时，自定义 tag 所对应的 jinja2 扩展调用相应的树节点来写入 xls/x 文件。  

 
## 安装

```shell
pip install xltpl
```

### 使用 uv 开发安装与测试

```shell
uv venv
uv pip install -e .[test]
uv run pytest
```

### CLI 命令行 (模板 + TOML)

**新格式（推荐）**：单一 TOML 配置文件

```shell
uv run xltpl config.toml
```

TOML 文件中同时定义模板、输出和变量：

```toml
[xltpl_input]
template = "examples/sample_{{ doc_type }}.xlsx"

[[xltpl_output]]
path = "result_{{ doc_type }}_{{ date }}.xlsx"

[[xltpl_output]]
path = "result_highlighted.xlsx"
highlight = true
highlight_color = "FFFF9999"

[variables]
doc_type = "invoice"
date = "2025-12-30"
name = "张三"

[[variables.items]]
name = "商品A"
price = 1000
```

需要按顺序执行多个操作（例如多个 Excel 模板和文件复制）时，使用 `[[xltpl_tasks]]`：

```toml
[variables]
project = "demo"
date = "2025-12-30"
customer = "ACME"
base_out = "output/{{ project }}/{{ date }}"

[[xltpl_tasks]]
type = "excel"
template = "examples/sample_invoice.xlsx"
[[xltpl_tasks.outputs]]
path = "{{ base_out }}/invoice_{{ customer }}.xlsx"
[[xltpl_tasks.outputs]]
path = "{{ base_out }}/invoice_{{ customer }}_highlight.xlsx"
highlight = true
highlight_color = "FFFF9999"

[[xltpl_tasks]]
type = "excel"
template = "examples/sample_list_template.xlsx"
[[xltpl_tasks.outputs]]
path = "{{ base_out }}/list_{{ project }}.xlsx"

[[xltpl_tasks]]
type = "copy"
source = "examples/images/*.jpg"
dest_dir = "{{ base_out }}/images"
preserve_tree = false
overwrite = true
```

#### 路径展开规则
- 所有 `template`/`path`/`source`/`dest_dir` 字段使用共享 `[variables]` 的值进行 Jinja2 (`{{ ... }}`) 展开。
- 相对路径以 TOML 配置文件所在目录为起点解析。
- `excel` 任务的每个输出可单独设置 `highlight` 和 `highlight_color`。
- `copy` 任务支持通配（例如 `**/*.pdf`），`preserve_tree` 保留目录结构，`overwrite` 控制是否覆盖。

**旧格式**：仍然支持，用于向后兼容

```shell
uv run xltpl -- tpl.xlsx data.toml result.xlsx --dual-output --highlight-color FFFF9999
```

**TOML 文件格式**

在 `[variables]` 部分定义模板变量：

```toml
[variables]
name = "张三"
issue_date = "2025-12-29"

# 对于列表，使用 [[variables.list_name]]
[[variables.items]]
name = "商品A"
price = 1000

[[variables.items]]
name = "商品B"
price = 2000
```

旧格式 `[[payloads]]` 仍然支持，以保持向后兼容性。

## 使用

*   要使用 xltpl，需要了解 [jinja2 模板的语法](http://docs.jinkan.org/docs/jinja2/templates.html) 。  
*   选择一个 xls/x 文件作为模板。  
*   在单元格中插入变量： 
```jinja2
{{name}}
```  
*   ~~在单元格的批注中插入控制语句（使用 beforerow、beforecell 和 aftercell 指定其位置）：~~  


```jinja2
beforerow{% for item in items %}
```
```jinja2
beforerow{% endfor %}
```

*   或在单元格中插入控制语句(**v0.9**)：

```jinja2
{%- for row in rows %}
{% set outer_loop = loop %}{% for row in rows %}
Cell
{{outer_loop.index}}{{loop.index}}
{%+ endfor%}{%+ endfor%}
```

**图片插入**

使用 `img` 过滤器插入图片：

```jinja2
{{ image_path | img(120, 140) }}
```

- 第一个参数：图片文件路径
- 第二个参数（可选）：宽度（像素）
- 第三个参数（可选）：高度（像素）

也可以使用关键字参数：

```jinja2
{{ image_path | img(width=120, height=140) }}
```

在 TOML 文件中指定图片路径：

```toml
[variables]
avatar_path = "images/avatar.jpg"
```

*   运行代码
```python
from xltpl.writerx import BookWriter
writer = BookWriter('tpl.xlsx')
person_info = {'name': u'Hello Wizard'}
items = ['1', '1', '1', '1', '1', '1', '1', '1', ]
person_info['items'] = items
payloads = [person_info]
writer.render_book(payloads)
writer.save('result.xlsx')
```

## 支持的特性
* xls (xlrd/xlwt) / xlsx、xlsm（openpyxl）
* 合并单元格 (MergedCell)   
* 单元格非字符串值 (使用 **{% xv variable %}** 来表示变量)   
* 对于 xlsx 系列     
图片 (使用 **{% img variable %}**)     
数据有效性(DataValidation)     
筛选 (AutoFilter)   


## 相关
* [pydocxtpl](https://github.com/zhangyu836/pydocxtpl)  
使用 docx 文件作为模板来生成 docx 文件。  
其实现方法与 xltpl 类似。
* [django-excel-export](https://github.com/zhangyu836/django-excel-export)  
利用 xltpl 和 pydocxtpl 在 Django admin 后台以xls/x 和 docx 格式导出数据。  
[演示项目](https://github.com/zhangyu836/django-excel-export-demo)  
[在线演示](https://tranquil-tundra-83829.herokuapp.com/) (用户名: admin
密码: admin)   
* [nodejs 版本的 xltpl](https://github.com/zhangyu836/node-xlsx-template)   
CodeSandbox examples: 
[browser](https://codesandbox.io/s/xlsx-export-with-exceljs-and-xltpl-58j9g6)
[node](https://codesandbox.io/s/exceljs-template-with-xltpl-4w58xo)   
* [xltpl for java](https://github.com/zhangyu836/xltpl4java)


## 说明

### xlrd

xlrd 不会读入打印设置。  
如果需要一致的打印设置，可以使用[这里的 xlrd](https://github.com/zhangyu836/xlrd) 。 

### xlwt
  
xlwt 总是将默认字体设置为 'Arial'。  
Excel 基于默认字体来设置单元格宽度。   
如果需要一致的单元格宽度，可以使用[这里的 xlwt](https://github.com/zhangyu836/xlwt) 。  
