
# xltpl
A python module to generate xls/x files from a xls/x template. [中文](README.md) | [日本語](README_JA.md)

## How it works

When xltpl reads a xls/x file, it creates a tree for each worksheet.  
And, each tree is translated to a jinja2 template with custom tags.  
When the template is rendered, jinja2 extensions of cumtom tags call corresponding tree nodes to write the xls/x file.

## How to install

```shell
pip install xltpl
```

### Develop & test with uv

```shell
uv venv
uv pip install -e .[test]
uv run pytest
```

### CLI (template + TOML)

**New format (recommended)**: Single TOML configuration file

```shell
uv run xltpl config.toml
```

Define template, outputs, and variables all in the TOML file:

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
name = "John Doe"

[[variables.items]]
name = "Product A"
price = 1000
```

For multiple operations in order (e.g., several Excel templates and file copies), use `[[xltpl_tasks]]`:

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

#### Path Expansion Rules
- All `template`/`path`/`source`/`dest_dir` fields use Jinja2 expansion from shared `[variables]`.
- Relative paths are resolved from the TOML file location.
- For `excel` tasks, each output can set `highlight` and `highlight_color` independently.
- `copy` tasks support globbing (e.g., `**/*.pdf`), with `preserve_tree` to keep directory layout and `overwrite` to control replacing files.

**Legacy format**: Still supported for backward compatibility

```shell
uv run xltpl -- tpl.xlsx data.toml result.xlsx --dual-output --highlight-color FFFF9999
```

**TOML file format**

Define template variables in the `[variables]` section:

```toml
[variables]
name = "John Doe"
issue_date = "2025-12-29"

# For lists, use [[variables.list_name]]
[[variables.items]]
name = "Product A"
price = 1000

[[variables.items]]
name = "Product B"
price = 2000
```

The legacy `[[payloads]]` format is still supported for backward compatibility.

## How to use

*   To use xltpl, you need to be familiar with the [syntax of jinja2 template](https://jinja.palletsprojects.com/).
*   Get a pre-written xls/x file as the template.
*   Insert variables in the cells, such as : 

```jinja2
{{name}}
```
  
*   ~~Insert control statements in the notes(comments) of cells, use beforerow, beforecell or aftercell to seperate them :~~


```jinja2
beforerow{% for item in items %}
```
```jinja2
beforerow{% endfor %}
```

*   Insert control statements in the cells (**v0.9**) :

```jinja2
{%- for row in rows %}
{% set outer_loop = loop %}{% for row in rows %}
Cell
{{outer_loop.index}}{{loop.index}}
{%+ endfor%}{%+ endfor%}
```

**Image insertion**

To insert images, use the `img` filter:

```jinja2
{{ image_path | img(120, 140) }}
```

- First argument: Path to image file
- Second argument (optional): Width in pixels
- Third argument (optional): Height in pixels

You can also use keyword arguments:

```jinja2
{{ image_path | img(width=120, height=140) }}
```

In your TOML file:

```toml
[variables]
avatar_path = "images/avatar.jpg"
```

*   Run the code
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

## Supported
* xls (xlrd/xlwt) / xlsx and xlsm (openpyxl)
* MergedCell   
* Non-string value for a cell (use **{% xv variable %}** to specify a variable) 
* For xlsx family  
Image (use **{% img variable %}**)  
DataValidation   
AutoFilter


## Related
* [pydocxtpl](https://github.com/zhangyu836/pydocxtpl)  
A python module to generate docx files from a docx template.
* [django-excel-export](https://github.com/zhangyu836/django-excel-export)  
A Django library for exporting data in xlsx, xls, docx format, utilizing xltpl and pydocxtpl, with admin integration.  
[Demo project](https://github.com/zhangyu836/django-excel-export-demo)   
[Live demo](https://tranquil-tundra-83829.herokuapp.com/) (User name: admin
Password: admin)   

* [xltpl for nodejs](https://github.com/zhangyu836/node-xlsx-template)   
CodeSandbox examples: 
[browser](https://codesandbox.io/s/xlsx-export-with-exceljs-and-xltpl-58j9g6)
[node](https://codesandbox.io/s/exceljs-template-with-xltpl-4w58xo)    
* [xltpl for java](https://github.com/zhangyu836/xltpl4java)


## Notes

### xlrd

xlrd does not extract print settings.   
[This repo](https://github.com/zhangyu836/xlrd) does. 

### xlwt
  
xlwt always sets the default font to 'Arial'.  
Excel measures column width units based on the default font.   
[This repo](https://github.com/zhangyu836/xlwt) does not.  
