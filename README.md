
# xltpl  
使用 xls/x 文件作为模板来生成 xls/x 文件。 [English](README_EN.md) | [日本語](README_JA.md)

> **注意**：此工具设计用于与 [Taskfile](https://taskfile.dev/) 配合使用。使用 YAML 的 `vars:` 部分定义变量，并从 Taskfile 指定模板和输出文件。
> Taskfile 的 `{{ .VAR }}` 语法并非完全兼容 Go 模板，但会在内部转换为 `{{ VAR }}` 后再渲染。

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

### CLI 命令行（模板 + YAML）

指定模板文件、输出文件和变量文件来执行：

```shell
uv run xltpl template.xlsx output.xlsx vars.yaml
```

**与 Taskfile 集成示例：**

```yaml
# Taskfile.yml
version: '3'

vars:
  DOC_TYPE: invoice
  DATE: "2025-12-30"
  NAME: "张三"

tasks:
  render:
    cmds:
      - xltpl templates/{{.DOC_TYPE}}.xlsx output/result.xlsx vars.yaml
```

YAML 文件中仅定义变量（与 Taskfile 的 `vars:` 样式相同）：

```yaml
vars:
  doc_type: "invoice"
  date: "2025-12-30"
  name: "张三"
  items:
    - name: "商品A"
      price: 1000
    - name: "商品B"
      price: 2000
```

#### 路径展开规则
- 模板文件和输出文件从命令行指定。
- YAML 文件中仅包含 `vars` 部分。
- 相对路径以执行目录为起点解析。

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
