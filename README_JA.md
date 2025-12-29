# xltpl
Excel (xls/xlsx) のテンプレートから同形式のファイルを生成するライブラリです。 [English](README_EN.md) | [中文](README.md)

## しくみ
- テンプレートの各シートをツリー構造に変換
- ツリーをカスタムタグ付きの jinja2 テンプレートに変換
- テンプレートをレンダリングすると、カスタムタグがシート構造に対応して Excel に書き込みます

## インストール
```shell
pip install xltpl
```

## uv を使った開発インストール＆テスト
```shell
uv venv
uv pip install -e .[test]
uv run pytest
```

### CLI でテンプレート + TOML をレンダリング

**新形式（推奨）**：単一の TOML 設定ファイル

```shell
uv run xltpl config.toml
```

TOML ファイルでテンプレート、出力、変数をすべて定義します：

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
name = "山田太郎"

[[variables.items]]
name = "商品A"
price = 1000
```

複数の処理を順序通りに実行したい場合は、`[[xltpl_tasks]]` を使います（Excelテンプレート複数、ファイルコピーなど混在可能）：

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

#### パス展開のルール
- `[variables]` の値で `template`/`path`/`source`/`dest_dir` は Jinja2 (`{{ ... }}`) により展開されます。
- 相対パスは「設定ファイルの場所（TOML）」を起点に解決されます。
- `excel` タスクの各出力で `highlight` と `highlight_color` を個別指定できます。
- `copy` タスクはグロブに対応（例: `**/*.pdf`）。`preserve_tree` でフォルダ構造維持、`overwrite` で上書き可否を制御します。

**旧形式**：後方互換性のため引き続きサポート

```shell
uv run xltpl -- tpl.xlsx data.toml result.xlsx --dual-output --highlight-color FFFF9999
```

**TOML ファイル形式**

`[variables]` セクションでテンプレート変数を定義します：

```toml
[variables]
name = "山田太郎"
issue_date = "2025-12-29"

# リストの場合は [[variables.list_name]] で定義
[[variables.items]]
name = "商品A"
price = 1000

[[variables.items]]
name = "商品B"
price = 2000
```

レガシー形式の `[[payloads]]` も引き続きサポートされています。

## 使い方の概要
- jinja2 のテンプレート構文を理解しているとスムーズです。
- xls/xlsx をテンプレートとして用意し、セルに変数を埋め込みます。
```jinja2
{{ name }}
```
- セル内に制御構文を置くこともできます。
```jinja2
{%- for row in rows %}
{{ loop.index }}
{%- endfor %}
```

**画像の挿入**

画像を挿入するには `img` フィルターを使います：

```jinja2
{{ image_path | img(120, 140) }}
```

- 第一引数: 画像ファイルのパス
- 第二引数（オプション）: 幅（ピクセル）
- 第三引数（オプション）: 高さ（ピクセル）

キーワード引数でも指定できます：

```jinja2
{{ image_path | img(width=120, height=140) }}
```

TOML ファイルで画像パスを指定：

```toml
[variables]
avatar_path = "images/avatar.jpg"
```

- シンプルな使用例:
```python
from xltpl.writerx import BookWriter

# 通常出力
writer = BookWriter("tpl.xlsx")
payloads = [{"name": "Hello Wizard", "items": ["1"] * 8}]
writer.render_book(payloads)
writer.save("result.xlsx")

# 通常版とハイライト版を同時出力（*_highlight.xlsx）
writer2 = BookWriter("tpl.xlsx")
writer2.render_and_save(payloads, "result.xlsx", dual_output=True, highlight_color="FFFF9999")
```

## サポート状況
- xls (xlrd/xlwt) / xlsx・xlsm（openpyxl）
- マージセル、リッチテキスト、画像など

## ライセンス
MIT License
