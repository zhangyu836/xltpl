# xltpl
Excel (xls/xlsx) のテンプレートから同形式のファイルを生成するライブラリです。 [English](README_EN.md) | [中文](README.md)

> **Note**: このツールは [Taskfile](https://taskfile.dev/) との併用を想定して設計されています。変数定義に YAML の `vars:` セクションを使用し、Taskfile からテンプレートと出力ファイルを指定できます。
> Taskfile の `{{ .VAR }}` 記法は完全な Go テンプレート互換ではありませんが、先頭ドット付きプレースホルダは内部で `{{ VAR }}` に置換した上でレンダリングします。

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

### CLI でテンプレート + YAML をレンダリング

テンプレートファイル、出力ファイル、変数ファイルを指定して実行：

```shell
uv run xltpl template.xlsx output.xlsx vars.yaml
```

**Taskfile との連携例：**

```yaml
# Taskfile.yml
version: '3'

vars:
  DOC_TYPE: invoice
  DATE: "2025-12-30"
  NAME: "山田太郎"

tasks:
  render:
    cmds:
      - xltpl templates/{{.DOC_TYPE}}.xlsx output/result.xlsx vars.yaml
```

YAML ファイルでは変数のみを定義します（Taskfile の `vars:` と同じスタイル）：

```yaml
vars:
  doc_type: "invoice"
  date: "2025-12-30"
  name: "山田太郎"
  items:
    - name: "商品A"
      price: 1000
    - name: "商品B"
      price: 2000
```

#### パス展開のルール
- テンプレートファイルと出力ファイルはコマンドラインから指定します。
- YAML ファイルには `vars` セクションのみを記述します。
- 相対パスは実行ディレクトリを起点に解決されます。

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

YAML ファイルで画像パスを指定：

```yaml
vars:
  avatar_path: "images/avatar.jpg"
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
