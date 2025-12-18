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
```shell
uv run xltpl -- tpl.xlsx data.toml result.xlsx --dual-output --highlight-color FFFF9999
```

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
- xls (xlrd/xlwt) / xlsx (openpyxl)
- マージセル、リッチテキスト、画像など

## ライセンス
MIT License
