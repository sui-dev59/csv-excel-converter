# Python 開発テンプレート

日本語の CSV、Excel、データ集計、HTML 解析を扱う案件やポートフォリオ向けのテンプレートです。

## セットアップ

Python 3.12 と uv を用意し、リポジトリのルートで実行します。

```sh
uv sync --locked
uv run --locked --no-sync pytest
uv run --locked --no-sync ruff check .
```

Python は `.python-version` で指定し、依存関係は `pyproject.toml` と
`uv.lock` で管理します。pytest と Ruff は開発用の依存関係です。
初回の同期では PyPI からパッケージを取得します。テストでは一時ファイルと
ローカルの HTML 文字列を使い、外部サイトへのリクエストは送信しません。

パッケージを追加するときは `uv add <package>` を使います。開発用パッケージには
`uv add --dev <package>` を使い、変更された `pyproject.toml` と
`uv.lock` を一緒にコミットしてください。

## 保存先

| 保存先 | 内容 |
| --- | --- |
| GitHub | `.python-version`、`pyproject.toml`、`uv.lock`、`tests/`、`README.md`、`.gitignore` |
| クラウド環境設定 | Install script。既定の対象は `/workspace/template-python`。別のリポジトリでは `CODEX_PROJECT_DIR` にそのルートの絶対パスを指定します。 |
| 各作業環境 | `.venv/` とキャッシュ |

uv のキャッシュ先は `pyproject.toml` の `[tool.uv]` で設定してあり、リポジトリ内の
`.cache/uv` を使います。新しいワークスペースでも `UV_CACHE_DIR` の設定は不要です。
リポジトリのルートで `uv cache dir` を実行すると、実際の保存先を確認できます。

`.venv/`、`.cache/`、pytest・Ruff・Python のキャッシュは Git の管理対象外です。
