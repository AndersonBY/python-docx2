# Contributing to python-docx2

Thank you for helping improve `python-docx2`.

## Development setup

The project supports Python 3.12, 3.13, and 3.14.

```console
uv sync --group dev
```

Run the full verification suite from the repository root:

```console
uv run pytest -q
uv run behave --format progress --stop --tags=-wip
uv run ruff check src tests
uv run ty check src/docx tests
uv run sphinx-build -W -b html -d docs/_build/doctrees-en docs docs/_build/html
uv run sphinx-build -W -b html -D language=zh_CN -d docs/_build/doctrees-zh docs docs/_build/html/zh
```

## Pull requests

Keep changes focused and explain the user-facing behavior. Add or update tests for behavior changes. Update the documentation when an API or supported workflow changes. Pull requests must pass all checks listed above and preserve compatibility with supported Python versions.

Please search existing issues before opening a new issue. Bug reports should include a minimal reproduction, the `python-docx2` version, the Python version, and the operating system.
