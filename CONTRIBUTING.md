# Contributing to python-docx

Thank you for helping improve python-docx.

## Development setup

The project supports Python 3.12, 3.13, and 3.14.

```console
uv sync --group dev
```

Run the test suite from the repository root.

```console
uv run pytest -q
uv run behave --format progress --stop --tags=-wip
uv run ruff check src tests
uv run sphinx-build -W -b html docs docs/_build/html
```

## Pull requests

Keep changes focused and explain the user-facing behavior. Add or update tests for behavior changes. Update the documentation when an API or supported workflow changes. Pull requests should pass the checks listed above and preserve compatibility with supported Python versions.

Please search existing issues before opening a new issue. Bug reports should include a minimal reproduction, the python-docx version, the Python version, and the operating system.
