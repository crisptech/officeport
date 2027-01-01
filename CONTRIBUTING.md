# Contributing

Thanks for helping. Bug reports, new formats and fixes are all welcome.

## Reporting a bug

Open an issue with the file that fails, if you can share it, and what officeport did with it: the error, or what looks
wrong on the page. For a file you can't share, the report from `python -m officeport file out.pdf --report` often helps.

Security problems go through [SECURITY.md](SECURITY.md) instead, not a public issue.

## Making a change

With [typeport](https://github.com/crisptech/typeport) and [bookport](https://github.com/crisptech/bookport) checked
out beside this folder:

```
python -m venv .venv
.venv\Scripts\python ..\typeport\tools\build.py
.venv\Scripts\pip install ..\typeport ..\bookport
.venv\Scripts\pip install -e .[dev]
.venv\Scripts\python -m pytest -q
.venv\Scripts\ruff check .
```

GitHub Actions runs the tests on Windows (Python 3.10 and 3.13) and `ruff check` on every push and pull request.
The layout tests measure with the fonts Windows brings.

- **Write from the published specifications and from what the original application's PDFs show.** Don't read the source
  of LibreOffice or another layout engine.
- **A layout rule** gets a test that fails with the rule taken out.
- **Damaged files** must raise `OfficeportError`, never crash or hang.
- **Changelog:** add a dated entry to [CHANGELOG.md](CHANGELOG.md) for anything a user would notice.

How the pages are scored against Word's PDFs is in [docs/measured.md](docs/measured.md).

## License

By contributing, you agree that your contribution is licensed under the [MIT License](LICENSE).
