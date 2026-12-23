# Contributing

Thank you for helping! Bug reports, documentation and code are all welcome. For a large
change, open an issue first so nobody does work twice.

## How a change gets released

```
your branch  ->  pull request to dev  ->  pull request to main  ->  release
                 (tests + review)         (owner approves)          (automatic)
```

1. Fork the repository, and create a branch from `dev`, for example `fix/empty-folder`.
2. Make your change, with a test.
3. Open a pull request **to `dev`**. The maintainers are notified automatically.
4. When the checks pass and a maintainer approves, it is merged into `dev`.
5. A pull request from `dev` to `main` opens by itself. Only the owner can merge that one.

## Set up

You need Python 3.10 or newer.

```bash
git clone https://github.com/YOUR-NAME/mbox-eml_to_outlook-converter-importer.git
cd mbox-eml_to_outlook-converter-importer
git switch dev
python -m venv .venv
source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -e ".[dev]"
```

| Command | What it does |
|---|---|
| `python -m thunderbird_to_outlook` | Start the app |
| `pytest` | Run the tests |
| `ruff check . && ruff format .` | Check and format the code |

## Where things are

| File in `src/thunderbird_to_outlook/` | Purpose |
|---|---|
| `mbox.py` | Finding mailboxes and splitting them into `.eml` files |
| `import_eml.ps1` | The import into Outlook. Must work in Windows PowerShell 5.1 |
| `outlook.py` | Starts that script and follows its progress |
| `app.py`, `web/` | The browser UI |
| `localapp.py` | Local web server and background jobs |
| `cli.py` | Command line |

The PowerShell tests run with `Invoke-Pester tests` and use a fake Outlook. If you change the
import, please also follow [the test with a real Outlook](docs/outlook-test.md).

**Never commit real mail**, not even in tests.

## For maintainers

- **Release:** on `dev`, change `__version__` in `src/thunderbird_to_outlook/__init__.py` and add a section
  with the same version to `CHANGELOG.md`. After the merge to `main`, the release is built
  and published automatically.
- **New maintainer:** give them *Write* access in the repository settings and add them to
  `.github/CODEOWNERS`. Only the owner can merge to `main`.
