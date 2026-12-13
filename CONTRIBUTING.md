# Contributing

Thanks for your interest in improving Universal Excel Automation!

## Setup
```bash
git clone https://github.com/0723naman/universal-excel-automation.git
cd universal-excel-automation
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -e ".[dev]"
pytest
```

## Workflow
1. Open an issue first for anything non-trivial.
2. Create a branch, make your change, and add or update tests in `tests/`.
3. Run `pytest` and make sure it passes.
4. Open a pull request describing what changed and why.

## Guidelines
- Keep the tool zero-config: new analysis should work on any schema without setup.
- Never commit virtualenvs, generated reports or private data.
- Be kind: see the [Code of Conduct](CODE_OF_CONDUCT.md).
