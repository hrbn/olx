"""outlook_cli — command-line control of classic Outlook desktop on Windows."""

# Plain literals rather than importlib.metadata lookups, which cost a
# filesystem scan on every CLI invocation. tests/test_version.py asserts
# both agree with the packaging metadata in pyproject.toml.
__version__ = "0.4.0"

REPOSITORY_URL = "https://github.com/hrbn/outlook-cli"
