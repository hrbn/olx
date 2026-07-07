"""Allow ``python -m outlook_cli`` to run the CLI."""

import sys

from outlook_cli.cli import main

if __name__ == "__main__":
    sys.exit(main())
