#!/usr/bin/env python3
"""Register a webhook subscription against a running `olx serve` instance.

Standalone (stdlib-only) so it can be run without installing the project —
just needs network access to the API server.

Examples:
    python scripts/register_webhook.py https://example.com/hooks/olx
    python scripts/register_webhook.py https://example.com/hooks/olx \\
        --folder "Inbox/Projects" --folder "Inbox/Support" \\
        --event mail.received --api-key change-me
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import urllib.error
import urllib.request
from pathlib import Path


def load_dotenv(path: Path = Path(".env")) -> None:
    """Populate os.environ from a .env file, without overriding real env vars."""
    if not path.is_file():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        value = value.strip()
        # One matched pair only: stripping each end independently would eat
        # the last byte of a value that merely ends in a quote.
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "'\"":
            value = value[1:-1]
        os.environ.setdefault(key.strip(), value)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("target_url", help="URL that should receive webhook deliveries.")
    parser.add_argument(
        "--event",
        dest="events",
        action="append",
        default=[],
        help="Event type to subscribe to (repeatable). Default: mail.received",
    )
    parser.add_argument(
        "--folder",
        dest="folders",
        action="append",
        default=[],
        help="Scope delivery to this folder (repeatable). Omit for all watched folders.",
    )
    parser.add_argument(
        "--secret",
        default=None,
        help="Pre-shared secret for signing deliveries. Server generates one if omitted.",
    )
    parser.add_argument(
        "--server",
        default=os.environ.get("OLX_SERVER_URL", "http://127.0.0.1:8742"),
        help="Base URL of the olx API server (default: %(default)s, or $OLX_SERVER_URL).",
    )
    parser.add_argument(
        "--api-key",
        default=os.environ.get("OLX_API_KEY"),
        help="Value for the X-API-Key header (default: $OLX_API_KEY).",
    )
    return parser.parse_args(argv)


def register_webhook(
    server: str,
    api_key: str,
    target_url: str,
    events: list[str],
    folders: list[str],
    secret: str | None,
) -> dict:
    payload = {
        "url": target_url,
        "events": events or ["mail.received"],
        "folders": folders,
    }
    if secret:
        payload["secret"] = secret

    request = urllib.request.Request(
        url=f"{server.rstrip('/')}/webhooks",
        data=json.dumps(payload).encode("utf-8"),
        method="POST",
        headers={
            "Content-Type": "application/json",
            "X-API-Key": api_key,
        },
    )
    try:
        with urllib.request.urlopen(request) as response:
            return json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="replace")
        raise SystemExit(f"Server returned {exc.code}: {body}") from exc
    except urllib.error.URLError as exc:
        raise SystemExit(f"Could not reach {server}: {exc.reason}") from exc


def main(argv: list[str] | None = None) -> None:
    load_dotenv()
    args = parse_args(argv)

    if not args.api_key:
        raise SystemExit("An API key is required: pass --api-key or set OLX_API_KEY.")

    sub = register_webhook(
        server=args.server,
        api_key=args.api_key,
        target_url=args.target_url,
        events=args.events,
        folders=args.folders,
        secret=args.secret,
    )

    print(f"Subscription {sub['id']} created for {sub['url']}")
    print(f"  events:  {', '.join(sub['events'])}")
    print(f"  folders: {', '.join(sub['folders']) or '(all watched folders)'}")
    print(f"  secret:  {sub['secret']}")
    print("\nSave the secret now — it won't be shown again. Use it to verify")
    print("X-Olx-Signature (HMAC-SHA256 over the raw request body) on deliveries.")


if __name__ == "__main__":
    main(sys.argv[1:])
