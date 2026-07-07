"""Safety helpers: DASL escaping for search filters."""

from __future__ import annotations


def safe_dasl(query: str) -> str:
    """Escape a string for safe inclusion in a DASL ``LIKE`` value.

    Quotes are doubled so the query can't break out of the filter
    string. ``%`` and ``_`` are passed through as-is: they act as SQL
    wildcards, which at worst *widens* a search. Bracket-escaping them
    (``[%]``/``[_]``) is Jet syntax only — in DASL the brackets are
    literal characters, and verified against a live mailbox they make
    any query containing ``_`` or ``%`` return zero results.
    """
    if query is None:
        return ""
    return query.replace("'", "''").replace('"', '""')
