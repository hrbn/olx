"""The repository URL must match the packaging metadata.

The version itself is resolved straight from the installed distribution's
metadata at the point of use (see ``outlook_classic_cli.cli._print_version``), so there's
nothing to drift-check there. ``REPOSITORY_URL`` is still a hand-kept
literal, so assert it against the ``Project-URL`` metadata instead.
"""

from __future__ import annotations

import importlib.metadata as importlib_metadata

import pytest

from outlook_classic_cli import REPOSITORY_URL

DISTRIBUTION_NAME = "outlook-classic-cli"


@pytest.fixture(scope="module")
def distribution_metadata():
    try:
        return importlib_metadata.metadata(DISTRIBUTION_NAME)
    except importlib_metadata.PackageNotFoundError:  # pragma: no cover
        pytest.skip(f"{DISTRIBUTION_NAME} is not installed in this environment")


def test_repository_url_matches_packaging_metadata(distribution_metadata):
    project_urls = dict(
        entry.split(", ", 1) for entry in distribution_metadata.get_all("Project-URL")
    )
    assert project_urls["Homepage"] == REPOSITORY_URL
