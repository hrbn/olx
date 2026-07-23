"""The version and repository URL literals must match the packaging metadata.

``olx`` keeps both as plain literals so the CLI pays no
filesystem-scan cost on startup. That means nothing stops them drifting
from ``pyproject.toml`` — as ``__version__`` had already drifted before
these tests existed — so assert the agreement here instead.
"""

from __future__ import annotations

import importlib.metadata as importlib_metadata

import pytest

from olx import REPOSITORY_URL, __version__

DISTRIBUTION_NAME = "olx"


@pytest.fixture(scope="module")
def distribution_metadata():
    try:
        return importlib_metadata.metadata(DISTRIBUTION_NAME)
    except importlib_metadata.PackageNotFoundError:  # pragma: no cover
        pytest.skip(f"{DISTRIBUTION_NAME} is not installed in this environment")


def test_version_matches_packaging_metadata(distribution_metadata):
    assert __version__ == distribution_metadata["Version"]


def test_repository_url_matches_packaging_metadata(distribution_metadata):
    project_urls = dict(
        entry.split(", ", 1) for entry in distribution_metadata.get_all("Project-URL")
    )
    assert project_urls["Homepage"] == REPOSITORY_URL
