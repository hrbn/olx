"""Tests for utils.paths — attachment + output_dir validation."""

import os
from pathlib import Path

import pytest

from outlook_classic_cli.errors import OutlookError
from outlook_classic_cli.utils.paths import (
    validate_attachment_path,
    validate_output_dir,
)


def test_attachment_rejects_empty():
    with pytest.raises(OutlookError):
        validate_attachment_path("")


def test_attachment_rejects_missing(tmp_path):
    missing = tmp_path / "nope.txt"
    with pytest.raises(OutlookError, match="not found"):
        validate_attachment_path(str(missing))


def test_attachment_accepts_absolute_path(tmp_path):
    f = tmp_path / "ok.txt"
    f.write_text("hi")
    out = validate_attachment_path(str(f))
    assert os.path.normcase(out) == os.path.normcase(str(f.resolve()))


def test_attachment_accepts_relative_path(tmp_path, monkeypatch):
    f = tmp_path / "ok.txt"
    f.write_text("hi")
    monkeypatch.chdir(tmp_path)
    out = validate_attachment_path("ok.txt")
    assert os.path.normcase(out) == os.path.normcase(str(f.resolve()))


def test_output_dir_creates(tmp_path):
    target = tmp_path / "fresh" / "dir"
    out = validate_output_dir(str(target))
    assert Path(out).is_dir()


def test_output_dir_accepts_relative_path(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    out = validate_output_dir("fresh/dir")
    assert Path(out).is_dir()
    assert os.path.normcase(out) == os.path.normcase(str((tmp_path / "fresh" / "dir").resolve()))


def test_output_dir_rejects_empty():
    with pytest.raises(OutlookError):
        validate_output_dir("")
