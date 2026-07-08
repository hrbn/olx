"""Sphinx configuration for the outlook-cli documentation."""

from __future__ import annotations

import sys
from pathlib import Path

from docutils import nodes

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "src"))

from outlook_cli import __version__  # noqa: E402

project = "outlook-cli"
copyright = "2026, hrbn"
author = "hrbn"
release = __version__
version = __version__

extensions = [
    "sphinxarg.ext",
    "sphinx_markdown_builder",
]

templates_path = ["_templates"]
exclude_patterns = ["_build", "Thumbs.db", ".DS_Store"]

html_theme = "furo"
html_static_path = ["_static"]


def _option_lists_to_definition_lists(app, doctree, docname):
    """sphinx-argparse renders each command's flags as a docutils
    ``option_list``. sphinx-markdown-builder has no visitor for that node
    type and silently drops its contents, so the markdown build would
    otherwise lose every "Named/Positional Arguments" description.
    Rewrite it as a ``definition_list``, which the builder already
    renders as ``term`` / ``: definition``.
    """
    if app.builder.name != "markdown":
        return
    for option_list in list(doctree.findall(nodes.option_list)):
        definition_list = nodes.definition_list()
        for item in option_list.findall(nodes.option_list_item):
            group = item.next_node(nodes.option_group)
            description = item.next_node(nodes.description)
            term = nodes.term("", "", nodes.literal(text=group.astext() if group else ""))
            definition = nodes.definition("", *(description.children if description else []))
            definition_list += nodes.definition_list_item("", term, definition)
        option_list.replace_self(definition_list)


def setup(app):
    app.connect("doctree-resolved", _option_lists_to_definition_lists)
