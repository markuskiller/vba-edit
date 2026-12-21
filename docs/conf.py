"""Sphinx settings shared by Read the Docs and the local preview."""

import os

project = "vba-edit"
author = "vba-edit contributors"
extensions = ["myst_parser"]
source_suffix = {".md": "markdown"}
root_doc = "index"
html_theme = "shibuya"
html_title = "vba-edit Documentation"
html_theme_options = {
    "accent_color": "green",
    "color_mode": "dark",
    "nav_links": [
        {"title": "Quickstart", "url": "quickstart"},
        {"title": "GitHub", "url": "https://github.com/markuskiller/vba-edit", "external": True},
    ],
    "show_ai_links": False,
    "globaltoc_expand_depth": 1,
    "toctree_titles_only": True,
}
templates_path = ["_templates"]
html_static_path = []
html_css_files = ["handbook.css", "pages.css"]
html_js_files = ["handbook.js"]
html_show_sourcelink = False
html_copy_source = False
html_use_index = False
html_permalinks_icon = "#"
smartquotes = False


def configure_assets(app, config):
    assets = app.srcdir / "_static"
    config.html_static_path.append(str(assets))
    if (assets / "casts.js").is_file():
        config.html_js_files.insert(0, "casts.js")
    if app.tags.has("local_preview"):
        config.html_static_path.append("_preview")
        config.html_js_files.append("picker.js")
        config.html_css_files.append("picker.css")
    else:
        config.html_baseurl = os.environ.get("READTHEDOCS_CANONICAL_URL", "")
        config.html_context["handbook_version"] = os.environ.get("READTHEDOCS_VERSION", "latest")
    if config.language == "de":
        config.html_title = "vba-edit Dokumentation"
        config.html_theme_options["nav_links"][0]["title"] = "Schnelleinstieg"


def setup(app):
    app.connect("config-inited", configure_assets, priority=100)
