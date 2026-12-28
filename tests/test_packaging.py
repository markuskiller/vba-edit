"""Local checks of package metadata and the Windows build script."""

import re
import sys
import tomllib
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
from unittest.mock import Mock, patch

import pytest
from packaging.requirements import Requirement

ROOT = Path(__file__).resolve().parents[1]


def test_readme_picture_sources_work_outside_the_repository():
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    sources = re.findall(r'<(?:source|img)\b[^>]*\bsrc(?:set)?="([^"]+)"', readme)
    assert sources
    for url in sources:
        assert url.startswith("https://"), url
        if url.startswith("https://raw.githubusercontent.com/markuskiller/vba-edit/"):
            pinned = re.search(r"/[0-9a-f]{40}/(.+)$", url)
            assert pinned, url
            # Published README images are pinned to a commit from before the docs move.
            asset = pinned[1].replace("website/handbook/_static/", "docs/_static/")
            asset = asset.replace("website/public/assets/", "docs/_static/").replace("website/public/", "docs/_static/")
            assert asset.startswith("docs/_static/") and (ROOT / asset).is_file(), url


def test_gui_and_builds_do_not_require_image_packages():
    for path in [ROOT / "pyproject.toml", *ROOT.glob("packages/*/pyproject.toml")]:
        metadata = tomllib.loads(path.read_text(encoding="utf-8"))
        project = metadata["project"]
        requirements = [*metadata["build-system"]["requires"], *project.get("dependencies", [])]
        for extra in project.get("optional-dependencies", {}).values():
            requirements.extend(extra)
        assert not {"pillow", "ttkbootstrap"} & {Requirement(r).name.lower() for r in requirements}, path


def test_setuptools_floor_supports_spdx():
    for path in [ROOT / "pyproject.toml", *ROOT.glob("packages/*/pyproject.toml")]:
        requirements = tomllib.loads(path.read_text(encoding="utf-8"))["build-system"]["requires"]
        setuptools = next(r for r in map(Requirement, requirements) if r.name == "setuptools")
        assert "77.0.2" not in setuptools.specifier, path


def test_verification_guide_ships_with_security_policy():
    manifest = (ROOT / "MANIFEST.in").read_text(encoding="utf-8")
    assert "include SECURITY_VERIFICATION.md" in manifest.splitlines()
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    assert not any(name.endswith(".md") for name in project["license-files"])
    assert "prune tests" in manifest.splitlines()
    files = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["tool"]["setuptools"]["data-files"]
    assert {"AUTHORS.md", "SECURITY.md", "SECURITY_VERIFICATION.md"} <= set(files["share/doc/vba-edit"])


def test_all_wrappers_ship_current_license():
    wrappers = list(ROOT.glob("packages/*/pyproject.toml"))
    assert {"excel-vba", "word-vba", "access-vba", "powerpoint-vba"} <= {path.parent.name for path in wrappers}
    for path in wrappers:
        project = tomllib.loads(path.read_text(encoding="utf-8"))["project"]
        assert project["license-files"] == ["LICENSE"]
        assert (path.parent / "LICENSE").read_text(encoding="utf-8") == (ROOT / "LICENSE").read_text(encoding="utf-8")


@pytest.fixture
def builder(tmp_path):
    spec = spec_from_file_location("create_binaries", ROOT / "create_binaries.py")
    module = module_from_spec(spec)
    with patch.dict(sys.modules, {"PyInstaller.__main__": Mock()}):
        spec.loader.exec_module(module)
    module.__file__ = str(tmp_path / "create_binaries.py")
    return module


def test_build_does_not_modify_license(builder, tmp_path, monkeypatch):
    license_file = tmp_path / "LICENSE"
    original = "Copyright (c) 2024, Markus Killer"
    license_file.write_text(original, encoding="utf-8")
    monkeypatch.setattr(sys, "argv", [builder.__file__, "--apps", "excel", "--debug"])
    with patch.object(builder, "build_executable", return_value=True) as build:
        builder.main()
    assert license_file.read_text(encoding="utf-8") == original
    assert "--noupx" not in build.call_args.args[-1]


def test_build_requires_package_version(builder, tmp_path):
    project = tmp_path / "pyproject.toml"
    with pytest.raises(FileNotFoundError):
        builder.get_version()
    project.write_text("[project]\n", encoding="utf-8")
    with pytest.raises(ValueError, match="version"):
        builder.get_version()
    project.write_text('[project]\nversion = "0.6.1a1"\n', encoding="utf-8")
    assert builder.get_version() == "0.6.1a1"


def test_debug_help_does_not_claim_to_disable_upx(builder, monkeypatch, capsys):
    monkeypatch.setattr(sys, "argv", [builder.__file__, "--help"])
    with pytest.raises(SystemExit) as done:
        builder.main()
    assert done.value.code == 0
    assert "no UPX compression" not in capsys.readouterr().out
