"""Tests for CLI config loading, option precedence and legacy merge helpers."""

import argparse
import sys
from unittest.mock import Mock

import pytest

from vba_edit.cli_common import (
    CONFIG_KEY_DETECT_ENCODING,
    CONFIG_KEY_FILE,
    CONFIG_KEY_FORCE_OVERWRITE,
    CONFIG_KEY_NO_CUSTOM,
    CONFIG_KEY_NO_DEFAULT,
    CONFIG_KEY_NO_INSTALLED,
    CONFIG_KEY_REFS_FILE,
    CONFIG_KEY_SAVE_METADATA,
    CONFIG_KEY_SKIP_EMPTY,
    CONFIG_KEY_VBA_DIRECTORY,
    CONFIG_KEY_VERBOSE,
    CONFIG_KEY_WITH_REFERENCES,
    CONFIG_SECTION_GENERAL,
    CONFIG_SECTION_REFERENCES,
    _merge_config_section,
    merge_config_with_args,
)
from vba_edit.office_cli import OfficeVBACLI


@pytest.fixture
def parse_with_config(tmp_path):
    """Use the same parser and config-loading steps as the production CLI."""

    def parse(config, *arguments):
        path = tmp_path / "options.toml"
        path.write_text(config, encoding="utf-8")
        cli = OfficeVBACLI("excel")
        parser = cli.create_cli_parser()
        argv = [*arguments, "--conf", str(path)]
        pre_args, _ = parser.parse_known_args(argv)
        _, failed = cli._load_cli_config(parser, pre_args)
        assert not failed
        return parser.parse_args(argv)

    return parse


@pytest.mark.parametrize("command", ["edit", "export", "import"])
def test_explicit_strings_and_lists_win_over_config(parse_with_config, command):
    args = parse_with_config(
        "[general]\nfile = 'configured.xlsm'\ninclude = ['FromConfig']\nexclude = ['Vendor*']\n",
        command,
        "-f",
        "explicit.xlsm",
        "--include",
        "First",
        "--include",
        "Second",
    )
    assert args.file == "explicit.xlsm"
    assert args.include == ["First", "Second"]
    assert args.exclude == ["Vendor*"]


@pytest.mark.parametrize("command", ["edit", "export", "import"])
def test_cli_flags_override_false_while_unset_flags_inherit_config(parse_with_config, command):
    args = parse_with_config(
        "[general]\nverbose = false\nrubberduck_folders = true\nwith_references = true\n",
        command,
        "--verbose",
    )
    assert args.verbose is True
    assert args.rubberduck_folders is True
    assert args.with_references is True


# ---------------------------------------------------------------------------
# _merge_config_section
# ---------------------------------------------------------------------------
class TestMergeConfigSection:
    """Tests for _merge_config_section()."""

    def test_missing_section_is_noop(self):
        args_dict = {CONFIG_KEY_VERBOSE: None, CONFIG_KEY_FILE: None}
        original = args_dict.copy()
        _merge_config_section(args_dict, {}, CONFIG_SECTION_GENERAL, None)
        assert args_dict == original

    def test_non_dict_section_is_noop(self):
        args_dict = {CONFIG_KEY_VERBOSE: None}
        config = {CONFIG_SECTION_GENERAL: "not-a-dict"}
        _merge_config_section(args_dict, config, CONFIG_SECTION_GENERAL, None)
        assert args_dict[CONFIG_KEY_VERBOSE] is None

    def test_legacy_none_check_applies_config(self):
        """Without cli_explicit, only None values are overridden."""
        args_dict = {CONFIG_KEY_VERBOSE: None, CONFIG_KEY_FILE: None}
        config = {CONFIG_SECTION_GENERAL: {"verbose": True, "file": "doc.xlsm"}}
        _merge_config_section(args_dict, config, CONFIG_SECTION_GENERAL, None)
        assert args_dict[CONFIG_KEY_VERBOSE] is True
        assert args_dict[CONFIG_KEY_FILE] == "doc.xlsm"

    def test_legacy_none_check_preserves_non_none(self):
        """Without cli_explicit, non-None values are NOT overridden."""
        args_dict = {CONFIG_KEY_VERBOSE: False, CONFIG_KEY_FILE: "other.xlsm"}
        config = {CONFIG_SECTION_GENERAL: {"verbose": True, "file": "doc.xlsm"}}
        _merge_config_section(args_dict, config, CONFIG_SECTION_GENERAL, None)
        # False is non-None → not overridden
        assert args_dict[CONFIG_KEY_VERBOSE] is False
        assert args_dict[CONFIG_KEY_FILE] == "other.xlsm"

    def test_cli_explicit_protects_explicit_args(self):
        """With cli_explicit, explicitly set args are NOT overridden."""
        args_dict = {CONFIG_KEY_VERBOSE: True, CONFIG_KEY_FILE: "cli.xlsm"}
        config = {CONFIG_SECTION_GENERAL: {"verbose": False, "file": "config.xlsm"}}
        cli_explicit = {CONFIG_KEY_VERBOSE, CONFIG_KEY_FILE}
        _merge_config_section(args_dict, config, CONFIG_SECTION_GENERAL, cli_explicit)
        assert args_dict[CONFIG_KEY_VERBOSE] is True
        assert args_dict[CONFIG_KEY_FILE] == "cli.xlsm"

    def test_cli_explicit_allows_non_explicit_override(self):
        """With cli_explicit, args NOT in the set ARE overridden by config."""
        args_dict = {CONFIG_KEY_VERBOSE: False, CONFIG_KEY_FILE: None}
        config = {CONFIG_SECTION_GENERAL: {"verbose": True, "file": "config.xlsm"}}
        cli_explicit = set()  # Nothing explicitly set
        _merge_config_section(args_dict, config, CONFIG_SECTION_GENERAL, cli_explicit)
        assert args_dict[CONFIG_KEY_VERBOSE] is True
        assert args_dict[CONFIG_KEY_FILE] == "config.xlsm"

    def test_hyphen_to_underscore_mapping(self):
        """Config keys with hyphens map to underscored arg keys."""
        args_dict = {CONFIG_KEY_VBA_DIRECTORY: None}
        config = {CONFIG_SECTION_GENERAL: {"vba-directory": "/some/path"}}
        _merge_config_section(args_dict, config, CONFIG_SECTION_GENERAL, None)
        assert args_dict[CONFIG_KEY_VBA_DIRECTORY] == "/some/path"

    def test_unknown_config_key_ignored(self):
        """Config keys with no matching arg are silently skipped."""
        args_dict = {CONFIG_KEY_VERBOSE: None}
        config = {CONFIG_SECTION_GENERAL: {"nonexistent_key": "value"}}
        _merge_config_section(args_dict, config, CONFIG_SECTION_GENERAL, None)
        assert "nonexistent_key" not in args_dict

    def test_references_section(self):
        """[references] section keys are applied correctly."""
        args_dict = {
            CONFIG_KEY_REFS_FILE: None,
            CONFIG_KEY_NO_DEFAULT: None,
            CONFIG_KEY_NO_INSTALLED: None,
            CONFIG_KEY_NO_CUSTOM: None,
        }
        config = {
            CONFIG_SECTION_REFERENCES: {
                "refs_file": "my_refs.toml",
                "no_default": True,
                "no_installed": False,
                "no_custom": True,
            }
        }
        _merge_config_section(args_dict, config, CONFIG_SECTION_REFERENCES, None)
        assert args_dict[CONFIG_KEY_REFS_FILE] == "my_refs.toml"
        assert args_dict[CONFIG_KEY_NO_DEFAULT] is True
        assert args_dict[CONFIG_KEY_NO_INSTALLED] is False
        assert args_dict[CONFIG_KEY_NO_CUSTOM] is True


# ---------------------------------------------------------------------------
# merge_config_with_args — full function with cli_explicit
# ---------------------------------------------------------------------------
class TestMergeConfigWithArgs:
    """Tests for merge_config_with_args() with the cli_explicit parameter."""

    def test_legacy_call_without_cli_explicit(self):
        """Calling without cli_explicit preserves backward-compatible behavior."""
        args = argparse.Namespace(verbose=None, file=None, vba_directory=None, conf="test.toml")
        config = {CONFIG_SECTION_GENERAL: {"verbose": True, "file": "doc.xlsm"}}
        result = merge_config_with_args(args, config)
        assert result.verbose is True
        assert result.file == "doc.xlsm"

    def test_legacy_preserves_non_none(self):
        args = argparse.Namespace(verbose=False, file="cli.xlsm", conf="test.toml")
        config = {CONFIG_SECTION_GENERAL: {"verbose": True, "file": "config.xlsm"}}
        result = merge_config_with_args(args, config)
        assert result.verbose is False
        assert result.file == "cli.xlsm"

    def test_cli_explicit_empty_set_applies_all_config(self):
        """cli_explicit=set() means nothing was explicitly set — all config applied."""
        args = argparse.Namespace(verbose=False, file=None, conf="test.toml")
        config = {CONFIG_SECTION_GENERAL: {"verbose": True, "file": "config.xlsm"}}
        result = merge_config_with_args(args, config, cli_explicit=set())
        assert result.verbose is True
        assert result.file == "config.xlsm"

    def test_cli_explicit_protects_verbose(self):
        """Explicitly set --verbose should NOT be overridden by config."""
        args = argparse.Namespace(verbose=True, file=None, conf="test.toml")
        config = {CONFIG_SECTION_GENERAL: {"verbose": False}}
        result = merge_config_with_args(args, config, cli_explicit={"verbose"})
        assert result.verbose is True

    def test_merges_both_general_and_references_sections(self):
        """Both [general] and [references] sections should be merged."""
        args = argparse.Namespace(
            verbose=None,
            file=None,
            refs_file=None,
            no_default=None,
            conf="test.toml",
        )
        config = {
            CONFIG_SECTION_GENERAL: {"verbose": True, "file": "doc.xlsm"},
            CONFIG_SECTION_REFERENCES: {"refs_file": "refs.toml", "no_default": True},
        }
        result = merge_config_with_args(args, config)
        assert result.verbose is True
        assert result.file == "doc.xlsm"
        assert result.refs_file == "refs.toml"
        assert result.no_default is True

    def test_stores_config_and_path(self):
        """_config and _config_file_path are stored on the result namespace."""
        args = argparse.Namespace(verbose=None, conf="test.toml")
        config = {CONFIG_SECTION_GENERAL: {"verbose": True}}
        result = merge_config_with_args(args, config)
        assert result._config is config
        assert hasattr(result, "_config_file_path")

    def test_cli_explicit_with_references_section(self):
        """cli_explicit also protects reference args."""
        args = argparse.Namespace(
            refs_file="cli_refs.toml",
            no_default=True,
            no_installed=False,
            conf="test.toml",
        )
        config = {
            CONFIG_SECTION_REFERENCES: {
                "refs_file": "config_refs.toml",
                "no_default": False,
                "no_installed": True,
            }
        }
        cli_explicit = {CONFIG_KEY_REFS_FILE, CONFIG_KEY_NO_DEFAULT}
        result = merge_config_with_args(args, config, cli_explicit=cli_explicit)
        # Explicit CLI args protected
        assert result.refs_file == "cli_refs.toml"
        assert result.no_default is True
        # Non-explicit arg overridden by config
        assert result.no_installed is True


# ---------------------------------------------------------------------------
# New [general] config keys
# ---------------------------------------------------------------------------
class TestNewGeneralConfigKeys:
    """Tests for new config keys in the [general] section."""

    @pytest.mark.parametrize(
        "config_key, config_value, expected",
        [
            (CONFIG_KEY_WITH_REFERENCES, True, True),
            (CONFIG_KEY_SKIP_EMPTY, True, True),
            (CONFIG_KEY_FORCE_OVERWRITE, True, True),
            (CONFIG_KEY_SAVE_METADATA, True, True),
            (CONFIG_KEY_DETECT_ENCODING, True, True),
            (CONFIG_KEY_WITH_REFERENCES, False, False),
        ],
    )
    def test_general_key_applied_via_merge(self, config_key, config_value, expected):
        """Each new [general] key should be applied when not explicitly set on CLI."""
        args = argparse.Namespace(**{config_key: None, "conf": "test.toml"})
        config = {CONFIG_SECTION_GENERAL: {config_key: config_value}}
        result = merge_config_with_args(args, config)
        assert getattr(result, config_key) == expected

    @pytest.mark.parametrize(
        "config_key",
        [
            CONFIG_KEY_WITH_REFERENCES,
            CONFIG_KEY_SKIP_EMPTY,
            CONFIG_KEY_FORCE_OVERWRITE,
            CONFIG_KEY_SAVE_METADATA,
            CONFIG_KEY_DETECT_ENCODING,
        ],
    )
    def test_general_key_not_overridden_when_explicit(self, config_key):
        """CLI-explicit args should not be overridden by config."""
        args = argparse.Namespace(**{config_key: False, "conf": "test.toml"})
        config = {CONFIG_SECTION_GENERAL: {config_key: True}}
        result = merge_config_with_args(args, config, cli_explicit={config_key})
        assert getattr(result, config_key) is False


# ---------------------------------------------------------------------------
# [references] config section
# ---------------------------------------------------------------------------
class TestReferencesConfigSection:
    """Tests for the [references] config section."""

    def test_all_references_keys_applied(self):
        """All four [references] keys should be applied."""
        args = argparse.Namespace(
            refs_file=None,
            no_default=None,
            no_installed=None,
            no_custom=None,
            conf="test.toml",
        )
        config = {
            CONFIG_SECTION_REFERENCES: {
                "refs_file": "project_refs.toml",
                "no_default": True,
                "no_installed": True,
                "no_custom": False,
            }
        }
        result = merge_config_with_args(args, config)
        assert result.refs_file == "project_refs.toml"
        assert result.no_default is True
        assert result.no_installed is True
        assert result.no_custom is False

    def test_references_section_with_hyphen_keys(self):
        """Hyphenated TOML keys should map to underscored dest names."""
        args = argparse.Namespace(
            refs_file=None,
            no_default=None,
            no_installed=None,
            no_custom=None,
            conf="test.toml",
        )
        config = {
            CONFIG_SECTION_REFERENCES: {
                "refs-file": "hyphen_refs.toml",
                "no-default": True,
                "no-installed": True,
                "no-custom": True,
            }
        }
        result = merge_config_with_args(args, config)
        assert result.refs_file == "hyphen_refs.toml"
        assert result.no_default is True
        assert result.no_installed is True
        assert result.no_custom is True

    def test_empty_references_section_is_noop(self):
        args = argparse.Namespace(refs_file=None, no_default=None, conf="test.toml")
        config = {CONFIG_SECTION_REFERENCES: {}}
        result = merge_config_with_args(args, config)
        assert result.refs_file is None
        assert result.no_default is None

    def test_general_and_references_combined(self):
        """Both sections should be merged in a single call."""
        args = argparse.Namespace(
            verbose=None,
            with_references=None,
            refs_file=None,
            no_default=None,
            conf="test.toml",
        )
        config = {
            CONFIG_SECTION_GENERAL: {
                "verbose": True,
                "with_references": True,
            },
            CONFIG_SECTION_REFERENCES: {
                "refs_file": "combined.toml",
                "no_default": True,
            },
        }
        result = merge_config_with_args(args, config)
        assert result.verbose is True
        assert result.with_references is True
        assert result.refs_file == "combined.toml"
        assert result.no_default is True


@pytest.mark.parametrize("key", ["skip_empty", "save_metadata", "force_overwrite", "detect_encoding"])
@pytest.mark.parametrize("explicit", [True, False])
def test_export_flag_precedence(parse_with_config, key, explicit):
    cli = ["--" + key.replace("_", "-")] if explicit else []
    value = "false" if explicit else "true"
    args = parse_with_config(f"[general]\n{key} = {value}\n", "export", *cli)
    assert getattr(args, key) is True


def test_references_config_applies_to_nested_command(parse_with_config):
    args = parse_with_config(
        "[general]\nverbose = true\n[references]\nno_default = false\nno_installed = true\n"
        "refs_file = 'project.toml'\n",
        "references",
        "export",
        "--no-default",
    )
    assert args.verbose is True
    assert args.no_default is True
    assert args.no_installed is True
    assert args.no_custom is False
    assert args.refs_file == "project.toml"


def test_unrelated_reference_flags_do_not_create_export_options(parse_with_config):
    args = parse_with_config(
        "[general]\nwith_references = true\n[references]\nno_default = true\nrefs_file = 'project.toml'\n",
        "export",
    )
    assert args.with_references is True
    assert not hasattr(args, "refs_file")
    assert not hasattr(args, "no_default")


def test_reference_options_cannot_redirect_a_source_import(parse_with_config):
    config = "[general]\nfile = 'Budget.xlsm'\n[references]\nfile = 'Other.xlsm'\n"
    assert parse_with_config(config, "import").file == "Budget.xlsm"
    assert parse_with_config(config, "references", "list").file == "Other.xlsm"


def test_main_passes_references_config_to_dispatcher(tmp_path, monkeypatch):
    document = tmp_path / "Book.xlsm"
    document.touch()
    config = tmp_path / "settings.toml"
    config.write_text(
        f"[general]\nfile = '{document}'\n[references]\nno_default = true\nrefs_file = 'project.toml'\n",
        encoding="utf-8",
    )
    monkeypatch.setattr(sys, "argv", ["excel-vba", "references", "export", "--conf", str(config)])
    monkeypatch.setattr("vba_edit.office_cli.setup_logging", Mock())
    cli = OfficeVBACLI("excel")
    dispatch = Mock()
    monkeypatch.setattr(cli, "_handle_references_command", dispatch)
    cli.main()

    dispatch.assert_called_once()
    args = dispatch.call_args.args[0]
    assert args.file == str(document)
    assert args.no_default is True
    assert args.refs_file == "project.toml"
