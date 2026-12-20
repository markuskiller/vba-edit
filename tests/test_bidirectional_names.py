"""Localized VBA names, unsupported identifiers and Windows device names."""

from pathlib import Path
from unittest.mock import Mock

import pytest

from tests.test_bidirectional import Component, change_file, session, settle, source
from vba_edit.bidirectional import Snapshot
from vba_edit.exceptions import VBAError


@pytest.mark.parametrize("name, kind", [("Änderungen", 1), ("Été2", 1), ("Лист1", 100), ("ЭтаКнига", 100)])
def test_localized_modules_can_be_exported_and_edited(session, name, kind):
    h = session.adapter.handler
    h.encoding = h.office_encoding = "utf-8"
    component = Component(name, kind)

    def export(path):
        Path(path).write_text(f'Attribute VB_Name = "{name}"\n{component.CodeModule.body}\n', encoding="utf-8")

    component.Export = export
    h.get_vba_project().VBComponents.append(component)
    session.startup()
    path = h.vba_dir / (name + (".cls" if kind == 100 else ".bas"))
    assert name in path.read_text(encoding="utf-8")
    path.write_text(f'Attribute VB_Name = "{name}"\nUpdated\n', encoding="utf-8")
    settle(session)
    assert component.CodeModule.body == "Updated"
    assert session.baseline(name).body == "Updated"
    assert not session.state["paused"]


def test_new_localized_module_on_disk(session):
    session.startup()
    change_file(session, "New source", "München")
    settle(session)
    assert session.adapter.handler.get_vba_project().VBComponents("München").CodeModule.body == "New source"
    assert not session.state["paused"]


@pytest.mark.parametrize("name", ["../outside", "C:component", "nul", "CON", "Com2", "LPT9", "123"])
def test_unsafe_names_are_excluded_without_blocking_other_modules(session, name, caplog):
    components = session.adapter.handler.get_vba_project().VBComponents
    bad = Component(name)
    bad.Export = Mock()
    components.append(bad)
    assert set(session.adapter.inventory()) == {"Module1"}
    assert name in session.adapter.excluded
    session.startup()
    components("Module1").CodeModule.body = "Updated"
    settle(session)
    assert "Updated" in source(session).read_text()
    assert not session.read_failed
    assert sum(f"Excluded {name}" in record.message for record in caplog.records) == 1
    bad.Export.assert_not_called()


@pytest.mark.parametrize("name", ["CON", "PRN", "aux", "COM1", "LPT8", "A/B", "1Module"])
def test_new_unsafe_name_does_not_add_component(session, name):
    components = session.adapter.handler.get_vba_project().VBComponents
    with pytest.raises(VBAError):
        session.adapter.apply(Snapshot(name, 1, name + ".bas", "body"), None)
    assert len(components) == 1
