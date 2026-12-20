"""Header markers are meaningful only before the first line of VBA code."""

import pytest

from tests.test_class_reimport import HEADER, FakeComponent, FakeComponents
from tests.test_failure_reporting import make_handler


@pytest.mark.parametrize("marker", ["VERSION", "Begin", "VERSION = 3"])
def test_header_like_text_in_body_is_code(tmp_path, marker):
    handler = make_handler(tmp_path)
    code = f"Option Explicit\n\nPublic Enum Field\n    Name\n    {marker}\n    Size\nEnd Enum"
    path = handler.vba_dir / "Widget.cls"
    path.write_text(code)
    assert handler.component_handler.split_vba_content(code) == ("", code)
    assert not handler.component_handler.has_inline_headers(path)
    assert not handler._is_empty_vba_file(path)


def test_headerless_class_import_preserves_body_once(tmp_path):
    handler = make_handler(tmp_path)
    widget = FakeComponent("Widget", HEADER, "Sub Old()\nEnd Sub")
    components = FakeComponents(widget)
    path = handler.vba_dir / "Widget.cls"
    code = "Option Explicit\nPublic Enum Field\n    VERSION\n    Size\nEnd Enum"
    path.write_text(code)
    handler.import_component(path, components)
    assert components.removed == []
    assert widget.CodeModule.body == code


def test_one_way_export_and_import_keep_first_line_indentation(tmp_path):
    handler = make_handler(tmp_path)
    code = "    ' indented\nOption Explicit"
    widget = FakeComponent("Widget", HEADER, code)
    handler.export_component(widget, handler.vba_dir)
    file = handler.vba_dir / "Widget.cls"
    assert file.read_text() == code + "\n"
    widget.CodeModule.body = ""
    handler.import_component(file, FakeComponents(widget))
    assert widget.CodeModule.body == code
