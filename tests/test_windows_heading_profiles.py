"""Exercise M5 style setup and real heading insertion against a small COM double."""

from copy import deepcopy
from types import SimpleNamespace

import pytest

from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
from skills.WPSComposer.scripts.longform.windows_executor import WindowsLongformExecutor
from skills.WPSComposer.scripts.msoffice.windows_host import NativeWordComposer
from skills.WPSComposer.scripts.writer import WriterComposer


class _Format(SimpleNamespace):
    @property
    def Duplicate(self):
        return deepcopy(self)


class _Style:
    def __init__(self, name):
        self.NameLocal = name
        self.Font = _Format(Name="Theme font", Size=20, Color=0x61470F)
        self.ParagraphFormat = _Format(OutlineLevel=10)
        self.template = None

    def LinkToListTemplate(self, template, level):
        self.template = template


class _Styles:
    def __init__(self, localized):
        self.builtins = {-1: _Style("Normal")}
        self.builtins.update({
            -level - 1: _Style(f"标题 {level}" if localized else f"Heading {level}")
            for level in range(1, 7)
        })
        self.named = {style.NameLocal: style for style in self.builtins.values()}

    def __call__(self, key):
        return self.builtins[key] if isinstance(key, int) else self.named[key]

    def Add(self, name, style_type):
        assert style_type == 1
        self.named[name] = _Style(name)
        return self.named[name]


class _ListLevel(SimpleNamespace):
    def __init__(self, styles, template):
        self.styles, self.template = styles, template

    @property
    def LinkedStyle(self):
        return self._linked_style

    @LinkedStyle.setter
    def LinkedStyle(self, name):
        self._linked_style = name
        self.styles(name).template = self.template


class _ListTemplates:
    def __init__(self, styles):
        self.styles, self.items = styles, []

    def Add(self, outline):
        assert outline is True
        template = SimpleNamespace()
        levels = {level: _ListLevel(self.styles, template) for level in range(1, 5)}
        template.ListLevels = levels.__getitem__
        self.items.append(template)
        return template


class _ListFormat:
    def __init__(self, owner):
        self.owner = owner
        self.removed = False

    @property
    def ListString(self):
        return "1" if self.owner.Style.template and not self.removed else ""

    def RemoveNumbers(self, kind):
        assert kind == 1
        self.removed = True


class _Range:
    def __init__(self, start, end, style):
        self.Start, self.End = start, end
        self.Style = style
        self.ListFormat = _ListFormat(self)

    @property
    def Style(self):
        return self._style

    @Style.setter
    def Style(self, style):
        self._style = style
        self.Font = style.Font.Duplicate
        self.ParagraphFormat = style.ParagraphFormat.Duplicate


class _Selection(_Range):
    def __init__(self, document):
        self.Document = document
        self.paragraphs = []
        super().__init__(0, 0, document.Styles(-1))

    @property
    def Range(self):
        return self

    def ClearFormatting(self):
        self.Style = self.Style

    def TypeText(self, text):
        self.End += len(text)

    def TypeParagraph(self):
        self.End += 1
        paragraph = _Range(self.Start, self.End, self.Style)
        paragraph.Font = self.Font.Duplicate
        paragraph.ParagraphFormat = self.ParagraphFormat.Duplicate
        self.paragraphs.append(paragraph)
        self.Start = self.End

    def Paragraphs(self, index):
        assert index == 1
        return SimpleNamespace(Previous=lambda: SimpleNamespace(Range=self.paragraphs[-1]))


def _composer(composer_type=WriterComposer, localized=False):
    styles = _Styles(localized)
    document = SimpleNamespace(Styles=styles, ListTemplates=_ListTemplates(styles))
    selection = _Selection(document)
    document.Windows = SimpleNamespace(Item=lambda index: SimpleNamespace(Selection=selection))
    document.Range = lambda start, end: next(
        paragraph for paragraph in selection.paragraphs
        if (paragraph.Start, paragraph.End) == (start, end)
    )
    writer = object.__new__(composer_type)
    writer._doc = document
    writer._app = SimpleNamespace(Selection=selection)
    # Host ownership is external to the style/insertion interaction under test.
    writer._verify_document = lambda document: None
    writer._deps = SimpleNamespace(identity=id)
    return writer, selection


@pytest.mark.parametrize("composer_type", [WriterComposer, NativeWordComposer])
@pytest.mark.parametrize("localized", [False, True])
@pytest.mark.parametrize("profile,font,sizes,spacing", [
    ("compact-explainer", "宋体", [13.5, 11.5, 11.5, 11.5, 11.5, 11.5], [7.5, 4.5, 4.5, 4.5, 4.5, 4.5]),
    ("formal", "黑体", [16, 15, 15, 14, 14, 12], [5, 5, 5, 5, 5, 5]),
])
def test_m5_profile_survives_native_heading_insertion(composer_type, localized, profile, font, sizes, spacing):
    writer, selection = _composer(composer_type, localized)
    build = build_longform_generation(f"---\ntypography_profile: {profile}\n---\n# Title\n\nBody")
    ensure = next(op for op in build.plan.operations if op.op == "writer.ensure_styles")
    executor = object.__new__(WindowsLongformExecutor)
    executor._dispatch_one(writer, ensure)

    for chapter in range(2):
        for level in range(1, 7):
            writer.add_heading_level_native("Heading", level, numbering=level <= 4, scheme="decimal")
            inserted = selection.paragraphs[-1]
            assert inserted.Font.Size == sizes[level - 1]
            assert inserted.Font.NameFarEast == font
            assert inserted.Font.NameAscii == "Times New Roman"
            assert inserted.Font.Bold is True
            assert inserted.Font.Color == 0
            assert inserted.ParagraphFormat.SpaceAfter == spacing[level - 1]
            assert inserted.ParagraphFormat.Alignment == (1 if level == 1 and profile == "formal" else 0)
            assert inserted.ParagraphFormat.KeepWithNext is True
            assert inserted.ParagraphFormat.OutlineLevel == level

    assert len(writer._doc.ListTemplates.items) == 1
    template = writer._doc.ListTemplates.items[0]
    assert all(writer._doc.Styles(-level - 1).template is template for level in range(1, 5))
    assert all(writer._doc.Styles(-level - 1).Font.Size == sizes[level - 1] for level in range(1, 7))


def test_explicit_heading_style_update_survives_insertion_and_direct_overrides():
    writer, selection = _composer()
    writer.ensure_heading_styles({1: {"font_name": "宋体", "font_size": 13.5, "color": "#000000"}})
    writer.add_heading_level("Override", 1, size=18, bold=False, color="#123456")
    assert selection.paragraphs[-1].Font.Size == 18
    assert selection.paragraphs[-1].Font.Bold is False
    assert selection.paragraphs[-1].Font.Color == 0x563412
    writer.add_heading_level("Profile again", 1)
    assert selection.paragraphs[-1].Font.Size == 13.5
    assert selection.paragraphs[-1].Font.NameFarEast == "宋体"
    assert selection.paragraphs[-1].Font.Color == 0
    writer.ensure_styles({"Heading 1": {"fontSize": 12.5}})
    writer.add_heading_level_native("Updated profile", 1)
    assert selection.paragraphs[-1].Font.Size == 12.5


def test_unconfigured_heading_levels_keep_legacy_defaults():
    writer, selection = _composer()
    writer.ensure_heading_styles({1: {"font_size": 13.5}})
    for level, size in enumerate([15, 15, 14, 14, 12], start=2):
        writer.add_heading_level("Legacy", level)
        assert selection.paragraphs[-1].Font.Size == size
        assert selection.paragraphs[-1].Font.NameFarEast == "黑体"
        assert selection.paragraphs[-1].Font.Bold is True


def test_heading_initialization_does_not_leak_to_a_new_document():
    writer, selection = _composer()
    writer.ensure_heading_styles({1: {"font_size": 13.5}})
    other, selection = _composer()
    writer._doc, writer._app = other._doc, other._app
    writer.add_heading_level("Fresh document", 1)
    assert selection.paragraphs[-1].Font.Size == 16
    assert selection.paragraphs[-1].Font.NameFarEast == "黑体"
