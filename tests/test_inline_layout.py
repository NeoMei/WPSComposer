from dataclasses import replace
import pytest
from skills.WPSComposer.scripts.md_parser import _parse_inline, parse_markdown
from skills.WPSComposer.scripts.document_model import Section, Span
from skills.WPSComposer.scripts.generation_plan import _validate_operation_args, OperationPlanError


def test_small_role_nested_formatting_and_code_literals():
    spans = _parse_inline('A<small>来源 **bold** [link](https://example.com)</small>B ` <small>x</small>` ~~cut~~')
    assert ''.join(s.text for s in spans) == 'A来源 bold linkB  <small>x</small> cut'
    assert next(s for s in spans if s.text == 'bold').bold
    assert next(s for s in spans if s.text == 'bold').role == 'source-note'
    assert next(s for s in spans if s.text == 'link').link == 'https://example.com'
    assert next(s for s in spans if s.text == 'B ').role is None
    assert spans[-1].strikethrough


def test_heading_model_preserves_plain_text_and_spans():
    section = parse_markdown('## 01 **标题**<small>来源</small>', longform=True).sections[0]
    assert section.heading == '01 标题来源'
    assert section.heading_spans[1].bold
    assert Section(2, 'old', []).heading_spans == []


@pytest.mark.parametrize('op,args', [
    ('writer.add_paragraph', {'text':'hello','spans':[{'text':'hello','role':'source-note'}]}),
    ('writer.add_heading', {'text':'hello','level':2,'spans':[{'text':'hello','bold':True}]}),
    ('writer.add_list', {'items':['hello'],'ordered':False,'itemSpans':[[{'text':'hello','italic':True}]]}),
])
def test_closed_rich_schema_accepts_matching_visible_text(op,args):
    _validate_operation_args(op,args,'legacy')


@pytest.mark.parametrize('op,args', [
    ('writer.add_paragraph', {'text':'hello','spans':[{'text':'wrong'}]}),
    ('writer.add_heading', {'text':'hello','level':2,'spans':[{'text':'wrong'}]}),
    ('writer.add_list', {'items':['hello'],'ordered':False,'itemSpans':[]}),
    ('writer.add_list', {'items':['hello'],'ordered':False,'itemSpans':[[{'text':'wrong'}]]}),
    ('writer.add_paragraph', {'text':'hello','spans':[{'text':'hello','role':'anything'}]}),
])
def test_closed_rich_schema_rejects_mismatch_or_unknown_role(op,args):
    with pytest.raises(OperationPlanError):
        _validate_operation_args(op,args,'legacy')


def test_native_numbering_slices_heading_spans_and_plan_preserves_formats():
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    result = build_longform_generation('---\nheading_numbering: decimal\n---\n# **Title**\n\n## **01 标题**<small>来源</small>\n\n**Body** normal <small>note</small>\n\n- *item*\n', base_dir='.')
    ops = result.plan.operations
    heading = next(o for o in ops if o.op == 'writer.add_heading')
    assert heading.args['text'] == '标题来源'
    assert heading.args['spans'][0]['text'] == '标题'
    assert heading.args['spans'][0]['bold'] is True
    assert heading.args['spans'][1]['role'] == 'source-note'
    paragraph = next(o for o in ops if o.op == 'writer.add_paragraph' and o.args.get('text','').startswith('Body'))
    assert paragraph.args['spans'][0]['bold'] is True
    assert next(o for o in ops if o.op == 'writer.add_list').args['itemSpans'][0][0]['italic'] is True


class _Font:
    Bold = False
    Italic = False
    StrikeThrough = False
    Size = 13.5
    Name = '宋体'
    Color = 0


class _Range:
    def __init__(self, start, end):
        self.Start, self.End, self.Font = start, end, _Font()


class _Links:
    def __init__(self): self.calls = []
    def Add(self, **kwargs): self.calls.append(kwargs)


class _Doc:
    def __init__(self): self.ranges, self.Hyperlinks = [], _Links()
    def Range(self,start,end):
        r = _Range(start,end)
        self.ranges.append(r)
        return r


def test_com_range_formats_inherit_and_use_utf16_without_leaking():
    from skills.WPSComposer.scripts.writer import WriterComposer
    writer = object.__new__(WriterComposer)
    writer._doc = _Doc()
    writer.apply_inline_spans(7, [{'text':'😀','bold':True}, {'text':'note','role':'source-note'}, {'text':'end'}, {'text':'link','link':'https://example.com'}])
    a,b,link = sorted(writer._doc.ranges, key=lambda r:r.Start)
    assert (a.Start,a.End,a.Font.Bold) == (7,9,True)
    assert (b.Start,b.End,b.Font.Size,b.Font.Color,b.Font.Bold,b.Font.Name) == (9,13,10,0x555555,False,'宋体')
    assert (link.Start,link.End) == (16,20)
    assert writer._doc.Hyperlinks.calls[0]['Anchor'] is link


def test_com_hyperlink_failure_is_not_swallowed():
    from skills.WPSComposer.scripts.writer import WriterComposer
    writer = object.__new__(WriterComposer)
    writer._doc = _Doc()
    def fail(**kw): raise RuntimeError('link failed')
    writer._doc.Hyperlinks.Add = fail
    with pytest.raises(Exception,match='link'):
        writer.apply_inline_spans(0,[{'text':'link','link':'https://example.com'}])


def test_word_script_formats_after_paragraph_style_and_uses_utf16(tmp_path):
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    from skills.WPSComposer.scripts.msoffice.macos_script import compile_plan
    build = build_longform_generation('# Title\n\n## **Head**<small>source</small>\n\n😀**bold** plain [link](https://example.com)\n\n- <small>note</small> end')
    script = compile_plan(build.plan, {}, tmp_path/'owned.docx', timeout=20).source
    assert 'set inlineStart to start of content of r' in script
    assert 'start (inlineStart + 2) end (inlineStart + 6)' in script
    assert 'set font size of font object of inlineRange to 10' in script
    assert 'make new hyperlink' in script
    assert script.index('set style of r to style heading1') < script.index('set inlineStart to start of content of r')


def test_mixed_citation_keeps_literal_format_and_closed_run_schema(tmp_path):
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    from skills.WPSComposer.scripts.msoffice.macos_script import compile_plan
    from skills.WPSComposer.scripts.generation_plan import _reference_run
    build = build_longform_generation('# Title\n\n**See** <small>source {{cite:smith}}</small> normal.\n\n:::bibliography\n[smith] Smith. Title.\n:::\n')
    op = next(o for o in build.plan.operations if o.op == 'writer.add_cross_reference')
    runs = op.to_dict()['args']['runs']
    assert runs[0]['format'] == {'bold':True}
    assert next(r for r in runs if r['type']=='citation')['fallbackText'] == '[1]'
    assert next(r for r in runs if r.get('text')=='source ')['format']['role'] == 'source-note'
    script = compile_plan(build.plan, {}, tmp_path/'owned.docx', timeout=20).source
    assert 'set inlineSaved0 to r' in script
    assert script.index('set r to inlineSaved0') > script.index('set style of r to style body text', script.index('set inlineSaved0 to r'))
    _reference_run({'type':'text','text':'a','format':{'bold':True,'role':'source-note'}},'run')
    with pytest.raises(OperationPlanError):
        _reference_run({'type':'text','text':'a','format':{'size':5}},'run')


@pytest.mark.parametrize('profile,spacing',[('formal',1.5),('compact-explainer',1.6)])
def test_body_style_uses_multiple_line_measurement(profile,spacing,tmp_path):
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    from skills.WPSComposer.scripts.msoffice.macos_script import compile_plan
    build = build_longform_generation(f'---\ntypography_profile: {profile}\n---\n# Title\n\nBody')
    body = next(s for o in build.plan.operations if o.op=='writer.ensure_styles' for s in o.args['styles'] if s['name']=='Body Text')
    assert body['lineSpacingRule'] == 'multiple'
    assert body['lineSpacing'] == spacing
    script=compile_plan(build.plan,{},tmp_path/'owned.docx',timeout=10).source
    assert 'set line spacing of paragraph format of ownStyle to '+str(spacing*12) in script


def test_small_nested_inside_emphasis_remains_bounded():
    spans = _parse_inline('**main <small>source</small> tail**')
    assert ''.join(s.text for s in spans) == 'main source tail'
    assert next(s for s in spans if s.text == 'source').role == 'source-note'
    assert all(s.bold for s in spans)


def test_compact_plain_lists_opt_into_profile_while_formal_ops_stay_plain():
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    compact = build_longform_generation('---\ntypography_profile: compact-explainer\n---\n# Title\n\n- plain')
    formal = build_longform_generation('# Title\n\n- plain')
    assert next(o for o in compact.plan.operations if o.op=='writer.add_list').args['itemSpans'][0][0]['text']=='plain'
    assert 'itemSpans' not in next(o for o in formal.plan.operations if o.op=='writer.add_list').args


def test_com_mixed_citation_formats_after_insert_and_inherits_profile():
    from types import SimpleNamespace
    from skills.WPSComposer.scripts.writer import WriterComposer
    from skills.WPSComposer.scripts.inline_format import utf16_length
    class Selection:
        def __init__(self):
            self.pos=0
            self.ParagraphFormat=SimpleNamespace(TabStops=SimpleNamespace(Add=lambda value: None))
        @property
        def Range(self): return _Range(self.pos,self.pos)
        def TypeText(self,text): self.pos += utf16_length(text)
        def TypeParagraph(self): self.pos += 1
    doc=_Doc()
    geometry=SimpleNamespace(LineSpacingRule=5,LineSpacing=19.2,SpaceBefore=2.25,SpaceAfter=2.25)
    doc.Styles=lambda name: SimpleNamespace(ParagraphFormat=geometry)
    writer=object.__new__(WriterComposer)
    writer._doc=doc
    selection=Selection()
    writer._app=SimpleNamespace(Selection=selection)
    writer._reset_selection_to_normal=lambda:None
    writer.add_citation_paragraph(runs=[{'type':'text','text':'😀','format':{'bold':True}},{'type':'citation','fallbackText':'[1]'}, {'type':'text','text':'note','format':{'role':'source-note'}}, {'type':'text','text':'normal'}], listFormatting={'kind':'bullet','indentPt':24.0,'style':'Body Text'})
    assert selection.pos == 16
    assert [(r.Start,r.End) for r in doc.ranges] == [(5,9),(0,2)]
    assert selection.ParagraphFormat.LineSpacing == 19.2
    assert selection.ParagraphFormat.SpaceAfter == 2.25
    assert doc.ranges[0].Font.Size == 10


def test_heading_prefix_slicing_does_not_count_trimmed_suffix_as_prefix():
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    build=build_longform_generation('---\nheading_numbering: decimal\n---\n# Title\n\n## **01 😀标题 **<small>来源 </small>')
    heading=next(o for o in build.plan.operations if o.op=='writer.add_heading')
    assert heading.args['text']=='😀标题 来源'
    assert ''.join(s['text'] for s in heading.args['spans']) == heading.args['text']
    assert heading.args['spans'][0]['text']=='😀标题 '


def test_repeated_heading_prefix_text_keeps_visible_span():
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    build=build_longform_generation('---\nheading_numbering: decimal\n---\n# Title\n\n## **01** <small>01</small>')
    heading=next(o for o in build.plan.operations if o.op=='writer.add_heading')
    assert heading.args['text']=='01'
    assert [s['text'] for s in heading.args['spans']]==['01']
    assert heading.args['spans'][0]['role']=='source-note'


def test_windows_rich_paragraph_preserves_explicit_base_format_before_spans():
    from types import SimpleNamespace
    from skills.WPSComposer.scripts.writer import WriterComposer
    writer=object.__new__(WriterComposer)
    writer._doc=_Doc()
    writer._native_position=lambda:0
    writer.add_styled_paragraph=lambda text,style:None
    paragraph=_Range(0,5)
    paragraph.ParagraphFormat=SimpleNamespace()
    writer._doc.Range=lambda start,end:paragraph
    writer._set_line_spacing=lambda pf,spacing,rule: setattr(pf,'LineSpacing',(spacing,rule))
    writer._set_font_family=lambda font,cjk,ascii: (setattr(font,'Name',cjk),setattr(font,'NameAscii',ascii))
    overlays=[]
    writer.apply_inline_spans=lambda start,spans:overlays.append((paragraph.Font.Size,paragraph.ParagraphFormat.Alignment))
    writer.add_inline_paragraph('hello',[{'text':'hello','italic':True}], 'Body Text', size=18,bold=True,italic=False,color='#123456',align=2,indent_first=9,line_spacing=1.8,line_spacing_rule='multiple',space_before=4,space_after=7,font_name='宋体',font_name_ascii='Arial')
    assert (paragraph.Font.Size,paragraph.Font.Bold,paragraph.Font.Italic,paragraph.Font.Color)==(18,True,False,0x563412)
    assert (paragraph.Font.Name,paragraph.Font.NameAscii)==('宋体','Arial')
    assert (paragraph.ParagraphFormat.Alignment,paragraph.ParagraphFormat.FirstLineIndent,paragraph.ParagraphFormat.SpaceBefore,paragraph.ParagraphFormat.SpaceAfter,paragraph.ParagraphFormat.LineSpacing)==(2,9,4,7,(1.8,'multiple'))
    assert overlays==[(18,2)]


def test_com_hyperlink_mutation_applies_later_spans_first_and_styles_result():
    from skills.WPSComposer.scripts.writer import WriterComposer
    writer=object.__new__(WriterComposer)
    doc=_Doc()
    writer._doc=doc
    events=[]
    result=_Range(20,24)
    def add(**kw):
        events.append(('link',kw['Anchor'].Start))
        return type('Link',(),{'Range':result})()
    doc.Hyperlinks.Add=add
    native_range=doc.Range
    def range_at(start,end):
        events.append(('range',start,end))
        return native_range(start,end)
    doc.Range=range_at
    writer.apply_inline_spans(0,[{'text':'link','link':'https://example.com','bold':True},{'text':'bold','bold':True},{'text':'note','role':'source-note'}])
    assert events[:3]==[('range',8,12),('range',4,8),('range',0,4)]
    assert result.Font.Bold is True


def test_windows_executor_forwards_closed_paragraph_format_with_spans(tmp_path):
    from types import SimpleNamespace
    from skills.WPSComposer.scripts.longform.windows_executor import WindowsLongformExecutor
    from skills.WPSComposer.scripts.generation_plan import GenerationOperation
    calls=[]
    composer=SimpleNamespace(add_inline_paragraph=lambda *args,**kw:calls.append((args,kw)))
    executor=WindowsLongformExecutor(staging_dir=str(tmp_path))
    executor._dispatch_one(composer,GenerationOperation('writer.add_paragraph',{'text':'x','spans':[{'text':'x','bold':True}],'size':18,'fontName':'宋体','bold':False,'italic':True,'color':'#123456','align':2,'indentFirst':9,'lineSpacing':1.8,'lineSpacingRule':'multiple','spaceBefore':4,'spaceAfter':7}))
    assert calls[0][1]=={'size':18,'font_name':'宋体','bold':False,'italic':True,'color':'#123456','align':2,'indent_first':9,'line_spacing':1.8,'line_spacing_rule':'multiple','space_before':4,'space_after':7}


def test_word_hyperlinks_format_right_to_left_and_reacquire_visible_result():
    from skills.WPSComposer.scripts.msoffice.macos_script import _inline_spans
    script='\n'.join(_inline_spans([{'text':'link','link':'https://example.com','bold':True},{'text':'bold','bold':True},{'text':'note','role':'source-note'}]))
    assert script.index('start (inlineStart + 8)') < script.index('start (inlineStart + 4)') < script.index('start (inlineStart + 0)')
    assert script.index('set inlineRange to text object of inlineLink') < script.rindex('set bold of font object of inlineRange to true')
