"""Public typography selection and explicit native paper geometry."""
import pytest
from test_plan import make_semantic
from skills.WPSComposer.scripts.md_parser import parse_markdown
from skills.WPSComposer.scripts.longform.semantic import normalize_longform_document
from skills.WPSComposer.scripts.longform.policy import build_policy
from skills.WPSComposer.scripts.longform.plan import build_longform_plan
from skills.WPSComposer.scripts.longform.resources import preflight_resources

@pytest.mark.parametrize('value,expected,invalid', [('compact-explainer','compact-explainer',False), ('formal','formal',False), ('unknown','formal',True)])
def test_profile_resolves_from_public_frontmatter(value, expected, invalid):
    result = normalize_longform_document(parse_markdown(f'---\ntypography_profile: {value}\n---\n# 示例\n正文', longform=True))
    assert result.config.typography_profile == expected
    assert any(i.code == 'CONFIG_VALUE_INVALID' for i in result.issues) == invalid

def test_compact_profile_emits_resolved_styles_and_a4():
    semantic = make_semantic()
    semantic.config.typography_profile = 'compact-explainer'
    policy = build_policy(semantic.config)
    plan = build_longform_plan(semantic, preflight_resources([], "."))
    ops = {op.op: op.args for op in plan.operations}
    assert {key: ops['writer.configure_page'][key] for key in ('landscape','pageWidth','pageHeight')} == {'landscape': False, 'pageWidth':595.28,'pageHeight':841.89}
    styles = {s['name']:s for s in ops['writer.ensure_styles']['styles']}
    assert policy.body_font['cjk'] == '宋体'
    assert styles['Body Text']['fontSize'] == 10.5
    assert styles['Body Text']['lineSpacing'] == 1.6
    assert styles['Body Text']['indentFirst'] == 0
    assert styles['Body Text']['spaceBefore'] == styles['Body Text']['spaceAfter'] == 2.25
    assert styles['Title']['fontSize'] == 16
    for level,size,before,after in [(1,13.5,15,7.5),(2,11.5,12,4.5),(3,11.5,10,4.5),(4,11.5,8,4.5),(5,11.5,6,4.5),(6,11.5,4,4.5)]:
        h=styles[f'Heading {level}']
        assert (h['fontName'],h['fontSize'],h['spaceBefore'],h['spaceAfter'],h['align'],h['bold']) == ('宋体',size,before,after,0,True)

def test_windows_page_dispatch_sets_orientation_before_dimensions(tmp_path):
    from skills.WPSComposer.scripts.longform.windows_executor import WindowsLongformExecutor
    from skills.WPSComposer.scripts.generation_plan import GenerationOperation
    events=[]
    class Composer:
        def set_orientation(self, value): events.append(('orientation',value))
        def set_page_size(self, width,height): events.append(('size',width,height))
        def set_margins(self,*args): events.append(('margins',args))
    executor=WindowsLongformExecutor(staging_dir=str(tmp_path))
    executor._dispatch_one(Composer(),GenerationOperation(op='writer.configure_page',args={'landscape':False,'pageWidth':595.28,'pageHeight':841.89}))
    assert events[:2] == [('orientation',False),('size',595.28,841.89)]

def test_mac_word_emits_orientation_before_a4_dimensions(tmp_path):
    from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation
    from skills.WPSComposer.scripts.msoffice.macos_script import compile_plan
    source=compile_plan(build_longform_generation('# Example\n\nBody').plan,{},tmp_path/'owned.docx',timeout=20).source
    assert source.index('set orientation of page setup of ownedDoc to orient portrait') < source.index('set page width of page setup of ownedDoc to 595.28')

def test_mac_wps_sets_orientation_before_dimensions():
    import json
    import subprocess
    from pathlib import Path
    path = Path('macos/wps-jsapi-probe/addin/writer-longform-v2.js').resolve()
    script = """
const assert=require('assert'),fs=require('fs');global.window={};
eval(fs.readFileSync(ADDIN,'utf8'));
const events=[];
const setup=new Proxy({}, {set:(target,key,value)=>{events.push([key,value]);target[key]=value;return true;}});
window.WPSComposerLongformV2.__test.runOperation({PageSetup:setup},{op:'writer.configure_page',args:{landscape:false,pageWidth:595.28,pageHeight:841.89}},{},[],[]);
assert(events.findIndex(x=>x[0]==='Orientation') < events.findIndex(x=>x[0]==='PageWidth'));
assert.equal(setup.Orientation,0);assert.equal(setup.PageHeight,841.89);
""".replace('ADDIN', json.dumps(str(path)))
    subprocess.run(['node','-e',script],check=True,capture_output=True,text=True)

def test_mac_wps_unnumbered_heading_keeps_resolved_paragraph_style():
    import json
    import subprocess
    from pathlib import Path
    path = Path('macos/wps-jsapi-probe/addin/writer-longform-v2.js').resolve()
    script = """
const assert=require('assert'),fs=require('fs');global.window={};eval(fs.readFileSync(ADDIN,'utf8'));
const source={Font:{Name:'宋体',Size:13.5,Bold:-1},ParagraphFormat:{Alignment:0,SpaceBefore:15,SpaceAfter:7.5,KeepWithNext:true,LineSpacing:16.8,FirstLineIndent:0}};
const custom={};const document={Styles:{Item(key){if(key===-2||key==='heading 1')return source;if(custom[key])return custom[key];throw Error('missing');},Add(name){return custom[name]={Font:{},ParagraphFormat:{}};}},Content:{Start:0,End:0,Font:{},ParagraphFormat:{}}};
window.WPSComposerLongformV2.__test.runOperation(document,{op:'writer.add_heading',args:{text:'Chapter',level:1,numbering:false}},{},[],[]);
const actual=custom['WPSC Unnumbered Heading 1'];
for(const key of ['Alignment','SpaceBefore','SpaceAfter','KeepWithNext','LineSpacing','FirstLineIndent'])assert.equal(actual.ParagraphFormat[key],source.ParagraphFormat[key],key);
assert.equal(actual.ParagraphFormat.OutlineLevel,1);
""".replace('ADDIN', json.dumps(str(path)))
    subprocess.run(['node','-e',script],check=True,capture_output=True,text=True)
