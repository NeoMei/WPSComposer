const assert = require('node:assert/strict');
const fs = require('node:fs');
global.window = {};
global.Application = {};
eval(fs.readFileSync('macos/wps-jsapi-probe/addin/writer-longform-v2.js', 'utf8'));
const api = window.WPSComposerLongformV2.__test;
function fixture() {
  const ranges = [], links = [];
  return {ranges, links, Range(start, end) {
    const range = {Start:start, End:end, Font:{}};
    ranges.push(range); return range;
  }, Hyperlinks:{Add(...args) {links.push(args);}}};
}
const doc = fixture();
api.applyInlineSpans(doc, 7, [{text:'中😀', bold:true}, {text:'注', role:'source-note'}, {text:'x', code:true, italic:false, strikethrough:true, link:'https://example.test', linkTitle:'tip'}, {text:'plain'}]);
assert.deepEqual(doc.ranges.slice().sort((a,b)=>a.Start-b.Start).map(r=>[r.Start,r.End]), [[7,10],[10,11],[11,12],[12,17]]);
doc.ranges.sort((a,b)=>a.Start-b.Start);
assert.equal(doc.ranges[0].Font.Bold,-1);
assert.deepEqual(doc.ranges[1].Font,{Size:10,Color:0x555555,Bold:0});
assert.equal(doc.ranges[2].Font.StrikeThrough,-1);
assert.equal(doc.ranges[2].Font.Italic,0);
assert.ok(doc.ranges[2].Font.NameAscii);
assert.deepEqual(doc.ranges[3].Font,{});
assert.equal(doc.links[0][0],doc.ranges[2]);
assert.equal(doc.links[0][1],'https://example.test');
assert.equal(doc.links[0][3],'tip');
const failing=fixture(); failing.Hyperlinks.Add=()=>{throw Error('link failed');};
assert.throws(()=>api.applyInlineSpans(failing,0,[{text:'x',link:'https://example.test'}]),/link failed/);
assert.throws(()=>api.applyInlineSpans(fixture(),0,[{text:'x',role:'unknown'}]));
console.log('inline native range tests passed');
function writingFixture() {
  const doc=fixture(); doc.Content={End:1}; doc.text='';
  doc._wpscRunOwnsAppendCursor=true;
  const body={Name:'Body Text'}, heading={Name:'Heading 1'};
  doc.Styles={Item(name) {return name===-67 || name==='Body Text' ? body : heading;}};
  const baseRange=doc.Range;
  doc.Range=function(start,end) {
    const range=baseRange.call(doc,start,end); range.ParagraphFormat={};
    Object.defineProperty(range,'Style',{set(style) {range.style=style; range.Font={Inherited:style.Name};}});
    range.InsertAfter=function(text) {doc.text+=text;range.End+=text.length;doc.Content.End=doc.text.length+1;};
    return range;
  };
  doc._wpscAppendCursorRange=doc.Range(0,0);
  return doc;
}
let w=writingFixture();
api.addParagraph(w,{text:'中😀plain',style:'Body Text',spans:[{text:'中😀',bold:true},{text:'plain'}]});
assert.equal(w.text,'中😀plain\r');
assert.equal(w.ranges.find(r=>r.Start===0&&r.End===3).Font.Bold,-1);
assert.deepEqual(w.ranges.find(r=>r.Start===3&&r.End===8).Font,{});
w=writingFixture();
api.addList(w,{items:['😀x'],ordered:true,itemSpans:[[{text:'😀',italic:true},{text:'x',role:'source-note'}]]});
assert.equal(w.text,'1.\t😀x\r');
assert.equal(w.ranges.find(r=>r.Start===3&&r.End===5).Font.Italic,-1);
assert.equal(w.ranges.find(r=>r.Start===5&&r.End===6&&r.Font.Size===10).Font.Size,10);
assert.equal(w.ranges.find(r=>r.Start===0&&r.End===6).style.Name,'Body Text');
for(const method of ['addCitationParagraph','addCrossReferenceParagraph','addCrossReferenceFallback']) {
  w=writingFixture();
  api[method](w,{runs:[{type:'text',text:'😀',format:{bold:true}},{type:'text',text:'plain'}],listFormatting:{indentPt:24,style:'Body Text'}}, {}, {childResults:[],issues:[]});
  // Fallback helper has no resources argument.
  assert.equal(w.text,'😀plain\r');
  const para=w.ranges.find(r=>r.Start===0&&r.End===7&&r.style);
  assert.equal(para.style.Name,'Body Text');
  assert.equal(w.ranges.find(r=>r.Start===0&&r.End===2&&r.Font.Bold===-1).Font.Bold,-1);
}
console.log('paragraph, list and mixed-text integration tests passed');
w=writingFixture();
const headingStyle={Name:'Heading 1',LinkToListTemplate(){}};
const baseStyles=w.Styles;w.Styles={Item(name){return typeof name==='number'&&name!==-67?headingStyle:baseStyles.Item(name);}};
w.ListTemplates={Add(){return {ListLevels:{Item(){return {};}}};}};
const headingRange=w.Range;w.Range=function(start,end){const range=headingRange(start,end);range.ListFormat={ListString:'1'};return range;};
w.Bookmarks={Add(name,range){w.bookmark={name,range};}};
api.addHeadingNative(w,{level:1,text:'章😀注',numbering:true,bookmarkName:'wpsc_head_'+'a'.repeat(24),spans:[{text:'章😀'},{text:'注',role:'source-note'}]});
assert.equal(w.text,'章😀注\r');
assert.equal(w.bookmark.range.style,headingStyle);
assert.equal(w.bookmark.range.ListFormat.ListLevelNumber,1);
assert.equal(w.ranges.find(r=>r.Start===3&&r.End===4).Font.Bold,0);
for(const method of ['addCitationParagraph','addCrossReferenceParagraph']) {
  w=writingFixture();
  w.Bookmarks={Exists(){return true;},Item(){return {Range:{Fields:{Count:1}}};}};
  w.Fields={Count:0,Add(target,kind,code){
    this.Count++;const start=target.Start;target.InsertAfter('章1');
    const range={Start:start,End:start+2,Text:'章1'};
    return {Result:range,Range:range,Code:{Text:code}};
  }};
  api[method](w,{runs:[{type:'text',text:'😀',format:{italic:true}},{type:'reference',prefix:'(',suffix:')',bookmarkName:'ref'},{type:'text',text:'注',format:{role:'source-note'}}]}, {}, {ownerNodeId:'owner',childResults:[],issues:[]});
  assert.equal(w.text,'😀(章1)注\r');
  assert.equal(w.Fields.Count,1);
  assert.equal(w._wpscNativeFields.length,1);
  assert.equal(w.ranges.find(r=>r.Start===6&&r.End===7&&r.Font.Size===10).Font.Size,10);
}
w=writingFixture();
api.addCrossReferenceFallback(w,{runs:[{type:'text',text:'😀',format:{bold:true}},{type:'citation',nodeId:'citation',fallbackText:'[1]'},{type:'text',text:'注',format:{role:'source-note'}}]}, {childResults:[],issues:[]});
assert.equal(w.text,'😀[1]注\r');
assert.equal(w.ranges.find(r=>r.Start===5&&r.End===6&&r.Font.Size===10).Font.Size,10);
console.log('native heading numbering/bookmarks and mixed field tests passed');

const sourceCodeDoc=fixture();
api.applyInlineSpans(sourceCodeDoc,0,[{text:'source',code:true,role:'source-note'}]);
assert.equal(sourceCodeDoc.ranges[0].Font.Name,undefined);
assert.equal(sourceCodeDoc.ranges[0].Font.NameAscii,undefined);
assert.equal(sourceCodeDoc.ranges[0].Font.Size,10);
w=writingFixture();
const plainListStyle={Name:'List Paragraph'};
const plainStyles=w.Styles;
w.Styles={Item(name){return name==='List Paragraph'?plainListStyle:plainStyles.Item(name);}};
api.addList(w,{items:['plain'],ordered:false});
assert.equal(w.ranges.find(r=>r.style).style,plainListStyle);
console.log('plain list compatibility and source-note font inheritance passed');
for (const [lines,points] of [[1.5,18],[1.6,19.200000000000003]]) {
  const style={Font:{},ParagraphFormat:{}};
  api.applyParagraphFormat(style.ParagraphFormat,{lineSpacing:lines,lineSpacingRule:'multiple'});
  assert.equal(style.ParagraphFormat.LineSpacingRule,5);
  assert.equal(style.ParagraphFormat.LineSpacing,points);
}
// A final source note must never style the insertion cursor before the paragraph
// mark exists: native hosts can carry that character formatting to the next line.
for(const method of ['addCitationParagraph','addCrossReferenceParagraph','addCrossReferenceFallback']) {
  const noteDoc=writingFixture(), nativeRange=noteDoc.Range;
  noteDoc.Range=function(start,end) {
    const r=nativeRange(start,end);
    r.Font=new Proxy({}, {set(target,key,value) {
      if(key==='Size' && value===10) {
        assert.ok(noteDoc.text.endsWith('\r'), 'paragraph mark precedes source-note overlay');
        assert.ok(end<=noteDoc.text.length-1, 'source note excludes paragraph mark');
      }
      target[key]=value; return true;
    }});
    return r;
  };
  api[method](noteDoc,{runs:[{type:'text',text:'normal'},{type:'text',text:'note',format:{role:'source-note'}}]}, {}, {childResults:[],issues:[]});
}
const mutated=fixture(), mutations=[];
const rangeMutate=mutated.Range;
mutated.Range=function(start,end) {mutations.push(['range',start,end]);return rangeMutate(start,end);};
const linkResult={Font:{}};
mutated.Hyperlinks.Add=function(range) {mutations.push(['link',range.Start]); return {Range:linkResult};};
api.applyInlineSpans(mutated,0,[{text:'link',link:'https://example.com',bold:true},{text:'bold',bold:true},{text:'note',role:'source-note'}]);
assert.deepEqual(mutations.slice(0,3),[['range',8,12],['range',4,8],['range',0,4]]);
assert.equal(linkResult.Font.Bold,-1);
// Simulate the host expanding HYPERLINK instructions into native coordinates.
for (const mixed of [false,true]) {
  const shifting=writingFixture(), original=shifting.Range, styled=[];
  shifting.Range=function(start,end) {
    const r=original(start,end);
    r.Font=new Proxy({}, {set(target,key,value) {
      if(key==='Bold'&&value===-1 || key==='Size'&&value===10) styled.push(shifting.text.slice(start,end));
      target[key]=value;return true;
    }});
    return r;
  };
  shifting.Hyperlinks.Add=function(range) {
    shifting.text=shifting.text.slice(0,range.Start)+'HYPERLINK instruction '+shifting.text.slice(range.Start);
    shifting.Content.End=shifting.text.length+1;
    return {Range:{Font:{}}};
  };
  const spans=[{text:'link',link:'https://example.com'},{text:'bold',bold:true},{text:'note',role:'source-note'}];
  if(mixed) api.addCitationParagraph(shifting,{runs:spans.map(s=>({type:'text',text:s.text,format:Object.fromEntries(Object.entries(s).filter(([k])=>k!=='text'))}))},{},{issues:[],childResults:[]});
  else api.addParagraph(shifting,{text:'linkboldnote',style:'Body Text',spans});
  assert.deepEqual(styled,['note','bold']);
}
