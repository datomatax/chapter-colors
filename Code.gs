/** Chapter Colors 2.0 — Google Docs Editor add-on. */
const CC_STYLES = ['TITLE','SUBTITLE','HEADING_1','HEADING_2','HEADING_3','HEADING_4','HEADING_5','HEADING_6'];
const CC_BORDERS = ['borderTop','borderBottom','borderLeft','borderRight','borderBetween'];
// Edit this built-in palette to distribute the same colors to your team.
const CC_PALETTE = ['#B35A25','#285DA8','#63805B','#B18D42','#75638E','#397F80','#A35650','#364E91','#697C43','#BA795A','#516775','#333333'];
const CC_PREF_KEY = 'chapterColors.preferences.v2';

function onOpen(e) {
  DocumentApp.getUi().createMenu('Chapter Colors')
    .addItem('Chapter Colors…', 'openChapterColors')
    .addToUi();
}
function onInstall(e) { onOpen(e); }

function openChapterColors() {
  const ui = DocumentApp.getUi();
  try {
    const context = ccCapture_();
    const template = HtmlService.createTemplateFromFile('ChapterColors');
    // Safe embedding: document text must never be interpreted as HTML or JS.
    template.initialJson = JSON.stringify(context).replace(/[<>&\u2028\u2029]/g,
      c => '\\u' + c.charCodeAt(0).toString(16).padStart(4,'0'));
    ui.showModalDialog(template.evaluate().setWidth(540).setHeight(690), 'Chapter Colors');
  } catch (e) {
    ui.alert('Chapter Colors', e.message || String(e), ui.ButtonSet.OK);
  }
}

function ccActive_() {
  const doc = DocumentApp.getActiveDocument();
  if (!doc) throw new Error('Open a Google Docs document first.');
  const tab = doc.getActiveTab();
  return {doc, docId:doc.getId(), tabId:tab.getId(), body:tab.asDocumentTab().getBody()};
}
function ccFindTab_(tabs,id) {
  for (const tab of tabs || []) {
    if (tab.tabProperties.tabId === id) return tab.documentTab;
    const child = ccFindTab_(tab.childTabs,id);
    if (child) return child;
  }
  return null;
}
function ccRead_(active) {
  const doc = Docs.Documents.get(active.docId,{includeTabsContent:true});
  const tab = ccFindTab_(doc.tabs,active.tabId);
  if (!tab || !doc.revisionId) throw new Error('Cannot read the active tab or its revision. Check edit permissions.');
  const paragraphs = (tab.body.content || []).filter(e => e.paragraph).map(e => ({
    startIndex:e.startIndex, endIndex:e.endIndex,
    text:(e.paragraph.elements || []).map(x => x.textRun ? x.textRun.content : '').join(''),
    ps:e.paragraph.paragraphStyle || {}
  }));
  const styles = {};
  for (const s of (tab.namedStyles && tab.namedStyles.styles) || []) styles[s.namedStyleType] = s.paragraphStyle || {};
  return {revision:doc.revisionId, paragraphs, styles};
}
function ccNormalize_(t) { return String(t).replace(/\s+/g,' ').trim(); }
function ccStyle_(p) { return p.ps.namedStyleType || 'NORMAL_TEXT'; }
function ccIsHeading_(p) { return CC_STYLES.includes(ccStyle_(p)) && !!ccNormalize_(p.text); }
function ccBodyChild_(element,body) {
  const ET = DocumentApp.ElementType;
  while (element && element.getParent()) {
    const parent = element.getParent();
    if (parent.getType() === ET.BODY_SECTION) {
      if (element.getType() !== ET.PARAGRAPH && element.getType() !== ET.LIST_ITEM) return null;
      return body.getChildIndex(element);
    }
    element = parent;
  }
  return null;
}
function ccCapture_() {
  const active = ccActive_();
  const selection = active.doc.getSelection();
  const cursor = selection ? null : active.doc.getCursor();
  const selected = new Set();
  const ET = DocumentApp.ElementType;
  if (selection) {
    for (const re of selection.getRangeElements()) {
      const i = ccBodyChild_(re.getElement(),active.body);
      if (i !== null) selected.add(i);
    }
  }
  const cursorChild = cursor ? ccBodyChild_(cursor.getElement(),active.body) : null;
  const local = [];
  for (let i=0;i<active.body.getNumChildren();i++) {
    const e = active.body.getChild(i);
    if (e.getType() === ET.PARAGRAPH || e.getType() === ET.LIST_ITEM) local.push({i,text:e.getText()});
  }
  const data = ccRead_(active);
  if (local.length !== data.paragraphs.length) throw new Error('Paragraph structure mismatch. No changes made.');
  const indexes = [];
  let cursorIndex = null;
  for (let i=0;i<local.length;i++) {
    if (selected.has(local[i].i)) indexes.push(i);
    if (local[i].i === cursorChild) cursorIndex=i;
    // Check all non-empty headings, plus selected/cursor paragraphs, before mapping positions.
    if ((ccIsHeading_(data.paragraphs[i]) || selected.has(local[i].i) || local[i].i === cursorChild) &&
        ccNormalize_(local[i].text) !== ccNormalize_(data.paragraphs[i].text)) {
      throw new Error('Paragraph text mismatch. No changes made. Try a simpler selection.');
    }
  }
  if (!indexes.length && cursorIndex === null) throw new Error('Select body text or place the cursor in a chapter first.');
  const state = {docId:active.docId,tabId:active.tabId,revision:data.revision,indexes,cursorIndex};
  return {state, scopes:ccScopes_(data.paragraphs,state), palette:CC_PALETTE, prefs:ccPrefs_()};
}
function ccChapter_(paragraphs,index) {
  if (!Number.isInteger(index) || index < 0 || index >= paragraphs.length) return null;
  for (let i=index;i>=0;i--) if (ccStyle_(paragraphs[i]) === 'HEADING_1' && ccIsHeading_(paragraphs[i])) return i;
  return null;
}
function ccScopeIndexes_(paragraphs,state,scope) {
  if (!Array.isArray(state.indexes) || state.indexes.some(i => !Number.isInteger(i) || i<0 || i>=paragraphs.length)) throw new Error('Invalid selection. Reopen the dialog.');
  if (scope === 'selection') return [...new Set(state.indexes)].filter(i=>ccIsHeading_(paragraphs[i]));
  if (scope !== 'chapter') throw new Error('Invalid scope.');
  const anchors = state.indexes.length ? state.indexes : [state.cursorIndex];
  const start = ccChapter_(paragraphs,anchors[0]);
  if (start === null || anchors.some(i => ccChapter_(paragraphs,i)!==start)) return [];
  const result=[];
  for (let i=start;i<paragraphs.length;i++) {
    if (i>start && ccStyle_(paragraphs[i])==='HEADING_1' && ccIsHeading_(paragraphs[i])) break;
    if (ccIsHeading_(paragraphs[i])) result.push(i);
  }
  return result;
}
function ccScopes_(paragraphs,state) {
  const result={};
  for (const scope of ['selection','chapter']) {
    const indexes=ccScopeIndexes_(paragraphs,state,scope);
    const groups={};
    for (const s of CC_STYLES) groups[s]={count:0,samples:[]};
    for (const i of indexes) {
      const p=paragraphs[i], g=groups[ccStyle_(p)];
      g.count++;
      if (g.samples.length<4) g.samples.push(ccNormalize_(p.text).slice(0,220));
    }
    result[scope]={count:indexes.length,groups,chapterTitle:scope==='chapter' && indexes.length ? ccNormalize_(paragraphs[indexes[0]].text).slice(0,220):''};
  }
  return result;
}
function ccHex_(value) {
  const color=String(value || '').trim().replace(/^#/,'').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(color)) throw new Error('Enter a six-digit HEX color.');
  return '#'+color;
}
function ccRgb_(hex) { return {red:parseInt(hex.slice(1,3),16)/255,green:parseInt(hex.slice(3,5),16)/255,blue:parseInt(hex.slice(5,7),16)/255}; }
function ccColorList_(items,limit) {
  const out=[];
  for (const item of Array.isArray(items)?items:[]) {
    try { const c=ccHex_(item); if (!out.includes(c)) out.push(c); } catch(e) {}
    if(out.length>=limit) break;
  }
  return out;
}
function ccPrefs_() {
  let p={};
  try { p=JSON.parse(PropertiesService.getUserProperties().getProperty(CC_PREF_KEY)||'{}') || {}; } catch(e) {}
  return {saved:ccColorList_(p.saved,24),recent:ccColorList_(p.recent,8)};
}
function ccWritePrefs_(p) { PropertiesService.getUserProperties().setProperty(CC_PREF_KEY,JSON.stringify(p)); }
function saveChapterPalette(colors) {
  const lock=LockService.getUserLock(); lock.waitLock(5000);
  try { const p=ccPrefs_(); p.saved=ccColorList_(colors,24); ccWritePrefs_(p); return p; } finally {lock.releaseLock();}
}
function ccRemember_(color) {
  const lock=LockService.getUserLock(); lock.waitLock(5000);
  try { const p=ccPrefs_(); p.recent=ccColorList_([color,...p.recent],8); ccWritePrefs_(p); } finally {lock.releaseLock();}
}
function ccVisibleBorder_(b) { return !!(b && b.width && b.width.magnitude>0); }
function ccBuildRequests_(data,state,options) {
  const reset=options.action==='reset';
  if (!reset && options.action!=='apply') throw new Error('Invalid action.');
  const color=reset?null:ccHex_(options.color);
  if (!Array.isArray(options.styles) || options.styles.some(s=>!CC_STYLES.includes(s))) throw new Error('Invalid heading filters.');
  const allowed=new Set(options.styles);
  const indexes=ccScopeIndexes_(data.paragraphs,state,options.scope).filter(i=>allowed.has(ccStyle_(data.paragraphs[i])));
  if (!indexes.length) throw new Error('No headings match these settings.');
  const requests=[]; let borders=0,skippedBorders=0;
  for (const i of indexes) {
    const p=data.paragraphs[i];
    const range={startIndex:p.startIndex,endIndex:p.endIndex,tabId:state.tabId};
    requests.push({updateTextStyle:{range,textStyle:reset?{}:{foregroundColor:{color:{rgbColor:ccRgb_(color)}}},fields:'foregroundColor'}});
    if (options.borders!==true) continue;
    const named=data.styles[ccStyle_(p)]||{},normal=data.styles.NORMAL_TEXT||{};
    for (const name of CC_BORDERS) {
      const inherited=named[name]||normal[name];
      const original=p.ps[name]||inherited;
      if (!ccVisibleBorder_(original)) continue;
      const border=JSON.parse(JSON.stringify(original));
      if (reset) {
        // Restore only color. Never remove a custom border or change its width/padding.
        if (!p.ps[name]) continue; // already inherited
        if (!ccVisibleBorder_(inherited) || !inherited.color || !inherited.color.color) { skippedBorders++; continue; }
        border.color=JSON.parse(JSON.stringify(inherited.color));
      } else border.color={color:{rgbColor:ccRgb_(color)}};
      requests.push({updateParagraphStyle:{range,paragraphStyle:{[name]:border},fields:name}});
      borders++;
    }
  }
  return {requests,headings:indexes.length,borders,skippedBorders,color};
}
function applyChapterColors(state,options) {
  const active=ccActive_();
  if (!state || active.docId!==state.docId || active.tabId!==state.tabId) throw new Error('The active document or tab changed. Reopen Chapter Colors.');
  const data=ccRead_(active);
  if (data.revision!==state.revision) throw new Error('The document changed since the dialog opened. Close it and reopen Chapter Colors. No changes made.');
  const result=ccBuildRequests_(data,state,options);
  Docs.Documents.batchUpdate({requests:result.requests,writeControl:{requiredRevisionId:data.revision}},active.docId);
  let warning='';
  if(result.color) { try { ccRemember_(result.color); } catch(e) { warning='Colors were applied, but recent colors could not be saved.'; } }
  return {headings:result.headings,borders:result.borders,skippedBorders:result.skippedBorders,warning};
}
