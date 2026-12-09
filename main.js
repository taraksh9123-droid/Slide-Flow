import './styles.css';
import { PresentationStore } from './store.js';
import { fitTextFontSize } from './ai-text-fit.js';
import { isConversationalPrompt } from './ai-prompt-intent.js';
import { createPresentationPptx } from './pptx-export.js';
import { searchWikimediaImage } from './ai-image-search.js';

const app = document.querySelector('#app');
const store = new PresentationStore();
const slideFlowLogo = `${import.meta.env.BASE_URL}slide-flow-mark.svg`;
let activeTab = 'Home';
let activeTool = 'select';
let selectedIds = [];
let replaceImageTarget = null;
let view = 'normal';
let zoom = 72;
let notesOpen = true;
let backdropOpen = false;
let rightOpen = false;
let leftOpen = false;
let thumbnailsRight = false;
let gridOn = false;
let rulerOn = false;
let themePanelOpen = false;

const tabs = ['Home','Insert','Design','Transitions','Layout','Review','View','AI'];
const presentationThemes = {
  Office: { accent:'#4472c4', background:'#ffffff', text:'#1f1f1f', titleFont:'Aptos Display', font:'Aptos', palette:['#4472c4','#ed7d31','#a5a5a5','#ffc000','#5b9bd5'] },
  'Modern Blue': { accent:'#075da8', background:'#e3efff', text:'#12304a', titleFont:'Arial', font:'Aptos', palette:['#075da8','#23a6d5','#60a5fa','#f59e0b','#12304a'] },
  Forest: { accent:'#28743b', background:'#e3f0e2', text:'#24372a', titleFont:'Georgia', font:'Arial', palette:['#28743b','#719c58','#c3a75c','#417b8a','#24372a'] },
  Sunset: { accent:'#c2410c', background:'#ffeadb', text:'#49291e', titleFont:'Georgia', font:'Verdana', palette:['#c2410c','#e76f51','#f4a261','#e9c46a','#49291e'] },
  Monochrome: { accent:'#202124', background:'#e5e7eb', text:'#202124', titleFont:'Arial', font:'Arial', palette:['#202124','#4b5563','#6b7280','#9ca3af','#d1d5db'] }
};
const slideLayouts = [
  {id:'title-slide',name:'Title Slide',texts:[{role:'title',x:.1,y:.3,w:.8,h:.2,fontSize:54,align:'center',placeholder:'Click to add title'},{role:'subtitle',x:.16,y:.55,w:.68,h:.12,fontSize:28,align:'center',placeholder:'Click to add subtitle'}],pictures:[],preview:[{kind:'title',x:20,y:31,w:60,h:17},{kind:'body',x:29,y:56,w:42,h:10}]},
  {id:'title-content',name:'Title and Content',texts:[{role:'title',x:.07,y:.06,w:.86,h:.12,fontSize:42,placeholder:'Click to add title'},{role:'content',x:.08,y:.24,w:.84,h:.66,fontSize:26,placeholder:'Click to add text'}],pictures:[],preview:[{kind:'title',x:8,y:9,w:84,h:13},{kind:'body',x:8,y:29,w:84,h:60}]},
  {id:'section-header',name:'Section Header',texts:[{role:'title',x:.08,y:.3,w:.84,h:.18,fontSize:52,placeholder:'Section title'},{role:'subtitle',x:.08,y:.53,w:.84,h:.12,fontSize:28,placeholder:'Add a short introduction'}],pictures:[],preview:[{kind:'title',x:8,y:34,w:84,h:20},{kind:'body',x:8,y:62,w:58,h:10}]},
  {id:'two-content',name:'Two Content',texts:[{role:'title',x:.07,y:.06,w:.86,h:.12,fontSize:42,placeholder:'Click to add title'},{role:'content-left',x:.07,y:.25,w:.4,h:.62,fontSize:24,placeholder:'Click to add text'},{role:'content-right',x:.53,y:.25,w:.4,h:.62,fontSize:24,placeholder:'Click to add text'}],pictures:[],preview:[{kind:'title',x:8,y:9,w:84,h:13},{kind:'body',x:8,y:29,w:39,h:60},{kind:'body',x:53,y:29,w:39,h:60}]},
  {id:'comparison',name:'Comparison',texts:[{role:'title',x:.07,y:.05,w:.86,h:.12,fontSize:42,placeholder:'Click to add title'},{role:'heading-left',x:.07,y:.2,w:.4,h:.1,fontSize:28,placeholder:'Option 1'},{role:'heading-right',x:.53,y:.2,w:.4,h:.1,fontSize:28,placeholder:'Option 2'},{role:'content-left',x:.07,y:.34,w:.4,h:.53,fontSize:22,placeholder:'Click to add text'},{role:'content-right',x:.53,y:.34,w:.4,h:.53,fontSize:22,placeholder:'Click to add text'}],pictures:[],preview:[{kind:'title',x:8,y:6,w:84,h:13},{kind:'heading',x:8,y:23,w:39,h:10},{kind:'heading',x:53,y:23,w:39,h:10},{kind:'body',x:8,y:37,w:39,h:52},{kind:'body',x:53,y:37,w:39,h:52}]},
  {id:'title-only',name:'Title Only',texts:[{role:'title',x:.07,y:.06,w:.86,h:.13,fontSize:44,placeholder:'Click to add title'}],pictures:[],preview:[{kind:'title',x:8,y:9,w:84,h:14}]},
  {id:'blank',name:'Blank',texts:[],pictures:[],preview:[]},
  {id:'title-picture',name:'Title with Picture',texts:[{role:'title',x:.07,y:.05,w:.86,h:.12,fontSize:42,placeholder:'Click to add title'},{role:'content',x:.66,y:.25,w:.27,h:.6,fontSize:22,placeholder:'Add a caption or notes'}],pictures:[{x:.07,y:.24,w:.54,h:.62}],preview:[{kind:'title',x:8,y:7,w:84,h:13},{kind:'picture',x:8,y:25,w:52,h:62},{kind:'body',x:64,y:28,w:28,h:56}]},
  {id:'content-picture',name:'Content with Picture',texts:[{role:'title',x:.07,y:.05,w:.86,h:.12,fontSize:42,placeholder:'Click to add title'},{role:'content',x:.07,y:.25,w:.43,h:.62,fontSize:23,placeholder:'Click to add text'}],pictures:[{x:.55,y:.24,w:.38,h:.62}],preview:[{kind:'title',x:8,y:7,w:84,h:13},{kind:'body',x:8,y:26,w:40,h:60},{kind:'picture',x:54,y:26,w:38,h:60}]},
  {id:'agenda',name:'Agenda',texts:[{role:'title',x:.07,y:.06,w:.86,h:.12,fontSize:42,placeholder:"Today's agenda"},{role:'content',x:.12,y:.25,w:.76,h:.62,fontSize:30,placeholder:'1. First topic\\n2. Second topic\\n3. Third topic'}],pictures:[],preview:[{kind:'title',x:8,y:8,w:84,h:13},{kind:'body',x:15,y:29,w:70,h:58}]},
  {id:'statement',name:'Statement',texts:[{role:'title',x:.1,y:.23,w:.8,h:.35,fontSize:46,align:'center',placeholder:'Add a powerful statement'},{role:'subtitle',x:.2,y:.64,w:.6,h:.12,fontSize:22,align:'center',placeholder:'Add a source or attribution'}],pictures:[],preview:[{kind:'title',x:16,y:29,w:68,h:28},{kind:'body',x:28,y:67,w:44,h:10}]},
  {id:'number-large',name:'Number Large',texts:[{role:'title',x:.07,y:.06,w:.86,h:.12,fontSize:42,placeholder:'Click to add title'},{role:'metric',x:.08,y:.27,w:.38,h:.42,fontSize:116,align:'center',placeholder:'01'},{role:'content',x:.52,y:.35,w:.4,h:.28,fontSize:30,placeholder:'Add a key result'}],pictures:[],preview:[{kind:'title',x:8,y:8,w:84,h:13},{kind:'metric',x:8,y:29,w:38,h:47},{kind:'body',x:53,y:39,w:39,h:28}]}
];

app.innerHTML = `
  <div class="shell" id="shell">
    <header class="titlebar">
      <div class="brand-cluster">
        <button class="app-mark" id="fileTab" title="File menu" aria-label="Open File menu"><img src="${slideFlowLogo}" alt=""></button>
        <a class="product-name" href="${import.meta.env.BASE_URL}" aria-label="Slide Flow home">Slide <strong>Flow</strong></a>
      </div>
      <button class="quick" id="undoBtn" title="Undo (Ctrl+Z)">↶</button>
      <button class="quick" id="redoBtn" title="Redo (Ctrl+Y)">↷</button>
      <button class="quick" id="saveQuick" title="Save (Ctrl+S)">⌑</button>
      <button class="quick theme-toggle" id="themeToggle" title="Toggle dark mode">☾</button>
      <div class="title" id="docTitle">Presentation1 <span>Saved</span></div>
      <nav class="tabs" id="tabs"></nav>
      <div class="header-actions">
        <button id="newTop" title="New presentation">+ New</button>
        <button id="openTop" title="Open presentation">Open</button>
        <button id="aiTop" class="ai-button" title="Open Slide Flow AI">✦ AI</button>
        <button id="exportTop" title="Export presentation">Export</button>
      </div>
    </header>
    <div class="ribbon" id="ribbon"></div>
    <main class="workspace">
      <aside class="slides-pane" id="slidesPane">
        <div class="pane-head"><span>Slides</span><button id="thumbMinus">−</button><button id="thumbPlus">+</button></div>
        <div class="slides-list" id="slidesList"></div>
      </aside>
      <section class="editor-pane">
        <div class="canvas-toolbar">
          <button id="toggleLeft" title="Show slide thumbnails">☰</button>
          <button id="moveThumbnails" title="Move slide thumbnails to the right">⇄</button>
          <button id="toggleRight" title="Show properties panel">☷</button>
          <button id="toggleGrid" title="Toggle grid">▦</button>
          <button id="toggleRuler" title="Toggle rulers">⌗</button>
          <div class="selection-toolbar" id="selectionToolbar" hidden>
            <span id="selectionLabel">Selected object</span>
            <button data-selection-action="edit" title="Edit text">T</button>
            <button data-selection-action="format" title="Format selection">⚙</button>
            <button data-selection-action="duplicate" title="Duplicate selection">⧉</button>
            <button data-selection-action="comment" title="Comment on selection">＋</button>
            <button data-selection-action="delete" title="Delete selection">⌫</button>
          </div>
          <span class="canvas-toolbar-spacer"></span>
          <button id="fitSlide" title="Fit to window">Fit</button>
        </div>
        <div class="canvas-scroll" id="canvasScroll">
          <div class="ruler-horizontal" id="rulerH"></div>
          <div class="ruler-vertical" id="rulerV"></div>
          <div class="canvas-wrap" id="canvasWrap">
            <div class="slide-canvas" id="slideCanvas"></div>
          </div>
        </div>
        <div class="notes collapsed" id="notes"><div class="notes-head"><span>Notes</span><button id="toggleNotes" title="Expand notes">⌃</button></div><textarea id="notesText" placeholder="Add speaker notes…"></textarea></div>
      </section>
      <aside class="properties-pane" id="propertiesPane">
        <div class="properties-tabs"><button class="active">Design ideas</button><button id="closeProps">×</button></div>
        <div id="propertiesContent"></div>
      </aside>
    </main>
    <footer class="statusbar">
      <div class="status-left"><button id="normalView" title="Normal view">▣</button><button id="sorterView" title="Slide sorter">▦</button><button id="readingView" title="Reading view">▤</button></div>
      <div class="status-right"><span id="slideStatus">Slide 1 of 1</span><span>English (US)</span><button id="zoomOut">−</button><input id="zoomRange" type="range" min="1" max="100" value="72"><button id="zoomIn">+</button><span id="zoomLabel">72%</span></div>
    </footer>
  </div>
  <div class="backstage" id="backstage" hidden></div>
  <aside class="ai-drawer" id="aiDrawer" hidden>
    <div class="ai-drawer-head"><div class="ai-brand"><span class="ai-spark">✦</span><span class="ai-brand-copy"><strong>Presentation Agent</strong></span></div><button id="closeAi" title="Close AI">×</button></div>
    <div class="ai-drawer-body">
      <div class="ai-chat-history" id="aiChatHistory" aria-live="polite">
        <section class="ai-summary" aria-live="polite">
          <strong id="aiSummaryLabel">Agent summary</strong>
          <p id="aiStatus">Ready. Describe what you want to create or edit.</p>
        </section>
        <div class="ai-activity" id="aiActivity" role="status" aria-live="polite" hidden>
          <span class="ai-activity-indicator" aria-hidden="true"></span>
          <span id="aiActivityText"></span>
        </div>
      </div>
      <div class="ai-composer">
        <label class="ai-field-label" for="aiPresentationName">Presentation name <span>Optional</span></label>
        <input id="aiPresentationName" type="text" maxlength="80" placeholder="AI can name it for you">
        <label class="ai-field-label ai-prompt-label" for="aiPrompt">Message the presentation agent</label>
        <div class="ai-prompt-composer">
          <textarea id="aiPrompt" placeholder="Ask Slide Flow to create or improve a presentation…"></textarea>
          <button class="ai-send-button" type="button" data-ai-action="generate" title="Generate presentation" aria-label="Send prompt">
            <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 19V5m-7 7 7-7 7 7"/></svg>
          </button>
        </div>
        <div class="ai-generation-controls">
          <label for="aiSlideCount">Slides<input id="aiSlideCount" type="number" min="1" max="20" value="6"></label>
          <label for="aiThemeSelect">Theme<select id="aiThemeSelect">${Object.keys(presentationThemes).map((name) => `<option value="${name}">${name}</option>`).join('')}</select></label>
        </div>
        <div class="ai-composer-tools">
          <label class="ai-research-toggle"><input id="aiWebResearch" type="checkbox"> Web research</label>
          <label class="ai-research-toggle"><input id="aiUseImages" type="checkbox" checked> Add relevant images</label>
        </div>
        <div class="ai-options">
          <button data-ai-action="outline">Outline</button>
          <button data-ai-action="rewrite">Rewrite selection</button>
          <button data-ai-action="notes">Speaker notes</button>
        </div>
      </div>
    </div>
  </aside>
  <div class="context-menu" id="contextMenu" hidden></div>
  <div class="layout-gallery" id="layoutGallery" hidden></div>
  <input type="file" id="imageInput" accept="image/*" hidden>
  <input type="file" id="openInput" accept=".powr,.json,application/json" hidden>
  <div class="toast" id="toast" hidden></div>
`;

const $ = (selector) => document.querySelector(selector);
const els = {
  tabs: $('#tabs'), ribbon: $('#ribbon'), slidesList: $('#slidesList'), canvas: $('#slideCanvas'),
  canvasWrap: $('#canvasWrap'), canvasScroll: $('#canvasScroll'), workspace: $('.workspace'),
  slideStatus: $('#slideStatus'), zoomRange: $('#zoomRange'), zoomLabel: $('#zoomLabel'),
  notesText: $('#notesText'), properties: $('#propertiesContent'), title: $('#docTitle'),
  backstage: $('#backstage'), contextMenu: $('#contextMenu'), layoutGallery: $('#layoutGallery'), toast: $('#toast')
};
els.workspace.classList.add('left-closed', 'right-closed');

function currentSlide() {
  return store.presentation.slides[store.presentation.currentIndex || 0];
}

function setCurrentIndex(index) {
  store.presentation.currentIndex = Math.max(0, Math.min(index, store.presentation.slides.length - 1));
  selectedIds = [];
  renderAll();
}

function getSelection() {
  const slide = currentSlide();
  const selected = slide.objects.filter((object) => selectedIds.includes(object.id));
  if (selected.length !== selectedIds.length) selectedIds = selected.map((object) => object.id);
  return selected;
}

function toast(message) {
  els.toast.textContent = message;
  els.toast.hidden = false;
  clearTimeout(toast.timer);
  toast.timer = setTimeout(() => { els.toast.hidden = true; }, 2200);
}

function beforeChange() {
  store.commit();
}

function addSlide(layout = 'title') {
  beforeChange();
  const slide = {
    id: crypto.randomUUID(), name: layout === 'title' ? 'Title Slide' : 'Title and Content', hidden: false, section: '',
    background: { type: 'solid', color: store.presentation.theme.background },
    transition: { type: 'none', duration: 0.5, advanceOnClick: true, advanceAfter: 0 }, notes: '',
    objects: layout === 'blank' ? [] : [
      { id: crypto.randomUUID(), type: 'text', x: 100, y: 70, w: 1080, h: 90, text: 'Click to add title', fontSize: 36, fontFamily: store.presentation.theme.font, color: '#1f1f1f', bold: true, align: 'left', rotation: 0, animation: null },
      { id: crypto.randomUUID(), type: 'text', x: 100, y: 210, w: 1080, h: 380, text: 'Click to add text', fontSize: 24, fontFamily: store.presentation.theme.font, color: '#444444', align: 'left', rotation: 0, animation: null }
    ]
  };
  const index = (store.presentation.currentIndex || 0) + 1;
  store.presentation.slides.splice(index, 0, slide);
  store.presentation.currentIndex = index;
  selectedIds = [];
  renderAll();
}

function layoutPreview(layout) {
  return layout.preview.map((item) => `<span class="layout-preview-object ${item.kind}" style="left:${item.x}%;top:${item.y}%;width:${item.w}%;height:${item.h}%"></span>`).join('');
}

function openLayoutGallery() {
  const gallery = els.layoutGallery;
  gallery.innerHTML = `
    <section class="layout-gallery-panel" role="dialog" aria-label="Slide layouts">
      <div class="layout-gallery-head"><div><strong>Slide Layouts</strong><span>Choose a layout for the current slide</span></div><button id="closeLayoutGallery" title="Close layout gallery">Done</button></div>
      <div class="layout-gallery-grid">${slideLayouts.map((layout) => `<button class="layout-card${currentSlide().layout===layout.id?' active':''}" data-slide-layout="${layout.id}" title="Apply ${layout.name} layout"><span class="layout-preview">${layoutPreview(layout)}</span><span class="layout-card-name">${layout.name}</span></button>`).join('')}</div>
    </section>`;
  gallery.hidden = false;
  gallery.querySelector('#closeLayoutGallery').onclick = closeLayoutGallery;
  gallery.querySelectorAll('[data-slide-layout]').forEach((button) => {
    button.onclick = () => applySlideLayout(button.dataset.slideLayout);
  });
}

function closeLayoutGallery() {
  els.layoutGallery.hidden = true;
}

function createLayoutText(slot, source, theme, scaleX, scaleY) {
  const isHeading = slot.role === 'title' || slot.role.startsWith('heading') || slot.role === 'metric';
  return {
    ...(source || {}),
    id:source?.id || crypto.randomUUID(),
    type:'text',
    x:Math.round(slot.x * store.presentation.width),
    y:Math.round(slot.y * store.presentation.height),
    w:Math.round(slot.w * store.presentation.width),
    h:Math.round(slot.h * store.presentation.height),
    text:source?.text && !/^(Add a title|Add a subtitle|Click to add (title|text|subtitle))$/.test(source.text) ? source.text : slot.placeholder,
    fontSize:Math.round(slot.fontSize * Math.min(scaleX, scaleY)),
    fontFamily:source?.fontFamily || (isHeading ? theme.titleFont : theme.font),
    color:source?.color || (isHeading ? theme.accent : theme.text),
    bold:source?.bold ?? (slot.bold ?? isHeading),
    align:slot.align || source?.align || 'left',
    rotation:source?.rotation || 0,
    animation:source?.animation || null,
    layoutRole:slot.role
  };
}

function applySlideLayout(layoutId) {
  const layout = slideLayouts.find((item) => item.id === layoutId);
  if (!layout) return;
  beforeChange();
  const slide = currentSlide();
  const original = slide.objects;
  const textObjects = original.filter((object) => object.type === 'text');
  const titleObject = textObjects.reduce((largest, object) => !largest || (object.fontSize || 0) > (largest.fontSize || 0) ? object : largest, null);
  const bodyObjects = textObjects.filter((object) => object !== titleObject).sort((a, b) => a.y - b.y);
  const pictures = original.filter((object) => object.type === 'image' || object.type === 'picturePlaceholder');
  const usedTexts = new Set();
  const usedPictures = new Set();
  const newObjects = [];
  const theme = presentationThemes[slide.theme?.name || store.presentation.theme.name] || presentationThemes.Office;
  const scaleX = store.presentation.width / 1280;
  const scaleY = store.presentation.height / 720;
  let bodyIndex = 0;
  let pictureIndex = 0;

  layout.texts.forEach((slot) => {
    const source = slot.role === 'title' ? titleObject : bodyObjects[bodyIndex++];
    if (source) usedTexts.add(source.id);
    newObjects.push(createLayoutText(slot, source, theme, scaleX, scaleY));
  });

  layout.pictures.forEach((slot) => {
    const source = pictures[pictureIndex++];
    if (source) {
      usedPictures.add(source.id);
      newObjects.push({
        ...source,
        x:Math.round(slot.x * store.presentation.width),
        y:Math.round(slot.y * store.presentation.height),
        w:Math.round(slot.w * store.presentation.width),
        h:Math.round(slot.h * store.presentation.height)
      });
    } else {
      newObjects.push({
        id:crypto.randomUUID(),
        type:'picturePlaceholder',
        x:Math.round(slot.x * store.presentation.width),
        y:Math.round(slot.y * store.presentation.height),
        w:Math.round(slot.w * store.presentation.width),
        h:Math.round(slot.h * store.presentation.height),
        rotation:0,
        animation:null
      });
    }
  });

  original.forEach((object) => {
    if (object.type === 'text' && (usedTexts.has(object.id) || /^(Add a title|Add a subtitle|Click to add (title|text|subtitle)|Section title|Add a short introduction|Option [12]|Today'?s agenda|Add a powerful statement|Add a source or attribution|Add a key result|01)$/.test(object.text))) return;
    if (object.type === 'picturePlaceholder') return;
    if (object.type === 'image' && usedPictures.has(object.id)) return;
    newObjects.push(object);
  });

  slide.objects = newObjects;
  slide.layout = layout.id;
  slide.name = layout.name;
  selectedIds = [];
  closeLayoutGallery();
  renderAll();
  toast(`${layout.name} layout applied`);
}

function duplicateSlide() {
  beforeChange();
  const slides = store.presentation.slides;
  const index = store.presentation.currentIndex || 0;
  const copy = JSON.parse(JSON.stringify(slides[index]));
  copy.id = crypto.randomUUID();
  copy.objects.forEach((object) => { object.id = crypto.randomUUID(); });
  copy.name = `${copy.name} copy`;
  slides.splice(index + 1, 0, copy);
  store.presentation.currentIndex = index + 1;
  renderAll();
}

function deleteSlide() {
  if (store.presentation.slides.length === 1) { toast('A presentation needs at least one slide'); return; }
  beforeChange();
  const index = store.presentation.currentIndex || 0;
  store.presentation.slides.splice(index, 1);
  store.presentation.currentIndex = Math.min(index, store.presentation.slides.length - 1);
  selectedIds = [];
  renderAll();
}

function duplicateSelection() {
  beforeChange();
  const slide = currentSlide();
  const copies = [];
  getSelection().forEach((object) => {
    const copy = JSON.parse(JSON.stringify(object));
    copy.id = crypto.randomUUID();
    copy.x += 24;
    copy.y += 24;
    slide.objects.push(copy);
    copies.push(copy.id);
  });
  selectedIds = copies;
  renderAll();
}

function deleteSelection() {
  if (!selectedIds.length) return;
  beforeChange();
  const slide = currentSlide();
  slide.objects = slide.objects.filter((object) => !selectedIds.includes(object.id));
  selectedIds = [];
  renderAll();
}

function copySelection() {
  const objects = getSelection();
  if (!objects.length) return;
  navigator.clipboard?.writeText(JSON.stringify(objects)).catch(() => {});
  localStorage.setItem('powrflow-clipboard', JSON.stringify(objects));
  toast(`${objects.length} object${objects.length === 1 ? '' : 's'} copied`);
}

function cutSelection() {
  copySelection();
  deleteSelection();
}

function pasteSelection() {
  beforeChange();
  let objects;
  try { objects = JSON.parse(localStorage.getItem('powrflow-clipboard') || '[]'); } catch { objects = []; }
  if (!objects.length) { toast('Clipboard is empty'); return; }
  const slide = currentSlide();
  const ids = [];
  objects.forEach((object) => {
    const copy = JSON.parse(JSON.stringify(object));
    copy.id = crypto.randomUUID();
    copy.x += 32; copy.y += 32;
    slide.objects.push(copy);
    ids.push(copy.id);
  });
  selectedIds = ids;
  renderAll();
  toast('Pasted');
}

function addText() {
  beforeChange();
  const slide = currentSlide();
  const object = { id: crypto.randomUUID(), type: 'text', x: 420, y: 300, w: 440, h: 100, text: 'Text box', fontSize: 28, fontFamily: store.presentation.theme.font, color: '#1f1f1f', align: 'center', rotation: 0, animation: null };
  slide.objects.push(object);
  selectedIds = [object.id];
  renderAll();
  requestAnimationFrame(() => {
    const node = els.canvas.querySelector(`[data-id="${object.id}"]`);
    if (node) { node.contentEditable = 'true'; node.focus(); }
  });
}

function addShape(kind = 'rectangle') {
  beforeChange();
  const slide = currentSlide();
  const object = { id: crypto.randomUUID(), type: 'shape', shape: kind, x: 440, y: 250, w: 400, h: 220, fill: '#4472c4', outline: '#2f5597', outlineWidth: 2, rotation: 0, animation: null };
  slide.objects.push(object);
  selectedIds = [object.id];
  renderAll();
}

function addImageFromFile(file) {
  if (!file?.type.startsWith('image/')) return;
  const reader = new FileReader();
  reader.onload = () => {
    beforeChange();
    if(replaceImageTarget){
      const target=currentSlide().objects.find(object=>object.id===replaceImageTarget);
      if(target){target.type='image';target.src=reader.result;target.alt=file.name;replaceImageTarget=null;renderAll();toast('Picture replaced');return;}
      replaceImageTarget=null;
    }
    const slide = currentSlide();
    const object = { id: crypto.randomUUID(), type: 'image', x: 350, y: 170, w: 580, h: 380, src: reader.result, alt: file.name, rotation: 0, animation: null };
    slide.objects.push(object);
    selectedIds = [object.id];
    renderAll();
  };
  reader.readAsDataURL(file);
}

function addTable(rows = 3, cols = 3) {
  beforeChange();
  const slide = currentSlide();
  const object = { id: crypto.randomUUID(), type: 'table', x: 300, y: 180, w: 680, h: 360, rows, cols, data: Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => r === 0 ? `Header ${c + 1}` : `Cell ${r + 1}.${c + 1}`)), fill: '#ffffff', headerFill: '#4472c4', textColor: '#1f1f1f', border: '#b8c2cf', rotation: 0, animation: null };
  slide.objects.push(object);
  selectedIds = [object.id];
  renderAll();
}

function addChart(kind = 'bar') {
  beforeChange();
  const slide = currentSlide();
  const object = { id: crypto.randomUUID(), type: 'chart', chart: kind, x: 320, y: 170, w: 640, h: 380, labels: ['A','B','C','D'], values: [45,72,58,86], color: '#4472c4', title: 'Chart Title', rotation: 0, animation: null };
  slide.objects.push(object);
  selectedIds = [object.id];
  renderAll();
}

function shapeStyle(object) {
  if (object.shape === 'circle' || object.shape === 'ellipse') {
    return `border-radius:50%;`;
  }
  if (object.shape === 'triangle') {
    return `clip-path:polygon(50% 0,100% 100%,0 100%);`;
  }
  if (object.shape === 'star') {
    return `clip-path:polygon(50% 0,61% 35%,98% 35%,68% 57%,79% 91%,50% 70%,21% 91%,32% 57%,2% 35%,39% 35%);`;
  }
  if (object.shape === 'rounded') {
    return `border-radius:22px;`;
  }
  if (object.shape === 'arrow') {
    return `clip-path:polygon(0 25%,60% 25%,60% 0,100% 50%,60% 100%,60% 75%,0 75%);`;
  }
  return '';
}

function renderObject(object) {
  const left = `${object.x}px`, top = `${object.y}px`, width = `${object.w}px`, height = `${object.h}px`;
  const selected = selectedIds.includes(object.id) ? ' selected' : '';
  const transform = `transform:rotate(${object.rotation || 0}deg);`;
  if (object.type === 'text') {
    const textDecoration=[object.underline?'underline':'',object.strikethrough?'line-through':''].filter(Boolean).join(' ');
    return `<div class="slide-object text${selected}" data-id="${object.id}" contenteditable="false" style="left:${left};top:${top};width:${width};height:${height};font-size:${object.fontSize || 24}px;font-family:${object.fontFamily || 'Aptos'};color:${object.color || '#222'};text-align:${object.align || 'left'};font-weight:${object.bold ? 700 : 400};font-style:${object.italic?'italic':'normal'};text-decoration:${textDecoration||'none'};${transform}">${escapeHTML(object.text)}</div>`;
  }
  if (object.type === 'shape') {
    return `<div class="slide-object${selected}" data-id="${object.id}" style="left:${left};top:${top};width:${width};height:${height};background:${object.fill || '#4472c4'};border:${object.outlineWidth || 2}px solid ${object.outline || '#2f5597'};${shapeStyle(object)}${transform}"></div>`;
  }
  if (object.type === 'image') {
    return `<div class="slide-object${selected}" data-id="${object.id}" style="left:${left};top:${top};width:${width};height:${height};${transform}"><img src="${object.src}" alt="${escapeHTML(object.alt || '')}" style="width:100%;height:100%;object-fit:${object.fit||'contain'}"></div>`;
  }
  if (object.type === 'picturePlaceholder') {
    return `<div class="slide-object picture-placeholder${selected}" data-id="${object.id}" style="left:${left};top:${top};width:${width};height:${height};${transform}"><span class="picture-placeholder-icon">▧</span><strong>Add a picture</strong><small>Double-click to choose an image</small></div>`;
  }
  if (object.type === 'table') {
    let html = `<table style="width:100%;height:100%;border-collapse:collapse;font-size:${Math.max(12, object.h / object.rows * .28)}px">`;
    for (let r = 0; r < object.rows; r++) {
      html += '<tr>';
      for (let c = 0; c < object.cols; c++) {
        html += `<td style="border:1px solid ${object.border};padding:5px;background:${r === 0 ? object.headerFill : object.fill};color:${r === 0 ? '#fff' : object.textColor}">${escapeHTML(object.data[r]?.[c] || '')}</td>`;
      }
      html += '</tr>';
    }
    html += '</table>';
    return `<div class="slide-object${selected}" data-id="${object.id}" style="left:${left};top:${top};width:${width};height:${height};${transform}">${html}</div>`;
  }
  if (object.type === 'chart') {
    const values = Array.isArray(object.values) ? object.values.map(Number).filter(Number.isFinite) : [];
    const max = Math.max(1, ...values);
    const bars = values.map((value, index) => `<div style="flex:1;display:flex;flex-direction:column;justify-content:flex-end;align-items:center"><div style="height:${Math.max(0, value) / max * 80}%;width:55%;background:${object.color};border-radius:3px 3px 0 0"></div><small>${escapeHTML(object.labels?.[index] || '')}</small></div>`).join('');
    return `<div class="slide-object${selected}" data-id="${object.id}" style="left:${left};top:${top};width:${width};height:${height};padding:18px;display:flex;flex-direction:column;${transform}"><strong style="text-align:center">${escapeHTML(object.title)}</strong><div style="flex:1;display:flex;gap:8px;align-items:flex-end;border-bottom:1px solid #ccd3dc;padding:12px 8px 0">${bars}</div></div>`;
  }
  if (object.type === 'video') {
    return `<div class="slide-object${selected}" data-id="${object.id}" style="left:${left};top:${top};width:${width};height:${height};background:#202020;${transform}"><video src="${object.src}" controls style="width:100%;height:100%;object-fit:contain"></video></div>`;
  }
  if (object.type === 'audio') {
    return `<div class="slide-object${selected}" data-id="${object.id}" style="left:${left};top:${top};width:${width};height:${height};display:flex;align-items:center;justify-content:center;background:#f2f4f7;${transform}"><span>♪</span><audio src="${object.src}" controls style="width:70%"></audio></div>`;
  }
  return '';
}

function escapeHTML(value) {
  const div = document.createElement('div');
  div.textContent = String(value ?? '');
  return div.innerHTML;
}

function renderCanvas() {
  const slide = currentSlide();
  const width = store.presentation.width || 1280;
  const height = store.presentation.height || 720;
  els.canvas.innerHTML = slide.objects.map(renderObject).join('');
  els.canvas.style.background = slide.background?.type === 'image' ? `url(${slide.background.src}) center/cover` : slide.background?.color || store.presentation.theme.background;
  els.canvas.style.transform = `scale(${zoom / 100})`;
  els.canvas.style.width = `${width}px`;
  els.canvas.style.height = `${height}px`;
  els.canvasWrap.style.width = `${width * zoom / 100}px`;
  els.canvasWrap.style.height = `${height * zoom / 100}px`;
  els.canvas.classList.toggle('grid-on', gridOn);
  els.notesText.value = slide.notes || '';
  renderSelectionToolbar();
  els.slideStatus.textContent = `Slide ${(store.presentation.currentIndex || 0) + 1} of ${store.presentation.slides.length}`;
  els.zoomLabel.textContent = `${zoom}%`;
  els.zoomRange.value = zoom;
  attachCanvasEvents();
  renderProperties();
}

function renderSelectionToolbar(){
  const toolbar=$('#selectionToolbar');
  if(!toolbar)return;
  const objects=getSelection();
  toolbar.hidden=objects.length===0;
  $('#selectionLabel').textContent=objects.length>1?`${objects.length} objects selected`:objects[0]?.type==='text'?'Text selected':objects[0]?.type==='image'?'Picture selected':'Object selected';
  toolbar.querySelector('[data-selection-action="edit"]').hidden=objects.length!==1||objects[0]?.type!=='text';
}

function renderThumbnails() {
  els.slidesList.innerHTML = store.presentation.slides.map((slide, index) => {
    const selected = (store.presentation.currentIndex || 0) === index ? ' selected' : '';
    const objects = slide.objects.slice(0, 12).map((object) => {
      const scale = .15;
      const style = `left:${object.x * scale}px;top:${object.y * scale}px;width:${object.w * scale}px;height:${object.h * scale}px;font-size:${(object.fontSize || 20) * scale}px;background:${object.type === 'shape' ? (object.fill || '#4472c4') : 'transparent'};color:${object.color || '#333'}`;
      return `<div class="thumb-object" style="${style}">${object.type === 'text' ? escapeHTML(object.text) : ''}</div>`;
    }).join('');
    const background = slide.background?.color || store.presentation.theme.background;
    return `<div class="slide-thumb${selected}" draggable="true" data-index="${index}"><div class="slide-number">${index + 1}</div><div class="thumb-preview" style="background:${background}">${objects}</div></div>`;
  }).join('');
  els.slidesList.querySelectorAll('.slide-thumb').forEach((thumb) => {
    thumb.onclick = () => setCurrentIndex(Number(thumb.dataset.index));
    thumb.ondragstart = (event) => event.dataTransfer.setData('text/slide-index', thumb.dataset.index);
    thumb.ondragover = (event) => event.preventDefault();
    thumb.ondrop = (event) => {
      event.preventDefault();
      const from = Number(event.dataTransfer.getData('text/slide-index'));
      const to = Number(thumb.dataset.index);
      if (from === to) return;
      beforeChange();
      const [moved] = store.presentation.slides.splice(from, 1);
      store.presentation.slides.splice(to, 0, moved);
      store.presentation.currentIndex = to;
      renderAll();
    };
  });
}

function renderProperties() {
  const selection=getSelection();
  if (!selection.length) {
    els.properties.innerHTML = `
      <div class="property-card"><h3>Slide</h3>
        <div class="slide-theme-grid">${Object.entries(presentationThemes).map(([name,theme]) => `<button class="slide-theme-card${currentSlide().theme?.name===name?' active':''}" data-slide-theme="${name}" title="Apply ${name} to this slide">${themePreview(name,theme,'property')}<span class="theme-card-label">${name}</span></button>`).join('')}</div>
        <div class="property-row"><label>Background</label><input type="color" id="backgroundColor" value="${currentSlide().background?.color || '#ffffff'}"></div>
        <div class="property-row"><label>Transition</label><select id="transitionSelect">${['none','fade','push','wipe','split','reveal','flash','cover','uncover','morph'].map(v => `<option value="${v}" ${currentSlide().transition?.type===v?'selected':''}>${v[0].toUpperCase()+v.slice(1)}</option>`).join('')}</select><button id="previewTransition" title="Preview this transition">▶</button></div>
      </div>
      <div class="property-card"><h3>Slide format</h3>
        <div class="property-row"><label>Size</label><select id="slideSize">
          <option value="1280x720" ${store.presentation.width===1280&&store.presentation.height===720?'selected':''}>Widescreen 16:9</option>
          <option value="1024x768" ${store.presentation.width===1024&&store.presentation.height===768?'selected':''}>Standard 4:3</option>
          ${!(store.presentation.width===1280&&store.presentation.height===720)&&!(store.presentation.width===1024&&store.presentation.height===768)?`<option value="${store.presentation.width}x${store.presentation.height}" selected>Custom (${store.presentation.width} × ${store.presentation.height})</option>`:''}
        </select></div>
        <div class="property-row"><label>Notes</label><button id="openNotesBtn" class="wide">Edit notes</button></div>
      </div>`;
  } else {
    const object = selection[0];
    els.properties.innerHTML = `
      <div class="property-card"><h3>${object.type[0].toUpperCase()+object.type.slice(1)} format</h3>
        ${object.type === 'text' ? `
          <div class="property-row"><label>Font</label><select id="propFont">${['Aptos','Arial','Calibri','Georgia','Verdana','Courier New'].map(f=>`<option ${object.fontFamily===f?'selected':''}>${f}</option>`).join('')}</select></div>
          <div class="property-row"><label>Size</label><input id="propFontSize" type="number" min="8" max="144" value="${object.fontSize || 24}"></div>
          <div class="property-row"><label>Color</label><input id="propColor" type="color" value="${object.color || '#1f1f1f'}"></div>` : ''}
        ${object.type === 'shape' ? `
          <div class="property-row"><label>Fill</label><input id="propFill" type="color" value="${object.fill || '#4472c4'}"></div>
          <div class="property-row"><label>Outline</label><input id="propOutline" type="color" value="${object.outline || '#2f5597'}"></div>` : ''}
        ${object.type === 'chart' ? `
          <div class="property-row"><label>Title</label><input id="propChartTitle" value="${escapeHTML(object.title)}"></div>
          <div class="property-row"><label>Color</label><input id="propChartColor" type="color" value="${object.color}"></div>` : ''}
        <div class="property-row"><label>Width</label><input id="propW" type="number" value="${Math.round(object.w)}"></div>
        <div class="property-row"><label>Height</label><input id="propH" type="number" value="${Math.round(object.h)}"></div>
        <div class="property-row"><label>Rotation</label><input id="propRotation" type="number" value="${object.rotation || 0}"></div>
      </div>
      <div class="property-card"><h3>Arrange</h3><div class="property-row"><button id="alignLeft">Align left</button><button id="alignCenter">Center</button><button id="alignRight">Align right</button></div></div>`;
  }
  bindProperties();
}

function bindProperties() {
  $('#backgroundColor')?.addEventListener('change', (event) => { beforeChange(); currentSlide().background = { type:'solid', color:event.target.value }; currentSlide().customBackground = true; renderAll(); });
  $('#transitionSelect')?.addEventListener('change', (event) => { beforeChange(); currentSlide().transition.type = event.target.value; playSlideTransition(event.target.value); });
  $('#previewTransition')?.addEventListener('click', () => playSlideTransition(currentSlide().transition?.type || 'none'));
  $('#slideSize')?.addEventListener('change', (event) => { beforeChange(); const [w,h] = event.target.value.split('x').map(Number); store.presentation.width=w; store.presentation.height=h; renderAll(); fitSlide(false); });
  els.properties.querySelectorAll('[data-slide-theme]').forEach((button) => button.addEventListener('click', () => applySlideTheme(button.dataset.slideTheme)));
  $('#openNotesBtn')?.addEventListener('click', () => { $('#notes').classList.remove('collapsed'); els.notesText.focus(); });
  const object = getSelection()[0];
  if (!object) return;
  const bind = (id, key, transform=(v)=>v) => $(`#${id}`)?.addEventListener('change', (event) => { beforeChange(); object[key]=transform(event.target.value); renderAll(); });
  bind('propFont','fontFamily'); bind('propFontSize','fontSize',Number); bind('propColor','color'); bind('propFill','fill'); bind('propOutline','outline'); bind('propW','w',Number); bind('propH','h',Number); bind('propRotation','rotation',Number); bind('propChartTitle','title'); bind('propChartColor','color');
  $('#alignLeft')?.addEventListener('click', () => { beforeChange(); object.x=40; renderAll(); });
  $('#alignCenter')?.addEventListener('click', () => { beforeChange(); object.x=(store.presentation.width-object.w)/2; renderAll(); });
  $('#alignRight')?.addEventListener('click', () => { beforeChange(); object.x=store.presentation.width-object.w-40; renderAll(); });
}

const ribbonData = {
  Home: [
    {label:'Clipboard',buttons:[['paste','▣','Paste'],['copy','⧉','Copy'],['cut','✂','Cut'],['formatPainter','◒','Painter']]},
    {label:'Slides',buttons:[['newSlide','⊞','New Slide'],['layout','▦','Layout'],['resetSlide','↺','Reset'],['duplicateSlide','⧉','Duplicate'],['deleteSlide','⌫','Delete']]},
    {label:'Font',buttons:[['fontSelect','A','Font'],['bold','B','Bold'],['italic','I','Italic'],['underline','U','Underline'],['strikethrough','S̶','Strike'],['fontColor','A','Font Color']]},
    {label:'Paragraph',buttons:[['bullets','≡','Bullets'],['numbered','1.','Numbering'],['alignLeft','≡','Left'],['alignCenter','≡','Center'],['alignRight','≡','Right'],['indent','⇥','Indent']]},
    {label:'Drawing',buttons:[['shape','▱','Shapes'],['fill','◉','Fill'],['outline','◇','Outline'],['effects','◆','Effects'],['arrange','⬡','Arrange']]},
    {label:'Arrange',buttons:[['bring','⬆','Forward'],['send','⬇','Send Back'],['group','⛓','Group'],['ungroup','⛓̸','Ungroup'],['rotate','↻','Rotate']]},
    {label:'Editing',buttons:[['find','⌕','Find'],['replace','⇄','Replace'],['selectAll','▣','Select All'],['clearFormatting','A̸','Clear Format']]},
  ],
  Insert: [
    {label:'Slides',buttons:[['newSlide','⊞','New Slide'],['section','§','Section']]},
    {label:'Tables',buttons:[['table','▦','Table'],['tableRows','≡','Rows'],['tableColumns','▥','Columns']]},
    {label:'Images',buttons:[['image','▧','Picture'],['upload','↥','Upload'],['crop','⌗','Crop']]},
    {label:'Illustrations',buttons:[['shape','▱','Shapes'],['icons','✣','Icons'],['smartArt','◇','SmartArt'],['chart','▥','Chart']]},
    {label:'Links',buttons:[['hyperlink','🔗','Link'],['internalLink','⇥','Slide Link'],['action','▶','Action']]},
    {label:'Text',buttons:[['text','T','Text Box'],['wordart','A','WordArt'],['header','#','Header'],['slideNumber','#','Slide Number']]},
    {label:'Symbols',buttons:[['symbol','Ω','Symbol'],['equation','ƒ','Equation']]},
    {label:'Media',buttons:[['video','▶','Video'],['audio','♪','Audio'],['trim','✂','Trim']]},
  ],
  Draw: [
    {label:'Tools',buttons:[['select','↖','Select'],['pen','✎','Pen'],['highlight','▰','Highlighter'],['laser','•','Laser'],['eraser','◇','Eraser']]},
    {label:'Ink',buttons:[['inkBlack','●','Black'],['inkBlue','●','Blue'],['inkRed','●','Red'],['inkWidth','↔','Width']]},
    {label:'Shapes',buttons:[['shape','▱','Rectangle'],['rounded','▢','Rounded'],['circle','○','Circle'],['triangle','△','Triangle'],['arrow','➜','Arrow'],['freeform','〰','Freeform']]},
    {label:'Convert',buttons:[['convertInk','↗','Ink to Shape'],['convertText','T','Ink to Text']]},
  ],
  Design: [
    {label:'Slide Themes',buttons:[['themeOffice','◆','Office'],['themeBlue','●','Modern Blue'],['themeForest','■','Forest'],['themeSunset','●','Sunset'],['themeMono','◼','Monochrome']]},
    {label:'Colors',buttons:[['colorBlue','●','Blue'],['colorGreen','●','Green'],['colorOrange','●','Orange'],['colorGray','●','Gray']]},
    {label:'Fonts',buttons:[['fontAptos','Aa','Aptos'],['fontGeorgia','Aa','Georgia'],['fontArial','Aa','Arial']]},
    {label:'Background',buttons:[['background','▧','Format'],['bgSolid','◼','Solid'],['bgGradient','◒','Gradient'],['bgImage','▧','Picture']]},
    {label:'Customize',buttons:[['slideSize','⇲','Slide Size'],['applyThemeAll','▣','Apply to All'],['themeReset','↺','Reset Theme']]},
  ],
  Layout: [
    {label:'Arrange',buttons:[['bring','⬆','Bring Forward'],['send','⬇','Send Back'],['group','⛓','Group'],['ungroup','⛓̸','Ungroup']]},
    {label:'Align',buttons:[['alignLeft','≡','Left'],['alignCenter','≡','Center'],['alignRight','≡','Right'],['distribute','⇥','Distribute']]},
    {label:'Position',buttons:[['positionLeft','‹','Left'],['positionCenter','◆','Center'],['positionRight','›','Right'],['snap','⌗','Snap']]},
    {label:'Canvas',buttons:[['grid','▦','Grid'],['guides','⌖','Guides'],['ruler','⌗','Ruler'],['fit','↔','Fit']]},
  ],
  Transitions: [
    {label:'Preview',buttons:[['transPreview','▶','Preview']]},
    {label:'Transition',buttons:[['transNone','○','None'],['transFade','◐','Fade'],['transPush','⇒','Push'],['transWipe','◧','Wipe'],['transSplit','╫','Split'],['transReveal','◩','Reveal'],['transCover','⬇','Cover'],['transUncover','⬆','Uncover']]},
    {label:'Timing',buttons:[['transDuration','◷','Duration'],['transSound','♪','Sound'],['transClick','▣','On Click'],['transAuto','⏱','After Time']]},
    {label:'Advanced',buttons:[['transFlash','⚡','Flash'],['transMorph','↻','Morph'],['applyTransitionAll','▣','Apply to All']]},
  ],
  Animations: [
    {label:'Preview',buttons:[['animPreview','▶','Preview']]},
    {label:'Entrance',buttons:[['animAppear','○','Appear'],['animFade','◐','Fade'],['animFly','↗','Fly In'],['animZoom','⛶','Zoom']]},
    {label:'Emphasis',buttons:[['animPulse','●','Pulse'],['animSpin','↻','Spin'],['animGrow','↗','Grow'],['animTeeter','↔','Teeter']]},
    {label:'Exit',buttons:[['animDisappear','○','Disappear'],['animFadeOut','◐','Fade Out'],['animFlyOut','↘','Fly Out'],['animZoomOut','⛶','Zoom Out']]},
    {label:'Motion Paths',buttons:[['animLine','—','Line'],['animArc','⌒','Arc'],['animTurn','↻','Turn'],['animCustom','〰','Custom']]},
    {label:'Timing',buttons:[['animStart','▶','Start'],['animDuration','◷','Duration'],['animDelay','⏱','Delay'],['animRepeat','↻','Repeat']]},
    {label:'Animation',buttons:[['animPane','▤','Animation Pane'],['animReorder','⇅','Reorder']]},
  ],
  'Slide Show': [
    {label:'Start',buttons:[['showBeginning','▶','From Beginning'],['showCurrent','▷','From Current'],['preview','◉','Preview']]},
    {label:'Set Up',buttons:[['presenter','▥','Presenter View'],['customShow','≡','Custom Show'],['rehearse','◷','Rehearse'],['record','●','Record']]},
    {label:'Monitors',buttons:[['displaySettings','▣','Display'],['pointer','↖','Pointer'],['laser','•','Laser'],['blackScreen','■','Black Screen']]},
    {label:'Playback',buttons:[['loop','↻','Loop'],['hideControls','◧','Hide Controls'],['firstSlide','|◀','First'],['lastSlide','▶|','Last']]}
  ],
  Review: [
    {label:'Proofing',buttons:[['spell','ABC','Spelling'],['thesaurus','≡','Thesaurus'],['language','文','Language']]},
    {label:'Comments',buttons:[['comment','＋','New'],['editComment','✎','Edit'],['deleteComment','⌫','Delete'],['resolveComment','✓','Resolve']]},
    {label:'Compare',buttons:[['openCompare','⇄','Compare'],['merge','⛙','Merge Changes']]},
    {label:'Accessibility',buttons:[['accessibility','♿','Check'],['altText','▧','Alt Text']]},
    {label:'Insights',buttons:[['statistics','∑','Statistics'],['wordCount','A','Word Count']]}
  ],
  View: [
    {label:'Presentation Views',buttons:[['viewNormal','▣','Normal'],['viewSorter','▦','Sorter'],['viewNotes','▤','Notes'],['viewReading','▤','Reading']]},
    {label:'Master Views',buttons:[['slideMaster','▣','Slide Master'],['handoutMaster','▤','Handout Master'],['notesMaster','▦','Notes Master']]},
    {label:'Show',buttons:[['ruler','⌗','Ruler'],['grid','▦','Gridlines'],['guides','⌖','Guides'],['outline','≡','Outline']]},
    {label:'Zoom',buttons:[['zoomOut','−','Zoom Out'],['zoomIn','＋','Zoom In'],['fit','↔','Fit'],['zoom100','100','100%']]},
    {label:'Window',buttons:[['switchWindow','▧','Switch Window'],['sidePanels','☷','Side Panels'],['resetLayout','↺','Reset Layout']]},
  ],
  Help: [
    {label:'Help',buttons:[['help','?','Help'],['shortcuts','⌨','Shortcuts'],['tutorial','▷','Tutorial']]},
    {label:'Feedback',buttons:[['feedback','✉','Feedback'],['report','!','Report Issue']]},
    {label:'About',buttons:[['about','i','About Slide Flow'],['license','§','License'],['version','✓','Version']]}
  ]
};

function ribbonButton(id, icon, label) {
  if (id === 'fontSelect') return `<select class="ribbon-select" id="ribbonFont" title="Font">${['Aptos','Arial','Calibri','Georgia','Verdana','Courier New'].map(f=>`<option>${f}</option>`).join('')}</select>`;
  const themeNames = {themeOffice:'Office',themeBlue:'Modern Blue',themeForest:'Forest',themeSunset:'Sunset',themeMono:'Monochrome'};
  const themeName = themeNames[id];
  if (themeName) {
    const theme = presentationThemes[themeName];
    return `<button class="ribbon-button theme-ribbon-button" data-action="${id}" title="Apply ${themeName} theme to this slide">${themePreview(themeName, theme, 'ribbon')}<span>${label}</span></button>`;
  }
  return `<button class="ribbon-button" data-action="${id}" title="${label}"><span class="ribbon-icon">${icon}</span><span>${label}</span></button>`;
}

function themePreview(name, theme, variant) {
  const palette = theme.palette.map((color) => `<i style="--swatch-color:${color}"></i>`).join('');
  return `<span class="theme-preview ${variant}-theme-preview" aria-hidden="true" style="--theme-accent:${theme.accent};--theme-bg:${theme.background};--theme-text:${theme.text};--theme-title-font:'${theme.titleFont}'"><strong>Aa</strong><span class="theme-palette">${palette}</span></span>`;
}

function renderTabs() {
  els.tabs.innerHTML = tabs.map((tab) => `<button class="tab ${tab === activeTab ? 'active' : ''}" data-tab="${tab}">${tab}</button>`).join('');
  els.tabs.querySelectorAll('.tab').forEach((tab) => tab.onclick = () => {
    if (tab.dataset.tab === 'AI') { openAiDrawer(); return; }
    if (tab.dataset.tab === 'File') { openBackstage(); return; }
    activeTab = tab.dataset.tab;
    renderTabs();
    renderRibbon();
  });
}

function renderRibbon() {
  const groups = ribbonData[activeTab] || ribbonData.Home;
  els.ribbon.dataset.tab = activeTab;
  els.ribbon.closest('.shell').classList.toggle('home-ribbon', activeTab === 'Home');
  els.ribbon.innerHTML = groups.map((group) => `
    <div class="ribbon-group"><div class="ribbon-row">${group.buttons.map(([id,icon,label]) => ribbonButton(id,icon,label)).join('')}</div><div class="ribbon-group-label">${group.label}</div></div>
  `).join('');
  els.ribbon.querySelectorAll('[data-action]').forEach((button) => button.onclick = () => handleAction(button.dataset.action));
  $('#ribbonFont')?.addEventListener('change', (event) => formatSelection('fontFamily', event.target.value));
}

function formatSelection(key, value) {
  if (!selectedIds.length) { toast('Select an object first'); return; }
  beforeChange();
  getSelection().forEach((object) => { object[key] = value; });
  renderAll();
}

function applyTheme(name) {
  beforeChange();
  const theme = presentationThemes[name] || presentationThemes.Office;
  const {accent,background,font,titleFont,palette} = theme;
  Object.assign(store.presentation.theme,{name,accent,background,font,titleFont,palette});
  store.presentation.slides.forEach((slide) => applyThemeToSlide(slide,name,theme));
  document.documentElement.style.setProperty('--accent',accent);
  renderAll();
  toast(`${name} theme applied`);
}

function applyThemeToSlide(slide, name, theme) {
  slide.theme = { name, ...theme };
  slide.background = { type:'solid', color:theme.background };
  slide.customBackground = false;
  const title = slide.objects
    .filter((object) => object.type === 'text')
    .reduce((largest, object) => !largest || (object.fontSize || 0) > (largest.fontSize || 0) ? object : largest, null);
  let shapeIndex = 0;
  slide.objects.forEach((object) => {
    if (object.type === 'text') {
      object.fontFamily = object === title ? theme.titleFont : theme.font;
      object.color = object === title ? theme.accent : theme.text;
      if (object === title) object.bold = true;
    } else if (object.type === 'shape') {
      object.fill = theme.palette[shapeIndex++ % theme.palette.length];
      object.outline = theme.accent;
    } else if (object.type === 'chart') {
      object.color = theme.accent;
    } else if (object.type === 'table') {
      object.headerFill = theme.accent;
      object.fill = theme.background;
      object.textColor = theme.text;
      object.border = theme.palette[1] || theme.accent;
    }
  });
}

function applySlideTheme(name) {
  const theme = presentationThemes[name];
  if (!theme) return;
  beforeChange();
  applyThemeToSlide(currentSlide(), name, theme);
  renderAll();
  toast(`${name} applied to this slide`);
}

function handleAction(action) {
  const twoPartShape = {circle:'circle',triangle:'triangle',arrow:'arrow',shape:'rounded',pen:'pen',highlight:'highlight',eraser:'eraser'};
  if (action === 'newSlide') addSlide();
  else if (action === 'duplicateSlide') duplicateSlide();
  else if (action === 'deleteSlide') deleteSlide();
  else if (action === 'resetSlide') { beforeChange(); const index=store.presentation.currentIndex||0; store.presentation.slides[index]=JSON.parse(JSON.stringify(store.createPresentation().slides[0])); store.presentation.slides[index].id=crypto.randomUUID(); selectedIds=[]; renderAll(); toast('Slide reset'); }
  else if (action === 'section') { const name=window.prompt('Section name','New Section'); if(name){beforeChange();currentSlide().section=name;renderAll();toast(`Section "${name}" created`);} }
  else if (action === 'hideSlide') { beforeChange();currentSlide().hidden=!currentSlide().hidden;renderAll();toast(currentSlide().hidden?'Slide hidden':'Slide visible'); }
  else if (action === 'paste') pasteSelection();
  else if (action === 'copy') copySelection();
  else if (action === 'cut') cutSelection();
  else if (action === 'text') addText();
  else if (action === 'table') addTable();
  else if (action === 'image') $('#imageInput').click();
  else if (action === 'chart') addChart();
  else if (action === 'shape' || action === 'rectangle') addShape('rectangle');
  else if (action === 'circle' || action === 'triangle' || action === 'arrow') addShape(twoPartShape[action]);
  else if (action === 'selectAll') { selectedIds=currentSlide().objects.map(o=>o.id); renderAll(); }
  else if (action === 'bold') formatSelection('bold', getSelection()[0]?.bold ? false : true);
  else if (action === 'italic') formatSelection('italic', getSelection()[0]?.italic ? false : true);
  else if (action === 'underline') formatSelection('underline', getSelection()[0]?.underline ? false : true);
  else if (action === 'strikethrough') formatSelection('strikethrough', getSelection()[0]?.strikethrough ? false : true);
  else if (action === 'fontColor') { if(!selectedIds.length){toast('Select text first');return;} const value=window.prompt('Hex color','#4472c4'); if(value)formatSelection('color',value); }
  else if (action === 'clearFormatting') { beforeChange();getSelection().forEach(o=>{if(o.type==='text')Object.assign(o,{bold:false,italic:false,underline:false,strikethrough:false,color:'#1f1f1f',fontSize:24,fontFamily:'Aptos'});});renderAll();toast('Formatting cleared'); }
  else if (action === 'formatPainter') { if(!selectedIds.length){toast('Select a formatted object first');return;} const source=getSelection()[0];localStorage.setItem('powrflow-format',JSON.stringify(source));toast('Format copied; select another object'); }
  else if (action === 'alignCenter') formatSelection('align','center');
  else if (action === 'alignRight') formatSelection('align','right');
  else if (action === 'bring') { if(!selectedIds.length){toast('Select an object first');return;} const object=getSelection()[0];beforeChange();const slide=currentSlide();slide.objects=slide.objects.filter(o=>o.id!==object.id);slide.objects.push(object);renderAll(); }
  else if (action === 'send') { if(!selectedIds.length){toast('Select an object first');return;} const object=getSelection()[0];beforeChange();const slide=currentSlide();slide.objects=slide.objects.filter(o=>o.id!==object.id);slide.objects.unshift(object);renderAll(); }
  else if (action === 'rotate') { if(!selectedIds.length){toast('Select an object first');return;}beforeChange();getSelection().forEach(o=>o.rotation=((o.rotation||0)+90)%360);renderAll();toast('Rotated 90 degrees'); }
  else if (action === 'bullets') { formatSelection('list','bullets'); toast('Bullets applied'); }
  else if (action === 'numbered') { formatSelection('list','numbered'); toast('Numbering applied'); }
  else if (action === 'alignLeft') { formatSelection('align','left'); }
  else if (action === 'select') activeTool='select';
  else if (action === 'find') findText();
  else if (action === 'replace') replaceText();
  else if (action === 'spell') checkSpelling();
  else if (action === 'statistics') showStatistics();
  else if (action === 'accessibility') checkAccessibility();
  else if (action === 'comment') addComment();
  else if (action === 'themeOffice') applySlideTheme('Office');
  else if (action === 'themeBlue') applySlideTheme('Modern Blue');
  else if (action === 'themeForest') applySlideTheme('Forest');
  else if (action === 'themeSunset') applySlideTheme('Sunset');
  else if (action === 'themeMono') applySlideTheme('Monochrome');
  else if (action === 'fontAptos') formatSelection('fontFamily','Aptos');
  else if (action === 'fontGeorgia') formatSelection('fontFamily','Georgia');
  else if (action === 'fontArial') formatSelection('fontFamily','Arial');
  else if (action === 'bgSolid') { beforeChange();currentSlide().background={type:'solid',color:'#ffffff'};currentSlide().customBackground=true;renderAll();toast('Solid background applied'); }
  else if (action === 'bgGradient') { beforeChange();currentSlide().background={type:'solid',color:'#eaf2fb'};renderAll();toast('Gradient background is available in the format panel'); }
  else if (action === 'bgImage') $('#imageInput').click();
  else if (action === 'applyThemeAll') {
    beforeChange();
    const theme=currentSlide().theme||presentationThemes[store.presentation.theme.name]||presentationThemes.Office;
    const name=currentSlide().theme?.name||store.presentation.theme.name||'Office';
    Object.assign(store.presentation.theme,{name,accent:theme.accent,background:theme.background,font:theme.font});
    store.presentation.slides.forEach(slide=>applyThemeToSlide(slide,name,theme));
    document.documentElement.style.setProperty('--accent',theme.accent);
    renderAll();toast('Theme applied to all slides');
  }
  else if (action === 'themeReset') applyTheme('Office');
  else if (action === 'applyTransitionAll') { beforeChange();const transition=currentSlide().transition;store.presentation.slides.forEach(slide=>slide.transition=JSON.parse(JSON.stringify(transition)));toast('Transition applied to all slides'); }
  else if (action === 'zoomOut') setZoom(zoom-10);
  else if (action === 'zoom100') setZoom(100);
  else if (action === 'resetLayout') { leftOpen=true;rightOpen=true;els.workspace.classList.remove('left-closed','right-closed');$('#propertiesPane')?.classList.remove('closed');toast('Layout reset'); }
  else if (action === 'sidePanels') { leftOpen=!leftOpen;rightOpen=!rightOpen;els.workspace.classList.toggle('left-closed',!leftOpen);els.workspace.classList.toggle('right-closed',!rightOpen); }
  else if (action === 'outline') { toast('Outline view: select View > Slide Sorter for a full slide overview'); }
  else if (action === 'shortcuts') openHelp();
  else if (action === 'tutorial') toast('Use the ribbon tabs to add and format presentation content');
  else if (action === 'feedback') toast('Feedback: export and attach presentation details in the issue tracker');
  else if (action === 'license') toast('Slide Flow is a browser-based presentation editor');
  else if (action === 'version') toast('Slide Flow Presentation Editor 1.0');
  else if (action === 'slideSize') showSlideSize();
  else if (action === 'background') formatSlideBackground();
  else if (action.startsWith('trans')) handleTransition(action);
  else if (action.startsWith('anim')) handleAnimation(action);
  else if (action === 'showBeginning') startSlideshow(0);
  else if (action === 'showCurrent') startSlideshow(store.presentation.currentIndex || 0);
  else if (action === 'presenter') startPresenter();
  else if (action === 'rehearse') toast('Rehearse Timings started');
  else if (action === 'record') startRecording();
  else if (action === 'viewNormal') setView('normal');
  else if (action === 'viewSorter') setView('sorter');
  else if (action === 'viewNotes') setView('notes');
  else if (action === 'viewReading') setView('reading');
  else if (action === 'slideMaster') openSlideMaster();
  else if (action === 'ruler') toggleRulers();
  else if (action === 'grid') toggleGrid();
  else if (action === 'guides') toast(gridOn ? 'Guides enabled' : 'Enable grid snapping');
  else if (action === 'zoomIn') setZoom(Math.min(150, zoom+10));
  else if (action === 'fit') fitSlide();
  else if (action === 'help') openHelp();
  else if (action === 'about') toast('Slide Flow Presentation Editor 1.0');
  else if (action === 'hyperlink') addHyperlink();
  else if (action === 'action') toast('Action button ready: choose an object and add a link');
  else if (action === 'header') toast('Header and footer are available in Notes and export settings');
  else if (action === 'wordart') addWordArt();
  else if (action === 'video' || action === 'audio') insertMedia(action);
  else if (action === 'icons') addIcon();
  else if (action === 'layout') openLayoutGallery();
  else if (action === 'arrange') toast('Use drag and the right panel to arrange selected objects');
  else if (action === 'fill' || action === 'outline') toast('Use the right formatting panel');
  else if (action === 'thesaurus') toast('Thesaurus requires an online provider');
  else if (action === 'animationPane') toast('Animation Pane: animations are attached to selected objects');
  else toast(`${action.replace(/([A-Z])/g,' $1')} is ready`);
}

function attachCanvasEvents() {
  els.canvas.querySelectorAll('.slide-object').forEach((node) => {
    node.onpointerdown = (event) => {
      if (event.button !== 0 || event.target.closest('.handle')) return;
      event.stopPropagation();
      if (node.contentEditable === 'true') return;
      const id = node.dataset.id;
      if (!event.shiftKey) selectedIds = [id];
      else if (!selectedIds.includes(id)) selectedIds.push(id);
      else selectedIds = selectedIds.filter((value) => value !== id);
      renderCanvas();
      renderProperties();
      const object = currentSlide().objects.find(o=>o.id===id);
      if (!object || !selectedIds.includes(id)) return;
      beginObjectDrag(event, selectedIds);
    };
    node.ondblclick=(event)=>{
      event.stopPropagation();
      const object=currentSlide().objects.find(o=>o.id===node.dataset.id);
      if(object?.type==='text'){
        beforeChange();
        node.contentEditable='true';
        node.focus();
        document.execCommand('selectAll',false,null);
        document.getSelection()?.collapseToEnd();
      } else if(object?.type==='picturePlaceholder'){
        replaceImageTarget=object.id;
        $('#imageInput').click();
      }
    };
    node.oninput=()=>{
      const object=currentSlide().objects.find(o=>o.id===node.dataset.id);
      if(object?.type==='text')object.text=node.textContent||'';
    };
    node.onblur=()=>{
      const object=currentSlide().objects.find(o=>o.id===node.dataset.id);
      if(object?.type==='text'&&node.contentEditable==='true'){
        object.text=node.textContent||'';
        node.contentEditable='false';
        store.scheduleAutosave();
        renderAll();
      }
    };
  });
  els.canvas.onpointerdown=(event)=>{
    if(event.target===els.canvas){
      selectedIds=[];
      renderCanvas();
    }
  };
  els.canvas.querySelectorAll('.slide-object.selected').forEach((node)=>{
    ['nw','n','ne','e','se','s','sw','w'].forEach((position)=>{
      const handle=document.createElement('button');
      handle.type='button';
      handle.className=`handle ${position}`;
      handle.setAttribute('aria-label',`Resize ${position.toUpperCase()}`);
      node.appendChild(handle);
      handle.onpointerdown=(event)=>{
        event.stopPropagation();
        const object=currentSlide().objects.find(o=>o.id===node.dataset.id);
        if(object)beginObjectResize(event, object, position);
      };
    });
  });
}

function beginObjectDrag(event, ids) {
  const slide=currentSlide();
  const objects=slide.objects.filter(object=>ids.includes(object.id));
  const startX=event.clientX,startY=event.clientY,scale=zoom/100;
  const origins=objects.map(object=>({object,x:object.x,y:object.y}));
  let changed=false;
  const move=(moveEvent)=>{
    const dx=(moveEvent.clientX-startX)/scale,dy=(moveEvent.clientY-startY)/scale;
    if(!changed&&(Math.abs(dx)>1||Math.abs(dy)>1)){beforeChange();changed=true;}
    if(!changed)return;
    origins.forEach(({object,x,y})=>{
      object.x=Math.round(Math.max(0,Math.min(store.presentation.width-object.w,x+dx)));
      object.y=Math.round(Math.max(0,Math.min(store.presentation.height-object.h,y+dy)));
      const node=els.canvas.querySelector(`[data-id="${object.id}"]`);
      if(node){node.style.left=`${object.x}px`;node.style.top=`${object.y}px`;}
    });
  };
  const finish=()=>{
    window.removeEventListener('pointermove',move);
    window.removeEventListener('pointerup',finish);
    window.removeEventListener('pointercancel',finish);
    if(changed){store.scheduleAutosave();renderThumbnails();renderProperties();}
  };
  window.addEventListener('pointermove',move);
  window.addEventListener('pointerup',finish,{once:true});
  window.addEventListener('pointercancel',finish,{once:true});
}

function beginObjectResize(event, object, position) {
  const startX=event.clientX,startY=event.clientY,scale=zoom/100;
  const {x,y,w,h}=object;
  let changed=false;
  const move=(moveEvent)=>{
    const dx=(moveEvent.clientX-startX)/scale,dy=(moveEvent.clientY-startY)/scale;
    if(!changed&&(Math.abs(dx)>1||Math.abs(dy)>1)){beforeChange();changed=true;}
    if(!changed)return;
    let nextX=x,nextY=y,nextW=w,nextH=h;
    if(position.includes('e'))nextW=Math.max(40,w+dx);
    if(position.includes('s'))nextH=Math.max(40,h+dy);
    if(position.includes('w')){nextW=Math.max(40,w-dx);nextX=x+w-nextW;}
    if(position.includes('n')){nextH=Math.max(40,h-dy);nextY=y+h-nextH;}
    nextW=Math.min(nextW,store.presentation.width-nextX);
    nextH=Math.min(nextH,store.presentation.height-nextY);
    object.x=Math.round(Math.max(0,nextX));
    object.y=Math.round(Math.max(0,nextY));
    object.w=Math.round(Math.max(40,nextW));
    object.h=Math.round(Math.max(40,nextH));
    const node=els.canvas.querySelector(`[data-id="${object.id}"]`);
    if(node){
      node.style.left=`${object.x}px`;
      node.style.top=`${object.y}px`;
      node.style.width=`${object.w}px`;
      node.style.height=`${object.h}px`;
    }
  };
  const finish=()=>{
    window.removeEventListener('pointermove',move);
    window.removeEventListener('pointerup',finish);
    window.removeEventListener('pointercancel',finish);
    if(changed){store.scheduleAutosave();renderAll();}
  };
  window.addEventListener('pointermove',move);
  window.addEventListener('pointerup',finish,{once:true});
  window.addEventListener('pointercancel',finish,{once:true});
}

function findText() {
  const term=window.prompt('Find text');
  if(!term)return;
  let found=false;
  store.presentation.slides.forEach((slide,index)=>{
    slide.objects.forEach((object)=>{
      if(object.type==='text'&&object.text?.toLowerCase().includes(term.toLowerCase())){found=true;object.highlight=true;store.presentation.currentIndex=index;selectedIds=[object.id];}
    });
  });
  renderAll();toast(found?'Text matches selected':'No matches found');
}
function replaceText(){
  const find=window.prompt('Find text');if(!find)return;
  const replace=window.prompt('Replace with','')??'';beforeChange();let count=0;
  store.presentation.slides.forEach(slide=>slide.objects.forEach(object=>{if(object.type==='text'&&object.text?.includes(find)){object.text=object.text.split(find).join(replace);count++;}}));
  renderAll();toast(`Replaced ${count} occurrence${count===1?'':'s'}`);
}
function checkSpelling(){
  const words=[];store.presentation.slides.forEach(slide=>slide.objects.forEach(o=>{if(o.type==='text')words.push(...(o.text||'').split(/\s+/).filter(w=>w.length>8));}));
  toast(words.length?`Found ${words.length} words to review: ${[...new Set(words)].slice(0,5).join(', ')}`:'No unusually long words found');
}
function showStatistics(){
  let text=0,objects=0;store.presentation.slides.forEach(slide=>slide.objects.forEach(o=>{objects++;if(o.type==='text')text+=(o.text||'').split(/\s+/).filter(Boolean).length;}));
  els.properties.innerHTML=`<div class="property-card"><h3>Presentation statistics</h3><div class="property-row"><label>Slides</label><span>${store.presentation.slides.length}</span></div><div class="property-row"><label>Objects</label><span>${objects}</span></div><div class="property-row"><label>Words</label><span>${text}</span></div></div>`;
}
function checkAccessibility(){
  const missing=[];store.presentation.slides.forEach((slide,index)=>slide.objects.forEach(o=>{if(o.type==='image'&&!o.alt)missing.push(`Slide ${index+1}: image missing alt text`);}));toast(missing.length?missing.join('; '):'No obvious accessibility issues found');
}
function addComment(){
  if(!selectedIds.length){toast('Select an object before adding a comment');return;}
  const text=window.prompt('Comment');if(!text)return;beforeChange();const object=getSelection()[0];object.comment={text,createdAt:new Date().toISOString(),resolved:false};renderAll();toast('Comment added');
}
function showSlideSize(){
  els.backstage.hidden=false;renderBackstage('settings');
}
function formatSlideBackground(){
  els.properties.scrollIntoView?.();$('#backgroundColor')?.focus();
}
function addHyperlink(){
  if(!selectedIds.length){toast('Select an object first');return;}const url=window.prompt('Link URL or slide number (for example 2)');if(!url)return;beforeChange();const object=getSelection()[0];object.link=url;renderAll();toast('Link added');
}
function addWordArt(){
  beforeChange();const object={id:crypto.randomUUID(),type:'text',x:300,y:260,w:680,h:170,text:'WordArt',fontSize:64,fontFamily:'Georgia',color:'#4472c4',bold:true,align:'center',rotation:-8,animation:null};currentSlide().objects.push(object);selectedIds=[object.id];renderAll();
}
function insertMedia(type){
  const input=document.createElement('input');input.type='file';input.accept=type==='video'?'video/*':'audio/*';input.onchange=()=>{const file=input.files[0];if(!file)return;const reader=new FileReader();reader.onload=()=>{beforeChange();const object={id:crypto.randomUUID(),type:type,x:420,y:230,w:440,h:260,src:reader.result,name:file.name,controls:true,autoplay:false,volume:100,rotation:0,animation:null};currentSlide().objects.push(object);selectedIds=[object.id];renderAll();};reader.readAsDataURL(file);};input.click();
}
function addIcon(){
  beforeChange();const object={id:crypto.randomUUID(),type:'text',x:520,y:260,w:240,h:200,text:'✦',fontSize:120,fontFamily:'Segoe UI Symbol',color:'#4472c4',align:'center',rotation:0,animation:null};currentSlide().objects.push(object);selectedIds=[object.id];renderAll();
}

function handleTransition(action) {
  const map={transNone:'none',transFade:'fade',transPush:'push',transWipe:'wipe',transSplit:'split',transReveal:'reveal',transFlash:'flash',transCover:'cover',transUncover:'uncover',transMorph:'morph',transPreview:'preview'};
  if(action==='transPreview'){playSlideTransition(currentSlide().transition?.type || 'none');return;}
  if(action==='transDuration'){const value=Number(window.prompt('Duration in seconds','0.5'));if(value>=0){beforeChange();currentSlide().transition.duration=value;toast(`Duration set to ${value}s`);}return;}
  if(action==='transSound'){const sound=window.prompt('Sound file name or leave blank','');beforeChange();currentSlide().transition.sound=sound||null;return;}
  if(action==='transClick'){beforeChange();currentSlide().transition.advanceOnClick=currentSlide().transition.advanceOnClick===false;toast(`Advance on click ${currentSlide().transition.advanceOnClick?'enabled':'disabled'}`);return;}
  if(action==='transAuto'){const value=Number(window.prompt('Automatically advance after seconds (0 disables)','0'));if(Number.isFinite(value)&&value>=0){beforeChange();currentSlide().transition.advanceAfter=value;toast(value?`Auto advance set to ${value}s`:'Auto advance disabled');}return;}
  beforeChange();currentSlide().transition.type=map[action]||'none';renderProperties();
  if(map[action]==='none')toast('No transition applied');
  else{toast(`${map[action]} transition applied`);playSlideTransition(map[action]);}
}

function getTransitionKeyframes(type, direction=1) {
  const transitions = {
    fade:[{opacity:0},{opacity:1}],
    push:[{opacity:.7,transform:`translateX(${direction*7}%)`},{opacity:1,transform:'translateX(0)'}],
    wipe:direction>0?[{clipPath:'inset(0 100% 0 0)'},{clipPath:'inset(0 0 0 0)'}]:[{clipPath:'inset(0 0 0 100%)'},{clipPath:'inset(0 0 0 0)'}],
    split:[{clipPath:'inset(50% 0)'},{clipPath:'inset(0 0)'}],
    reveal:[{clipPath:'circle(0% at 50% 50%)'},{clipPath:'circle(75% at 50% 50%)'}],
    cover:[{transform:`translateY(${direction*100}%)`},{transform:'translateY(0)'}],
    uncover:[{opacity:0,transform:'scale(.96)'},{opacity:1,transform:'scale(1)'}],
    flash:[{opacity:0},{opacity:1,offset:.35},{opacity:.65,offset:.55},{opacity:1}],
    morph:[{opacity:0,transform:'scale(.96)'},{opacity:1,transform:'scale(1)'}]
  };
  return transitions[type] || null;
}

function playSlideTransition(type=currentSlide().transition?.type || 'none') {
  if (type === 'none') { toast('Select a transition to preview'); return; }
  if (matchMedia('(prefers-reduced-motion: reduce)').matches) { toast('Motion is disabled by your system preference'); return; }
  const keyframes = getTransitionKeyframes(type);
  if (!keyframes || typeof els.canvasWrap.animate !== 'function') {
    toast(`Preview unavailable for ${type}`);
    return;
  }
  const duration = Number(currentSlide().transition?.duration);
  els.canvasWrap.getAnimations().forEach((animation) => animation.cancel());
  els.canvasWrap.animate(keyframes, {
    duration:Math.max(120,(Number.isFinite(duration) ? duration : 0.5)*1000),
    easing:'cubic-bezier(.22,.75,.2,1)'
  });
}

function handleAnimation(action) {
  if(!selectedIds.length){toast('Select an object first');return;}
  const object=getSelection()[0];
  if(action==='animPreview'){previewObjectAnimation(object);return;}
  if(action==='animPane'){els.properties.innerHTML=`<div class="property-card"><h3>Animation Pane</h3>${currentSlide().objects.filter(o=>o.animation).map((o,i)=>`<div class="property-row"><span>${i+1}. ${o.type}</span><button data-remove-animation="${o.id}">Remove</button></div>`).join('')||'<div class="property-row"><span>No animations yet</span></div>'}</div>`;els.properties.querySelectorAll('[data-remove-animation]').forEach(b=>b.onclick=()=>{beforeChange();const o=currentSlide().objects.find(x=>x.id===b.dataset.removeAnimation);if(o)o.animation=null;renderAll();});return;}
  const map={animAppear:'appear',animFade:'fade',animFly:'fly-in',animZoom:'zoom',animPulse:'pulse',animSpin:'spin',animDisappear:'disappear',animFadeOut:'fade-out'};
  beforeChange();object.animation={type:map[action]||'appear',start:'click',duration:0.6,delay:0,repeat:1};
  renderAll();previewObjectAnimation(object);
}

function previewObjectAnimation(object){
  const node=els.canvas.querySelector(`[data-id="${object.id}"]`);
  if(!node){toast('Preview unavailable');return;}
  const type=object.animation?.type||'fade';
  node.animate(type==='zoom'||type==='fly-in'?[{opacity:0,transform:`${type==='zoom'?`scale(.2)`:''} translateY(30px)`},{opacity:1,transform:'scale(1) translateY(0)'}]:[{opacity:.15},{opacity:1}],{duration:600,easing:'ease-out'});
}

function setView(name){
  view=name;
  if(name==='sorter'){els.canvas.className='sorter-grid';const slide=currentSlide();els.canvas.innerHTML=store.presentation.slides.map((s,i)=>`<div class="sorter-slide ${i===(store.presentation.currentIndex||0)?'selected':''}" data-sort-index="${i}">${s.objects.map(renderObject).join('')}</div>`).join('');els.canvas.querySelectorAll('.sorter-slide').forEach(n=>n.onclick=()=>setCurrentIndex(Number(n.dataset.sortIndex)));return;}
  els.canvas.className='slide-canvas'+(gridOn?' grid-on':'')+(rulerOn?' rulers-on':'');
  renderCanvas();
  toast(`${name[0].toUpperCase()+name.slice(1)} view`);
}

function setZoom(value){
  zoom=Math.max(1,Math.min(maxFitZoom(),value));renderCanvas();
}
function maxFitZoom(){
  const width=store.presentation.width||1280;
  const height=store.presentation.height||720;
  return Math.max(1,Math.min(100,Math.floor(Math.min((els.canvasScroll.clientWidth-32)/width,(els.canvasScroll.clientHeight-32)/height)*100)));
}
function fitSlide(showToast=true){setZoom(maxFitZoom());if(showToast)toast('Slide fitted to window');}
function toggleGrid(){gridOn=!gridOn;els.canvas.classList.toggle('grid-on',gridOn);toast(gridOn?'Gridlines shown':'Gridlines hidden');}
function toggleRulers(){rulerOn=!rulerOn;$('#canvasScroll').classList.toggle('rulers-on',rulerOn);toast(rulerOn?'Rulers shown':'Rulers hidden');}

function openBackstage(){
  backdropOpen=true;els.backstage.hidden=false;els.backstage.innerHTML=`
    <div class="backstage-layout"><nav class="backstage-nav">
      <button data-back="back">← Back</button><button data-bmenu="new" class="active">New</button><button data-bmenu="open">Open</button><button data-bmenu="recent">Recent</button>
      <button data-bmenu="save">Save</button><button data-bmenu="saveAs">Save As</button><button data-bmenu="export">Export</button>
      <button data-bmenu="print">Print</button><button data-bmenu="share">Share</button><button data-bmenu="properties">Presentation Properties</button><button data-bmenu="settings">Settings</button>
    </nav><div class="backstage-content" id="backstageContent"></div></div>`;
  els.backstage.querySelector('[data-back]').onclick=closeBackstage;
  els.backstage.querySelectorAll('[data-bmenu]').forEach(b=>b.onclick=()=>renderBackstage(b.dataset.bmenu));
  renderBackstage('new');
}
function closeBackstage(){backdropOpen=false;els.backstage.hidden=true;}
function renderBackstage(menu){
  const content=$('#backstageContent');if(!content)return;
  els.backstage.querySelectorAll('[data-bmenu]').forEach(b=>b.classList.toggle('active',b.dataset.bmenu===menu));
  if(menu==='new')content.innerHTML=`<h1>New Presentation</h1><div class="backstage-actions"><button class="backstage-action" data-new="blank"><strong>Blank Presentation</strong><span>Start with a clean widescreen slide</span></button><button class="backstage-action" data-new="office"><strong>Office</strong><span>Professional business theme</span></button><button class="backstage-action" data-new="modern"><strong>Modern</strong><span>Clean visual theme</span></button></div>`;
  else if(menu==='open')content.innerHTML=`<h1>Open</h1><div class="backstage-actions"><button class="backstage-action" id="openFileBtn"><strong>Browse</strong><span>Open a .powr or .json presentation</span></button></div>`;
  else if(menu==='save')content.innerHTML=`<h1>Save</h1><div class="backstage-actions"><button class="backstage-action" id="saveBtn"><strong>Save</strong><span>Save an editable .powr file</span></button><button class="backstage-action" id="saveCopyBtn"><strong>Save a Copy</strong><span>Download a separate copy</span></button></div>`;
  else if(menu==='saveAs')content.innerHTML=`<h1>Save As</h1><div class="property-row" style="max-width:500px"><label>File name</label><input id="saveName" value="${store.presentation.name}"></div><button class="backstage-action" id="saveAsBtn" style="margin-top:12px">Save presentation</button>`;
  else if(menu==='recent')content.innerHTML=`<h1>Recent Presentations</h1><div class="backstage-actions"><button class="backstage-action" id="recoverBtn"><strong>Recovered presentation</strong><span>Open the latest local autosave</span></button></div>`;
  else if(menu==='export')content.innerHTML=`<h1>Export</h1><div class="backstage-actions"><button class="backstage-action" id="exportPptx"><strong>PowerPoint (.pptx)</strong><span>Editable slides and speaker notes</span></button><button class="backstage-action" id="exportJson"><strong>Presentation (.powr)</strong><span>Editable Slide Flow presentation</span></button><button class="backstage-action" id="exportPdf"><strong>PDF</strong><span>Print to PDF with browser dialog</span></button><button class="backstage-action" id="exportHtml"><strong>HTML</strong><span>Standalone slideshow file</span></button><button class="backstage-action" id="exportPng"><strong>PNG</strong><span>Save the current slide as an image</span></button></div>`;
  else if(menu==='print')content.innerHTML=`<h1>Print</h1><button class="backstage-action" id="printBtn"><strong>Print Presentation</strong><span>Print slides or save as PDF</span></button>`;
  else if(menu==='share')content.innerHTML=`<h1>Share</h1><div class="backstage-actions"><button class="backstage-action" id="shareLink"><strong>Copy share link</strong><span>Copies the current app URL</span></button><button class="backstage-action" id="downloadShare"><strong>Download presentation</strong><span>Send the editable file to another user</span></button></div>`;
  else if(menu==='properties')content.innerHTML=`<h1>Presentation Properties</h1><div class="property-row" style="max-width:500px"><label>Title</label><input id="propertyTitle" value="${store.presentation.name}"></div><div class="property-row" style="max-width:500px"><label>Created</label><input value="${new Date(store.presentation.createdAt).toLocaleString()}\" readonly></div><div class="property-row" style="max-width:500px"><label>Updated</label><input value="${new Date(store.presentation.updatedAt).toLocaleString()}\" readonly></div>`;
  else if(menu==='settings')content.innerHTML=`<h1>Settings</h1><div class="property-card" style="max-width:600px"><h3>Appearance</h3><div class="property-row"><label>Theme</label><select id="uiTheme"><option value="light" ${document.body.classList.contains('dark')?'':'selected'}>Light</option><option value="dark" ${document.body.classList.contains('dark')?'selected':''}>Dark</option></select></div><div class="property-row"><label>Autosave</label><select id="autosaveInterval"><option>700 ms</option><option>5 seconds</option><option>30 seconds</option></select></div><div class="property-row"><label>Default font</label><select><option>Aptos</option><option>Arial</option><option>Calibri</option></select></div></div><div class="property-card" style="max-width:600px"><h3>TarakshGPT</h3><p>Your presentation assistant. Provider credentials are managed securely.</p></div>`;
  bindBackstage(menu);
}

function downloadBlob(blob, filename) {
  if (!(blob instanceof Blob)) throw new Error('The export did not produce a downloadable file.');
  const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=filename;a.hidden=true;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);
}
async function exportPptx(){
  try {
    toast('Preparing PowerPoint file…');
    const pptx=await createPresentationPptx(store.presentation);
    const blob=await pptx.write({outputType:'blob'});
    const filename=`${store.presentation.name||'Presentation'}.pptx`;
    downloadBlob(blob,filename);
    toast('PowerPoint download started');
  } catch(error) {
    console.error('PowerPoint export failed',error);
    toast(`PowerPoint export failed: ${error.message}`);
  }
}
function savePresentation(rename=false){
  const name=rename?$('#saveName')?.value?.trim():store.presentation.name;
  if(name)store.presentation.name=name;
  els.title.textContent=name||'Presentation';
  store.autosave();
  downloadBlob(new Blob([store.exportJSON()],{type:'application/json'}),`${name||'Presentation'}.powr`);
  toast('Presentation saved');
}
function openPresentationFile(file){
  if(!file)return;
  const reader=new FileReader();
  reader.onload=()=>{try{const presentation=JSON.parse(reader.result);if(!presentation.slides||!Array.isArray(presentation.slides))throw new Error('Invalid presentation');beforeChange();store.presentation=presentation;store.presentation.currentIndex=0;selectedIds=[];els.title.textContent=presentation.name||file.name.replace(/\.[^.]+$/,'');closeBackstage();renderAll();toast('Presentation opened');}catch(error){toast(error.message);}};
  reader.readAsText(file);
}

function bindBackstage(menu){
  contentHandlers();
  $('[data-new]')?.forEach?.(()=>{});
  document.querySelectorAll('[data-new]').forEach(b=>b.onclick=()=>{
    beforeChange();
    store.presentation=store.createPresentation();store.presentation.name=b.dataset.new==='blank'?'Presentation1':`${b.dataset.new} Presentation`;
    if(b.dataset.new==='office')applyTheme('Office');if(b.dataset.new==='modern')applyTheme('Modern Blue');
    closeBackstage();renderAll();
  });
  $('#openFileBtn')?.addEventListener('click',()=>$('#openInput').click());
  $('#saveBtn')?.addEventListener('click',()=>savePresentation());
  $('#saveCopyBtn')?.addEventListener('click',()=>savePresentation());
  $('#saveAsBtn')?.addEventListener('click',()=>savePresentation(true));
  $('#recoverBtn')?.addEventListener('click',()=>{const recovered=store.loadRecovery();if(!recovered){toast('No recovery copy found');return;}beforeChange();store.presentation=recovered;closeBackstage();renderAll();toast('Recovered presentation opened');});
  $('#exportJson')?.addEventListener('click',()=>savePresentation());
  $('#exportPptx')?.addEventListener('click',exportPptx);
  $('#exportPdf')?.addEventListener('click',()=>{closeBackstage();setTimeout(()=>window.print(),100);});
  $('#exportHtml')?.addEventListener('click',exportHTML);
  $('#exportPng')?.addEventListener('click',exportCurrentImage);
  $('#printBtn')?.addEventListener('click',()=>window.print());
  $('#shareLink')?.addEventListener('click',()=>navigator.clipboard?.writeText(location.href).then(()=>toast('App link copied')).catch(()=>toast(location.href)));
  $('#downloadShare')?.addEventListener('click',()=>savePresentation());
  $('#propertyTitle')?.addEventListener('change',(event)=>{beforeChange();store.presentation.name=event.target.value;els.title.textContent=event.target.value;});
  $('#uiTheme')?.addEventListener('change',(event)=>setUiTheme(event.target.value));
}
function contentHandlers(){}

function exportHTML(){
  const slideWidth=store.presentation.width||1280;
  const slideHeight=store.presentation.height||720;
  const slides=store.presentation.slides.map((slide,index)=>{
    const objects=slide.objects.map((object)=>{
      const position=`left:${object.x/slideWidth*100}%;top:${object.y/slideHeight*100}%;width:${object.w/slideWidth*100}%;height:${object.h/slideHeight*100}%;`;
      if(object.type==='text')return `<div style="position:absolute;${position}font-size:${object.fontSize||24}px;color:${object.color||'#222'};text-align:${object.align||'left'};font-weight:${object.bold?'700':'400'};white-space:pre-wrap">${escapeHTML(object.text)}</div>`;
      if(object.type==='image')return `<img src="${object.src}" alt="${escapeHTML(object.alt||'')}" style="position:absolute;${position}object-fit:${object.fit||'contain'}">`;
      if(object.type==='shape')return `<div style="position:absolute;${position}background:${object.fill||'#4472c4'}"></div>`;
      return '';
    }).join('');
    return `<section class="slide ${index===0?'active':''}" style="background:${slide.background?.color||'#fff'}">${objects}</section>`;
  }).join('');
  const html=`<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><style>*{box-sizing:border-box}body{margin:0;background:#111;overflow:hidden}.slide{position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);width:min(100vw,${slideWidth/slideHeight*100}vh);aspect-ratio:${slideWidth}/${slideHeight};display:none;overflow:hidden}.slide.active{display:block}</style></head><body>${slides}<script>let i=0,s=[...document.querySelectorAll('.slide')];addEventListener('keydown',e=>{if(e.key==='ArrowRight'||e.key===' '){s[i].classList.remove('active');i=Math.min(i+1,s.length-1);s[i].classList.add('active')}if(e.key==='ArrowLeft'||e.key==='Escape'){s[i].classList.remove('active');i=Math.max(i-1,0);s[i].classList.add('active')}});<\\/script></body></html>`;
  downloadBlob(new Blob([html],{type:'text/html'}),`${store.presentation.name}.html`);toast('HTML presentation exported');
}
async function exportCurrentImage(){
  try {
    const width=store.presentation.width||1280;
    const height=store.presentation.height||720;
    const canvas=document.createElement('canvas');canvas.width=width;canvas.height=height;const ctx=canvas.getContext('2d');
    if(!ctx)throw new Error('Canvas rendering is unavailable.');
    const slide=currentSlide();
    ctx.fillStyle=slide.background?.color||'#fff';ctx.fillRect(0,0,width,height);
    if(slide.background?.type==='image'&&slide.background.src){
      const background=new Image();
      await new Promise((resolve,reject)=>{background.onload=resolve;background.onerror=()=>reject(new Error('The slide background image could not be loaded.'));background.src=slide.background.src;});
      ctx.drawImage(background,0,0,width,height);
    }
    for(const object of slide.objects){
      ctx.save();ctx.translate(object.x+object.w/2,object.y+object.h/2);ctx.rotate((object.rotation||0)*Math.PI/180);ctx.translate(-(object.x+object.w/2),-(object.y+object.h/2));
      if(object.type==='shape'){ctx.fillStyle=object.fill||'#4472c4';ctx.fillRect(object.x,object.y,object.w,object.h);}
      if(object.type==='text'){
        ctx.fillStyle=object.color||'#222';ctx.textAlign=object.align||'left';ctx.textBaseline='top';ctx.font=`${object.bold?'bold ':''}${object.fontSize||24}px ${object.fontFamily||'Arial'}`;
        const lineHeight=(object.fontSize||24)*1.2;
        const textX=object.align==='center'?object.x+object.w/2:object.align==='right'?object.x+object.w:object.x;
        const lines=String(object.text||'').split('\n');
        let lineY=object.y;
        for(const paragraph of lines){
          const words=paragraph.split(/\s+/);let line='';
          for(const word of words){
            const next=line?`${line} ${word}`:word;
            if(line&&ctx.measureText(next).width>object.w){ctx.fillText(line,textX,lineY,object.w);line=word;lineY+=lineHeight;}
            else line=next;
          }
          if(line)ctx.fillText(line,textX,lineY,object.w);
          lineY+=lineHeight;
          if(lineY>object.y+object.h)break;
        }
      }
      if(object.type==='image'&&object.src){
        const image=new Image();
        await new Promise((resolve,reject)=>{image.onload=resolve;image.onerror=()=>reject(new Error('An image could not be loaded for PNG export.'));image.src=object.src;});
        const scale=object.fit==='cover'?Math.max(object.w/image.naturalWidth,object.h/image.naturalHeight):Math.min(object.w/image.naturalWidth,object.h/image.naturalHeight);
        const drawW=image.naturalWidth*scale,drawH=image.naturalHeight*scale;
        const drawX=object.x+(object.w-drawW)/2,drawY=object.y+(object.h-drawH)/2;
        ctx.save();ctx.beginPath();ctx.rect(object.x,object.y,object.w,object.h);ctx.clip();ctx.drawImage(image,drawX,drawY,drawW,drawH);ctx.restore();
      }
      if(object.type==='picturePlaceholder'){
        ctx.fillStyle='#f3f6f9';ctx.fillRect(object.x,object.y,object.w,object.h);
        ctx.strokeStyle='#829bb1';ctx.setLineDash([8,6]);ctx.strokeRect(object.x,object.y,object.w,object.h);ctx.setLineDash([]);
        ctx.fillStyle='#486176';ctx.textAlign='center';ctx.textBaseline='middle';ctx.font='18px Arial';
        ctx.fillText('Add a picture',object.x+object.w/2,object.y+object.h/2,object.w-16);
      }
      if(object.type==='video'||object.type==='audio'){
        ctx.fillStyle=object.type==='video'?'#202020':'#f2f4f7';ctx.fillRect(object.x,object.y,object.w,object.h);
        ctx.fillStyle=object.type==='video'?'#fff':'#3e4d5e';ctx.textAlign='center';ctx.textBaseline='middle';ctx.font='18px Arial';
        ctx.fillText(object.type==='video'?'Video':'Audio',object.x+object.w/2,object.y+object.h/2,object.w-16);
      }
      if(object.type==='table'){
        const rows=Math.max(1,Number(object.rows)||1),cols=Math.max(1,Number(object.cols)||1),cellW=object.w/cols,cellH=object.h/rows;
        for(let row=0;row<rows;row++)for(let col=0;col<cols;col++){
          const x=object.x+col*cellW,y=object.y+row*cellH;
          ctx.fillStyle=row===0?(object.headerFill||'#4472c4'):(object.fill||'#fff');ctx.fillRect(x,y,cellW,cellH);
          ctx.strokeStyle=object.border||'#b8c2cf';ctx.strokeRect(x,y,cellW,cellH);
          ctx.fillStyle=row===0?'#fff':object.textColor||'#222';ctx.font=`${row===0?'bold ':''}${Math.max(10,Math.min(18,cellH*.28))}px Arial`;ctx.textAlign='left';ctx.textBaseline='middle';
          ctx.fillText(String(object.data?.[row]?.[col]||''),x+5,y+cellH/2,Math.max(0,cellW-10));
        }
      }
      if(object.type==='chart'){
        const values=Array.isArray(object.values)?object.values.map(Number).filter(Number.isFinite):[];
        const max=Math.max(1,...values),slot=object.w/Math.max(values.length,1),base=object.y+object.h*.82;
        ctx.fillStyle=object.color||'#4472c4';ctx.font='bold 20px Arial';ctx.textAlign='center';ctx.fillText(object.title||'Chart',object.x+object.w/2,object.y+4,object.w);
        values.forEach((value,index)=>{
          const barH=Math.max(0,value)/max*object.h*.58;
          ctx.fillRect(object.x+index*slot+slot*.225,base-barH,slot*.55,barH);
          ctx.fillStyle='#333';ctx.font='12px Arial';ctx.fillText(String(object.labels?.[index]||''),object.x+index*slot,base+4,slot);
          ctx.fillStyle=object.color||'#4472c4';
        });
      }
      ctx.restore();
    }
    canvas.toBlob((blob)=>{
      if(!blob){toast('PNG export failed: the browser could not encode the slide');return;}
      try { downloadBlob(blob,`${store.presentation.name}-slide-${(store.presentation.currentIndex||0)+1}.png`);toast('Current slide exported as PNG'); }
      catch(error){console.error('PNG export failed',error);toast(`PNG export failed: ${error.message}`);}
    },'image/png');
  } catch(error) {
    console.error('PNG export failed',error);
    toast(`PNG export failed: ${error.message}`);
  }
}

function startSlideshow(startIndex=0){
  const host=document.createElement('div');
  host.id='slideshow';
  host.style.cssText='position:fixed;inset:0;z-index:5000;background:#111;color:white;display:flex;align-items:center;justify-content:center';
  let index=startIndex, previousIndex=null, autoTimer=null;
  const render=()=>{
    const slide=store.presentation.slides[index];
    const scale=Math.min(innerWidth/store.presentation.width,innerHeight/store.presentation.height);
    host.innerHTML=`<div style="width:${store.presentation.width*scale}px;height:${store.presentation.height*scale}px;position:relative;background:${slide.background?.color||'#fff'};overflow:hidden">${slide.objects.map(object=>{
      const style=`position:absolute;left:${object.x*scale}px;top:${object.y*scale}px;width:${object.w*scale}px;height:${object.h*scale}px;transform:rotate(${object.rotation||0}deg)`;
      if(object.type==='text')return `<div style="${style};font-size:${(object.fontSize||24)*scale}px;color:${object.color||'#222'};text-align:${object.align||'left'};white-space:pre-wrap">${escapeHTML(object.text)}</div>`;
      if(object.type==='shape')return `<div style="${style};background:${object.fill||'#4472c4'};border:${object.outlineWidth||2}px solid ${object.outline||'#2f5597'}"></div>`;
      if(object.type==='image')return `<img src="${object.src}" style="${style};object-fit:contain">`;
      if(object.type==='chart')return `<div style="${style};background:#fff;color:#222;padding:10px"><strong>${escapeHTML(object.title)}</strong></div>`;
      if(object.type==='video')return `<video src="${object.src}" controls style="${style};object-fit:contain"></video>`;
      if(object.type==='audio')return `<audio src="${object.src}" controls style="${style}"></audio>`;
      return '';
    }).join('')}<div id="slideshowControls" style="position:absolute;right:12px;bottom:12px;display:flex;gap:6px"><button data-ss="prev">←</button><button data-ss="next">→</button><button data-ss="exit">Esc</button></div></div>`;
    const frame=host.firstElementChild;
    const direction=previousIndex===null||index>=previousIndex?1:-1;
    if(previousIndex!==null&&slide.transition?.type&&slide.transition.type!=='none'&&!matchMedia('(prefers-reduced-motion: reduce)').matches){
      const keyframes=getTransitionKeyframes(slide.transition.type,direction);
      if(keyframes)frame.animate(keyframes,{duration:Math.max(120,(slide.transition.duration||.5)*1000),easing:'cubic-bezier(.22,.75,.2,1)'});
    }
    previousIndex=index;
    const objects=host.querySelectorAll('[style*="position: absolute"], [style*="position:absolute"]');
    objects.forEach((node,i)=>{const animation=slide.objects[i]?.animation;if(animation){node.animate([{opacity:0},{opacity:1}],{duration:(animation.duration||.6)*1000,delay:(animation.delay||0)*1000,easing:'ease-out'});}});
    host.querySelectorAll('[data-ss]').forEach(button=>button.onclick=(event)=>{event.stopPropagation();if(button.dataset.ss==='prev')navigate(-1);if(button.dataset.ss==='next')navigate(1);if(button.dataset.ss==='exit')close();});
    clearTimeout(autoTimer);
    if(slide.transition?.advanceAfter>0)autoTimer=setTimeout(()=>navigate(1),slide.transition.advanceAfter*1000);
  };
  const navigate=(delta)=>{
    const next=Math.max(0,Math.min(store.presentation.slides.length-1,index+delta));if(next===index&&delta>0)return close();index=next;render();
  };
  const close=()=>{clearTimeout(autoTimer);host.remove();document.onkeydown=null;document.onmousedown=null;};
  document.body.appendChild(host);render();
  host.requestFullscreen?.().catch(()=>{});
  document.onkeydown=(event)=>{
    if(event.key==='Escape'||event.key==='End')close();
    if(event.key==='ArrowRight'||event.key==='PageDown'||event.key===' ')navigate(1);
    if(event.key==='ArrowLeft'||event.key==='PageUp'||event.key==='Backspace')navigate(-1);
    if(event.key==='b'||event.key==='B'){host.style.background='#000';host.querySelector(':scope > div')?.replaceWith(document.createElement('div'));}
  };
  document.onmousedown=(event)=>{if(event.button===0&&!event.target.closest('[data-ss]')&&store.presentation.slides[index].transition?.advanceOnClick!==false)navigate(1);};
}

function startPresenter(){
  startSlideshow(store.presentation.currentIndex||0);
  toast('Presenter view opened in slideshow mode');
}

async function startRecording(){
  if(!navigator.mediaDevices?.getUserMedia){toast('Recording is not supported by this browser');return;}
  try{
    const stream=await navigator.mediaDevices.getUserMedia({audio:true,video:false});
    const recorder=new MediaRecorder(stream);const chunks=[];
    recorder.ondataavailable=e=>chunks.push(e.data);
    recorder.onstop=()=>{const blob=new Blob(chunks,{type:recorder.mimeType||'audio/webm'});downloadBlob(blob,`${store.presentation.name}-narration.webm`);stream.getTracks().forEach(track=>track.stop());toast('Narration recorded and downloaded');};
    recorder.start();toast('Recording started — press OK to stop',0);
    window.prompt('Narration recording. Click OK to stop.');
    recorder.stop();
  }catch(error){toast('Microphone permission was not granted');}
}

function openSlideMaster(){
  els.properties.innerHTML=`<div class="property-card"><h3>Slide Master</h3><div class="property-row"><label>Font</label><select id="masterFont">${['Aptos','Arial','Georgia','Verdana'].map(f=>`<option>${f}</option>`).join('')}</select></div><div class="property-row"><label>Accent</label><input id="masterColor" type="color" value="${store.presentation.theme.accent}"></div><div class="property-row"><button id="applyMaster">Apply to slides</button></div></div>`;
  $('#applyMaster')?.addEventListener('click',()=>{beforeChange();store.presentation.theme.font=$('#masterFont').value;store.presentation.theme.accent=$('#masterColor').value;store.presentation.slides.forEach(slide=>slide.objects.forEach(o=>{if(o.type==='text')o.fontFamily=store.presentation.theme.font;}));renderAll();toast('Slide master applied');});
}
function openHelp(){
  els.properties.innerHTML=`<div class="property-card"><h3>Keyboard shortcuts</h3><div class="property-row"><label>New slide</label><span>Ctrl+M</span></div><div class="property-row"><label>Save</label><span>Ctrl+S</span></div><div class="property-row"><label>Slideshow</label><span>F5</span></div><div class="property-row"><label>Undo</label><span>Ctrl+Z</span></div><div class="property-row"><label>Redo</label><span>Ctrl+Y</span></div></div>`;
}

function openContextMenu(event){
  const canvas=event.target.closest('.slide-canvas');
  if(!canvas)return;
  event.preventDefault();
  const node=event.target.closest('.slide-object');
  if(node)selectedIds=[node.dataset.id];
  else selectedIds=[];
  renderCanvas();
  const object=getSelection()[0];
  const common=[
    ['cut','✂ Cut'],['copy','▢ Copy'],['paste','▣ Paste'],['duplicate','⧉ Duplicate'],['delete','⌫ Delete']
  ];
  const objectActions=object?.type==='text'
    ?[['edit','T Edit Text'],['bold','B Bold'],['italic','I Italic'],['underline','U Underline'],['font','A Font Size…'],['align','↔ Text Alignment…'],['comment','＋ New Comment']]
    :object?.type==='image'||object?.type==='picturePlaceholder'
      ?[['replaceImage','▧ Change Picture…'],['altText','▤ Edit Alt Text…'],['fitImage','⌗ Fit / Crop'],['link','↗ Add Hyperlink…'],['comment','＋ New Comment']]
      :object
        ?[['fill','◉ Shape Fill…'],['outline','◇ Shape Outline…'],['link','↗ Add Hyperlink…'],['comment','＋ New Comment']]
        :[['addText','T Add Text Box'],['addShape','▱ Add Shape'],['addImage','▧ Insert Picture'],['addTable','▦ Insert Table'],['newSlide','⊞ New Slide']];
  const arrange=object?[['bring','⬆ Bring to Front'],['send','⬇ Send to Back'],['format','⚙ Format Object']]:[];
  const rows=[...common,...objectActions,...arrange];
  els.contextMenu.innerHTML=rows.map(([command,label],index)=>`${index===5||index===5+objectActions.length?'<hr>':''}<button type="button" data-cmd="${command}">${label}</button>`).join('');
  els.contextMenu.hidden=false;
  const rect=els.contextMenu.getBoundingClientRect();
  els.contextMenu.style.left=`${Math.max(8,Math.min(event.clientX,innerWidth-rect.width-8))}px`;
  els.contextMenu.style.top=`${Math.max(8,Math.min(event.clientY,innerHeight-rect.height-8))}px`;
  els.contextMenu.querySelectorAll('[data-cmd]').forEach(button=>button.onclick=()=>runContextCommand(button.dataset.cmd));
}

function runContextCommand(command){
  const object=getSelection()[0];
  els.contextMenu.hidden=true;
  if(command==='cut')return cutSelection();
  if(command==='copy')return copySelection();
  if(command==='paste')return pasteSelection();
  if(command==='duplicate')return duplicateSelection();
  if(command==='delete')return deleteSelection();
  if(command==='addText')return addText();
  if(command==='addShape')return addShape();
  if(command==='addImage')return $('#imageInput').click();
  if(command==='addTable')return addTable();
  if(command==='newSlide')return addSlide();
  if(command==='comment')return addComment();
  if(command==='format'){
    rightOpen=true;
    els.workspace.classList.remove('right-closed');
    renderProperties();
    return;
  }
  if(command==='edit'&&object?.type==='text'){
    beforeChange();
    const node=els.canvas.querySelector(`[data-id="${object.id}"]`);
    if(node){node.contentEditable='true';node.focus();}
    return;
  }
  if(command==='bold'||command==='italic'||command==='underline'){
    beforeChange();
    const key=command;
    object[key]=!object[key];
    return renderAll();
  }
  if(command==='font'){
    const size=Number(window.prompt('Font size',String(object.fontSize||24)));
    if(size>=8&&size<=144){beforeChange();object.fontSize=size;renderAll();}
    return;
  }
  if(command==='align'){
    const align=window.prompt('Text alignment: left, center, or right',object.align||'left');
    if(['left','center','right'].includes(align)){beforeChange();object.align=align;renderAll();}
    return;
  }
  if(command==='replaceImage'){
    replaceImageTarget=object.id;
    $('#imageInput').click();
    return;
  }
  if(command==='altText'){
    const alt=window.prompt('Describe this picture',object.alt||'');
    if(alt!==null){beforeChange();object.alt=alt;renderAll();}
    return;
  }
  if(command==='fitImage'){
    beforeChange();object.fit=object.fit==='cover'?'contain':'cover';renderAll();
    return;
  }
  if(command==='fill'||command==='outline'){
    const key=command==='fill'?'fill':'outline';
    const value=window.prompt(`${command==='fill'?'Fill':'Outline'} color`,object[key]||'#4472c4');
    if(value){beforeChange();object[key]=value;renderAll();}
    return;
  }
  if(command==='link'){
    const url=window.prompt('Enter a URL or slide number');
    if(url){beforeChange();object.link=url;renderAll();}
    return;
  }
  if(command==='bring'||command==='send'){
    beforeChange();
    const objects=currentSlide().objects;
    const index=objects.findIndex(item=>item.id===object.id);
    objects.splice(index,1);
    command==='bring'?objects.push(object):objects.unshift(object);
    renderAll();
  }
}
document.addEventListener('contextmenu',openContextMenu);
document.addEventListener('click',(event)=>{
  if(!event.target.closest('.context-menu'))els.contextMenu.hidden=true;
  if(event.target===els.layoutGallery)closeLayoutGallery();
  const action=event.target.closest('[data-selection-action]')?.dataset.selectionAction;
  if(!action)return;
  if(action==='duplicate')duplicateSelection();
  if(action==='delete')deleteSelection();
  if(action==='comment')addComment();
  if(action==='format')runContextCommand('format');
  if(action==='edit')runContextCommand('edit');
});

$('#undoBtn').onclick=()=>{if(store.undo())renderAll();else toast('Nothing to undo');};
$('#redoBtn').onclick=()=>{if(store.redo())renderAll();else toast('Nothing to redo');};
$('#saveQuick').onclick=()=>savePresentation();
$('#themeToggle').onclick=toggleUiTheme;
$('#fileTab').onclick=openBackstage;
$('#normalView').onclick=()=>setView('normal');
$('#sorterView').onclick=()=>setView('sorter');
$('#readingView').onclick=()=>setView('reading');
$('#zoomOut').onclick=()=>setZoom(zoom-10);
$('#zoomIn').onclick=()=>setZoom(zoom+10);
$('#zoomRange').oninput=(event)=>setZoom(Number(event.target.value));
$('#fitSlide').onclick=fitSlide;
$('#toggleGrid').onclick=toggleGrid;
$('#toggleRuler').onclick=toggleRulers;
$('#toggleLeft').onclick=()=>{
  leftOpen=!leftOpen;els.workspace.classList.toggle('left-closed',!leftOpen);
  $('#toggleLeft').title=leftOpen?'Hide slide thumbnails':'Show slide thumbnails';
};
$('#moveThumbnails').onclick=()=>{
  thumbnailsRight=!thumbnailsRight;
  els.workspace.classList.toggle('thumbs-right',thumbnailsRight);
  $('#moveThumbnails').title=thumbnailsRight?'Move slide thumbnails to the left':'Move slide thumbnails to the right';
};
$('#toggleRight').onclick=()=>{
  rightOpen=!rightOpen;els.workspace.classList.toggle('right-closed',!rightOpen);
  $('#toggleRight').title=rightOpen?'Hide properties panel':'Show properties panel';
};
$('#toggleNotes').onclick=()=>{
  const notes=$('#notes');
  notes.classList.toggle('collapsed');
  const collapsed=notes.classList.contains('collapsed');
  $('#toggleNotes').textContent=collapsed?'⌃':'⌄';
  $('#toggleNotes').title=collapsed?'Expand notes':'Collapse notes';
};
$('#closeProps').onclick=()=>{
  rightOpen=!rightOpen;els.workspace.classList.toggle('right-closed',!rightOpen);
};
$('#notesText').oninput=(event)=>{beforeChange();currentSlide().notes=event.target.value;};
$('#imageInput').onchange=(event)=>{
  const file=event.target.files[0];
  if(file)addImageFromFile(file);
  else replaceImageTarget=null;
  event.target.value='';
};
$('#openInput').onchange=(event)=>openPresentationFile(event.target.files[0]);
$('#newTop').onclick=()=>{beforeChange();store.presentation=store.createPresentation();renderAll();toast('New presentation created');};
$('#openTop').onclick=()=>$('#openInput').click();
$('#exportTop').onclick=()=>{openBackstage();renderBackstage('export');};
$('#aiTop').onclick=openAiDrawer;
$('#thumbPlus').onclick=()=>{if(store.presentation.slides.length<100)addSlide();};
$('#thumbMinus').onclick=()=>deleteSlide();

document.addEventListener('keydown',(event)=>{
  const editing=event.target?.isContentEditable||event.target?.tagName==='INPUT'||event.target?.tagName==='TEXTAREA';
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='s'){event.preventDefault();savePresentation();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='n'){event.preventDefault();beforeChange();store.presentation=store.createPresentation();renderAll();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='o'){event.preventDefault();$('#openInput').click();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='z'){event.preventDefault();store.undo();renderAll();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='y'){event.preventDefault();store.redo();renderAll();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='c'&&!editing){event.preventDefault();copySelection();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='x'&&!editing){event.preventDefault();cutSelection();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='v'&&!editing){event.preventEvent?.();event.preventDefault();pasteSelection();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='d'&&!editing){event.preventDefault();duplicateSelection();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='a'&&!editing){event.preventDefault();selectedIds=currentSlide().objects.map(o=>o.id);renderAll();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='m'){event.preventDefault();addSlide();}
  if((event.ctrlKey||event.metaKey)&&event.key.toLowerCase()==='g'){event.preventDefault();toast('Select multiple objects to group');}
  if(event.key==='Delete'&&!editing){event.preventDefault();selectedIds.length?deleteSelection():deleteSlide();}
  if(event.key==='F5'){event.preventDefault();startSlideshow(event.shiftKey?(store.presentation.currentIndex||0):0);}
  if(!editing&&['ArrowLeft','ArrowRight','ArrowUp','ArrowDown'].includes(event.key)){
    event.preventDefault();
    if(selectedIds.length){beforeChange();const dx=event.key==='ArrowLeft'?-1:event.key==='ArrowRight'?1:0;const dy=event.key==='ArrowUp'?-1:event.key==='ArrowDown'?1:0;const step=event.shiftKey?10:1;getSelection().forEach(o=>{o.x+=dx*step;o.y+=dy*step;});renderAll();}
    else{setCurrentIndex((store.presentation.currentIndex||0)+(event.key==='ArrowRight'||event.key==='ArrowDown'?1:-1));}
  }
});

document.addEventListener('paste',(event)=>{
  const item=[...event.clipboardData?.items||[]].find(i=>i.type.startsWith('image/'));
  if(item){event.preventDefault();addImageFromFile(item.getAsFile());}
});

function renderAll(){
  els.title.textContent=store.presentation.name;
  document.documentElement.style.setProperty('--accent',store.presentation.theme.accent);
  renderTabs();
  renderRibbon();
  renderThumbnails();
  renderCanvas();
}

function setUiTheme(theme){
  const isDark=theme==='dark';
  document.body.classList.toggle('dark',isDark);
  localStorage.setItem('powrflow-ui-theme',isDark?'dark':'light');
  updateThemeToggle();
}
function toggleUiTheme(){
  const dark=!document.body.classList.contains('dark');
  setUiTheme(dark?'dark':'light');
  toast(dark?'Dark workspace enabled':'Light workspace enabled');
}
function updateThemeToggle(){
  const button=$('#themeToggle');
  if(!button)return;
  const dark=document.body.classList.contains('dark');
  button.textContent=dark?'☀':'☾';
  button.title=dark?'Switch to light mode':'Switch to dark mode';
  button.setAttribute('aria-label',button.title);
}

const GROQ_WORKER_URL=(import.meta.env.VITE_GROQ_WORKER_URL||'https://powerflow.tarakshchoudhary.workers.dev').replace(/\/+$/,'');
const DEFAULT_GROQ_MODEL='openai/gpt-oss-120b';
const FALLBACK_GROQ_MODEL='openai/gpt-oss-20b';
const GROQ_WEB_SEARCH_MODELS=['openai/gpt-oss-120b','openai/gpt-oss-20b'];

function openAiDrawer(){
  const drawer=$('#aiDrawer');
  drawer.hidden=false;
  drawer.classList.add('open');
  $('#shell').classList.add('ai-open');
  $('#aiPresentationName').value='';
  $('#aiThemeSelect').value=presentationThemes[store.presentation.theme.name]?store.presentation.theme.name:'Office';
  $('#aiSummaryLabel').textContent='Agent summary';
  $('#aiStatus').textContent='Ready. Describe a presentation or ask for an edit.';
  setAiActivity('');
  $('#aiPrompt').focus({preventScroll:true});
  $('#aiChatHistory').scrollTop=0;
}
function closeAiDrawer(){
  $('#aiDrawer').classList.remove('open');
  $('#aiDrawer').hidden=true;
  $('#shell').classList.remove('ai-open');
}

async function groqChatCompletion(messages, jsonMode=false, webSearch=false, maxCompletionTokens=6000, model=DEFAULT_GROQ_MODEL){
  if(webSearch&&(!GROQ_WEB_SEARCH_MODELS.includes(model)||jsonMode)){
    throw new Error('Groq web search requires a supported GPT-OSS model and cannot be combined with JSON mode.');
  }
  const controller=new AbortController();
  const timeout=setTimeout(()=>controller.abort(),120000);
  try{
    const response=await fetch(`${GROQ_WORKER_URL}/chat/completions`,{
      method:'POST',
      signal:controller.signal,
      headers:{'Content-Type':'application/json'},
      body:JSON.stringify({
        model,
        messages,
        temperature:webSearch?1:.65,
        max_completion_tokens:Math.min(webSearch?2048:6000,maxCompletionTokens),
        web_search:webSearch,
        ...(jsonMode?{response_format:{type:'json_object'}}:{})
      })
    });
    const responseText=await response.text();
    let data;
    try{data=JSON.parse(responseText);}catch{data=null;}
    if(!response.ok){
      const providerMessage=String(data?.error?.message||data?.message||'').trim().slice(0,240);
      if(response.status===429){
        if(model===DEFAULT_GROQ_MODEL){
          setAiActivity('The main model is temporarily limited. Retrying with the faster backup model…');
          return groqChatCompletion(messages,jsonMode,webSearch,maxCompletionTokens,FALLBACK_GROQ_MODEL);
        }
        const retryIn=providerMessage.match(/try again in ([^.]+)\./i)?.[1];
        throw new Error(`TarakshGPT models are temporarily rate-limited${retryIn?`; retry in ${retryIn}`:''}. Try again after the limit resets${webSearch?' or turn off Web research':''}.`);
      }
      throw new Error(providerMessage||`TarakshGPT request failed (${response.status}).`);
    }
    const choice=data?.choices?.[0];
    const message=choice?.message;
    const text=typeof message?.content==='string'?message.content.trim():'';
    if(!text){
      const finishReason=choice?.finish_reason?` (finish reason: ${choice.finish_reason})`:'';
      const nextStep=webSearch?' Turn off Web research and retry.':' Please try again.';
      throw new Error(`TarakshGPT returned no final text${finishReason}.${nextStep}`);
    }
    return text;
  }catch(error){
    if(error.name==='AbortError')throw new Error('TarakshGPT request timed out after 2 minutes. Try again with fewer slides or turn off web research.');
    throw error;
  }finally{
    clearTimeout(timeout);
  }
}

function parseAiPresentation(text){
  const json=text.trim().replace(/^```(?:json)?\s*/i,'').replace(/\s*```$/,'');
  let result;
  try{result=JSON.parse(json);}catch{throw new Error('TarakshGPT returned invalid presentation data. Try generating again.');}
  if(!result||!Array.isArray(result.slides)||result.slides.length<1||result.slides.length>20){
    throw new Error('TarakshGPT must return between 1 and 20 slides.');
  }
  result.slides.forEach((slide,index)=>{
    if(!slide||typeof slide.title!=='string'||!slide.title.trim()){
      throw new Error(`Slide ${index+1} is missing a title. Try generating again.`);
    }
    const hasBody=Boolean(
      aiStringArray(slide.bullets).length
      ||[slide.body,slide.content,slide.metric,slide.attribution].some(value=>typeof value==='string'&&value.trim())
      ||(typeof slide.statement==='string'&&slide.statement.trim()!==slide.title.trim())
      ||(Array.isArray(slide.columns)&&slide.columns.some(column=>aiStringArray(column?.bullets||column?.content).length))
    );
    if(index>0&&!hasBody){
      throw new Error(`Slide ${index+1} is missing visible body content. Your current presentation was kept; try generating again with fewer slides.`);
    }
  });
  return result;
}

function normalizePresentationName(value){
  return String(value||'').replace(/[<>:"/\\|?*\u0000-\u001f]/g,'-').replace(/\s+/g,' ').trim().slice(0,80)||'AI Presentation';
}

function cleanAiText(value){
  if(Array.isArray(value))return value.map(item=>String(item||'').trim()).filter(Boolean);
  if(typeof value==='string')return value.trim();
  return '';
}

function aiTextValue(value){
  return typeof value==='string'?value.trim():'';
}

function aiStringArray(value){
  const cleaned=cleanAiText(value);
  if(Array.isArray(cleaned))return cleaned;
  return cleaned?cleaned.split(/\r?\n/).map(item=>item.trim()).filter(Boolean):[];
}

function slideBulletText(slide){
  const bullets=aiStringArray(slide.bullets);
  if(bullets.length)return bullets.slice(0,5).map(item=>`• ${item.slice(0,150)}`).join('\n');
  if(Array.isArray(slide.columns)){
    const columns=slide.columns.slice(0,2).map(column=>{
      const heading=aiTextValue(column?.heading);
      const points=aiStringArray(column?.bullets||column?.content).slice(0,2).map(item=>`• ${item.slice(0,120)}`);
      return [heading,...points].filter(Boolean).join('\n');
    }).filter(Boolean);
    if(columns.length)return columns.join('\n\n');
  }
  const body=cleanAiText(slide.body||slide.content);
  if(body)return (Array.isArray(body)?body.join('\n'):body).slice(0,1200);
  const statement=aiTextValue(slide.statement);
  return statement===aiTextValue(slide.title)?'':statement.slice(0,1200);
}

let aiTextMeasureContext;
function fitGeneratedText(object){
  if(!aiTextMeasureContext)aiTextMeasureContext=document.createElement('canvas').getContext('2d');
  if(!aiTextMeasureContext)return;
  const role=object.layoutRole||'content';
  const minFontSize=role==='title'?22:role==='metric'?30:role.startsWith('heading')?18:14;
  const fontFamily=`${JSON.stringify(object.fontFamily||'Aptos')}, sans-serif`;
  const weight=object.bold?700:400;
  object.fontSize=fitTextFontSize(
    object.text,
    object.w-18,
    object.h-18,
    object.fontSize||24,
    Math.min(object.fontSize||24,minFontSize),
    (text,size)=>{
      aiTextMeasureContext.font=`${weight} ${size}px ${fontFamily}`;
      return aiTextMeasureContext.measureText(text).width;
    }
  );
}

function buildAiSlide(data,index,theme,themeName){
  const title=data.title.trim().slice(0,100);
  const layout=slideLayouts.find(item=>item.id===data.layout)
    ||slideLayouts.find(item=>item.name.toLowerCase()===String(data.layout||'').toLowerCase())
    ||slideLayouts.find(item=>item.id===(index===0?'title-slide':'title-content'));
  const columns=Array.isArray(data.columns)?data.columns.slice(0,2):[];
  const bullets=aiStringArray(data.bullets);
  const body=slideBulletText(data);
  const scaleX=store.presentation.width/1280;
  const scaleY=store.presentation.height/720;
  const slide={
    id:crypto.randomUUID(),
    name:title,
    layout:layout.id,
    hidden:false,
    section:'',
    background:{type:'solid',color:theme.background},
    transition:{type:'none',duration:.5,advanceOnClick:true,advanceAfter:0},
    notes:[
      typeof data.notes==='string'?data.notes.slice(0,2000):'',
      data.imageAsset?`Image credit: ${[data.imageAsset.title,data.imageAsset.artist,data.imageAsset.license].filter(Boolean).join(' — ')}. Source: ${data.imageAsset.source}`:''
    ].filter(Boolean).join('\n\n'),
    objects:[]
  };
  const textForSlot=(slot)=>{
    if(slot.role==='title')return aiTextValue(data.statement)||title;
    if(slot.role==='subtitle')return aiTextValue(data.subtitle)||aiTextValue(data.attribution)||' ';
    if(slot.role==='metric')return String(data.metric||'01').slice(0,30);
    if(slot.role==='heading-left')return aiTextValue(columns[0]?.heading)||'Key points';
    if(slot.role==='heading-right')return aiTextValue(columns[1]?.heading)||'Takeaways';
    if(slot.role==='content-left'){
      const items=aiStringArray(columns[0]?.bullets||columns[0]?.content);
      return (items.length?items.slice(0,5):bullets.slice(0,Math.ceil(bullets.length/2))).map(item=>`• ${item.slice(0,150)}`).join('\n')||body||' ';
    }
    if(slot.role==='content-right'){
      const items=aiStringArray(columns[1]?.bullets||columns[1]?.content);
      return (items.length?items.slice(0,5):bullets.slice(Math.ceil(bullets.length/2))).map(item=>`• ${item.slice(0,150)}`).join('\n')||' ';
    }
    if(slot.role==='content')return body||aiTextValue(data.subtitle)||' ';
    return body||aiTextValue(data.subtitle)||' ';
  };

  layout.texts.forEach(slot=>{
    slide.objects.push(createLayoutText(
      slot,
      {id:crypto.randomUUID(),text:textForSlot(slot)},
      theme,
      scaleX,
      scaleY
    ));
  });
  layout.pictures.forEach(slot=>{
    const image=data.imageAsset;
    slide.objects.push({
      id:crypto.randomUUID(),
      type:image?'image':'picturePlaceholder',
      x:Math.round(slot.x*store.presentation.width),
      y:Math.round(slot.y*store.presentation.height),
      w:Math.round(slot.w*store.presentation.width),
      h:Math.round(slot.h*store.presentation.height),
      ...(image?{src:image.src,alt:image.alt||title,source:image.source,fit:'cover'}:{}),
      rotation:0,
      animation:null
    });
  });

  const hasTitleSlot=layout.texts.some(slot=>slot.role==='title');
  if(!hasTitleSlot){
    slide.objects.push(createLayoutText(
      {role:'title',x:.08,y:.08,w:.84,h:.14,fontSize:42,placeholder:title},
      {id:crypto.randomUUID(),text:title},
      theme,
      scaleX,
      scaleY
    ));
  }
  const hasContentSlot=layout.texts.some(slot=>slot.role.startsWith('content'));
  if(!hasContentSlot&&body&&layout.id!=='title-slide'){
    const bodyY=layout.id==='statement' ? 0.8 : 0.68;
    const bodyHeight=layout.id==='statement' ? 0.1 : 0.18;
    slide.objects.push({
      id:crypto.randomUUID(),type:'text',
      x:Math.round(.1*store.presentation.width),y:Math.round(bodyY*store.presentation.height),
      w:Math.round(.8*store.presentation.width),h:Math.round(bodyHeight*store.presentation.height),
      text:body,fontSize:Math.round(20*Math.min(scaleX,scaleY)),
      fontFamily:theme.font,color:theme.text,align:'center',rotation:0,animation:null
    });
  }
  slide.objects.filter(object=>object.type==='text').forEach(fitGeneratedText);
  slide.objects.unshift({
    id:crypto.randomUUID(),type:'shape',shape:'rectangle',
    x:0,y:0,w:store.presentation.width,h:12,
    fill:theme.accent,outline:theme.accent,outlineWidth:0,rotation:0,animation:null
  });
  applyThemeToSlide(slide,themeName,theme);
  slide.objects[0].fill=theme.palette[index%theme.palette.length];
  slide.objects[0].outline=slide.objects[0].fill;
  return slide;
}

function aiSlideHasPictureLayout(slide){
  const layout=slideLayouts.find(item=>item.id===slide.layout)
    ||slideLayouts.find(item=>item.name.toLowerCase()===String(slide.layout||'').toLowerCase());
  return Boolean(layout?.pictures.length);
}

async function addAiImageAssets(slides){
  const preferred=slides.map((slide,index)=>({slide,index}))
    .filter(({slide})=>aiSlideHasPictureLayout(slide)||aiTextValue(slide.imageQuery))
    .map(({index})=>index);
  const selected=preferred.slice(0,4);
  const minimum=Math.min(slides.length,2);
  for(let index=0;selected.length<minimum&&index<slides.length;index++){
    if(!selected.includes(index))selected.push(index);
  }
  preferred.filter(index=>!selected.includes(index)).forEach(index=>{
    slides[index].layout=index===0?'title-slide':'title-content';
  });
  const results=await Promise.all(selected.map(async(index)=>{
    const slide=slides[index];
    if(!aiSlideHasPictureLayout(slide))slide.layout=index===0?'title-picture':'content-picture';
    const query=aiTextValue(slide.imageQuery)||slide.title;
    try{
      const image=await searchWikimediaImage(query);
      return {index,image,error:image?null:new Error('No matching openly licensed image was found.')};
    }catch(error){
      return {index,image:null,error};
    }
  }));
  const failures=[];
  let added=0;
  results.forEach(({index,image,error})=>{
    if(image){
      slides[index].imageAsset=image;
      added++;
    }else{
      failures.push(`Slide ${index+1}: ${error.message}`);
    }
  });
  return {added,failures};
}

function createAiPresentation(data,prompt,requestedName,themeName){
  const selectedThemeName=presentationThemes[themeName]?themeName:'Office';
  const theme=presentationThemes[selectedThemeName];
  const slides=data.slides.map((slide,index)=>buildAiSlide(slide,index,theme,selectedThemeName));
  const presentation=store.createPresentation();
  presentation.name=normalizePresentationName(requestedName||aiTextValue(data.name)||prompt.slice(0,80));
  presentation.theme={name:selectedThemeName,...theme};
  presentation.slides=slides;
  presentation.currentIndex=0;
  return presentation;
}

let aiActionBusy=false;
let aiActivityTimer=null;
let aiActivityStartedAt=0;
let aiCurrentActivity='';

function setAiActivity(message){
  aiCurrentActivity=message;
  const activity=$('#aiActivity');
  activity.hidden=!message;
  $('#aiActivityText').textContent=message;
  if(message&&aiActionBusy)$('#aiStatus').textContent=message;
}

function setAiBusy(isBusy,activity=''){
  document.querySelectorAll('[data-ai-action]').forEach(button=>{button.disabled=isBusy;});
  clearInterval(aiActivityTimer);
  if(isBusy){
    aiActivityStartedAt=Date.now();
    setAiActivity(activity);
    aiActivityTimer=setInterval(()=>{
      if(!aiCurrentActivity)return;
      const elapsed=Math.floor((Date.now()-aiActivityStartedAt)/1000);
      if(elapsed>=10)$('#aiActivityText').textContent=`${aiCurrentActivity} · ${elapsed}s`;
    },1000);
  }else{
    aiActivityStartedAt=0;
    setAiActivity('');
  }
}

async function runAiAction(action){
  if(aiActionBusy)return;
  const prompt=$('#aiPrompt').value.trim();
  const selected=getSelection().find(object=>object.type==='text');
  if(action==='generate'&&!prompt){
    $('#aiStatus').textContent='Describe the presentation you want to generate.';
    return;
  }
  if(action==='rewrite'&&!selected?.text&&!prompt){
    $('#aiStatus').textContent='Select a text box or enter text to rewrite.';
    return;
  }
  if(action==='generate'&&isConversationalPrompt(prompt)){
    aiActionBusy=true;
    $('#aiSummaryLabel').textContent='Agent response';
    setAiBusy(true,'Thinking through your message…');
    try{
      const reply=await groqChatCompletion([
        {role:'system',content:'You are Slide Flow, a friendly conversational presentation assistant. Reply naturally to greetings and general questions in 1-3 concise sentences. Help with slide creation when relevant, but do not claim to have edited or generated a presentation unless you actually did. Do not output JSON unless explicitly requested. Do not reveal private chain-of-thought; if asked about your approach, give a short high-level summary.'},
        {role:'user',content:prompt}
      ],false,false,512);
      $('#aiStatus').textContent=reply;
      $('#aiPrompt').value='';
      $('#aiPrompt').focus({preventScroll:true});
    }catch(error){
      $('#aiStatus').textContent=`I couldn't respond: ${error.message}`;
    }finally{
      aiActionBusy=false;
      setAiBusy(false);
    }
    return;
  }
  $('#aiSummaryLabel').textContent='Agent summary';
  const requestedName=$('#aiPresentationName').value.trim();
  const slideCount=Math.max(1,Math.min(20,Math.round(Number($('#aiSlideCount').value)||6)));
  const themeName=$('#aiThemeSelect').value;
  const useWebResearch=$('#aiWebResearch').checked&&action==='generate';
  const useImages=$('#aiUseImages').checked&&action==='generate';
  let instruction='';
  let jsonMode=false;
  if(action==='generate'){
    jsonMode=true;
    instruction=`Create exactly ${slideCount} complete, polished slides about this request: "${prompt}".
The user-selected visual theme is "${themeName}". Return JSON only with this exact structure:
{"name":"short memorable presentation name","slides":[{"title":"short slide title","layout":"one allowed layout ID","subtitle":"optional subtitle","bullets":["point one","point two"],"body":"optional paragraph","columns":[{"heading":"column heading","bullets":["point"]},{"heading":"column heading","bullets":["point"]}],"metric":"optional metric","statement":"optional statement text","attribution":"optional source","imageQuery":"short search terms for a real relevant image","notes":"speaker notes"}]}.
Allowed layout IDs: title-slide, title-content, section-header, two-content, comparison, title-only, blank, title-picture, content-picture, agenda, statement, number-large.
Vary the layouts to make the deck visually engaging. Use title-slide for the opening slide, then choose layouts that suit each slide's content. Keep titles to 3-7 words. Give every slide after the opening a visible body with 3-5 concise bullets or an equivalent paragraph/column; never return a title-only content slide. Use columns for comparison and two-content layouts. ${useImages?'Use picture layouts on 2-4 slides and provide specific imageQuery search terms for each; never invent image URLs.':'Do not use picture layouts or request images.'} Put source URLs or citations for factual claims in speaker notes when research context is supplied. Never include markdown or extra keys outside the JSON object.`;
  }else if(action==='outline'){
    instruction=`Create a concise ${slideCount}-slide presentation outline for: ${prompt||'the selected presentation topic'}. Return exactly one short slide title per line, with no bullets or extra commentary.`;
  }else if(action==='rewrite'){
    instruction=`Rewrite this text professionally and clearly. Return only the revised text:\n${selected?.text||prompt}`;
  }else if(action==='notes'){
    instruction=`Write concise, useful speaker notes for this slide:\n${prompt||selected?.text||currentSlide().objects.filter(object=>object.type==='text').map(object=>object.text).filter(Boolean).join('\n')}`;
  }
  const systemPrompt='You are Slide Flow, an expert presentation designer. Create clear, accurate, audience-focused presentation content and follow the requested output format exactly. Think through requests privately; do not reveal hidden chain-of-thought, scratchpad text, or private deliberations. If asked to explain your approach, provide only a concise, high-level summary of the plan or actions taken.';
  const initialActivity=useWebResearch&&action==='generate'
    ?'Searching the web for current, reliable information…'
    :action==='generate'?'Thinking through your request and planning the slides…'
    :action==='outline'?'Organizing your topic into a clear slide outline…'
    :action==='rewrite'?'Reviewing and refining the text…'
    :'Preparing concise speaker notes…';
  aiActionBusy=true;
  setAiBusy(true,initialActivity);
  let actionSummary='';
  try{
    let messages=[
      {role:'system',content:systemPrompt},
      {role:'user',content:instruction}
    ];
    if(useWebResearch&&action==='generate'){
      const research=await groqChatCompletion([
        {role:'system',content:'Research factual claims for a presentation. Use browser search and return a concise research brief with key facts, dates, and source URLs or citations. Distinguish verified facts from uncertainty.'},
        {role:'user',content:`Research this presentation topic for current, accurate facts: ${prompt}`}
      ],false,true,1024);
      setAiActivity('Reviewing the research and drafting your slides…');
      messages=[
        {role:'system',content:`${systemPrompt} Use the supplied research context for factual claims. Include relevant source URLs or citations in the speaker notes; do not invent sources.`},
        {role:'user',content:`${instruction}\n\nResearch context from Groq browser search:\n${research}`}
      ];
    }
    const maxCompletionTokens=action==='generate'
      ?Math.min(6000,500+slideCount*650)
      :action==='outline'?Math.min(3000,300+slideCount*100):action==='rewrite'?1200:1800;
    const text=await groqChatCompletion(messages,jsonMode,false,maxCompletionTokens);
    if(action==='generate'){
      const data=parseAiPresentation(text);
      if(data.slides.length!==slideCount)throw new Error(`TarakshGPT returned ${data.slides.length} slides instead of ${slideCount}. Try generating again.`);
      if(!window.confirm('Replace the current presentation with this generated deck? You can undo afterward.')) {
        $('#aiStatus').textContent='Generation canceled. Your current presentation was kept.';
        return;
      }
      let imageResult={added:0,failures:[]};
      if(useImages){
        setAiActivity('Finding openly licensed images for your slides…');
        imageResult=await addAiImageAssets(data.slides);
      }
      const nextPresentation=createAiPresentation(data,prompt,requestedName,themeName);
      beforeChange();
      store.presentation=nextPresentation;
      store.scheduleAutosave();
      selectedIds=[];
      $('#aiPresentationName').value=nextPresentation.name;
      renderAll();
      toast(`Created "${nextPresentation.name}"`);
      const imageSummary=useImages
        ?` Added ${imageResult.added} relevant images${imageResult.failures.length?`; ${imageResult.failures.length} image searches fell back to editable placeholders (${imageResult.failures.join('; ')}).`:'.'}`
        :'';
      actionSummary=`Created "${nextPresentation.name}" with ${nextPresentation.slides.length} slides using the ${themeName} theme.${imageSummary}`;
    }else if(action==='outline'){
      const lines=text.split(/\r?\n/).map(line=>line.trim()).filter(Boolean);
      if(!lines.length)throw new Error('TarakshGPT returned an empty outline.');
      for(const line of lines){
        addSlide();
        const title=currentSlide().objects.find(object=>object.type==='text');
        if(title)title.text=line.replace(/^[-*]\s*/,'').replace(/^\d+[.)]\s*/,'');
      }
      renderAll();
      toast('AI outline inserted');
      actionSummary=`Added ${lines.length} slides from your outline.`;
    }else if(action==='rewrite'){
      if(selected){beforeChange();selected.text=text;renderAll();actionSummary='Rewrote the selected text.';}
      else {$('#aiPrompt').value=text;actionSummary='Drafted a rewrite in the message box.';}
    }else if(action==='notes'){
      beforeChange();currentSlide().notes=text;renderAll();actionSummary=`Added speaker notes to slide ${store.presentation.currentIndex+1}.`;
    }
    $('#aiStatus').textContent=actionSummary||'Done.';
  }catch(error){
    $('#aiStatus').textContent=`I couldn't complete that request: ${error.message}`;
  }finally{
    aiActionBusy=false;
    setAiBusy(false);
  }
}

const savedTheme=localStorage.getItem('powrflow-ui-theme')||'dark';
if(savedTheme==='dark')document.body.classList.add('dark');
updateThemeToggle();
$('#closeAi').onclick=closeAiDrawer;
document.querySelectorAll('[data-ai-action]').forEach(button=>button.onclick=()=>runAiAction(button.dataset.aiAction));
$('#aiPrompt').addEventListener('keydown',event=>{
  if(event.key==='Enter'&&!event.shiftKey&&!event.isComposing){
    event.preventDefault();
    runAiAction('generate');
  }
});
renderAll();
requestAnimationFrame(() => fitSlide(false));
if ('ResizeObserver' in window) {
  const canvasResizeObserver = new ResizeObserver(() => {
    if (view === 'normal') requestAnimationFrame(() => fitSlide(false));
  });
  canvasResizeObserver.observe(els.canvasScroll);
}
