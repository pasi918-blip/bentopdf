import './style.css';
import * as pdfjsLib from 'pdfjs-dist';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { PDFDocument, StandardFonts, degrees, rgb } from 'pdf-lib';
import type { PDFFont } from 'pdf-lib';
import {
  WORD_ACCEPT,
  WordError,
  buildWord,
  extOf,
  isWordName,
  loadWord,
  suggestedPara,
  wordMime,
} from './word';
import type { Align, Insertion, WordDoc } from './word';
import type {
  PDFDocumentProxy,
  PDFPageProxy,
  PageViewport,
  RenderTask,
} from 'pdfjs-dist';

pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl;

// ---------------------------------------------------------------------------
// Typen & Zustand
// ---------------------------------------------------------------------------

interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Ein eigenes Element auf der Seite. Koordinaten in PDF-Punkten (Ansicht, Maßstab 1). */
interface Item {
  id: number;
  page: number;
  kind: 'text' | 'image';
  x: number;
  y: number;
  // Text
  text?: string;
  size?: number;
  color?: string;
  /** Weiße Fläche über dem ursprünglichen Text (bei „Text ändern“). */
  cover?: Rect;
  // Bild (Unterschrift)
  w?: number;
  h?: number;
  src?: string;
  el?: HTMLDivElement;
  coverEl?: HTMLDivElement;
}

interface PageView {
  index: number;
  proxy: PDFPageProxy;
  vp1: PageViewport;
  scale: number;
  el: HTMLDivElement;
  canvas: HTMLCanvasElement;
  overlay: HTMLDivElement;
  origLayer: HTMLDivElement;
  rendered: boolean;
  renderTask?: RenderTask;
  textLoaded: boolean;
}

type Mode = 'none' | 'add-text' | 'edit-text';

let pdfBytes: Uint8Array | null = null;
let pdfDoc: PDFDocumentProxy | null = null;
let fileName = 'dokument.pdf';
let pages: PageView[] = [];
let items: Item[] = [];
let nextId = 1;
let mode: Mode = 'none';
let selectedId: number | null = null;
let dirty = false;
let observer: IntersectionObserver | null = null;

const SIGN_KEY = 'pdfedit.signature';
const SIZE_KEY = 'pdfedit.textsize';
const FONT_CSS = 'Helvetica, Arial, sans-serif';
const LINE_HEIGHT = 1.2;

// ---------------------------------------------------------------------------
// DOM-Helfer
// ---------------------------------------------------------------------------

const $ = <T extends HTMLElement = HTMLElement>(id: string) =>
  document.getElementById(id) as T;

const startEl = $('start');
const editorEl = $('editor');
const pagesEl = $('pages');
const toolbarEl = $('toolbar');
const hintEl = $('hint');
const titleEl = $('doc-title');
const closeBtn = $<HTMLButtonElement>('btn-close');
const allToolsLink = $('all-tools');

function show(el: HTMLElement, on = true) {
  el.hidden = !on;
}

let toastTimer = 0;
function toast(msg: string, ms = 2800) {
  const t = $('toast');
  t.textContent = msg;
  show(t);
  clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => show(t, false), ms);
}

function busy(on: boolean) {
  show($('busy'), on);
}

/** Abstand der Grundlinie vom oberen Rand einer Textzeile (Anteil der Schriftgröße). */
const BASELINE = (() => {
  const d = document.createElement('div');
  d.style.cssText = `position:absolute;visibility:hidden;left:-9999px;top:0;white-space:pre;font:100px/${LINE_HEIGHT} ${FONT_CSS}`;
  d.textContent = 'Hg';
  const s = document.createElement('span');
  s.style.cssText =
    'display:inline-block;width:1px;height:0;vertical-align:baseline';
  d.appendChild(s);
  document.body.appendChild(d);
  const v = s.offsetTop / 100;
  d.remove();
  return v > 0.5 && v < 1.3 ? v : 0.95;
})();

// ---------------------------------------------------------------------------
// Dokument laden
// ---------------------------------------------------------------------------

async function openBytes(bytes: Uint8Array, name: string) {
  busy(true);
  try {
    const doc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    pdfBytes = bytes;
    pdfDoc = doc;
    fileName = name;
    items = [];
    selectedId = null;
    dirty = false;
    titleEl.textContent = name;
    show(startEl, false);
    show(editorEl);
    show(toolbarEl);
    show(closeBtn);
    show(allToolsLink, false);
    await buildPages();
  } catch (err) {
    console.error(err);
    const msg = String((err as Error)?.name || err);
    if (msg.includes('Password')) {
      toast('Diese PDF ist mit einem Passwort geschützt.');
    } else {
      toast('Die Datei konnte nicht geöffnet werden.');
    }
  } finally {
    busy(false);
  }
}

async function buildPages() {
  observer?.disconnect();
  pagesEl.innerHTML = '';
  pages = [];
  if (!pdfDoc) return;

  observer = new IntersectionObserver(
    (entries) => {
      for (const e of entries) {
        if (!e.isIntersecting) continue;
        const pv = pages.find((p) => p.el === e.target);
        if (pv && !pv.rendered) renderPage(pv);
      }
    },
    { rootMargin: '800px 0px' }
  );

  for (let i = 0; i < pdfDoc.numPages; i++) {
    const proxy = await pdfDoc.getPage(i + 1);
    const vp1 = proxy.getViewport({ scale: 1 });
    const el = document.createElement('div');
    el.className = 'page';
    const canvas = document.createElement('canvas');
    const overlay = document.createElement('div');
    overlay.className = 'overlay';
    const origLayer = document.createElement('div');
    origLayer.className = 'overlay';
    origLayer.hidden = true;
    overlay.appendChild(origLayer);
    const label = document.createElement('div');
    label.className = 'page-label';
    label.textContent = `Seite ${i + 1} von ${pdfDoc.numPages}`;
    el.append(canvas, overlay, label);
    pagesEl.appendChild(el);

    const pv: PageView = {
      index: i,
      proxy,
      vp1,
      scale: 1,
      el,
      canvas,
      overlay,
      origLayer,
      rendered: false,
      textLoaded: false,
    };
    pages.push(pv);
    overlay.addEventListener('click', (e) => onOverlayClick(pv, e));
  }
  layout();
  pages.forEach((p) => observer!.observe(p.el));
}

function layout() {
  const avail = Math.min(window.innerWidth - 16, 1000);
  for (const pv of pages) {
    pv.scale = avail / pv.vp1.width;
    pv.el.style.width = `${avail}px`;
    pv.el.style.height = `${pv.vp1.height * pv.scale}px`;
    pv.rendered = false;
    pv.origLayer.innerHTML = '';
    pv.textLoaded = false;
  }
  for (const it of items) positionItem(it);
  // Sichtbare Seiten neu zeichnen
  if (observer) {
    pages.forEach((p) => {
      observer!.unobserve(p.el);
      observer!.observe(p.el);
    });
  }
  if (mode === 'edit-text') loadAllOrigText();
}

async function renderPage(pv: PageView) {
  pv.rendered = true;
  pv.renderTask?.cancel();
  const dpr = Math.min(window.devicePixelRatio || 1, 2.5);
  const vp = pv.proxy.getViewport({ scale: pv.scale * dpr });
  const canvas = pv.canvas;
  canvas.width = Math.floor(vp.width);
  canvas.height = Math.floor(vp.height);
  const task = pv.proxy.render({ canvas, viewport: vp });
  pv.renderTask = task;
  try {
    await task.promise;
  } catch (err) {
    if ((err as Error)?.name !== 'RenderingCancelledException') {
      console.error(err);
    }
  }
}

// ---------------------------------------------------------------------------
// Vorhandenen Text erkennen („Ändern“)
// ---------------------------------------------------------------------------

async function loadOrigText(pv: PageView) {
  if (pv.textLoaded) return;
  pv.textLoaded = true;
  const content = await pv.proxy.getTextContent();
  const frag = document.createDocumentFragment();
  for (const raw of content.items) {
    if (!('str' in raw)) continue;
    const str = raw.str;
    if (!str || !str.trim()) continue;
    const tx = pdfjsLib.Util.transform(pv.vp1.transform, raw.transform);
    // Nur waagerechten Text anbieten
    if (Math.abs(tx[1]) > 0.01 || Math.abs(tx[2]) > 0.01) continue;
    const size = Math.abs(tx[3]) || raw.height;
    if (size < 2) continue;
    const baseline = tx[5];
    const x = tx[4];
    const w = Math.max(raw.width * pv.vp1.scale, size * 0.5);
    const top = baseline - size;
    const h = size * 1.25;

    const box = document.createElement('div');
    box.className = 'orig-text';
    box.style.left = `${x * pv.scale}px`;
    box.style.top = `${top * pv.scale}px`;
    box.style.width = `${w * pv.scale}px`;
    box.style.height = `${h * pv.scale}px`;
    box.addEventListener('click', (e) => {
      e.stopPropagation();
      openTextSheet({
        title: 'Text ändern',
        text: str,
        size: Math.round(size * 10) / 10,
        color: '#000000',
        onOk: (text, sz, color) => {
          const item: Item = {
            id: nextId++,
            page: pv.index,
            kind: 'text',
            x,
            y: baseline - sz * BASELINE,
            text,
            size: sz,
            color,
            cover: {
              x: x - 1,
              y: baseline - size * 1.0,
              w: w + 2,
              h: size * 1.3,
            },
          };
          box.remove();
          addItem(item);
        },
      });
    });
    frag.appendChild(box);
  }
  pv.origLayer.appendChild(frag);
}

function loadAllOrigText() {
  pages.forEach((p) => loadOrigText(p).catch(console.error));
}

// ---------------------------------------------------------------------------
// Eigene Elemente
// ---------------------------------------------------------------------------

function addItem(item: Item) {
  items.push(item);
  createItemEl(item);
  select(item.id);
  dirty = true;
}

function createItemEl(item: Item) {
  const pv = pages[item.page];
  if (item.cover) {
    const c = document.createElement('div');
    c.className = 'item';
    c.style.background = '#fff';
    c.style.pointerEvents = 'none';
    item.coverEl = c;
    // Abdeckung unter allen Elementen, aber über dem Originaltext-Layer
    pv.overlay.insertBefore(c, pv.origLayer.nextSibling);
  }
  const el = document.createElement('div');
  el.className = 'item';
  if (item.kind === 'text') {
    const t = document.createElement('div');
    t.className = 'txt';
    el.appendChild(t);
  } else {
    const img = document.createElement('img');
    img.src = item.src!;
    img.alt = 'Unterschrift';
    el.appendChild(img);
  }
  const del = document.createElement('div');
  del.className = 'handle del';
  del.textContent = '✕';
  const resize = document.createElement('div');
  resize.className = 'handle resize';
  resize.textContent = '⤡';
  el.append(del, resize);
  if (item.kind === 'text') {
    const edit = document.createElement('div');
    edit.className = 'handle edit';
    edit.textContent = '✎';
    el.appendChild(edit);
    edit.addEventListener('pointerdown', (e) => {
      e.stopPropagation();
      editTextItem(item);
    });
  }
  del.addEventListener('pointerdown', (e) => {
    e.stopPropagation();
    removeItem(item.id);
  });
  setupResize(item, resize);
  setupDrag(item, el);
  el.addEventListener('click', (e) => e.stopPropagation());
  item.el = el;
  pv.overlay.appendChild(el);
  positionItem(item);
}

function positionItem(item: Item) {
  const pv = pages[item.page];
  if (!pv || !item.el) return;
  const s = pv.scale;
  item.el.style.left = `${item.x * s}px`;
  item.el.style.top = `${item.y * s}px`;
  if (item.kind === 'text') {
    const t = item.el.querySelector('.txt') as HTMLDivElement;
    t.textContent = item.text || ' ';
    t.style.fontSize = `${item.size! * s}px`;
    t.style.color = item.color || '#000';
  } else {
    item.el.style.width = `${item.w! * s}px`;
    item.el.style.height = `${item.h! * s}px`;
  }
  if (item.cover && item.coverEl) {
    const c = item.cover;
    Object.assign(item.coverEl.style, {
      left: `${c.x * s}px`,
      top: `${c.y * s}px`,
      width: `${c.w * s}px`,
      height: `${c.h * s}px`,
    });
  }
}

function select(id: number | null) {
  selectedId = id;
  for (const it of items) it.el?.classList.toggle('selected', it.id === id);
}

function removeItem(id: number) {
  const it = items.find((i) => i.id === id);
  if (!it) return;
  it.el?.remove();
  it.coverEl?.remove();
  items = items.filter((i) => i.id !== id);
  if (it.cover) {
    // Originaltext wieder anklickbar machen
    const pv = pages[it.page];
    pv.origLayer.innerHTML = '';
    pv.textLoaded = false;
    if (mode === 'edit-text') loadOrigText(pv);
  }
  select(null);
  dirty = true;
}

function setupDrag(item: Item, el: HTMLDivElement) {
  let startX = 0;
  let startY = 0;
  let ox = 0;
  let oy = 0;
  let moved = false;
  let wasSelected = false;
  let active = false;

  el.addEventListener('pointerdown', (e) => {
    if ((e.target as HTMLElement).classList.contains('handle')) return;
    e.stopPropagation();
    wasSelected = selectedId === item.id;
    select(item.id);
    active = true;
    moved = false;
    startX = e.clientX;
    startY = e.clientY;
    ox = item.x;
    oy = item.y;
    el.setPointerCapture(e.pointerId);
  });
  el.addEventListener('pointermove', (e) => {
    if (!active) return;
    const dx = e.clientX - startX;
    const dy = e.clientY - startY;
    if (!moved && Math.hypot(dx, dy) < 6) return;
    moved = true;
    const s = pages[item.page].scale;
    item.x = ox + dx / s;
    item.y = oy + dy / s;
    positionItem(item);
  });
  const end = () => {
    if (!active) return;
    active = false;
    if (moved) dirty = true;
    else if (wasSelected && item.kind === 'text') editTextItem(item);
  };
  el.addEventListener('pointerup', end);
  el.addEventListener('pointercancel', end);
}

function setupResize(item: Item, handle: HTMLDivElement) {
  let startX = 0;
  let base = 0;
  let baseH = 0;
  let active = false;
  handle.addEventListener('pointerdown', (e) => {
    e.stopPropagation();
    active = true;
    startX = e.clientX;
    base = item.kind === 'text' ? item.size! : item.w!;
    baseH = item.h || 0;
    handle.setPointerCapture(e.pointerId);
  });
  handle.addEventListener('pointermove', (e) => {
    if (!active) return;
    const s = pages[item.page].scale;
    const dx = (e.clientX - startX) / s;
    if (item.kind === 'text') {
      // Breite des Texts grob über die Zeichenzahl abschätzen
      const longest = Math.max(
        ...(item.text || ' ').split('\n').map((l) => l.length),
        1
      );
      item.size = Math.max(4, Math.min(120, base + dx / (longest * 0.5)));
    } else {
      const ratio = baseH / base;
      item.w = Math.max(20, base + dx);
      item.h = item.w * ratio;
    }
    positionItem(item);
  });
  const end = () => {
    if (active) dirty = true;
    active = false;
  };
  handle.addEventListener('pointerup', end);
  handle.addEventListener('pointercancel', end);
}

// ---------------------------------------------------------------------------
// Modus & Werkzeugleiste
// ---------------------------------------------------------------------------

function setMode(m: Mode) {
  mode = m;
  document.querySelectorAll<HTMLButtonElement>('.tool').forEach((b) => {
    b.classList.toggle('active', b.dataset.tool === m);
  });
  pages.forEach((p) => (p.origLayer.hidden = m !== 'edit-text'));
  if (m === 'add-text') {
    hintEl.textContent = 'Tippe auf die Stelle, an die der Text soll.';
    show(hintEl);
  } else if (m === 'edit-text') {
    hintEl.textContent = 'Tippe auf einen markierten Text, um ihn zu ändern.';
    show(hintEl);
    loadAllOrigText();
  } else {
    show(hintEl, false);
  }
}

function onOverlayClick(pv: PageView, e: MouseEvent) {
  if (mode !== 'add-text') {
    select(null);
    return;
  }
  const r = pv.overlay.getBoundingClientRect();
  const x = (e.clientX - r.left) / pv.scale;
  const y = (e.clientY - r.top) / pv.scale;
  const lastSize = Number(localStorage.getItem(SIZE_KEY)) || 12;
  openTextSheet({
    title: 'Neuer Text',
    text: '',
    size: lastSize,
    color: '#000000',
    onOk: (text, size, color) => {
      localStorage.setItem(SIZE_KEY, String(size));
      addItem({
        id: nextId++,
        page: pv.index,
        kind: 'text',
        x,
        y: y - size * 0.6,
        text,
        size,
        color,
      });
      setMode('none');
    },
  });
}

toolbarEl.addEventListener('click', (e) => {
  const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('.tool');
  if (!btn) return;
  const tool = btn.dataset.tool;
  select(null);
  if (tool === 'add-text') setMode(mode === 'add-text' ? 'none' : 'add-text');
  else if (tool === 'edit-text')
    setMode(mode === 'edit-text' ? 'none' : 'edit-text');
  else if (tool === 'sign') {
    setMode('none');
    openSignSheet();
  } else if (tool === 'save') {
    setMode('none');
    openSaveSheet();
  } else if (tool === 'print') {
    setMode('none');
    openPrintSheet();
  }
});

// ---------------------------------------------------------------------------
// Text-Sheet
// ---------------------------------------------------------------------------

interface TextSheetOpts {
  title: string;
  text: string;
  size: number;
  color: string;
  onOk: (text: string, size: number, color: string) => void;
  onDelete?: () => void;
}

const sheetText = $('sheet-text');
const textInput = $<HTMLTextAreaElement>('text-input');
const textSize = $<HTMLInputElement>('text-size');
const textSizeVal = $('text-size-val');
const textColor = $<HTMLInputElement>('text-color');
const textDelete = $<HTMLButtonElement>('text-delete');
let textOpts: TextSheetOpts | null = null;

function openTextSheet(opts: TextSheetOpts) {
  textOpts = opts;
  $('sheet-text-title').textContent = opts.title;
  textInput.value = opts.text;
  textSize.value = String(Math.round(opts.size));
  textSizeVal.textContent = `${Math.round(opts.size)} pt`;
  textColor.value = opts.color;
  show(textDelete, !!opts.onDelete);
  sheetText.classList.toggle('word-mode', !!word);
  show(sheetText);
  setTimeout(() => {
    textInput.focus();
    textInput.select();
  }, 50);
}

function closeTextSheet() {
  show(sheetText, false);
  textOpts = null;
  textInput.blur();
}

textSize.addEventListener('input', () => {
  textSizeVal.textContent = `${textSize.value} pt`;
});
$('text-cancel').addEventListener('click', closeTextSheet);
$('text-ok').addEventListener('click', () => {
  const text = textInput.value.replace(/\s+$/, '');
  const opts = textOpts;
  closeTextSheet();
  if (!opts || !text) return;
  // Schriftgröße nur übernehmen, wenn sie verändert wurde (behält Kommastellen)
  const size =
    Number(textSize.value) === Math.round(opts.size)
      ? opts.size
      : Number(textSize.value);
  opts.onOk(text, size, textColor.value);
});
textDelete.addEventListener('click', () => {
  const opts = textOpts;
  closeTextSheet();
  opts?.onDelete?.();
});
sheetText.addEventListener('click', (e) => {
  if (e.target === sheetText) closeTextSheet();
});

function editTextItem(item: Item) {
  openTextSheet({
    title: 'Text bearbeiten',
    text: item.text || '',
    size: item.size || 12,
    color: item.color || '#000000',
    onOk: (text, size, color) => {
      item.text = text;
      item.size = size;
      item.color = color;
      positionItem(item);
      dirty = true;
    },
    onDelete: () => removeItem(item.id),
  });
}

// ---------------------------------------------------------------------------
// Unterschrift
// ---------------------------------------------------------------------------

const sheetSign = $('sheet-sign');
const pad = $<HTMLCanvasElement>('sign-pad');
const padCtx = pad.getContext('2d')!;
const signColor = $<HTMLSelectElement>('sign-color');
const signRemember = $<HTMLInputElement>('sign-remember');
let padHasInk = false;

function openSignSheet() {
  const saved = localStorage.getItem(SIGN_KEY);
  show($('saved-sign-wrap'), !!saved);
  if (saved) ($('saved-sign-img') as HTMLImageElement).src = saved;
  show(sheetSign);
  requestAnimationFrame(resetPad);
}

function resetPad() {
  const dpr = window.devicePixelRatio || 1;
  const r = pad.getBoundingClientRect();
  pad.width = Math.round(r.width * dpr);
  pad.height = Math.round(r.height * dpr);
  padCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
  padCtx.clearRect(0, 0, r.width, r.height);
  padCtx.lineCap = 'round';
  padCtx.lineJoin = 'round';
  padHasInk = false;
}

{
  let drawing = false;
  let last: { x: number; y: number } | null = null;
  const pos = (e: PointerEvent) => {
    const r = pad.getBoundingClientRect();
    return { x: e.clientX - r.left, y: e.clientY - r.top };
  };
  pad.addEventListener('pointerdown', (e) => {
    drawing = true;
    last = pos(e);
    pad.setPointerCapture(e.pointerId);
    padCtx.fillStyle = signColor.value;
    padCtx.beginPath();
    padCtx.arc(last.x, last.y, 1.3, 0, Math.PI * 2);
    padCtx.fill();
    padHasInk = true;
  });
  pad.addEventListener('pointermove', (e) => {
    if (!drawing || !last) return;
    const p = pos(e);
    const pressure = e.pressure && e.pressure !== 0.5 ? e.pressure : 0.5;
    padCtx.strokeStyle = signColor.value;
    padCtx.lineWidth = 1.6 + pressure * 2;
    padCtx.beginPath();
    padCtx.moveTo(last.x, last.y);
    const mid = { x: (last.x + p.x) / 2, y: (last.y + p.y) / 2 };
    padCtx.quadraticCurveTo(last.x, last.y, mid.x, mid.y);
    padCtx.lineTo(p.x, p.y);
    padCtx.stroke();
    last = p;
  });
  const stop = () => {
    drawing = false;
    last = null;
  };
  pad.addEventListener('pointerup', stop);
  pad.addEventListener('pointercancel', stop);
}

/** Schneidet die Unterschrift auf den beschriebenen Bereich zu. */
function trimmedSignature(): { src: string; w: number; h: number } | null {
  const { width, height } = pad;
  const data = padCtx.getImageData(0, 0, width, height).data;
  let minX = width;
  let minY = height;
  let maxX = -1;
  let maxY = -1;
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (data[(y * width + x) * 4 + 3] > 10) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }
  if (maxX < 0) return null;
  const padPx = 6;
  minX = Math.max(0, minX - padPx);
  minY = Math.max(0, minY - padPx);
  maxX = Math.min(width - 1, maxX + padPx);
  maxY = Math.min(height - 1, maxY + padPx);
  const w = maxX - minX + 1;
  const h = maxY - minY + 1;
  const out = document.createElement('canvas');
  out.width = w;
  out.height = h;
  out.getContext('2d')!.drawImage(pad, minX, minY, w, h, 0, 0, w, h);
  return { src: out.toDataURL('image/png'), w, h };
}

function placeSignature(src: string, w: number, h: number) {
  if (word) {
    addWordInsertion({ kind: 'image', src, w, h });
    return;
  }
  const pv = visiblePage();
  if (!pv) return;
  const width = Math.min(pv.vp1.width * 0.4, 220);
  const height = (width * h) / w;
  const r = pv.el.getBoundingClientRect();
  // Mitte des sichtbaren Bereichs der Seite
  const visTop = Math.max(r.top, 60);
  const visBottom = Math.min(r.bottom, window.innerHeight - 80);
  const cy = ((visTop + visBottom) / 2 - r.top) / pv.scale;
  addItem({
    id: nextId++,
    page: pv.index,
    kind: 'image',
    x: (pv.vp1.width - width) / 2,
    y: Math.max(0, Math.min(pv.vp1.height - height, cy - height / 2)),
    w: width,
    h: height,
    src,
  });
  toast('Unterschrift mit dem Finger an die richtige Stelle ziehen.');
}

function visiblePage(): PageView | undefined {
  // Seite mit der größten sichtbaren Fläche
  const top = 60;
  const bottom = window.innerHeight - 80;
  let best: PageView | undefined;
  let bestArea = -1;
  for (const p of pages) {
    const r = p.el.getBoundingClientRect();
    const vis = Math.min(r.bottom, bottom) - Math.max(r.top, top);
    if (vis > bestArea) {
      bestArea = vis;
      best = p;
    }
  }
  return best;
}

function imageSize(src: string): Promise<{ w: number; h: number }> {
  return new Promise((res) => {
    const img = new Image();
    img.onload = () => res({ w: img.naturalWidth, h: img.naturalHeight });
    img.onerror = () => res({ w: 3, h: 1 });
    img.src = src;
  });
}

$('sign-clear').addEventListener('click', resetPad);
$('sign-cancel').addEventListener('click', () => show(sheetSign, false));
$('sign-ok').addEventListener('click', () => {
  if (!padHasInk) {
    toast('Bitte zuerst im weißen Feld unterschreiben.');
    return;
  }
  const sig = trimmedSignature();
  show(sheetSign, false);
  if (!sig) return;
  if (signRemember.checked) {
    try {
      localStorage.setItem(SIGN_KEY, sig.src);
    } catch {
      /* Speicher voll – egal */
    }
  }
  placeSignature(sig.src, sig.w, sig.h);
});
$('saved-sign-btn').addEventListener('click', async () => {
  const src = localStorage.getItem(SIGN_KEY);
  show(sheetSign, false);
  if (!src) return;
  const { w, h } = await imageSize(src);
  placeSignature(src, w, h);
});
sheetSign.addEventListener('click', (e) => {
  if (e.target === sheetSign) show(sheetSign, false);
});

// ---------------------------------------------------------------------------
// Speichern
// ---------------------------------------------------------------------------

function hexToRgb(hex: string) {
  const n = parseInt(hex.replace('#', ''), 16) || 0;
  return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
}

/** Ersetzt Zeichen, die die Standardschrift nicht kennt. */
function safeText(font: PDFFont, s: string) {
  let out = '';
  for (const ch of s) {
    try {
      font.encodeText(ch);
      out += ch;
    } catch {
      const map: Record<string, string> = {
        '‘': "'",
        '’': "'",
        '“': '"',
        '”': '"',
        '–': '-',
        '—': '-',
      };
      out += map[ch] ?? '?';
    }
  }
  return out;
}

async function buildPdf(): Promise<Uint8Array> {
  if (!pdfBytes) throw new Error('Kein Dokument');
  const doc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const imgCache = new Map<string, Awaited<ReturnType<typeof doc.embedPng>>>();

  for (const it of items) {
    const pv = pages[it.page];
    const page = doc.getPage(it.page);
    const vp = pv.vp1;
    const rot = degrees(((pv.proxy.rotate % 360) + 360) % 360);
    const pt = (x: number, y: number) => {
      const [px, py] = vp.convertToPdfPoint(x, y);
      return { x: px, y: py };
    };

    if (it.cover) {
      const c = it.cover;
      const p = pt(c.x, c.y + c.h);
      page.drawRectangle({
        x: p.x,
        y: p.y,
        width: c.w,
        height: c.h,
        color: rgb(1, 1, 1),
        rotate: rot,
      });
    }

    if (it.kind === 'text') {
      const size = it.size || 12;
      const color = hexToRgb(it.color || '#000000');
      (it.text || '').split('\n').forEach((line, i) => {
        if (!line) return;
        const p = pt(it.x, it.y + size * BASELINE + i * size * LINE_HEIGHT);
        page.drawText(safeText(font, line), {
          x: p.x,
          y: p.y,
          size,
          font,
          color,
          rotate: rot,
        });
      });
    } else if (it.src) {
      let img = imgCache.get(it.src);
      if (!img) {
        img = await doc.embedPng(it.src);
        imgCache.set(it.src, img);
      }
      const p = pt(it.x, it.y + it.h!);
      page.drawImage(img, {
        x: p.x,
        y: p.y,
        width: it.w!,
        height: it.h!,
        rotate: rot,
      });
    }
  }
  return doc.save();
}

const sheetSave = $('sheet-save');
const saveName = $<HTMLInputElement>('save-name');
const shareBtn = $<HTMLButtonElement>('save-share');
const saveAsBtn = $<HTMLButtonElement>('save-as');
const downloadBtn = $<HTMLButtonElement>('save-download');

declare global {
  interface Window {
    showSaveFilePicker?: (opts: {
      suggestedName?: string;
      startIn?: string;
      types?: { description: string; accept: Record<string, string[]> }[];
    }) => Promise<FileSystemFileHandle>;
  }
}

/** Endung und Dateityp der Datei, die gespeichert wird. */
function outType() {
  if (word) return { ext: word.ext, mime: wordMime(word.ext) };
  return { ext: 'pdf', mime: 'application/pdf' };
}

function outName() {
  const { ext } = outType();
  let n = saveName.value.trim() || 'dokument';
  if (!n.toLowerCase().endsWith('.' + ext)) n += '.' + ext;
  return n;
}

function openSaveSheet() {
  const { ext, mime } = outType();
  if (word) {
    const base = word.name.replace(/\.[^.]+$/, '');
    saveName.value = word.inserts.length
      ? `${base}-unterschrieben.${ext}`
      : `${base}.${ext}`;
  } else {
    const base = fileName.replace(/\.pdf$/i, '');
    saveName.value = items.length ? `${base}-bearbeitet.pdf` : `${base}.pdf`;
  }
  const canShare =
    typeof navigator.canShare === 'function' &&
    navigator.canShare({
      files: [new File([new Uint8Array(1)], 'x.' + ext, { type: mime })],
    });
  show(shareBtn, !!canShare);
  // „Speichern unter …“ mit Ordnerwahl, wenn der Browser es kann
  const hasPicker = typeof window.showSaveFilePicker === 'function';
  show(saveAsBtn, hasPicker);
  downloadBtn.classList.toggle('primary', !hasPicker);
  show(sheetSave);
}

async function makeFile(): Promise<File | null> {
  busy(true);
  try {
    const bytes = word
      ? await buildWord(word.bytes, word.name, word.inserts, {
          widthCm: word.widthCm,
          align: word.align,
        })
      : await buildPdf();
    return new File([bytes as Uint8Array<ArrayBuffer>], outName(), {
      type: outType().mime,
    });
  } catch (err) {
    console.error(err);
    toast(
      word
        ? 'Speichern hat nicht geklappt.'
        : 'Speichern hat nicht geklappt. Ist die PDF geschützt?'
    );
    return null;
  } finally {
    busy(false);
  }
}

$('save-cancel').addEventListener('click', () => show(sheetSave, false));
$('save-download').addEventListener('click', async () => {
  const file = await makeFile();
  if (!file) return;
  show(sheetSave, false);
  const url = URL.createObjectURL(file);
  const a = document.createElement('a');
  a.href = url;
  a.download = file.name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
  dirty = false;
  toast('Gespeichert: ' + file.name);
});
saveAsBtn.addEventListener('click', async () => {
  let handle: FileSystemFileHandle;
  try {
    // Dialog direkt beim Tippen öffnen (sonst blockiert der Browser ihn)
    handle = await window.showSaveFilePicker!({
      suggestedName: outName(),
      startIn: 'documents',
      types: [
        {
          description: word ? 'Word-Dokument' : 'PDF-Dokument',
          accept: { [outType().mime]: ['.' + outType().ext] },
        },
      ],
    });
  } catch (err) {
    if ((err as Error)?.name !== 'AbortError') {
      toast('Ordnerwahl nicht möglich. Bitte „Herunterladen“ nutzen.');
    }
    return;
  }
  const file = await makeFile();
  if (!file) return;
  try {
    const w = await handle.createWritable();
    await w.write(file);
    await w.close();
    show(sheetSave, false);
    dirty = false;
    toast('Gespeichert: ' + handle.name);
  } catch (err) {
    console.error(err);
    toast('Speichern am gewählten Ort hat nicht geklappt.');
  }
});

shareBtn.addEventListener('click', async () => {
  const file = await makeFile();
  if (!file) return;
  show(sheetSave, false);
  try {
    await navigator.share({ files: [file], title: file.name });
    dirty = false;
  } catch (err) {
    if ((err as Error)?.name !== 'AbortError') {
      toast('Teilen nicht möglich. Bitte „Herunterladen“ nutzen.');
    }
  }
});
sheetSave.addEventListener('click', (e) => {
  if (e.target === sheetSave) show(sheetSave, false);
});

// ---------------------------------------------------------------------------
// Drucken
// ---------------------------------------------------------------------------

const sheetPrint = $('sheet-print');
const printArea = $('print-area');
const printAppBtn = $<HTMLButtonElement>('print-app');

function canShareFiles() {
  return (
    typeof navigator.canShare === 'function' &&
    navigator.canShare({
      files: [
        new File([new Uint8Array(1)], 'x.pdf', { type: 'application/pdf' }),
      ],
    })
  );
}

function openPrintSheet() {
  show(printAppBtn, canShareFiles());
  show(printAppBtn.nextElementSibling as HTMLElement, canShareFiles());
  show(sheetPrint);
}

$('print-cancel').addEventListener('click', () => show(sheetPrint, false));
sheetPrint.addEventListener('click', (e) => {
  if (e.target === sheetPrint) show(sheetPrint, false);
});

printAppBtn.addEventListener('click', async () => {
  const base = fileName.replace(/\.pdf$/i, '');
  saveName.value = `${base}.pdf`;
  const file = await makeFile();
  if (!file) return;
  show(sheetPrint, false);
  try {
    await navigator.share({ files: [file], title: file.name });
  } catch (err) {
    if ((err as Error)?.name !== 'AbortError') {
      toast('Teilen nicht möglich. Bitte „Druckdialog öffnen“ nutzen.');
    }
  }
});

/** Rendert die fertige PDF als Bilder und öffnet den Druckdialog des Browsers. */
$('print-system').addEventListener('click', async () => {
  show(sheetPrint, false);
  busy(true);
  const urls: string[] = [];
  try {
    const bytes = await buildPdf();
    const doc = await pdfjsLib.getDocument({ data: bytes }).promise;
    printArea.innerHTML = '';
    for (let i = 1; i <= doc.numPages; i++) {
      const page = await doc.getPage(i);
      // ca. 150 dpi
      const vp = page.getViewport({ scale: 150 / 72 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.floor(vp.width);
      canvas.height = Math.floor(vp.height);
      const ctx = canvas.getContext('2d')!;
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvas, viewport: vp }).promise;
      const blob = await new Promise<Blob | null>((r) =>
        canvas.toBlob(r, 'image/jpeg', 0.92)
      );
      if (!blob) continue;
      const url = URL.createObjectURL(blob);
      urls.push(url);
      const img = document.createElement('img');
      img.src = url;
      img.alt = `Seite ${i}`;
      printArea.appendChild(img);
      await img.decode().catch(() => undefined);
    }
    await doc.destroy();
  } catch (err) {
    console.error(err);
    toast('Drucken hat nicht geklappt.');
    busy(false);
    return;
  }
  busy(false);
  const cleanup = () => {
    printArea.innerHTML = '';
    urls.forEach((u) => URL.revokeObjectURL(u));
    window.removeEventListener('afterprint', cleanup);
  };
  window.addEventListener('afterprint', cleanup);
  window.print();
});

// ---------------------------------------------------------------------------
// Word-Datei unterschreiben
// ---------------------------------------------------------------------------

interface WordState {
  name: string;
  ext: string;
  bytes: ArrayBuffer;
  doc: WordDoc;
  inserts: Insertion[];
  sel: number;
  widthCm: number;
  align: Align;
}

const WORD_WIDTH_KEY = 'pdfedit.word.width';
const WORD_ALIGN_KEY = 'pdfedit.word.align';
let word: WordState | null = null;
const wordEl = $('word');
const wordDocEl = $('word-doc');
const wordToolbar = $('word-toolbar');
const wordWidth = $<HTMLInputElement>('word-width');
const wordWidthVal = $('word-width-val');
const wordAlign = $<HTMLSelectElement>('word-align');

async function openWord(file: File) {
  busy(true);
  try {
    const bytes = await file.arrayBuffer();
    const doc = await loadWord(bytes, file.name);
    const widthCm = Number(localStorage.getItem(WORD_WIDTH_KEY)) || 5;
    const align = (localStorage.getItem(WORD_ALIGN_KEY) as Align) || 'left';
    word = {
      name: file.name,
      ext: extOf(file.name),
      bytes,
      doc,
      inserts: [],
      sel: suggestedPara(doc.paras),
      widthCm,
      align,
    };
    dirty = false;
    wordWidth.value = String(widthCm);
    wordWidthVal.textContent = `${widthCm} cm`;
    wordAlign.value = align;
    titleEl.textContent = file.name;
    show(startEl, false);
    show(wordEl);
    show(wordToolbar);
    show(closeBtn);
    show(allToolsLink, false);
    renderWord();
    wordDocEl
      .querySelector('.wp.sel')
      ?.scrollIntoView({ block: 'center', behavior: 'instant' });
  } catch (err) {
    console.error(err);
    word = null;
    toast(
      err instanceof WordError
        ? err.message
        : 'Die Word-Datei konnte nicht geöffnet werden.',
      6000
    );
  } finally {
    busy(false);
  }
}

function closeWord() {
  word = null;
  dirty = false;
  wordDocEl.innerHTML = '';
  titleEl.textContent = 'Wilhelm PDF';
  show(wordEl, false);
  show(wordToolbar, false);
  show(closeBtn, false);
  show(allToolsLink);
  show(startEl);
}

function insertEl(it: Insertion) {
  const box = document.createElement('div');
  box.className = 'wins';
  box.style.textAlign = word!.align;
  if (it.kind === 'image') {
    const img = document.createElement('img');
    img.src = it.src!;
    img.alt = 'Unterschrift';
    // Vorschau: Textbreite einer A4-Seite ≈ 16 cm
    img.style.width = `${Math.min(100, (word!.widthCm / 16) * 100)}%`;
    img.style.marginLeft = word!.align === 'left' ? '0' : 'auto';
    img.style.marginRight = word!.align === 'right' ? '0' : 'auto';
    box.appendChild(img);
  } else {
    box.textContent = it.text || '';
  }
  const del = document.createElement('button');
  del.className = 'del';
  del.textContent = '✕';
  del.setAttribute('aria-label', 'Entfernen');
  del.addEventListener('click', (e) => {
    e.stopPropagation();
    if (!word) return;
    word.inserts = word.inserts.filter((x) => x.id !== it.id);
    dirty = word.inserts.length > 0;
    renderWord();
  });
  box.appendChild(del);
  return box;
}

function renderWord() {
  if (!word) return;
  const frag = document.createDocumentFragment();
  for (const p of word.doc.paras) {
    const div = document.createElement('div');
    div.className = 'wp';
    if (!p.text.trim() && !p.hasImage) div.classList.add('empty');
    if (p.inTable) div.classList.add('in-table');
    if (p.heading) div.classList.add('heading');
    if (p.index === word.sel) div.classList.add('sel');
    div.style.textAlign = p.align;
    div.textContent = p.text.replace(/\t/g, '    ');
    if (p.hasImage) {
      const s = document.createElement('span');
      s.className = 'wp-img';
      s.textContent = p.text ? ' [Bild]' : '[Bild]';
      div.appendChild(s);
    }
    div.addEventListener('click', () => {
      if (!word) return;
      word.sel = p.index;
      wordDocEl.querySelector('.wp.sel')?.classList.remove('sel');
      div.classList.add('sel');
    });
    frag.appendChild(div);
    for (const it of word.inserts) {
      if (it.after === p.index) frag.appendChild(insertEl(it));
    }
  }
  wordDocEl.replaceChildren(frag);
}

function addWordInsertion(part: Omit<Insertion, 'id' | 'after'>) {
  if (!word) return;
  word.inserts.push({ ...part, id: nextId++, after: word.sel });
  dirty = true;
  renderWord();
  toast(
    part.kind === 'image'
      ? 'Unterschrift eingefügt. Zum Schluss auf „Speichern“ tippen.'
      : 'Text eingefügt.'
  );
}

wordWidth.addEventListener('input', () => {
  if (!word) return;
  word.widthCm = Number(wordWidth.value);
  wordWidthVal.textContent = `${word.widthCm} cm`;
  localStorage.setItem(WORD_WIDTH_KEY, String(word.widthCm));
  renderWord();
});
wordAlign.addEventListener('change', () => {
  if (!word) return;
  word.align = wordAlign.value as Align;
  localStorage.setItem(WORD_ALIGN_KEY, word.align);
  renderWord();
});

wordToolbar.addEventListener('click', (e) => {
  const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('.tool');
  if (!btn || !word) return;
  const action = btn.dataset.word;
  if (action === 'sign') openSignSheet();
  else if (action === 'text') {
    openTextSheet({
      title: 'Text unter dem Absatz',
      text: '',
      size: 12,
      color: '#000000',
      onOk: (text) => addWordInsertion({ kind: 'text', text }),
    });
  } else if (action === 'save') openSaveSheet();
});

// ---------------------------------------------------------------------------
// Start, Schließen, Installation
// ---------------------------------------------------------------------------

$<HTMLInputElement>('file-input').addEventListener('change', async (e) => {
  const input = e.target as HTMLInputElement;
  const file = input.files?.[0];
  input.value = '';
  if (!file) return;
  if (isWordName(file.name)) {
    await openWord(file);
    return;
  }
  const bytes = new Uint8Array(await file.arrayBuffer());
  await openBytes(bytes, file.name);
});

const wordInput = $<HTMLInputElement>('word-input');
wordInput.accept = WORD_ACCEPT;
wordInput.addEventListener('change', async () => {
  const file = wordInput.files?.[0];
  wordInput.value = '';
  if (file) await openWord(file);
});

$('btn-blank').addEventListener('click', async () => {
  const doc = await PDFDocument.create();
  doc.addPage([595.28, 841.89]);
  await openBytes(await doc.save(), 'neues-dokument.pdf');
  setMode('add-text');
});

closeBtn.addEventListener('click', () => {
  if (dirty && !confirm('Änderungen verwerfen?')) return;
  if (word) {
    closeWord();
    return;
  }
  observer?.disconnect();
  pdfDoc?.destroy();
  pdfDoc = null;
  pdfBytes = null;
  pages = [];
  items = [];
  dirty = false;
  pagesEl.innerHTML = '';
  setMode('none');
  titleEl.textContent = 'Wilhelm PDF';
  show(editorEl, false);
  show(toolbarEl, false);
  show(closeBtn, false);
  show(allToolsLink);
  show(startEl);
});

window.addEventListener('beforeunload', (e) => {
  if (dirty) {
    e.preventDefault();
    e.returnValue = '';
  }
});

let resizeTimer = 0;
let lastWidth = window.innerWidth;
window.addEventListener('resize', () => {
  // Nur bei Breitenänderung (nicht beim Ein-/Ausblenden der Tastatur)
  if (window.innerWidth === lastWidth) return;
  lastWidth = window.innerWidth;
  clearTimeout(resizeTimer);
  resizeTimer = window.setTimeout(() => pages.length && layout(), 250);
});

// Installation als App
interface InstallPromptEvent extends Event {
  prompt: () => Promise<void>;
}
let installEvent: InstallPromptEvent | null = null;
const installBtn = $<HTMLButtonElement>('btn-install');
const standalone =
  window.matchMedia('(display-mode: standalone)').matches ||
  (navigator as unknown as { standalone?: boolean }).standalone === true;

window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  installEvent = e as InstallPromptEvent;
  show(installBtn);
});
installBtn.addEventListener('click', async () => {
  if (!installEvent) return;
  await installEvent.prompt();
  installEvent = null;
  show(installBtn, false);
});
window.addEventListener('appinstalled', () => show(installBtn, false));

const isIOS =
  /iphone|ipad|ipod/i.test(navigator.userAgent) ||
  (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
if (isIOS && !standalone) show($('ios-hint'));

if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker
    .register(new URL('../sw.js', location.href).href, {
      scope: new URL('../', location.href).href,
    })
    .catch((err) => console.warn('Service Worker:', err));
}

// PDF über "Öffnen mit" / Dateizuordnung (Chrome, installierte App)
interface LaunchParams {
  files: { getFile: () => Promise<File> }[];
}
const launchQueue = (
  window as unknown as {
    launchQueue?: { setConsumer: (cb: (p: LaunchParams) => void) => void };
  }
).launchQueue;
launchQueue?.setConsumer(async (params) => {
  const handle = params.files?.[0];
  if (!handle) return;
  const file = await handle.getFile();
  if (isWordName(file.name)) {
    await openWord(file);
    return;
  }
  await openBytes(new Uint8Array(await file.arrayBuffer()), file.name);
});
