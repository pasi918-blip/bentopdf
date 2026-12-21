// Word-Dateien (.docx, .docm, .dotx, .dotm) direkt im Browser unterschreiben.
// Die Datei bleibt eine Word-Datei: Unterschrift (als Bild) und Text werden als
// neue Absätze in word/document.xml eingefügt. Alles läuft lokal auf dem Gerät.
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP =
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const IMAGE_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

/** Endungen, die wir bearbeiten können (Office Open XML). */
export const WORD_EXT = ['docx', 'docm', 'dotx', 'dotm'] as const;
/** Alte Binärformate: erkennen wir, können sie aber nicht bearbeiten. */
export const OLD_WORD_EXT = ['doc', 'dot'];

export const WORD_ACCEPT =
  '.docx,.docm,.dotx,.dotm,.doc,.dot,' +
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document,' +
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template,' +
  'application/vnd.ms-word.document.macroEnabled.12,' +
  'application/vnd.ms-word.template.macroEnabled.12,application/msword';

const MIME: Record<string, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  docm: 'application/vnd.ms-word.document.macroEnabled.12',
  dotx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template',
  dotm: 'application/vnd.ms-word.template.macroEnabled.12',
};

export function extOf(name: string) {
  return (name.split('.').pop() || '').toLowerCase();
}

export function isWordName(name: string) {
  const e = extOf(name);
  return (
    (WORD_EXT as readonly string[]).includes(e) || OLD_WORD_EXT.includes(e)
  );
}

export function wordMime(ext: string) {
  return MIME[ext] || MIME.docx;
}

export type Align = 'left' | 'center' | 'right';

/** Ein Absatz der Vorschau. */
export interface WordPara {
  index: number;
  text: string;
  inTable: boolean;
  heading: boolean;
  align: Align;
  hasImage: boolean;
}

/** Etwas, das wir nach einem Absatz einfügen. */
export interface Insertion {
  id: number;
  after: number;
  kind: 'image' | 'text';
  /** PNG als data:-URL */
  src?: string;
  w?: number;
  h?: number;
  text?: string;
}

export interface WordDoc {
  zip: JSZip;
  docPath: string;
  dom: XMLDocument;
  paraEls: Element[];
  paras: WordPara[];
}

export class WordError extends Error {}

const parser = () => new DOMParser();

function parseXml(s: string) {
  const d = parser().parseFromString(s, 'application/xml');
  if (d.getElementsByTagName('parsererror').length) {
    throw new WordError('XML konnte nicht gelesen werden.');
  }
  return d;
}

function dirOf(path: string) {
  const i = path.lastIndexOf('/');
  return i < 0 ? '' : path.slice(0, i + 1);
}

function relsPathFor(path: string) {
  return `${dirOf(path)}_rels/${path.slice(dirOf(path).length)}.rels`;
}

function hasAncestor(el: Element, ns: string, local: string) {
  for (let p = el.parentElement; p; p = p.parentElement) {
    if (p.namespaceURI === ns && p.localName === local) return true;
  }
  return false;
}

function paraText(p: Element) {
  let out = '';
  const walk = (n: Element) => {
    for (const c of Array.from(n.children)) {
      if (c.namespaceURI === W) {
        if (c.localName === 't') out += c.textContent || '';
        else if (c.localName === 'tab') out += '\t';
        else if (c.localName === 'br' || c.localName === 'cr') out += '\n';
        else if (c.localName === 'p')
          continue; // verschachtelt (Textfeld)
        else if (c.localName === 'txbxContent') continue;
      }
      walk(c);
    }
  };
  walk(p);
  return out;
}

function directChild(el: Element, ns: string, local: string) {
  return (
    Array.from(el.children).find(
      (c) => c.namespaceURI === ns && c.localName === local
    ) || null
  );
}

function readAlign(p: Element): Align {
  const ppr = directChild(p, W, 'pPr');
  const jc = ppr && directChild(ppr, W, 'jc');
  const v = jc?.getAttributeNS(W, 'val') || jc?.getAttribute('w:val') || '';
  if (v === 'center') return 'center';
  if (v === 'right' || v === 'end') return 'right';
  return 'left';
}

function isHeading(p: Element) {
  const ppr = directChild(p, W, 'pPr');
  const st = ppr && directChild(ppr, W, 'pStyle');
  const v = (
    st?.getAttributeNS(W, 'val') ||
    st?.getAttribute('w:val') ||
    ''
  ).toLowerCase();
  return /heading|berschrift|title|titel/.test(v);
}

/** Öffnet eine Word-Datei und liest die Absätze für die Vorschau. */
export async function loadWord(bytes: ArrayBuffer, name: string) {
  const ext = extOf(name);
  if (OLD_WORD_EXT.includes(ext)) {
    throw new WordError(
      `Alte Word-Datei (.${ext}). Bitte in Word mit „Speichern unter“ als ` +
        `.${ext}x speichern und dann hier öffnen.`
    );
  }
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    throw new WordError(
      'Die Datei ist keine lesbare Word-Datei. Ist sie mit einem Passwort ' +
        'geschützt oder ein altes .doc/.dot? Dann in Word als .docx speichern.'
    );
  }
  const rootRels = await zip.file('_rels/.rels')?.async('string');
  let docPath = 'word/document.xml';
  if (rootRels) {
    const rd = parseXml(rootRels);
    for (const r of Array.from(
      rd.getElementsByTagNameNS(PKG_REL, 'Relationship')
    )) {
      if ((r.getAttribute('Type') || '').endsWith('/officeDocument')) {
        docPath = (r.getAttribute('Target') || docPath).replace(/^\//, '');
      }
    }
  }
  const xml = await zip.file(docPath)?.async('string');
  if (!xml) throw new WordError('Kein Word-Dokument in der Datei gefunden.');
  const dom = parseXml(xml);
  const body = dom.getElementsByTagNameNS(W, 'body')[0];
  if (!body) throw new WordError('Das Word-Dokument ist leer.');

  const paraEls = Array.from(body.getElementsByTagNameNS(W, 'p')).filter(
    (p) => !hasAncestor(p, W, 'txbxContent')
  );
  const paras: WordPara[] = paraEls.map((p, index) => ({
    index,
    text: paraText(p),
    inTable: hasAncestor(p, W, 'tbl'),
    heading: isHeading(p),
    align: readAlign(p),
    hasImage: p.getElementsByTagNameNS(W, 'drawing').length > 0,
  }));
  return { zip, docPath, dom, paraEls, paras } as WordDoc;
}

/** Vorschlag, wo die Unterschrift hin soll. */
export function suggestedPara(paras: WordPara[]) {
  const re = /unterschrift|unterzeichn|signatur|signature|_{4,}|\.{8,}/i;
  for (let i = paras.length - 1; i >= 0; i--) {
    if (re.test(paras[i].text)) return i;
  }
  for (let i = paras.length - 1; i >= 0; i--) {
    if (paras[i].text.trim()) return i;
  }
  return Math.max(0, paras.length - 1);
}

function dataUrlBytes(src: string) {
  const b64 = src.slice(src.indexOf(',') + 1);
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

const EMU_PER_CM = 360000;

export interface BuildOpts {
  widthCm: number;
  align: Align;
}

/** Baut die geänderte Word-Datei. Das geöffnete Dokument bleibt unverändert. */
export async function buildWord(
  bytes: ArrayBuffer,
  name: string,
  inserts: Insertion[],
  opts: BuildOpts
): Promise<Uint8Array> {
  // Frisch laden, damit mehrfaches Speichern nichts doppelt einfügt.
  const doc = await loadWord(bytes, name);
  const { zip, docPath, dom, paraEls } = doc;

  // Beziehungen (Bilder) des Hauptdokuments
  const relsPath = relsPathFor(docPath);
  const relsXml =
    (await zip.file(relsPath)?.async('string')) ||
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PKG_REL}"/>`;
  const rels = parseXml(relsXml);
  const relsRoot = rels.documentElement;
  const usedIds = new Set(
    Array.from(rels.getElementsByTagNameNS(PKG_REL, 'Relationship')).map(
      (r) => r.getAttribute('Id') || ''
    )
  );
  const newRelId = () => {
    let n = 1;
    while (usedIds.has(`rIdWpdf${n}`)) n++;
    const id = `rIdWpdf${n}`;
    usedIds.add(id);
    return id;
  };

  // Höchste vorhandene docPr-ID, damit unsere eindeutig sind
  let maxDocPr = 0;
  for (const el of Array.from(dom.getElementsByTagNameNS(WP, 'docPr'))) {
    maxDocPr = Math.max(maxDocPr, Number(el.getAttribute('id')) || 0);
  }

  const imgRel = new Map<string, { rid: string; file: string }>();
  let imgNo = 0;
  const mediaDir = dirOf(docPath) + 'media/';
  const imageFor = (src: string) => {
    let e = imgRel.get(src);
    if (e) return e;
    let file: string;
    do {
      imgNo++;
      file = `wilhelm-unterschrift-${imgNo}.png`;
    } while (zip.file(mediaDir + file));
    zip.file(mediaDir + file, dataUrlBytes(src));
    const rid = newRelId();
    const rel = rels.createElementNS(PKG_REL, 'Relationship');
    rel.setAttribute('Id', rid);
    rel.setAttribute('Type', IMAGE_REL);
    rel.setAttribute('Target', 'media/' + file);
    relsRoot.appendChild(rel);
    e = { rid, file };
    imgRel.set(src, e);
    return e;
  };

  const w = (local: string) => dom.createElementNS(W, 'w:' + local);
  const setW = (el: Element, attr: string, val: string) =>
    el.setAttributeNS(W, 'w:' + attr, val);

  const newPara = (spaceBefore: number) => {
    const p = w('p');
    const ppr = w('pPr');
    const sp = w('spacing');
    setW(sp, 'before', String(spaceBefore));
    setW(sp, 'after', '0');
    const jc = w('jc');
    setW(jc, 'val', opts.align === 'right' ? 'right' : opts.align);
    ppr.append(sp, jc);
    p.appendChild(ppr);
    return p;
  };

  const imagePara = (it: Insertion) => {
    const { rid, file } = imageFor(it.src!);
    const cx = Math.round(opts.widthCm * EMU_PER_CM);
    const cy = Math.round((cx * (it.h || 1)) / (it.w || 3));
    const id = ++maxDocPr;
    const frag = parseXml(
      `<w:r xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}">` +
        `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
        `<wp:extent cx="${cx}" cy="${cy}"/>` +
        `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
        `<wp:docPr id="${id}" name="Unterschrift ${id}" descr="Unterschrift"/>` +
        `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
        `<a:graphic><a:graphicData uri="${PIC}"><pic:pic>` +
        `<pic:nvPicPr><pic:cNvPr id="0" name="${file}"/><pic:cNvPicPr/></pic:nvPicPr>` +
        `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
        `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
        `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    );
    const run = dom.importNode(frag.documentElement, true) as Element;
    // Doppelte Namensraum-Angaben weglassen, wenn das Dokument sie schon hat
    const XMLNS = 'http://www.w3.org/2000/xmlns/';
    for (const pre of ['w', 'wp', 'a', 'pic', 'r']) {
      if (
        dom.documentElement.getAttributeNS(XMLNS, pre) ===
        run.getAttributeNS(XMLNS, pre)
      ) {
        run.removeAttributeNS(XMLNS, pre);
      }
    }
    const p = newPara(120);
    p.appendChild(run);
    return p;
  };

  const textPara = (it: Insertion) => {
    const p = newPara(0);
    const r = w('r');
    (it.text || '').split('\n').forEach((line, i) => {
      if (i > 0) r.appendChild(w('br'));
      const t = w('t');
      t.setAttributeNS(
        'http://www.w3.org/XML/1998/namespace',
        'xml:space',
        'preserve'
      );
      t.textContent = line;
      r.appendChild(t);
    });
    p.appendChild(r);
    return p;
  };

  // Pro Absatz in Reihenfolge einfügen
  const lastAfter = new Map<number, Element>();
  for (const it of inserts) {
    const anchor = lastAfter.get(it.after) || paraEls[it.after];
    if (!anchor) continue;
    const p = it.kind === 'image' ? imagePara(it) : textPara(it);
    anchor.after(p);
    lastAfter.set(it.after, p);
  }

  const ser = new XMLSerializer();
  const withDecl = (d: XMLDocument) => {
    const s = ser.serializeToString(d);
    return s.startsWith('<?xml')
      ? s
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s;
  };
  zip.file(docPath, withDecl(dom));

  if (imgRel.size) {
    zip.file(relsPath, withDecl(rels));
    // PNG im Inhaltsverzeichnis bekannt machen
    const ctXml = await zip.file('[Content_Types].xml')?.async('string');
    if (ctXml) {
      const ct = parseXml(ctXml);
      const hasPng = Array.from(ct.getElementsByTagNameNS(CT, 'Default')).some(
        (d) => (d.getAttribute('Extension') || '').toLowerCase() === 'png'
      );
      if (!hasPng) {
        const d = ct.createElementNS(CT, 'Default');
        d.setAttribute('Extension', 'png');
        d.setAttribute('ContentType', 'image/png');
        ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
        zip.file('[Content_Types].xml', withDecl(ct));
      }
    }
  }

  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    mimeType: wordMime(extOf(name)),
  });
}
