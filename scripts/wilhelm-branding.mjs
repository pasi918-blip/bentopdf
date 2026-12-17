// Ersetzt nach dem Build den Namen „BentoPDF“ in sichtbaren Texten durch den
// eigenen Markennamen (VITE_BRAND_NAME). URLs, Dateinamen und Code-Bezeichner
// (kleingeschrieben, z. B. bentopdf.com) bleiben unverändert.
// Aufruf: VITE_BRAND_NAME="Wilhelm PDF" node scripts/wilhelm-branding.mjs [dist]
import fs from 'fs';
import path from 'path';

const BRAND = process.env.VITE_BRAND_NAME;
const DIST = path.resolve(process.argv[2] || 'dist');
if (!BRAND) {
  console.log('VITE_BRAND_NAME nicht gesetzt, nichts zu tun.');
  process.exit(0);
}

// „BentoPDF“ / „Bento PDF“, aber nicht in URLs (…/BentoPDF, @BentoPDF)
const RE = /(?<![/@\w.-])Bento ?PDF(?![\w-]*\.(?:com|org|io))/g;
const replaceText = (s) => s.replace(RE, BRAND);

function replaceJsonValues(v) {
  if (typeof v === 'string') return replaceText(v);
  if (Array.isArray(v)) return v.map(replaceJsonValues);
  if (v && typeof v === 'object') {
    const out = {};
    for (const [k, val] of Object.entries(v)) out[k] = replaceJsonValues(val);
    return out;
  }
  return v;
}

let html = 0;
let json = 0;
function walk(dir) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      if (
        [
          'docs',
          'pdfjs-viewer',
          'pdfjs-annotation-viewer',
          'assets',
          'app',
        ].includes(entry.name)
      )
        continue;
      walk(full);
    } else if (entry.name.endsWith('.html')) {
      const src = fs.readFileSync(full, 'utf8');
      const out = replaceText(src);
      if (out !== src) {
        fs.writeFileSync(full, out);
        html++;
      }
    } else if (
      entry.name.endsWith('.json') &&
      full.includes(`${path.sep}locales${path.sep}`)
    ) {
      const src = fs.readFileSync(full, 'utf8');
      const out = JSON.stringify(replaceJsonValues(JSON.parse(src)), null, 2);
      if (out !== JSON.stringify(JSON.parse(src), null, 2)) {
        fs.writeFileSync(full, out);
        json++;
      }
    }
  }
}
walk(DIST);
console.log(
  `Branding „${BRAND}“: ${html} HTML-Dateien, ${json} Sprachdateien angepasst.`
);
