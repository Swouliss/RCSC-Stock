// Aperçu local : exécute backup/Code.gs et backup/Page.html sur une copie en mémoire du tableur.
// Rien n'est envoyé à Google : le vrai Sheet n'est jamais modifié.
//
//   node dev/preview.mjs                     http://localhost:4173
//   node dev/preview.mjs --lan               accessible depuis un téléphone du même Wi-Fi
//   node dev/preview.mjs --lag=0             sans la latence d'Apps Script simulée
//   node dev/preview.mjs --now=2026-12-09T12:20   fige la date du jour

import { createServer } from 'node:http';
import { readFileSync } from 'node:fs';
import { networkInterfaces } from 'node:os';
import { inflateRawSync } from 'node:zlib';
import vm from 'node:vm';

const ROOT = new URL('../', import.meta.url);
const args = Object.fromEntries(process.argv.slice(2).map(a => a.replace(/^--/, '').split('=')).map(([k, v]) => [k, v ?? true]));
const PORT = Number(args.port ?? process.env.PORT ?? 4173);
const LAG = Number(args.lag ?? 700);
const PAGE = args.page ?? 'backup/Page.html';
const OFFSET = args.now ? new Date(args.now) - Date.now() : 0;
const read = p => readFileSync(new URL(p, ROOT));

/* ---------- Lecture du .xlsx ---------- */
function unzip(buf) {
  const files = {};
  let p = buf.lastIndexOf(Buffer.from('PK\x05\x06', 'latin1'));
  const n = buf.readUInt16LE(p + 10);
  p = buf.readUInt32LE(p + 16);
  for (let i = 0; i < n; i++) {
    const method = buf.readUInt16LE(p + 10), size = buf.readUInt32LE(p + 20);
    const nameLen = buf.readUInt16LE(p + 28), skip = buf.readUInt16LE(p + 30) + buf.readUInt16LE(p + 32);
    const local = buf.readUInt32LE(p + 42);
    const start = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const raw = buf.subarray(start, start + size);
    files[buf.toString('utf8', p + 46, p + 46 + nameLen)] = method ? inflateRawSync(raw) : raw;
    p += 46 + nameLen + skip;
  }
  return files;
}

const attr = (s, k) => s.match(new RegExp('(?:^|\\s)' + k + '="([^"]*)"'))?.[1];
const text = s => [...s.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(m => m[1]).join('')
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

function readWorkbook(buf) {
  const z = unzip(buf), xml = p => z[p].toString('utf8');
  const strings = [...xml('xl/sharedStrings.xml').matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => text(m[1]));
  const styles = xml('xl/styles.xml');
  const custom = Object.fromEntries([...styles.matchAll(/<numFmt ([^>]*)\/>/g)].map(m => [attr(m[1], 'numFmtId'), attr(m[1], 'formatCode')]));
  const isDate = [...styles.match(/<cellXfs[\s\S]*?<\/cellXfs>/)[0].matchAll(/<xf ([^>]*)>/g)].map(m => {
    const id = Number(attr(m[1], 'numFmtId'));
    return (id >= 14 && id <= 22) || /[dyh]/i.test((custom[id] ?? '').replace(/"[^"]*"|\[[^\]]*\]/g, ''));
  });
  const rels = Object.fromEntries([...xml('xl/_rels/workbook.xml.rels').matchAll(/<Relationship ([^>]*)\/>/g)].map(m => [attr(m[1], 'Id'), attr(m[1], 'Target')]));
  return [...xml('xl/workbook.xml').matchAll(/<sheet ([^>]*)\/>/g)].map(m => {
    const rows = [];
    for (const [, a, inner] of xml('xl/' + rels[attr(m[1], 'r:id')]).matchAll(/<c ([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const [, col, row] = attr(a, 'r').match(/([A-Z]+)(\d+)/);
      const v = inner?.match(/<v>([\s\S]*?)<\/v>/)?.[1], t = attr(a, 't');
      const value = t === 'inlineStr' ? text(inner) : v === undefined ? '' : t === 's' ? strings[v] : t === 'b' ? v === '1' : t === 'str' ? v
        : isDate[attr(a, 's')] ? new Date(1899, 11, 30, 0, 0, Math.round(v * 86400)) : Number(v);
      const c = [...col].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
      if (value !== '') (rows[row - 1] ??= [])[c] = value;
    }
    return { name: attr(m[1], 'name'), rows: Array.from(rows, r => r ?? []) };
  });
}

/* ---------- Services Google simulés (le strict nécessaire pour Code.gs) ---------- */
class Sheet {
  constructor(name, rows = []) { this.name = name; this.rows = rows; }
  getSheetId() { return 0; }
  getLastRow() { return this.rows.findLastIndex(r => r.some(v => v !== undefined && v !== '')) + 1; }
  appendRow(r) { this.rows.length = this.getLastRow(); this.rows.push([...r]); }
  deleteRow(r) { this.rows.splice(r - 1, 1); }
  deleteRows(r, n) { this.rows.splice(r - 1, n); }
  clear() { this.rows = []; }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(10, ...this.rows.map(r => r.length))); }
  getRange(r, c, nr = 1, nc = 1) {
    const rows = this.rows, range = {
      getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => rows[r - 1 + i]?.[c - 1 + j] ?? '')),
      getValue: () => range.getValues()[0][0],
      setValues: v => { v.forEach((line, i) => line.forEach((x, j) => { while (rows.length < r + i) rows.push([]); rows[r - 1 + i][c - 1 + j] = x; })); return range; },
      setValue: v => range.setValues([[v]]),
      setNumberFormat: () => range,
    };
    return range;
  }
}

const sheets = readWorkbook(read('backup/Stock calcul.xlsx')).map(s => new Sheet(s.name, s.rows));
const ss = {
  getUrl: () => 'https://docs.google.com/spreadsheets/',
  getSheetByName: n => sheets.find(s => s.name.toLowerCase() === n.toLowerCase()) ?? null,
  insertSheet: n => { const s = new Sheet(n); sheets.push(s); return s; },
};
const pad = n => String(n).padStart(2, '0');
const file = { getUrl: () => 'https://drive.google.com/' };
const folder = { createFile: () => file, getName: () => '' };
class ShiftedDate extends Date {
  constructor(...a) { a.length ? super(...a) : super(Date.now() + OFFSET); }
  static [Symbol.hasInstance](v) { return Object.prototype.toString.call(v) === '[object Date]'; }
}
const gas = vm.createContext({
  Date: ShiftedDate,
  Logger: console,
  SpreadsheetApp: { getActive: () => ss, flush() {} },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Session: { getScriptTimeZone: () => 'Europe/Brussels' },
  DriveApp: { getFoldersByName: () => ({ hasNext: () => true, next: () => folder }), createFolder: () => folder, getRootFolder: () => folder },
  Utilities: {
    formatDate: (d, tz, f) => f.replace(/yyyy|MM|dd|HH|mm/g, k => ({ yyyy: d.getFullYear(), MM: pad(d.getMonth() + 1), dd: pad(d.getDate()), HH: pad(d.getHours()), mm: pad(d.getMinutes()) })[k]),
    newBlob: () => ({ getAs: () => ({ setName: n => n }) }),
  },
});
vm.runInContext(read('backup/Code.gs').toString('utf8'), gas);

/* ---------- Côté navigateur : google.script.* ---------- */
const CLIENT = `<script>
(() => {
  const o = ${OFFSET}, D = Date;
  if (o) window.Date = class extends D { constructor(...a) { a.length ? super(...a) : super(D.now() + o); } static now() { return D.now() + o; } };
  // Apps Script refuse ces valeurs en argument
  const permis = v => { if (v === undefined || typeof v === 'function' || v instanceof D || v instanceof Node) throw new TypeError('Argument interdit par Apps Script : ' + v); if (v && typeof v === 'object') Object.values(v).forEach(permis); };
  const runner = (ok, ko) => new Proxy({}, { get: (_, fn) =>
    fn === 'withSuccessHandler' ? f => runner(f, ko) :
    fn === 'withFailureHandler' ? f => runner(ok, f) :
    (...args) => {
      args.forEach(permis);
      fetch('/rpc', { method: 'POST', body: JSON.stringify({ fn, args }) }).then(r => r.json())
        .then(r => r.error ? (ko ? ko(new Error(r.error)) : console.error(r.error)) : ok && ok(r.value),
              () => ko ? ko(new Error('NetworkError: Connection failure due to HTTP 0')) : console.error('NetworkError'));
    } });
  const loc = () => ({ hash: location.hash.slice(1), parameter: Object.fromEntries(new URLSearchParams(location.search)) });
  const url = p => p ? '?' + new URLSearchParams(p) : undefined;
  window.google = { script: { run: runner(), url: { getLocation: f => f(loc()) }, history: {
    push: (s, p) => history.pushState(s, '', url(p)),
    replace: (s, p) => history.replaceState(s, '', url(p)),
    setChangeHandler: f => addEventListener('popstate', e => f({ state: e.state, location: loc() })),
  } } };
})();
</script>`;

function renderPage(query) {
  const scope = { JSON, code: query.get('code') ?? '', liste: query.get('liste') ?? '', section: query.get('section') ?? '' };
  return read(PAGE).toString('utf8')
    .replace(/<\?!?=([\s\S]*?)\?>/g, (_, expr) => vm.runInNewContext(expr, scope))
    .replace(/<head>/i, () => '<head>' + CLIENT);
}

/* ---------- Serveur ---------- */
const MIME = { png: 'image/png', json: 'application/manifest+json' };
const server = createServer(async (req, res) => {
  const url = new URL(req.url, 'http://localhost');
  const send = (type, body, status = 200) => res.writeHead(status, { 'content-type': type, 'cache-control': 'no-store' }).end(body);
  try {
    if (url.pathname === '/rpc') {
      let body = '';
      for await (const chunk of req) body += chunk;
      const { fn, args: a } = JSON.parse(body);
      await new Promise(r => setTimeout(r, LAG * (0.7 + Math.random() * 0.6)));
      let out;
      try { out = { value: gas[fn](...a) }; } catch (e) { out = { error: 'Error: ' + e.message }; }
      return send('application/json', JSON.stringify(out));
    }
    if (url.pathname === '/exec') return send('text/html; charset=utf-8', renderPage(url.searchParams));
    if (url.pathname === '/') return send('text/html; charset=utf-8', read('index.html').toString('utf8').replace(/https:\/\/script\.google\.com\/[^"']*\/exec/, '/exec'));
    if (/^\/[\w-]+\.(png|json)$/.test(url.pathname)) return send(MIME[url.pathname.split('.').pop()], read('.' + url.pathname));
    send('text/plain', 'Introuvable', 404);
  } catch (e) {
    send('text/plain; charset=utf-8', e.stack, 500);
  }
});

server.listen(PORT, args.lan ? '0.0.0.0' : 'localhost', () => {
  const { port } = server.address();
  console.log(`Aperçu : http://localhost:${port}`);
  if (args.lan) Object.values(networkInterfaces()).flat().filter(i => i.family === 'IPv4' && !i.internal).forEach(i => console.log(`Téléphone : http://${i.address}:${port}`));
});
