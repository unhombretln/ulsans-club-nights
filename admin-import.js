// Загрузка нового вечера в админке: чтение Excel (.xlsx) или вставленной из Excel таблицы,
// разбор бланка расписания, разбор списка пар из Facebook и сопоставление имён с известными игроками.
// Только чистые функции (без страницы), чтобы их можно было проверять отдельно, в том числе в Node.
const ULSImport = (() => {

// ---------- XML без DOMParser (работает и в браузере, и в Node) ----------
const ent = s => s.replace(/&(lt|gt|quot|apos|amp|#x[0-9a-f]+|#\d+);/gi, (m, e) => {
  const k = e.toLowerCase();
  if (k === 'lt') return '<'; if (k === 'gt') return '>'; if (k === 'quot') return '"'; if (k === 'apos') return "'"; if (k === 'amp') return '&';
  return String.fromCodePoint(k[1] === 'x' ? parseInt(k.slice(2), 16) : parseInt(k.slice(1), 10)); });
const attrs = s => { const o = {}; s.replace(/([\w:]+)\s*=\s*"([^"]*)"/g, (_, k, v) => { o[k] = ent(v); }); return o; };
// все элементы <tag ...>...</tag> или <tag .../>: [{a: атрибуты, body}]
const els = (xml, tag) => { const out = [], re = new RegExp(`<${tag}(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</${tag}>)`, 'g'); let m;
  while ((m = re.exec(xml))) out.push({a: attrs(m[1] || ''), body: m[2] || ''}); return out; };
const texts = xml => els(xml, 't').map(e => ent(e.body)).join('');

// ---------- ZIP (xlsx — это zip-архив) ----------
async function unzip(buf){
  const dv = new DataView(buf), u8 = new Uint8Array(buf), dec = new TextDecoder();
  let eocd = -1;
  for (let i = buf.byteLength - 22; i >= Math.max(0, buf.byteLength - 70000); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('not_zip');
  const n = dv.getUint16(eocd + 10, true); let p = dv.getUint32(eocd + 16, true);
  const files = {};
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('bad_zip');
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
    files[name] = {method, csize, off};
    p += 46 + nlen + xlen + clen;
  }
  const read = async name => {
    const f = files[name]; if (!f) return null;
    const start = f.off + 30 + dv.getUint16(f.off + 26, true) + dv.getUint16(f.off + 28, true);
    const data = u8.subarray(start, start + f.csize);
    if (f.method === 0) return dec.decode(data);
    if (f.method !== 8) throw new Error('bad_zip');
    const ds = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return await new Response(ds).text();
  };
  return {names: Object.keys(files), read};
}

// ---------- цвета Excel ----------
const INDEXED = ['000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF','000000','FFFFFF','FF0000','00FF00','0000FF','FFFF00','FF00FF','00FFFF','800000','008000','000080','808000','800080','008080','C0C0C0','808080','9999FF','993366','FFFFCC','CCFFFF','660066','FF8080','0066CC','CCCCFF','000080','FF00FF','FFFF00','00FFFF','800080','800000','008080','0000FF','00CCFF','CCFFFF','CCFFCC','FFFF99','99CCFF','FF99CC','CC99FF','FFCC99','3366FF','33CCCC','99CC00','FFCC00','FF9900','FF6600','666699','969696','003366','339966','003300','333300','993300','993366','333399','333333'];
function tint(hex, t){ // как в Excel (и в tools/import_excel.py): HLS, светлота умножается/подтягивается к белому
  let [r, g, b] = [0, 2, 4].map(i => parseInt(hex.substr(i, 2), 16) / 255);
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0, l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; s = l > .5 ? d / (2 - mx - mn) : d / (mx + mn);
    h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  const f = (p, q, x) => { if (x < 0) x += 1; if (x > 1) x -= 1; return x < 1/6 ? p + (q - p) * 6 * x : x < 1/2 ? q : x < 2/3 ? p + (q - p) * (2/3 - x) * 6 : p; };
  if (s === 0) r = g = b = l; else { const q = l < .5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; r = f(p, q, h + 1/3); g = f(p, q, h); b = f(p, q, h - 1/3); }
  return [r, g, b].map(v => Math.round(v * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}

// ---------- таблица: [[{v: текст, bg: '#RRGGBB'|null}]] ----------
const colIdx = ref => { const m = /^([A-Z]+)(\d+)$/.exec(ref); let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return [+m[2] - 1, c - 1]; };

async function gridFromXlsx(buf){
  const z = await unzip(buf);
  const wb = await z.read('xl/workbook.xml'); if (!wb) throw new Error('not_xlsx');
  const rels = await z.read('xl/_rels/workbook.xml.rels') || '';
  const first = els(wb, 'sheet')[0]; const rid = first && (first.a['r:id'] || Object.entries(first.a).find(([k]) => /:id$/.test(k))?.[1]);
  const rel = els(rels, 'Relationship').find(r => r.a.Id === rid);
  let path = rel ? rel.a.Target.replace(/^\/?(xl\/)?/, 'xl/') : z.names.find(n => /^xl\/worksheets\/sheet\d*\.xml$/.test(n));
  const sheet = await z.read(path); if (!sheet) throw new Error('not_xlsx');
  const ss = els(await z.read('xl/sharedStrings.xml') || '', 'si').map(e => texts(e.body));
  const theme = await z.read('xl/theme/theme1.xml') || '';
  const scheme = ['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6'].map(n => {
    const m = new RegExp(`<a:${n}>[\\s\\S]*?(?:srgbClr val|lastClr)="([0-9A-Fa-f]{6})"`).exec(theme); return m ? m[1].toUpperCase() : 'FFFFFF'; });
  const styles = await z.read('xl/styles.xml') || '';
  const fillsXml = (/<fills[^>]*>([\s\S]*?)<\/fills>/.exec(styles) || [])[1] || '';
  const fills = els(fillsXml, 'fill').map(f => {
    const pf = els(f.body, 'patternFill')[0]; if (!pf || !pf.a.patternType || pf.a.patternType === 'none') return null;
    const fg = els(pf.body, 'fgColor')[0]; if (!fg) return null; const a = fg.a;
    if (a.rgb && a.rgb.length >= 6 && a.rgb !== '00000000') return '#' + a.rgb.slice(-6).toUpperCase();
    if (a.theme !== undefined && scheme[+a.theme]) return '#' + tint(scheme[+a.theme], +(a.tint || 0));
    if (a.indexed !== undefined && INDEXED[+a.indexed]) return '#' + INDEXED[+a.indexed];
    return null; });
  const xfXml = (/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles) || [])[1] || '';
  const xfFill = els(xfXml, 'xf').map(x => fills[+(x.a.fillId || 0)] || null);
  const grid = [];
  for (const c of els(sheet, 'c')) {
    if (!c.a.r) continue;
    const [r, k] = colIdx(c.a.r), v = (/<v>([\s\S]*?)<\/v>/.exec(c.body) || [])[1];
    let val = '';
    if (c.a.t === 's') val = ss[+v] || ''; else if (c.a.t === 'inlineStr') val = texts(c.body); else if (v !== undefined) val = ent(v);
    (grid[r] ||= [])[k] = {v: val.replace(/\s+/g, ' ').trim(), bg: xfFill[+(c.a.s || 0)] || null};
  }
  return grid;
}

// вставка из Excel: в буфере обмена есть HTML-таблица (с цветами) и простой текст через табуляцию
function gridFromHtml(html, parseHtml){
  const doc = parseHtml(html), grid = [];
  doc.querySelectorAll('tr').forEach(tr => { const row = [];
    tr.querySelectorAll('td,th').forEach(td => {
      const st = (td.getAttribute('style') || '') + ';' + (td.getAttribute('bgcolor') ? `background:${td.getAttribute('bgcolor')}` : '');
      const m = /background(?:-color)?\s*:\s*(#[0-9a-f]{6}|#[0-9a-f]{3}\b|rgb\([^)]*\))/i.exec(st);
      let bg = null;
      if (m) { const c = m[1]; if (/^rgb/i.test(c)) bg = '#' + c.match(/\d+/g).slice(0, 3).map(x => (+x).toString(16).padStart(2, '0')).join('').toUpperCase();
        else bg = c.length === 4 ? '#' + [...c.slice(1)].map(x => x + x).join('').toUpperCase() : c.toUpperCase(); }
      if (bg === '#FFFFFF' || bg === '#000000') bg = null;
      const cell = {v: td.textContent.replace(/\s+/g, ' ').trim(), bg};
      row.push(cell); for (let i = 1; i < (+td.getAttribute('colspan') || 1); i++) row.push({v: '', bg: null});
    });
    grid.push(row); });
  return grid;
}
const gridFromText = text => text.replace(/\r/g, '').split('\n').map(l => l.split('\t').map(v => ({v: v.replace(/\s+/g, ' ').trim(), bg: null})));

// ---------- бланк расписания одной группы (как tools/import_excel.py) ----------
// Колонки: A — «Round N», B — корт, C/D — пара 1, E/F — счёт, G/H — пара 2. Шапка: «MAX 15-16», буква группы, «1 Game».
// Если таблицу вставили без первых колонок, ищем колонку, где стоят «Round»/номера кортов.
const PALETTE = ['#92D050','#FFFF00','#DA9694','#93CDDD','#FAC090','#8EB4E3','#E46C0A','#A6A6A6','#C4BD97','#B3A2C7','#00B0F0','#EE82D4','#59937D','#F4B183','#C9C9C9','#FFD966'];
function parseSchedule(grid){
  const cell = (r, c) => (grid[r] && grid[r][c]) || {v: '', bg: null};
  const warnings = [];
  // где таблица: ищем строку с «Round 1»
  let r0 = -1, c0 = 0;
  for (let r = 0; r < Math.min(grid.length, 15) && r0 < 0; r++) for (let c = 0; c < 4; c++) if (/^round\s*\d+/i.test(cell(r, c).v)) { r0 = r; c0 = c; break; }
  if (r0 < 0) throw new Error('no_rounds');
  const head = grid.slice(0, r0).flat().map(x => x && x.v).filter(Boolean).join(' ');
  const mg = /(\d+)\s*games?/i.exec(head), mc = /max\s*(\d+)\s*[-–:]\s*(\d+)/i.exec(head);
  const lm = grid.slice(0, r0).flat().map(x => x && x.v).find(v => /^[A-DА-Г]$/i.test(v || ''));
  const letter = lm ? lm.toUpperCase().replace('А', 'A').replace('В', 'B').replace('С', 'C') : '';
  const rules = {games: mg ? +mg[1] : 1, cap: mc ? +mc[2] : null, target: mc ? +mc[2] - 1 : null};
  const pairs = [], index = {}, matches = [];
  const num = v => { const n = parseFloat(String(v).replace(',', '.')); return Number.isFinite(n) ? Math.trunc(n) : null; };
  const pairId = (a, b, bg) => { const key = a + '|' + b;
    if (!(key in index)) { index[key] = pairs.length; pairs.push({short: [a, b], color: bg}); } return index[key]; };
  let rnd = 0;
  for (let r = r0; r < grid.length; r++) {
    const m = /^round\s*(\d+)/i.exec(cell(r, c0).v); if (m) rnd = +m[1];
    const court = num(cell(r, c0 + 1).v);
    const [c, d, e, f, g, h] = [2, 3, 4, 5, 6, 7].map(k => cell(r, c0 + k));
    if (!rnd || court === null) continue;
    const s1 = num(e.v), s2 = num(f.v);
    const last = matches[matches.length - 1];
    if (!c.v && last && last.court === court && last.round === rnd && last.slots.length < rules.games) { last.slots.push([s1, s2]); continue; }
    if (!c.v || !g.v) continue;
    if (!d.v || !h.v) warnings.push({k: 'onePlayer', round: rnd, court});
    matches.push({round: rnd, court, p1: pairId(c.v, d.v, c.bg || d.bg), p2: pairId(g.v, h.v, g.bg || h.bg), slots: [[s1, s2]]});
  }
  for (const m of matches) {
    const slots = m.slots; delete m.slots;
    if (slots.some(([a, b]) => (a === null) !== (b === null))) warnings.push({k: 'halfScore', round: m.round, court: m.court});
    const played = slots.filter(([a, b]) => a !== null && b !== null);
    if (played.length) { if (rules.games === 1) m.score = played[0]; else m.games = played; }
  }
  // проверки расписания: пара не играет дважды в раунде, корт не занят дважды, каждый с каждым — ровно один раз
  const byR = {};
  matches.forEach(m => (byR[m.round] ||= []).push(m));
  Object.entries(byR).forEach(([rn, ms]) => {
    const seen = {}, courts = {};
    ms.forEach(m => { [m.p1, m.p2].forEach(p => { if (seen[p]) warnings.push({k: 'twiceInRound', round: +rn, pair: p}); seen[p] = 1; });
      if (courts[m.court]) warnings.push({k: 'courtTwice', round: +rn, court: m.court}); courts[m.court] = 1; }); });
  const met = {};
  matches.forEach(m => { const k = [m.p1, m.p2].sort((a, b) => a - b).join('-'); met[k] = (met[k] || 0) + 1; });
  Object.entries(met).filter(([, n]) => n > 1).forEach(([k]) => warnings.push({k: 'metTwice', pairs: k.split('-').map(Number)}));
  // пары без цвета — цвет из палитры
  const used = new Set(pairs.map(p => p.color).filter(Boolean)); let pi = 0;
  pairs.forEach(p => { if (!p.color) { while (used.has(PALETTE[pi % PALETTE.length]) && pi < PALETTE.length) pi++; p.color = PALETTE[pi++ % PALETTE.length]; } });
  return {letter, rules, pairs, matches, warnings};
}

// ---------- список пар из Facebook ----------
// «1. Aleksei Podlesnov B» / «2. Илья Ивлев» — две строки подряд = пара, буква группы у одного из игроков.
function parsePairList(text){
  const items = [];
  text.replace(/\r/g, '').split('\n').forEach(line => {
    const m = /^\s*(\d+)\s*[.)]\s*(.+?)\s*$/.exec(line); if (!m) return;
    let name = m[2], g = '';
    const gm = /^(.*\S)\s+([A-DАВС])$/u.exec(name);
    if (gm) { name = gm[1]; g = gm[2].replace('А', 'A').replace('В', 'B').replace('С', 'C'); }
    items.push({n: +m[1], name: name.replace(/\s+/g, ' ').trim(), g});
  });
  const pairs = [];
  for (let i = 0; i + 1 < items.length; i += 2) pairs.push({group: items[i].g || items[i + 1].g, players: [items[i].name, items[i + 1].name]});
  return {pairs, odd: items.length % 2 === 1 ? items[items.length - 1].name : null};
}

// ---------- имена ----------
const CYR = {а:'a',б:'b',в:'v',г:'g',д:'d',е:'e',ё:'e',ж:'zh',з:'z',и:'i',й:'i',к:'k',л:'l',м:'m',н:'n',о:'o',п:'p',р:'r',с:'s',т:'t',у:'u',ф:'f',х:'h',ц:'ts',ч:'ch',ш:'sh',щ:'shch',ъ:'',ы:'y',ь:'',э:'e',ю:'ju',я:'ja'};
const CYR_NICE = {...CYR, х:'h', й:'i', ы:'õ'}; // для предложения нового имени латиницей
const NICK = {stas:'stanislav', sasha:'aleksandr', lesha:'aleksei', lesa:'aleksei', dima:'dmitri', sergei:'sergei', serezha:'sergei', kostia:'konstantin', kostja:'konstantin', nastia:'anastasia', natasha:'natalia', misha:'mihail', vova:'vladimir', tania:'tatjana', ilja:'ilia', zhenia:'evgeni'};
// «скелет» для сравнения: латиница, без диакритики, i/y/j одинаковы, удвоенные буквы схлопнуты
const skel = s => String(s).toLowerCase().replace(/[а-яё]/g, ch => CYR[ch] ?? ch).normalize('NFD').replace(/[̀-ͯ]/g, '')
  .replace(/kh/g, 'h').replace(/shch/g, 'sh').replace(/[yj]/g, 'i').replace(/[^a-z ]/g, '').replace(/(.)\1+/g, '$1').trim();
const words = s => skel(s).split(/\s+/).filter(Boolean);
const first = s => { const w = words(s)[0] || ''; return NICK[w] ? skel(NICK[w]) : w; };
const dist1 = (a, b) => { if (a === b) return true; if (Math.abs(a.length - b.length) > 1 || Math.min(a.length, b.length) < 5) return false;
  let i = 0, j = 0, e = 0; while (i < a.length && j < b.length) { if (a[i] === b[j]) { i++; j++; continue; } if (++e > 1) return false;
    if (a.length > b.length) i++; else if (b.length > a.length) j++; else { i++; j++; } } return e + (a.length - i) + (b.length - j) <= 1; };
// подходит ли полное имя к короткому из бланка («Natalia Kes», «Rithin M», «Alekser Tr»)
function fits(full, short){
  const sw = words(short); if (!sw.length) return false;
  const tryOrder = fw => { if (!fw.length || !dist1(NICK[fw[0]] ? skel(NICK[fw[0]]) : fw[0], NICK[sw[0]] ? skel(NICK[sw[0]]) : sw[0])) return false;
    const rest = sw.slice(1).join(' '); return !rest || fw.slice(1).join(' ').startsWith(rest) || fw.slice(1).some(w => w.startsWith(rest)); };
  const fw = words(full); return tryOrder(fw) || (fw.length === 2 && tryOrder([fw[1], fw[0]]));
}
const same = (a, b) => { const x = words(a), y = words(b); if (!x.length || !y.length) return false;
  const eq = (p, q) => p.length === q.length && p.every((w, i) => (i === 0 ? first(w) === first(q[i]) || dist1(w, q[i]) : w === q[i] || dist1(w, q[i])));
  return eq(x, y) || (x.length === 2 && eq([x[1], x[0]], y)); };
// предложение имени нового игрока латиницей: «Эрик Гутич» → «Erik Gutich», «Shcherbatyuk Maksim» оставляем
const latin = s => String(s).replace(/[А-ЯЁа-яё]/g, ch => { const l = CYR_NICE[ch.toLowerCase()] ?? ch; return ch === ch.toLowerCase() ? l : l.charAt(0).toUpperCase() + l.slice(1); })
  .replace(/\s+/g, ' ').trim().split(' ').map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ');

// сопоставить имя из бланка: known — известные игроки (полные имена с сайта), fbGroup — имена из списка Facebook этой группы
function resolveName(short, known, fbGroup){
  const fb = fbGroup.filter(n => fits(n, short));
  let k = known.filter(n => fits(n, short));
  // «Aleksei P» из старых вечеров — сокращение «Aleksei Podlesnov»: если есть полное имя, сокращение не предлагаем
  const rest = n => words(n).slice(1).join(' ');
  k = k.filter(n => !k.some(m => m !== n && first(m) === first(n) && rest(m).length > rest(n).length && rest(m).startsWith(rest(n))));
  // если в Facebook есть ровно один подходящий человек — берём известного игрока, который совпадает с ним полностью
  if (fb.length === 1) {
    const exact = k.filter(n => same(fb[0], n));
    if (exact.length === 1) return {name: exact[0], status: 'known', fb: fb[0]};
    // такого полного имени ещё не было (а «Aleksei P» из старых вечеров — не полное имя): новый игрок
    if (!exact.length) return {name: newName(fb[0], short, known), status: 'new', fb: fb[0], options: k};
    k = exact;
  }
  if (k.length > 1 && fb.length) { const nk = k.filter(n => fb.some(f => same(f, n))); if (nk.length) k = nk; }
  if (k.length === 1) return {name: k[0], status: 'known', fb: fb[0] || null};
  if (k.length > 1) return {name: '', status: 'choose', options: k, fb: fb[0] || null};
  if (fb.length > 1) return {name: '', status: 'choose', options: fb.map(f => newName(f, short, known)), fb: null};
  return {name: '', status: 'unknown', fb: null, options: []};
}
// имя нового игрока: из Facebook латиницей, но имя пишем как в бланке, если это то же имя («Ilya», а не «Ilja»; «Stanislav», а не «Стас»),
// а фамилию — как у уже известного игрока с той же фамилией («Shcherbatyuk», а не «Shcherbatjuk»)
function newName(fbName, short, known = []){
  let fw = latin(fbName).split(' ');
  const sw = String(short).trim().split(/\s+/);
  if (fw.length === 2 && !dist1(first(fw[0]), first(sw[0]))) fw = [fw[1], fw[0]];
  if (sw[0] && (first(fw[0]) === first(sw[0]))) fw[0] = sw[0];
  const surnames = known.map(n => n.split(' ').slice(1).join(' ')).filter(Boolean);
  if (fw.length > 1) { const m = surnames.find(x => skel(x) === skel(fw.slice(1).join(' '))); if (m) fw = [fw[0], m]; }
  return fw.join(' ');
}

// пара из Facebook соответствует паре расписания: оба игрока совпадают по полному имени или по короткому из бланка,
// а «Оксана Оксана» (без фамилии) засчитывается хотя бы по имени, если партнёр совпал полностью
function pairMatches(fbPlayers, full, short){
  const strong = (f, i) => same(f, full[i]) || fits(f, short[i]), weak = (f, i) => first(f) === first(full[i]) || first(f) === first(short[i]);
  return [[0, 1], [1, 0]].some(([x, y]) => (strong(fbPlayers[x], 0) && (strong(fbPlayers[y], 1) || weak(fbPlayers[y], 1))) || (strong(fbPlayers[y], 1) && weak(fbPlayers[x], 0)));
}

return {gridFromXlsx, gridFromHtml, gridFromText, parseSchedule, parsePairList, resolveName, pairMatches, fits, same, skel, latin};
})();
if (typeof module !== 'undefined') module.exports = ULSImport;
