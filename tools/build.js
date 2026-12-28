// Menyusun Perpustakaan Pribadi dari file Word.
//
//   buku/<nama-buku>/*.docx                    → satu buku, tiap file satu bagian
//   buku/<nama-buku>/<nama-tema>/*.docx        → buku dengan bagian dikelompokkan per tema
//   artikel/<nama-kumpulan>/*.docx             → kumpulan artikel (Ceramah Tarawih, Khotbah Jumat, ...),
//                                                tiap file satu artikel; subfolder = kelompok (mis. tahun)
//   <folder>/info.json           (opsional)    → judul, warna, judul bagian, file yang dilewati
//
// Hasilnya ditulis ke folder dist/ (tidak perlu disimpan di repo).
// Jalankan:  npm install  lalu  npm run build
const fs = require('fs');
const path = require('path');
const mammoth = require('mammoth');
const cheerio = require('cheerio');

const ROOT = path.join(__dirname, '..');
// Rak yang tampil di halaman depan, berurutan.
const SHELVES = [
  { dir: 'buku', name: 'Buku', unit: 'buku', kind: 'buku' },
  { dir: 'artikel', name: 'Artikel, Ceramah & Khotbah', unit: 'kumpulan', kind: 'artikel' },
];
const OUT = path.join(ROOT, 'dist');
const COLORS = ['#0F6E56', '#1B3A6B', '#7C3AED', '#B45309', '#0369A1', '#BE185D', '#4D7C0F', '#9F1239'];

const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const slug = s => s.toLowerCase().normalize('NFKD').replace(/[^\w\s-]/g, '').trim().replace(/[\s_]+/g, '-').replace(/-+/g, '-') || 'buku';
const firstNum = s => { const m = s.match(/\d+/); return m ? parseInt(m[0], 10) : Infinity; };
const byNum = (a, b) => firstNum(a) - firstNum(b) || a.localeCompare(b, 'id');

// "PERTEMUAN_3-edit.docx" → "Pertemuan 3"
function prettyName(name) {
  let t = name.replace(/\.docx$/i, '').replace(/(\p{L})(\d)/gu, '$1 $2').replace(/[_]+/g, ' ').replace(/\s*-\s*(edit|final|revisi|rev)\b.*$/i, '').replace(/\s+/g, ' ').trim();
  if (t === t.toUpperCase()) t = t.toLowerCase().replace(/(^|\s|-)(\p{L})/gu, (m, a, b) => a + b.toUpperCase());
  return t;
}

function isArabic(t) {
  const letters = t.replace(/[\s\d\p{P}\p{S}]/gu, '');
  if (!letters) return false;
  const ar = (letters.match(/[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/g) || []).length;
  return ar / letters.length > 0.6;
}

// ── Rapikan HTML hasil mammoth supaya enak dibaca di layar kecil ──
function tidy(html) {
  const $ = cheerio.load(`<div id="r">${html}</div>`, null, false);
  const r = $('#r');

  r.find('p').each((_, p) => {
    const t = $(p).text().trim();
    if (!t && !$(p).find('img').length) $(p).remove();
    else if (/^[━─_=\-–—\s]+$/.test(t)) $(p).remove();
  });
  r.find('h1,h2,h3,h4').each((_, h) => { $(h).html($(h).text().trim()); });

  // dokumen tanpa style Heading: paragraf pendek yang seluruhnya tebal dijadikan subjudul
  r.children('p').each((_, p) => {
    const $p = $(p);
    const t = $p.text().replace(/\s+/g, ' ').trim();
    const plain = $p.clone(); plain.find('strong,b,em,i,br').remove();
    if (!$p.find('strong').length || plain.text().trim() || isArabic(t)) return;
    const inner = $p.html().replace(/<\/?strong>/g, '');
    if (t.length <= 60 && /:$/.test(t) && !/^\d/.test(t)) { $p.replaceWith(`<h3>${inner}</h3>`); return; }
    if (t.length > 90 || /[.:;,?!]$/.test(t)) { $p.addClass('hl'); return; }
    const tag = /^\d+(\.\d+)+\.?\s/.test(t) ? 'h2' : 'h3';
    $p.replaceWith(`<${tag}>${inner}</${tag}>`);
  });

  // tabel satu sel → kotak bacaan
  r.find('table').each((_, t) => {
    const cells = $(t).find('td,th');
    if (cells.length === 1) $(t).replaceWith(`<div class="box">${cells.first().html()}</div>`);
  });

  // paragraf berawalan "•" berurutan → daftar berpoin
  const bulletRe = /^\s*[•●▪◦‣\-–]\s+/;
  r.find('p').each((_, p) => {
    const $p = $(p);
    if (!bulletRe.test($p.text()) || $p.parent().is('li')) return;
    const h = $p.html().replace(/^(\s|&nbsp;)*[•●▪◦‣\-–](\s|&nbsp;)+/, '');
    const prev = $p.prev();
    if (prev.is('ul.bl')) { prev.append(`<li>${h}</li>`); $p.remove(); }
    else $p.replaceWith(`<ul class="bl"><li>${h}</li></ul>`);
  });

  r.find('p,li').each((_, el) => { if ($(el).hasClass('ar') || isArabic($(el).text())) $(el).addClass('ar').attr('dir', 'rtl'); });
  r.find('a[href^="http"]').attr('target', '_blank').attr('rel', 'noopener');
  r.find('a[id^="_Toc"]:empty').remove();
  r.find('table').each((_, t) => { $(t).wrap('<div class="tw"></div>'); });
  return r.html();
}

// Gaya paragraf khusus yang sering dipakai di naskah Word
const STYLE_MAP = [
  "p[style-name='Daftar'] => p.daftar:fresh",
  "p[style-name='Ayat Arab'] => p.ar:fresh",
  "p[style-name='Arab'] => p.ar:fresh",
  "p[style-name='Terjemah'] => p.terjemah:fresh",
  "p[style-name='Catatan'] => p.catatan:fresh",
  "p[style-name='Tengah'] => p.tengah:fresh",
  "p[style-name='Judul Depan'] => p.judul-depan:fresh",
];

// Gambar disimpan sebagai file terpisah agar halaman tetap ringan
let IMG_N = 0;
function convertOpts(prefix) {
  return {
    styleMap: STYLE_MAP,
    convertImage: mammoth.images.imgElement(img => img.read().then(buf => {
      const ext = (img.contentType.split('/')[1] || 'png').replace('jpeg', 'jpg').replace(/[^a-z0-9]/g, '');
      const name = `img/${prefix}-${++IMG_N}.${ext}`;
      fs.mkdirSync(path.join(OUT, 'img'), { recursive: true });
      fs.writeFileSync(path.join(OUT, name), buf);
      return { src: name };
    })),
  };
}

// Satu file Word berisi satu buku utuh → dipecah per bab (Heading 1).
// Paragraf daftar isi (bertanda _Toc) yang bukan judul:
//   "Bagian I: …" diikuti bab  → nama kelompok
//   lainnya ("Pembuka: …", "Daftar Sumber") → bab tersendiri tanpa nomor
function splitBook(html) {
  const $ = cheerio.load(`<div id="r">${html}</div>`, null, false);
  const nodes = $('#r').children().toArray();
  const text = el => $(el).clone().find('br').replaceWith(' ').end().text().replace(/\s+/g, ' ').trim();
  const isMarker = el => el.tagName === 'p' && $(el).find('a[id^="_Toc"]').length && text(el);
  const nextSig = i => { for (let j = i + 1; j < nodes.length; j++) if (text(nodes[j]) || $(nodes[j]).find('img').length) return nodes[j]; return null; };
  const out = [];
  let cur = { title: 'Halaman Depan', group: '', num: false, parts: [] };
  let group = '';
  let bab = 0;
  nodes.forEach((el, i) => {
    if (el.tagName === 'h1' || isMarker(el)) {
      const t = text(el);
      const nx = nextSig(i);
      if (el.tagName !== 'h1' && nx && (nx.tagName === 'h1' || isMarker(nx))) { group = t; return; }
      if (cur.parts.length) out.push(cur);
      const isBab = el.tagName === 'h1';
      cur = { title: t, group: isBab ? group : '', num: isBab ? ++bab : false, parts: [] };
      if (!isBab) group = '';
      return;
    }
    // daftar isi cetak (dengan nomor halaman) tidak berguna di layar
    if ($(el).hasClass('daftar') || /^daftar isi$/i.test(text(el))) return;
    cur.parts.push($.html(el));
  });
  if (cur.parts.length) out.push(cur);
  return out.map(c => ({ ...c, html: c.parts.join('') }));
}

function readInfo(dir) {
  const f = path.join(dir, 'info.json');
  if (!fs.existsSync(f)) return {};
  try { return JSON.parse(fs.readFileSync(f, 'utf8')); }
  catch (e) { console.warn(`⚠ ${path.relative(ROOT, f)} tidak bisa dibaca: ${e.message}`); return {}; }
}

function listDocx(dir) {
  return fs.readdirSync(dir).filter(f => /\.docx$/i.test(f) && !f.startsWith('~$')).sort(byNum);
}

// label bawaan kumpulan artikel menurut nama foldernya
function defaultLabel(folder, kind) {
  if (kind !== 'artikel') return 'Bagian';
  if (/kh[ou]t?bah/i.test(folder)) return 'Khotbah';
  if (/ceramah|kultum|tausiyah/i.test(folder)) return 'Ceramah';
  return 'Artikel';
}

async function buildBook(shelf, folder, idx) {
  const dir = path.join(ROOT, shelf.dir, folder);
  const info = readInfo(dir);
  const skip = new Set(info.lewati || []);
  const titles = info.judulBagian || {};
  let label = info.label || defaultLabel(folder, shelf.kind);

  // kumpulkan file: langsung di folder buku, lalu per subfolder (tema)
  const entries = listDocx(dir).map(f => ({ rel: f, group: '' }));
  const subs = fs.readdirSync(dir, { withFileTypes: true }).filter(d => d.isDirectory()).map(d => d.name);
  const order = info.urutanTema || [];
  subs.sort((a, b) => {
    const ia = order.indexOf(a), ib = order.indexOf(b);
    return (ia < 0 ? 999 : ia) - (ib < 0 ? 999 : ib) || byNum(a, b);
  });
  for (const s of subs) {
    // angka di depan nama folder tema hanya untuk urutan: "1 Iman kepada Kitab" → "Iman kepada Kitab"
    const g = (info.namaTema || {})[s] || prettyName(s.replace(/^\d+[\s._-]*/, '')) || s;
    listDocx(path.join(dir, s)).forEach(f => entries.push({ rel: s + '/' + f, group: g }));
  }

  const seen = new Map();
  const chapters = [];
  const counter = {};
  const bookSlug = (shelf.kind === 'buku' ? '' : shelf.dir + '-') + slug(folder);
  let cover = null;
  let groupWord = shelf.kind === 'buku' ? 'tema' : 'kelompok';

  // satu file Word yang berisi banyak bab → pecah per bab
  if (entries.length === 1 && info.pecah !== false) {
    const e = entries[0];
    const file = path.join(dir, e.rel);
    const before = IMG_N;
    const res = await mammoth.convertToHtml({ path: file }, convertOpts(bookSlug));
    const parts = splitBook(res.value);
    if (parts.filter(p => p.num).length >= 3) {
      const m = res.value.match(/<img[^>]+src="(img\/[^"]+)"/);
      if (m && IMG_N > before) cover = m[1];
      const lb = info.label || 'Bab';
      label = lb;
      groupWord = 'bagian';
      for (const p of parts) {
        chapters.push({
          n: p.num ? String(p.num) : '·',
          t: (info.judulBagian || {})[p.title] || p.title,
          s: p.num ? lb + ' ' + p.num : p.title.split(':')[0],
          g: p.group,
          f: shelf.dir + '/' + folder + '/' + e.rel,
          h: tidy(p.html),
        });
      }
      console.log(`  · ${e.rel} dipecah menjadi ${chapters.length} bagian`);
      entries.length = 0;
    }
  }

  for (const e of entries) {
    if (skip.has(e.rel) || skip.has(path.basename(e.rel))) { console.log(`  · dilewati (info.json): ${e.rel}`); continue; }
    const file = path.join(dir, e.rel);
    const raw = (await mammoth.extractRawText({ path: file })).value.trim();
    if (seen.has(raw)) { console.log(`  · dilewati, isinya sama dengan ${seen.get(raw)}: ${e.rel}`); continue; }
    seen.set(raw, e.rel);
    const html = tidy((await mammoth.convertToHtml({ path: file }, convertOpts(bookSlug))).value);
    counter[e.group] = (counter[e.group] || 0) + 1;
    // buku: nomor diambil dari nama file (Pertemuan 3); artikel: nomor urut saja,
    // karena angka di judul artikel biasanya tahun atau tanggal
    const n = shelf.kind === 'buku' ? firstNum(path.basename(e.rel)) : Infinity;
    const num = Number.isFinite(n) ? String(n) : String(counter[e.group]);
    chapters.push({
      n: num,
      t: titles[e.rel] || titles[path.basename(e.rel)] || prettyName(path.basename(e.rel)),
      s: label + ' ' + num,
      g: e.group,
      f: shelf.dir + '/' + folder + '/' + e.rel,
      h: html,
    });
  }
  if (!chapters.length) { console.log(`  (kosong) ${folder}`); return null; }

  const book = {
    folder,
    slug: bookSlug,
    cover,
    shelf: shelf.dir,
    label,
    title: info.judul || prettyName(folder),
    subtitle: info.subjudul || `${chapters.length} ${label.toLowerCase()}`,
    color: info.warna || COLORS[idx % COLORS.length],
    icon: info.ikon || (prettyName(info.judul || folder).match(/\p{L}/u) || ['📖'])[0].toUpperCase(),
    count: chapters.filter(c => c.n !== '·').length,
    groupWord,
    groups: [...new Set(chapters.map(c => c.g).filter(Boolean))],
  };
  const tpl = fs.readFileSync(path.join(__dirname, 'reader-template.html'), 'utf8');
  const data = JSON.stringify(chapters).replace(/</g, '\\u003c');
  const html = tpl
    .replace(/{{TITLE}}/g, esc(book.title))
    .replace(/{{SUBTITLE}}/g, esc(book.subtitle))
    .replace(/{{COLOR}}/g, book.color)
    .replace(/{{LABEL}}/g, esc(label))
    .replace(/{{KEY}}/g, book.slug)
    .replace('{{DATA}}', () => data);
  fs.writeFileSync(path.join(OUT, book.slug + '.html'), html, 'utf8');
  console.log(`✓ ${book.slug}.html  (${chapters.length} bagian)  ${book.title}`);
  return book;
}

function copyDir(from, to) {
  fs.mkdirSync(to, { recursive: true });
  for (const e of fs.readdirSync(from, { withFileTypes: true })) {
    const a = path.join(from, e.name), b = path.join(to, e.name);
    if (e.isDirectory()) copyDir(a, b); else fs.copyFileSync(a, b);
  }
}

(async () => {
  fs.rmSync(OUT, { recursive: true, force: true });
  fs.mkdirSync(OUT, { recursive: true });
  const books = [];
  let sections = '';
  for (const shelf of SHELVES) {
    const src = path.join(ROOT, shelf.dir);
    const folders = fs.existsSync(src)
      ? fs.readdirSync(src, { withFileTypes: true }).filter(d => d.isDirectory()).map(d => d.name).sort((a, b) => a.localeCompare(b, 'id'))
      : [];
    const list = [];
    for (const f of folders) { const b = await buildBook(shelf, f, books.length); if (b) { books.push(b); list.push(b); } }
    if (!list.length) continue;
    const cards = list.map(b => `
      <a class="book" href="${b.slug}.html" style="--c:${b.color}">
        <div class="spine${shelf.kind === 'artikel' ? ' art' : ''}${b.cover ? ' img' : ''}">${b.cover ? `<img src="${b.cover}" alt="">` : `<span>${esc(b.icon)}</span>`}</div>
        <div class="meta"><b>${esc(b.title)}</b><small>${b.count} ${esc(b.label.toLowerCase())}${b.groups.length ? ' · ' + b.groups.length + ' ' + b.groupWord : ''}</small>
        <span class="last" data-k="pp-${b.slug}" data-l="${esc(b.label.toLowerCase())}"></span></div>
      </a>`).join('');
    sections += `\n  <h2 class="sh">${esc(shelf.name)}</h2>\n  <section class="shelf">${cards}\n  </section>`;
  }
  const summary = SHELVES.map(sh => { const n = books.filter(b => b.shelf === sh.dir).length; return n ? `${n} ${sh.unit}` : ''; }).filter(Boolean).join(' · ') || 'Belum ada isi';
  const idx = fs.readFileSync(path.join(__dirname, 'index-template.html'), 'utf8')
    .replace('{{SHELVES}}', () => sections || '<p class="empty">Belum ada bacaan. Upload folder berisi file Word ke <code>buku/</code> atau <code>artikel/</code> di GitHub.</p>')
    .replace('{{SUMMARY}}', summary);
  fs.writeFileSync(path.join(OUT, 'index.html'), idx, 'utf8');

  const sw = fs.readFileSync(path.join(__dirname, 'sw-template.js'), 'utf8')
    .replace('{{VERSION}}', 'pp-' + Date.now())
    .replace('{{PAGES}}', books.map(b => `'./${b.slug}.html'`).join(', '));
  fs.writeFileSync(path.join(OUT, 'sw.js'), sw, 'utf8');

  for (const f of ['manifest.webmanifest']) fs.copyFileSync(path.join(ROOT, f), path.join(OUT, f));
  copyDir(path.join(ROOT, 'icons'), path.join(OUT, 'icons'));
  for (const sh of SHELVES) { const src = path.join(ROOT, sh.dir); if (fs.existsSync(src)) copyDir(src, path.join(OUT, sh.dir)); }
  console.log(`\nSelesai: ${summary}`);
})().catch(e => { console.error(e); process.exit(1); });
