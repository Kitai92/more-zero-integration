// Выгрузка справочника из Notion в reference/reference.json для приложения (офлайн-справочник с поиском).
// Запуск: NOTION_TOKEN=... node tools/notion-export.mjs   (робот GitHub делает это каждую ночь, см. .github/workflows/reference.yml)
// Токен — ключ внутренней интеграции Notion, у которой есть доступ к странице «База знаний More & Zero».
// Текст PDF вытаскивается только для поиска и чтения; сами файлы открываются из Notion по ссылке.
import { writeFileSync, mkdirSync } from 'node:fs';
import { createHash } from 'node:crypto';

const TOKEN = process.env.NOTION_TOKEN;
const ROOT = process.env.NOTION_ROOT || '43720000bff1818d8685fc7e0cba8545'; // «База знаний More & Zero»
const SKIP = new Set(['691bd08c3d2b4b6493dec6bd7f5db73e']);                // «Архив» целиком не тянем: из разделов на его страницы есть прямые ссылки
const SITE = 'https://aeolian-manta-3ae.notion.site/';                     // публичный сайт базы: ссылки на файлы и «открыть в Notion»
const MAX_DEPTH = Number(process.env.MAX_DEPTH || 4);
const MAX_PAGES = Number(process.env.MAX_PAGES || 2500);
const PDF_MAX_BYTES = 40 * 1024 * 1024;
const PDF_MAX_CHARS = 60000;
const OUT_DIR = process.env.OUT_DIR || 'reference';
// Папка «Материалы» на Google Диске (доступ по ссылке): если там лежит файл с тем же названием, что в Notion,
// кнопка «Открыть» ведёт на Диск — там PDF открывается сразу, без страницы Notion.
const DRIVE_FOLDER = process.env.DRIVE_FOLDER ?? '1Y6ypxwpFPh1xpgb-PVJAHyD60DuBBmNX';

if (!TOKEN) { console.error('Нет NOTION_TOKEN'); process.exit(1); }

const plain = id => String(id).replace(/-/g, '');
const sleep = ms => new Promise(r => setTimeout(r, ms));

async function notion(path, opts = {}) {
  for (let attempt = 0; attempt < 6; attempt++) {
    await sleep(Number(process.env.NOTION_DELAY_MS ?? 340)); // лимит Notion ~3 запроса в секунду
    const res = await fetch('https://api.notion.com/v1/' + path, {
      method: opts.body ? 'POST' : 'GET',
      headers: { Authorization: 'Bearer ' + TOKEN, 'Notion-Version': '2022-06-28', 'Content-Type': 'application/json' },
      body: opts.body ? JSON.stringify(opts.body) : undefined
    });
    if (res.status === 429 || res.status >= 500) { await sleep(1500 * (attempt + 1)); continue; }
    const data = await res.json();
    if (!res.ok) { const e = new Error(`${res.status} ${data.code || ''} ${path}`); e.status = res.status; throw e; }
    return data;
  }
  throw new Error('Notion не отвечает: ' + path);
}

async function listChildren(id) {
  const out = []; let cursor;
  do {
    const d = await notion(`blocks/${id}/children?page_size=100` + (cursor ? '&start_cursor=' + cursor : ''));
    out.push(...d.results); cursor = d.has_more ? d.next_cursor : null;
  } while (cursor);
  return out;
}

async function queryDatabase(id) {
  const out = []; let cursor;
  do {
    const d = await notion(`databases/${id}/query`, { body: Object.assign({ page_size: 100 }, cursor ? { start_cursor: cursor } : {}) });
    out.push(...d.results); cursor = d.has_more ? d.next_cursor : null;
  } while (cursor);
  return out;
}

// ---------- файлы на Google Диске ----------
const driveFiles = new Map(); // нормализованное имя → ссылка
const fileKey = n => noCopySuffix(String(n || '')).toLowerCase().replace(/ё/g, 'е').replace(/\.[a-z0-9]{2,5}$/, '').replace(/[^a-zа-я0-9]+/g, '');
const unhtml = s => s.replace(/&amp;/g, '&').replace(/&#39;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
async function crawlDrive(folderId, depth = 0) {
  if (depth > 4) return;
  const res = await fetch('https://drive.google.com/embeddedfolderview?id=' + folderId);
  if (!res.ok) throw new Error('Диск ответил ' + res.status);
  const html = await res.text();
  const re = /<a href="([^"]+)"[^>]*>[\s\S]*?<div class="flip-entry-title">([\s\S]*?)<\/div>/g;
  let m;
  while ((m = re.exec(html))) {
    const url = unhtml(m[1]), name = unhtml(m[2]).trim();
    const sub = url.match(/\/folders\/([\w-]+)/);
    if (sub) await crawlDrive(sub[1], depth + 1);
    else if (/\/file\/d\//.test(url)) driveFiles.set(fileKey(name), url.replace(/\?usp=drive_web$/, ''));
  }
}

// ---------- состояние обхода ----------
const pages = {};         // id → { t, i, s, b }
const order = [];
const queue = [];         // [id, depth, sectionId]
const seen = new Set();
const titles = {};        // id → заголовок (и для недоступных, если известен)
const stats = { pdf: 0, pdfFail: 0, skipped: 0, drive: 0 };

function enqueue(id, depth, section) {
  id = plain(id);
  if (seen.has(id) || SKIP.has(id) || depth > MAX_DEPTH) return;
  seen.add(id); queue.push([id, depth, section]);
}

/** Rich text → строка: **жирный**, [текст](url), [[id|название]] для страниц. */
function rich(arr, ctx) {
  return (arr || []).map(r => {
    let t = r.plain_text || '';
    if (r.type === 'mention' && r.mention.type === 'page') {
      const id = plain(r.mention.page.id);
      titles[id] = titles[id] || t;
      enqueue(id, ctx.depth + 1, ctx.section);
      return `[[${id}|${t.replace(/[|\]]/g, ' ')}]]`;
    }
    if (r.type === 'mention' && r.mention.type === 'database') return t;
    if (!t.trim()) return t;
    const a = r.annotations || {};
    if (a.code) t = '`' + t + '`';
    if (a.bold) t = '**' + t + '**';
    if (r.href && r.type !== 'mention') t = `[${t}](${r.href})`;
    return t;
  }).join('');
}

function pageTitle(p) {
  const prop = Object.values(p.properties || {}).find(v => v.type === 'title');
  return prop ? prop.title.map(x => x.plain_text).join('').trim() : '';
}
function pageIcon(p) { return p.icon && p.icon.type === 'emoji' ? p.icon.emoji : ''; }

/**
 * Фрагменты страницы PDF → читаемый текст. Пробелы между словами pdf.js отдаёт сам, свои не добавляем.
 * Строки, перенесённые только из-за ширины колонки, склеиваем в абзац; между абзацами с отступом — пустая строка.
 */
function layoutText(items) {
  const lines = []; let cur = null;
  for (const it of items) {
    if (it.str && !cur) cur = { t: '', x: it.transform[4], y: it.transform[5], r: 0, h: 0 };
    if (cur) {
      cur.t += it.str;
      if (it.str.trim()) { cur.r = Math.max(cur.r, it.transform[4] + it.width); cur.h = Math.max(cur.h, it.height); }
      if (it.hasEOL) { lines.push(cur); cur = null; }
    }
  }
  if (cur) lines.push(cur);
  const rows = lines.map(l => ({ ...l, t: l.t.replace(/\s+/g, ' ').trim() })).filter(l => l.t);
  let out = '';
  rows.forEach((l, i) => {
    const p = rows[i - 1];
    if (!p) { out = l.t; return; }
    const gap = p.y - l.y, h = Math.max(p.h, l.h) || 1;
    const sameX = Math.abs(p.x - l.x) < 2 && gap > 0, far = gap > h * 1.7;
    const sameColumn = sameX && Math.abs(p.h - l.h) < 1;
    // правый край колонки = самая длинная строка с тем же левым краем и кеглем
    const right = Math.max(...rows.filter(q => Math.abs(q.x - l.x) < 2 && Math.abs(q.h - l.h) < 1).map(q => q.r));
    const width = right - l.x;
    const word = (l.r - l.x) * l.t.split(' ')[0].length / l.t.length;
    const midSentence = !/[.!?:;»)]$/.test(p.t);
    // фраза продолжается со строчной буквы (или с тире посреди предложения), и предыдущая строка не короткая
    const continues = midSentence && p.r - p.x > width * 0.6 && gap < h * 2.6
      && (/^[a-zа-яё]/.test(l.t) || (/^—\s/.test(l.t) && !/^—\s/.test(p.t)));
    // строка дошла до края широкой колонки; в узких колонках так выглядят списки, их не склеиваем
    const full = !far && width > h * 20 && !/^[•—–\-▪●]\s/.test(l.t) && p.r + word > right - h * 0.3;
    const wrapped = sameColumn && (continues || full);
    if (wrapped) out += (/[a-zа-яё]-$/i.test(p.t) ? '' : ' ') + l.t;
    else out += (sameX && far ? '\n\n' : '\n') + l.t;
  });
  return out;
}

let pdfjs = null;
async function pdfText(url) {
  try {
    if (!pdfjs) pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const res = await fetch(url);
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const len = Number(res.headers.get('content-length') || 0);
    if (len > PDF_MAX_BYTES) return '';
    const buf = new Uint8Array(await res.arrayBuffer());
    if (buf.length > PDF_MAX_BYTES) return '';
    const doc = await pdfjs.getDocument({ data: buf, useSystemFonts: true, isEvalSupported: false, verbosity: 0 }).promise;
    let text = '';
    for (let i = 1; i <= doc.numPages && text.length < PDF_MAX_CHARS; i++) {
      const page = await doc.getPage(i);
      text += layoutText((await page.getTextContent()).items) + '\n\n';
    }
    await doc.destroy();
    stats.pdf++;
    return text.replace(/\n{3,}/g, '\n\n').trim().slice(0, PDF_MAX_CHARS);
  } catch (e) {
    stats.pdfFail++;
    console.warn('  PDF не прочитан:', e.message);
    return '';
  }
}

/** «Файл (1).pdf» → «Файл.pdf»: хвост браузера у повторно скачанных файлов. */
const noCopySuffix = n => n.replace(/\s*\(\d{1,2}\)(?=\.[a-z0-9]{2,5}$)/i, '');
function fileName(b, f) {
  if (f.name) return noCopySuffix(f.name);
  const cap = (f.caption || []).map(x => x.plain_text).join('');
  if (cap) return cap;
  try { return decodeURIComponent(decodeURIComponent((f.file || f.external).url.split('?')[0].split('/').pop())); } catch (e) { return 'Файл'; }
}

/** Блоки страницы → компактный список для приложения. */
async function convert(blocks, ctx, out) {
  for (const b of blocks) {
    const v = b[b.type] || {};
    const kids = async () => (b.has_children ? convert(await listChildren(b.id), ctx, []) : []);
    switch (b.type) {
      case 'paragraph': { const t = rich(v.rich_text, ctx); if (t.trim()) out.push(['p', t]); if (b.has_children) out.push(...await kids()); break; }
      case 'heading_1': case 'heading_2': case 'heading_3': {
        const lvl = 'h' + b.type.slice(-1); const t = rich(v.rich_text, ctx);
        if (v.is_toggleable) out.push(['toggle', t, await kids(), lvl]); else if (t.trim()) out.push([lvl, t]);
        break;
      }
      case 'bulleted_list_item': out.push(['li', rich(v.rich_text, ctx), await kids()]); break;
      case 'numbered_list_item': out.push(['ol', rich(v.rich_text, ctx), await kids()]); break;
      case 'to_do': out.push(['li', (v.checked ? '☑ ' : '☐ ') + rich(v.rich_text, ctx), await kids()]); break;
      case 'quote': out.push(['quote', rich(v.rich_text, ctx), await kids()]); break;
      case 'callout': out.push(['callout', (v.icon && v.icon.emoji) || '💡', rich(v.rich_text, ctx), await kids()]); break;
      case 'toggle': out.push(['toggle', rich(v.rich_text, ctx), await kids()]); break;
      case 'code': out.push(['code', (v.rich_text || []).map(r => r.plain_text).join('')]); break;
      case 'divider': out.push(['hr']); break;
      case 'column_list': case 'column': case 'synced_block': case 'template':
        if (b.has_children) out.push(...await kids()); break;
      case 'table': {
        const rows = (await listChildren(b.id)).filter(r => r.type === 'table_row').map(r => r.table_row.cells.map(c => rich(c, ctx)));
        out.push(['table', rows, !!v.has_column_header]);
        break;
      }
      case 'child_page': {
        const id = plain(b.id); titles[id] = v.title;
        enqueue(id, ctx.depth + 1, ctx.depth === 0 ? id : ctx.section);
        if (ctx.depth === 0 && !SKIP.has(id)) sections.push({ id, t: v.title, i: '' });
        out.push(['page', id, v.title]);
        break;
      }
      case 'link_to_page': {
        const id = plain(v.page_id || v.database_id || '');
        if (v.type === 'page_id' && id) { enqueue(id, ctx.depth + 1, ctx.section); out.push(['page', id, titles[id] || '']); }
        break;
      }
      case 'child_database': {
        let rows = [];
        try { rows = await queryDatabase(b.id); } catch (e) { console.warn('  база недоступна:', v.title, e.message); }
        const section = ctx.depth === 0 ? 'db_' + plain(b.id) : ctx.section;
        if (ctx.depth === 0) sections.push({ id: section, t: v.title || 'База', i: '🗓' });
        const items = rows.map(r => ({ id: plain(r.id), t: pageTitle(r), i: pageIcon(r) }));
        items.sort((a, b) => a.t.localeCompare(b.t, 'ru', { numeric: true }));
        if (v.title && !/^(New database|Untitled|Без названия)$/i.test(v.title.trim())) out.push(['h3', v.title]);
        for (const it of items) { titles[it.id] = it.t; enqueue(it.id, ctx.depth + 1, section); out.push(['page', it.id, it.t]); }
        break;
      }
      case 'file': case 'pdf': case 'video': case 'audio': {
        const src = v.type === 'file' ? v.file.url : (v.external && v.external.url);
        const name = fileName(b, v);
        const link = v.type === 'external' ? src : (driveFiles.get(fileKey(name)) || SITE + ctx.page + '#' + plain(b.id));
        if (driveFiles.has(fileKey(name))) stats.drive++;
        const isPdf = /\.pdf$/i.test(name) || b.type === 'pdf' || /\.pdf(\?|$)/i.test(src || '');
        const text = isPdf && v.type === 'file' && src ? await pdfText(src) : '';
        out.push(['file', name, link, text]);
        break;
      }
      case 'bookmark': case 'embed': case 'link_preview': {
        const url = v.url; const cap = (v.caption || []).map(x => x.plain_text).join('');
        if (url) out.push(['p', `[${cap || url}](${url})`]);
        break;
      }
      case 'image': break; // картинки не тащим: тяжело, смысла для поиска нет
      case 'equation': out.push(['p', v.expression || '']); break;
      default: if (b.has_children) out.push(...await kids());
    }
  }
  return out;
}

const sections = [];       // разделы = страницы и базы на главной, в порядке появления

async function main() {
  if (DRIVE_FOLDER) {
    try { await crawlDrive(DRIVE_FOLDER); console.log(`Google Диск: ${driveFiles.size} файлов`); }
    catch (e) { console.warn('Google Диск недоступен, файлы откроются из Notion:', e.message); }
  }
  enqueue(ROOT, 0, null);
  while (queue.length && order.length < MAX_PAGES) {
    const [id, depth, section] = queue.shift();
    let meta;
    try { meta = await notion('pages/' + id); }
    catch (e) { stats.skipped++; console.warn('пропуск', id, titles[id] || '', e.message); continue; }
    if (meta.archived || meta.in_trash) { stats.skipped++; continue; }
    const t = pageTitle(meta) || titles[id] || 'Без названия';
    titles[id] = t;
    console.log(`${'  '.repeat(depth)}${t}`);
    const blocks = await convert(await listChildren(id), { depth, section: section || id, page: id }, []);
    pages[id] = { t, i: pageIcon(meta), s: depth === 0 ? '' : (section || id), d: depth, b: blocks, e: meta.last_edited_time };
    order.push(id);
  }

  // Пустые строки баз Notion (без названия и без текста) — мусор: убираем их и ссылки на них
  const empty = new Set(order.filter(id => pages[id].t === 'Без названия' && !pages[id].b.length));
  if (empty.size) {
    for (let k = order.length - 1; k >= 0; k--) if (empty.has(order[k])) { delete pages[order[k]]; order.splice(k, 1); }
    const clean = bl => bl.filter(x => !(x[0] === 'page' && empty.has(x[1]))).map(x => x.map(f => Array.isArray(f) && f.every(Array.isArray) ? clean(f) : f));
    for (const id of order) pages[id].b = clean(pages[id].b);
    console.log(`Убрано пустых страниц без названия: ${empty.size}`);
  }

  for (const sec of sections) if (pages[sec.id]) { sec.t = pages[sec.id].t; sec.i = pages[sec.id].i; }
  const live = sections.filter(sec => pages[sec.id] || sec.id.startsWith('db_'));

  const body = { root: ROOT, site: SITE, sections: live, pages: Object.fromEntries(order.map(id => [id, pages[id]])) };
  const json = JSON.stringify(body);
  const version = createHash('sha1').update(json).digest('hex').slice(0, 12);
  const generated = new Date().toISOString();
  mkdirSync(OUT_DIR, { recursive: true });
  writeFileSync(`${OUT_DIR}/reference.json`, JSON.stringify(Object.assign({ version, generated }, body)));
  writeFileSync(`${OUT_DIR}/meta.json`, JSON.stringify({ version, generated, pages: order.length, bytes: json.length }) + '\n');
  console.log(`\nГотово: ${order.length} страниц, ${live.length} разделов, PDF прочитано ${stats.pdf} (ошибок ${stats.pdfFail}), ссылок на Диск ${stats.drive}, пропущено ${stats.skipped}, ${(json.length / 1024).toFixed(0)} КБ, версия ${version}`);
}

main().catch(e => { console.error(e); process.exit(1); });
