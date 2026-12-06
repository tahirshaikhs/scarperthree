const $ = id => document.getElementById(id);
const sleep = ms => new Promise(r => setTimeout(r, ms));
const log = m => { const l = $('log'); l.textContent += m + '\n'; l.scrollTop = 1e9; };
let rows = [], stopped = false, running = false;

/* ---------- native fetch bridge (no CORS limits) ---------- */
const pending = {}; let seq = 0;
window.__fetchDone = (id, status, url, b64) => {
  const p = pending[id]; if (!p) return; delete pending[id];
  let html = '';
  try { const bin = atob(b64); const bytes = Uint8Array.from(bin, c => c.charCodeAt(0)); html = new TextDecoder('utf-8').decode(bytes); } catch {}
  p({ status, url, html });
};
function fetchHtml(url) {
  return new Promise((res, rej) => {
    if (typeof Android === 'undefined') {
      fetch(url).then(async r => res({ status: r.status, url: r.url, html: await r.text() })).catch(rej); return;
    }
    const id = String(++seq);
    const t = setTimeout(() => { delete pending[id]; rej(new Error('Request timed out')); }, 60000);
    pending[id] = r => { clearTimeout(t); if (r.status === -1) rej(new Error(r.html)); else res(r); };
    Android.fetchAsync(id, url);
  });
}
const parse = html => new DOMParser().parseFromString(html, 'text/html');

/* ---------- scraping ---------- */
function linksFromHtml(html, base, customSel) {
  const origin = new URL(base).origin, out = new Set();
  if (customSel) {
    parse(html).querySelectorAll(customSel).forEach(a => {
      const el = a.tagName === 'A' ? a : (a.querySelector('a') || a.closest('a'));
      const h = el && el.getAttribute('href');
      if (h) { try { out.add(new URL(h, base).href.split('#')[0]); } catch {} }
    });
    if (out.size) return [...out];
  }
  for (const m of html.matchAll(/\/itm\/(?:[^\/"'\s?<>\\]+\/)?(\d{9,})/g)) out.add(origin + '/itm/' + m[1]);
  return [...out];
}

function scrapeProduct(doc, url) {
  const meta = s => (doc.querySelector(s)?.getAttribute('content') || '').trim();
  const txt = s => (doc.querySelector(s)?.textContent || '').replace(/\s+/g, ' ').trim();
  const title = txt('h1.x-item-title__mainTitle') || txt('h1') || meta('meta[property="og:title"]') || txt('title');
  const price = txt('.x-price-primary') || txt('[itemprop="price"]') || meta('meta[property="product:price:amount"]');
  const description = meta('meta[name="description"]') || meta('meta[property="og:description"]');
  const sels = ['.ux-image-carousel img', '.ux-image-grid img', '.ux-image-filmstrip-carousel img',
                '[class*="image-carousel"] img', '[class*="gallery"] img', '[class*="Gallery"] img'];
  let imgs = []; sels.forEach(s => imgs.push(...doc.querySelectorAll(s)));
  const isEbay = url.includes('ebay');
  if (!imgs.length) imgs = [...doc.querySelectorAll('img')];
  const seen = new Set(), images = [];
  const push = u => {
    if (!u || u.startsWith('data:')) return;
    try { u = new URL(u, url).href; } catch { return; }
    let key = u;
    if (u.includes('ebayimg.com')) {
      u = u.replace(/s-l\d+\.(jpg|jpeg|png|webp)/i, 's-l1600.$1');
      const m = u.match(/\/g\/([^\/]+)\//); key = m ? m[1] : u;
    }
    if (seen.has(key)) return; seen.add(key); images.push(u);
  };
  imgs.forEach(i => push(i.getAttribute('data-zoom-src') || i.getAttribute('data-src') || i.getAttribute('src')));
  if (!images.length || !isEbay) push(meta('meta[property="og:image"]'));
  const ds = doc.querySelector('iframe#desc_ifr')?.getAttribute('src') || '';
  let descSrc = ''; try { descSrc = ds ? new URL(ds, url).href : ''; } catch {}
  const u = new URL(url);
  const itemId = (u.pathname.match(/\/itm\/(?:[^\/]+\/)?(\d+)/) || [])[1] || '';
  return { url: u.origin + u.pathname, itemId, title, price, description, images, descSrc };
}

async function fullDescription(src) {
  try {
    const r = await fetchHtml(src); const doc = parse(r.html);
    doc.querySelectorAll('script,style,noscript').forEach(n => n.remove());
    return (doc.body?.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 32000);
  } catch { return ''; }
}

/* ---------- pagination ---------- */
const PAGE_PARAMS = ['_pgn', 'page', 'pageNumber', 'pg'];
const pageParam = url => { const sp = new URL(url).searchParams; return PAGE_PARAMS.find(k => sp.has(k)) || '_pgn'; };
const startPageOf = url => parseInt(new URL(url).searchParams.get(pageParam(url)), 10) || 1;
function pageUrl(url, n) {
  const u = new URL(url);
  if (n === startPageOf(url) && u.searchParams.has(pageParam(url))) return url;
  if (n === 1 && !u.searchParams.has(pageParam(url))) return url;
  u.searchParams.set(pageParam(url), n); return u.href;
}

/* ---------- excel ---------- */
function buildB64() {
  const cols = Math.max(1, ...rows.map(r => r.images.length));
  const header = ['Item ID', 'URL', 'Title', 'Price', 'Description'];
  for (let i = 1; i <= cols; i++) header.push('image' + i);
  const aoa = [header, ...rows.map(r => {
    const line = [r.itemId, r.url, r.title, r.price, (r.fullDesc || r.description || '').slice(0, 32000)];
    for (let i = 0; i < cols; i++) line.push(r.images[i] || '');
    return line;
  })];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 14 }, { wch: 40 }, { wch: 50 }, { wch: 12 }, { wch: 70 }, ...Array(cols).fill({ wch: 50 })];
  for (let r = 1; r < aoa.length; r++) {
    if (aoa[r][1]) ws[XLSX.utils.encode_cell({ r, c: 1 })].l = { Target: aoa[r][1] };
    for (let c = 5; c < header.length; c++) if (aoa[r][c]) ws[XLSX.utils.encode_cell({ r, c })].l = { Target: aoa[r][c] };
  }
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Products');
  return XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
}
function download() {
  if (!rows.length) return;
  const name = 'products_' + new Date().toISOString().slice(0, 19).replace(/[:T]/g, '-') + '.xlsx';
  const b64 = buildB64();
  if (typeof Android !== 'undefined') log(Android.saveFile(name, b64));
  else { const a = document.createElement('a'); a.href = 'data:application/octet-stream;base64,' + b64; a.download = name; a.click(); }
}

/* ---------- main ---------- */
async function processProduct(url, o, n) {
  try {
    const r = await fetchHtml(url);
    if (r.status >= 400) throw new Error('HTTP ' + r.status);
    const d = scrapeProduct(parse(r.html), r.url || url);
    d.images = d.images.slice(0, o.maxImg);
    if (o.full && d.descSrc) d.fullDesc = await fullDescription(d.descSrc);
    rows.push(d);
    log(`  ✓ #${n} ${d.title.slice(0, 50)} — ${d.images.length} images`);
  } catch (e) {
    log(`  ✗ #${n} ${url} — ${e.message}`);
    rows.push({ url, itemId: '', title: 'ERROR: ' + e.message, price: '', description: '', images: [] });
  }
  $('dl').disabled = false;
}

async function start() {
  if (running) return;
  running = true; stopped = false; rows = [];
  $('log').textContent = ''; $('fill').style.width = '0';
  $('start').disabled = true; $('stop').disabled = false; $('dl').disabled = true;
  const o = { pages: +$('pages').value || 0, maxProd: +$('maxProd').value || 0, maxImg: +$('maxImg').value || 12,
    delay: (+$('delay').value || 0) * 1000, sel: $('sel').value.trim(), direct: $('direct').checked, full: $('fullDesc').checked };
  const CAP = 500, limitReached = () => o.maxProd && rows.length >= o.maxProd;
  const inputs = $('urls').value.split('\n').map(s => s.trim()).filter(Boolean).map(u => /^https?:\/\//i.test(u) ? u : 'https://' + u);
  const seen = new Set();
  try {
    if (!inputs.length) { log('Enter at least one URL.'); return; }
    if (o.direct) {
      for (const u of inputs) { if (stopped || limitReached()) break; await processProduct(u, o, rows.length + 1); await sleep(o.delay); }
    } else {
      for (const listing of inputs) {
        const startPage = startPageOf(listing);
        log(`Starting from page ${startPage}.`);
        for (let p = startPage; p < startPage + CAP && !stopped && !limitReached(); p++) {
          if (o.pages && p - startPage + 1 > o.pages) break;
          const pu = pageUrl(listing, p);
          log(`\n── Page ${p}`);
          let links = [];
          try {
            const r = await fetchHtml(pu);
            if (r.status >= 400) log(`  ! HTTP ${r.status} (site may be blocking the app)`);
            links = linksFromHtml(r.html, r.url || pu, o.sel);
          } catch (e) { log('  ✗ ' + e.message); break; }
          const fresh = links.filter(l => !seen.has(l));
          log(`  ${links.length} product links, ${fresh.length} new`);
          if (!links.length) log('  Tip: tap "Show browser" to see what the site returned (verification page?).');
          if (!fresh.length) { log('  No more products — last page reached.'); break; }
          fresh.forEach(l => seen.add(l));
          for (const url of fresh) {
            if (stopped || limitReached()) break;
            $('count').textContent = `Page ${p} — products done: ${rows.length}`;
            $('fill').style.width = Math.min(95, (p / (o.pages || p + 3)) * 100) + '%';
            await processProduct(url, o, rows.length + 1);
            await sleep(o.delay);
          }
        }
      }
    }
    $('fill').style.width = '100%'; $('count').textContent = `Finished — ${rows.length} products`;
    log(stopped ? '\nStopped.' : '\nDone.');
    if (rows.length) download();
  } finally { running = false; $('start').disabled = false; $('stop').disabled = true; $('dl').disabled = !rows.length; }
}
$('start').addEventListener('click', start);
$('stop').addEventListener('click', () => { stopped = true; log('Stopping after current item…'); });
$('dl').addEventListener('click', download);
$('br').addEventListener('click', () => { if (typeof Android !== 'undefined') Android.toggleBrowser(); });
