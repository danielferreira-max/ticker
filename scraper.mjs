/**
 * Ticker Browser: consulta SOMENTE seis origens autorizadas.
 * - Cinco URLs Google, com a mesma consulta (q) e filtro da última semana (tbs=qdr:w).
 * - Homepage do Pplware.
 * - Lê artigos APENAS ligados a partir dessas seis páginas.
 * - Não usa APIs pagas, proxies, stealth, nem resolve CAPTCHAs.
 * - Regista bloqueios explicitamente e não inventa datas ou empresas.
 * - Produz data/latest.json, que o Apps Script consegue importar.
 *
 * Uso: npm install; npx playwright install chromium; npm run consultar
 */
import { chromium } from 'playwright';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const OUTPUT = path.join(ROOT, 'data', 'latest.json');
const DIA = 86400_000;
const WEEK_MS = 7 * DIA;
const MAX_LINKS = 12;
const MAX_BODY_CHARS = 14000;
const MAX_ATTEMPTS = 2;
const TODAY = new Date();
const HEADLESS = process.env.BROWSER_HEADLESS !== 'false';

const SOURCES = Object.freeze([
  { id: 'Pplware', url: 'https://pplware.sapo.pt/', type: 'pplware' },
  { id: 'Google 1', url: 'https://www.google.pt/search?q=launch%2Bversion%2Bnew%2Bfeatures%2Bintegrated%2Bleading%2Bincluding%2Bable%2Bcertified%2Bspeed%2Befficiency&tbs=qdr%3Aw', type: 'google' },
  { id: 'Google 2', url: 'https://www.google.pt/search?q=been%2Bworking%2Bnew%2Bsystem%2Bprevented%2Banonymous%2Ballow%2Bsolution%2Bbenefits%2Badded&tbs=qdr%3Aw', type: 'google' },
  { id: 'Google 3', url: 'https://www.google.com/search?q=most%2Bprofitable%2Bcompanies%2Bby%2Bmargin&tbs=qdr%3Aw', type: 'google' },
  { id: 'Google 4', url: 'https://www.google.com/search?q=company+insiders+own+earnings+revenue+growth+second+largest+shareholder+insiders+heavily+invested&tbs=qdr%3Aw', type: 'google' },
  { id: 'Google 5', url: 'https://www.google.com/search?q=agreement+greater+china+license+agreement+million&tbs=qdr%3Aw', type: 'google' }
]);

// A lista é meramente indicativa. O Apps Script tem a sua própria lista de empresas.
// A ausência de correspondência NÃO significa que não existam empresas no artigo.
const NAMES = [
  ['Microsoft', 'XNAS:MSFT', /\bMicrosoft\b/i],
  ['Amazon', 'XNAS:AMZN', /\bAmazon(?:\.com)?\b/i],
  ['Micron Technology', 'XNAS:MU', /\bMicron\b/i],
  ['Dell Technologies', 'XNYS:DELL', /\bDell Technologies\b/i],
  ['Netflix', 'XNAS:NFLX', /\bNetflix\b/i],
  ['AMD', 'XNAS:AMD', /\bAMD\b|\bAdvanced Micro Devices\b/i],
  ['NVIDIA', 'XNAS:NVDA', /\bNVIDIA\b/i],
  ['Tesla', 'XNAS:TSLA', /\bTesla\b/i],
  ['Apple', 'XNAS:AAPL', /\bApple\b/i],
  ['Alphabet', 'XNAS:GOOGL', /\bAlphabet(?: Inc)?\b|\bGoogle\b/i],
  ['Oracle', 'XNYS:ORCL', /\bOracle\b/i],
  ['HPE', 'XNYS:HPE', /\bHewlett Packard Enterprise\b/i],
  ['Rigetti', 'XNAS:RGTI', /\bRigetti\b/i],
  ['Palantir', 'XNAS:PLTR', /\bPalantir\b/i],
  ['Samsung Electronics', 'XKRX:005930', /\bSamsung Electronics\b/i],
  ['Broadcom', 'XNAS:AVGO', /\bBroadcom\b/i],
  ['Qualcomm', 'XNAS:QCOM', /\bQualcomm\b/i],
  ['Intel', 'XNAS:INTC', /\bIntel\b/i],
  ['Meta Platforms', 'XNAS:META', /\bMeta Platforms\b/i],
  ['Adobe', 'XNAS:ADBE', /\bAdobe\b/i],
  ['IBM', 'XNYS:IBM', /\bIBM\b|\bInternational Business Machines\b/i],
  ['Bayer', 'XETR:BAYN', /\bBayer\b/i],
  ['Saudi Aramco', 'XSAU:2222', /\bSaudi Aramco\b/i],
  ['TotalEnergies', 'XPAR:TTE', /\bTotalEnergies\b/i],
  ['Eni', 'XMIL:ENI', /\bEni S\.p\.A\b/i],
  ['Zoom Communications', 'XNAS:ZM', /\bZoom Communications\b|\bZoom Video\b/i]
];

const sleep = n => new Promise(resolve => setTimeout(resolve, n));
const compact = text => String(text ?? '').replace(/\s+/g, ' ').trim();
function isPublicURL(raw) {
  try {
    const u = new URL(raw);
    if (!['http:', 'https:'].includes(u.protocol) || u.username || u.password) return false;
    const h = u.hostname.toLowerCase();
    if (h === 'localhost' || h.endsWith('.localhost') || h.endsWith('.local')) return false;
    if (/^(?:\d{1,3}\.){3}\d{1,3}$/.test(h) || h.includes(':')) return false;
    return true;
  } catch { return false; }
}
function cleanResultLink(href) {
  if (!href) return null;
  try {
    const maybe = new URL(href, 'https://www.google.com/');
    let url = maybe;
    if (maybe.hostname.endsWith('google.com') || maybe.hostname.endsWith('google.pt')) {
      if (maybe.pathname === '/url') url = new URL(maybe.searchParams.get('q') || maybe.searchParams.get('url'));
      else return null;
    }
    if (!isPublicURL(url.href)) return null;
    const hostname = url.hostname.toLowerCase();
    if (/(^|\.)google\.(com|pt)$/.test(hostname) || hostname === 'youtube.com') return null;
    url.hash = '';
    for (const q of [...url.searchParams.keys()]) if (/^utm_|^fbclid$|^gclid$/i.test(q)) url.searchParams.delete(q);
    return url.href;
  } catch { return null; }
}
function isPplwareArticle(urlString) {
  try {
    const u = new URL(urlString);
    if (u.hostname !== 'pplware.sapo.pt') return false;
    const parts = u.pathname.split('/').filter(Boolean);
    if (parts.length < 2) return false;
    return !/^(?:categoria|category|tag|author|page|feed|wp-admin|wp-content|wp-json|contactos)$/i.test(parts[0]);
  } catch { return false; }
}
function describeBlock(text, url) {
  const s = String(text || '') + ' ' + String(url || '');
  if (/unusual traffic|Our systems have detected|sorry\/index|captcha|recaptcha|robot check|verify you are human|access denied/i.test(s)) return 'bloqueada';
  if (/consent\.google\.|before you continue to google|antes de continuar para o google/i.test(s)) return 'consentimento';
  return null;
}
function mentionsFromText(text) {
  return NAMES.filter(([, , re]) => re.test(text)).map(([name, listing]) => ({ name, listing }));
}
async function guardedNavigate(page, url, tag) {
  for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
    try {
      const response = await page.goto(url, { waitUntil: 'domcontentloaded', timeout: 25000 });
      const code = response?.status() ?? 0;
      if ([401, 403, 429].includes(code)) return { code, error: 'HTTP ' + code, blocked: true };
      if (code >= 500) throw new Error('HTTP ' + code);
      if (code >= 400) return { code, error: 'HTTP ' + code, blocked: false };
      // O JS da página pode continuar a alterar a DOM após DOMContentLoaded.
      await page.waitForTimeout(1000);
      const title = await page.title().catch(() => '');
      const preview = (await page.locator('body').innerText({ timeout: 8000 }).catch(() => '')).slice(0, 1000);
      const blocked = describeBlock(`${title} ${preview}`, page.url());
      if (blocked) return { code, error: blocked, blocked: true };
      return { code, error: null, blocked: false };
    } catch (error) {
      if (attempt === MAX_ATTEMPTS) return { code: 0, error: compact(error.message).slice(0, 200), blocked: false };
      await sleep(900 * attempt);
    }
  }
  return { code: 0, error: tag + ': timeout', blocked: false };
}

// Resultados orgânicos: apenas links associados a cabeçalhos H3 na área de pesquisa.
async function googleLinks(page) {
  const raw = await page.locator('a:has(h3)').evaluateAll(anchors => anchors.map(a => ({
    href: a.href,
    title: a.querySelector('h3')?.textContent?.trim() || '',
    ads: Boolean(a.closest('#tads, #tadsb, [data-text-ad], [aria-label*="Sponsored"], [aria-label*="Patrocinado"]')),
    withinSearch: Boolean(a.closest('#search, #rso, main, [role="main"]'))
  })));
  const seen = new Set();
  const links = [];
  for (const item of raw) {
    const url = cleanResultLink(item.href);
    if (!url || item.ads || !item.withinSearch || !item.title || seen.has(url)) continue;
    seen.add(url);
    links.push({ url, title: compact(item.title).slice(0, 250) });
    if (links.length >= MAX_LINKS) break;
  }
  return links;
}

// Links editoriais da página principal do Pplware, não tags/menus/publicidade.
async function pplwareLinks(page) {
  const raw = await page.locator('article h2 a, article h3 a, h2.entry-title a, h3.entry-title a, .post-title a, .entry-title a').evaluateAll(anchors => anchors.map(a => ({
    href: a.href, title: a.textContent?.trim() || ''
  })));
  const seen = new Set();
  const links = [];
  for (const item of raw) {
    if (!isPplwareArticle(item.href) || seen.has(item.href) || item.title.length < 12) continue;
    seen.add(item.href);
    links.push({ url: item.href, title: compact(item.title).slice(0, 250) });
    if (links.length >= MAX_LINKS) break;
  }
  return links;
}

function dateInLastWeek(value) {
  if (!value) return null;
  const t = Date.parse(value);
  if (!Number.isFinite(t) || t > Date.now() + 5 * 60_000 || t < Date.now() - WEEK_MS) return null;
  return new Date(t).toISOString();
}

// Metadados publicados: não confundir data de atualização com data original.
async function readArticle(page, source, item) {
  const r = await guardedNavigate(page, item.url, 'artigo');
  if (r.error) return { error: r.error, blocked: r.blocked };
  const meta = await page.evaluate(() => {
    const metaContent = (sel) => document.querySelector(sel)?.getAttribute('content') || '';
    const jsonDates = [];
    for (const node of document.querySelectorAll('script[type="application/ld+json"]')) {
      try {
        const v = JSON.parse(node.textContent || '{}');
        const walk = x => {
          if (!x || typeof x !== 'object') return;
          if (Array.isArray(x)) return x.forEach(walk);
          if (x.datePublished) jsonDates.push(x.datePublished);
          if (x['@graph']) walk(x['@graph']);
        };
        walk(v);
      } catch { /* JSON-LD inválido: ignorar */ }
    }
    const candidates = [
      metaContent('meta[property="article:published_time"]'),
      metaContent('meta[name="datePublished"]'),
      metaContent('meta[itemprop="datePublished"]'),
      ...jsonDates,
      document.querySelector('article time[datetime]')?.getAttribute('datetime') || '',
      document.querySelector('main time[datetime]')?.getAttribute('datetime') || ''
    ].filter(Boolean);
    const body = document.querySelector('article [itemprop="articleBody"], article .entry-content, article .post-content, article .article-content, article, main article, [itemprop="articleBody"]');
    return {
      dates: candidates.slice(0, 8),
      editorial: body?.innerText || '',
      heading: document.querySelector('article h1, main h1, h1')?.innerText || '',
      canonical: document.querySelector('link[rel="canonical"]')?.href || ''
    };
  });
  const publishedAt = meta.dates.map(dateInLastWeek).find(Boolean);
  if (!publishedAt) return { error: 'data de publicação recente não confirmada', blocked: false };
  const text = compact(meta.editorial).slice(0, MAX_BODY_CHARS);
  if (text.length < 120) return { error: 'corpo editorial indisponível', blocked: false };
  const effective = compact(`${meta.heading} ${text}`);
  return {
    article: {
      sourceId: source.id,
      sourceUrl: source.url,
      articleUrl: item.url,
      title: compact(meta.heading || item.title).slice(0, 300),
      publishedAt,
      excerpt: text,
      mentions: mentionsFromText(effective),
      extraction: 'browser.article',
      sentiment: 'nao_verificado'
    }
  };
}

// Consulta uma página origem e os artigos a que ela liga, reutilizando o contexto.
async function scanSource(browser, source, report) {
  const context = await browser.newContext({ locale: 'pt-PT', timezoneId: 'Europe/Lisbon', viewport: { width: 1365, height: 900 } });
  const p = await context.newPage();
  const st = { id: source.id, url: source.url, status: 'por_consultar', method: 'chromium', linksFound: 0, articlesChecked: 0, articlesVerified: 0, errors: [] };
  report.sources.push(st);
  try {
    const r = await guardedNavigate(p, source.url, source.id);
    if (r.error) {
      st.status = r.blocked ? 'bloqueada' : 'inacessivel';
      st.errors.push(r.error);
      return;
    }
    const links = source.type === 'google' ? await googleLinks(p) : await pplwareLinks(p);
    st.linksFound = links.length;
    if (links.length === 0) {
      st.status = 'extracao_incompleta';
      st.errors.push('A página abriu, mas nenhum resultado editorial foi extraído; não se presume ausência de notícias.');
      return;
    }
    st.status = 'consultada';
    for (const link of links) {
      st.articlesChecked++;
      const articlePage = await context.newPage();
      try {
        const result = await readArticle(articlePage, source, link);
        if (result.article) {
          report.articles.push(result.article);
          st.articlesVerified++;
        } else {
          if (st.errors.length < 15) st.errors.push(`${link.title.slice(0, 55)}: ${result.error}`);
        }
      } catch (e) {
        if (st.errors.length < 15) st.errors.push(`${link.title.slice(0, 55)}: ${compact(e.message).slice(0, 120)}`);
      } finally { await articlePage.close().catch(() => {}); }
    }
    if (st.articlesVerified === 0) st.status = 'parcial';
  } catch (e) {
    st.status = 'inacessivel';
    st.errors.push(compact(e.message).slice(0, 250));
  } finally {
    await context.close().catch(() => {});
  }
}

async function main() {
  const report = {
    schemaVersion: 1,
    generatedAt: TODAY.toISOString(),
    allowedSourcesOnly: true,
    windowStart: new Date(TODAY.getTime() - WEEK_MS).toISOString(),
    sources: [], articles: [], notes: [
      'Nenhuma empresa entra neste relatório sem menção editorial encontrada numa das seis páginas de origem.',
      'Menções não determinam sentimento ou benefício; não são recomendações financeiras.',
      'Bloqueios do Google e datas incertas são reportados, nunca contornados ou inventados.'
    ]
  };
  let browser;
  try {
    browser = await chromium.launch({ headless: HEADLESS });
    for (const source of SOURCES) await scanSource(browser, source, report);
  } catch (e) {
    report.fatalError = compact(e.message).slice(0, 500);
  } finally {
    await browser?.close().catch(() => {});
  }
  await fs.mkdir(path.dirname(OUTPUT), { recursive: true });
  // Escrita atómica: evita JSON parcialmente escrito.
  const tmp = OUTPUT + '.tmp';
  await fs.writeFile(tmp, JSON.stringify(report, null, 2), 'utf8');
  await fs.rename(tmp, OUTPUT);
  console.log(JSON.stringify({ generatedAt: report.generatedAt,
    sources: report.sources.map(({ id, status, linksFound, articlesVerified }) => ({ id, status, linksFound, articlesVerified })),
    articles: report.articles.length, fatalError: report.fatalError || null }, null, 2));
  // Deixar relatório disponível mesmo que haja bloqueios. O consumidor decide.
  if (report.fatalError) process.exitCode = 1;
}

await main();
