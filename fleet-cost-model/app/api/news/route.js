import Parser from 'rss-parser';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const parser = new Parser({ timeout: 9000, headers: { 'User-Agent': 'fleet-cost-model/1.0' } });

// Build a Google News RSS URL from a free-text topic query.
function googleNewsRss(query) {
  const q = encodeURIComponent(query);
  return `https://news.google.com/rss/search?q=${q}&hl=en-ID&gl=ID&ceid=ID:en`;
}

async function fetchOne(src, perSource) {
  const url = (src.feed && src.feed.trim()) ? src.feed.trim()
    : (src.query && src.query.trim()) ? googleNewsRss(src.query.trim())
      : null;
  if (!url) return [];
  try {
    const feed = await parser.parseURL(url);
    return (feed.items || []).slice(0, perSource).map(it => ({
      source: src.name || feed.title || 'Web',
      headline: (it.title || '').trim(),
      date: (it.isoDate || it.pubDate || '').slice(0, 10),
      link: it.link || '',
    })).filter(x => x.headline);
  } catch (e) {
    return [];
  }
}

export async function POST(req) {
  let body = {};
  try { body = await req.json(); } catch { /* ignore */ }
  const sources = Array.isArray(body.sources) ? body.sources : [];
  const perSource = Math.max(1, Math.min(10, body.perSource || 5));
  if (!sources.length) {
    return Response.json({ items: [], error: 'No sources supplied.' }, { status: 400 });
  }
  const results = await Promise.all(sources.map(s => fetchOne(s, perSource)));
  // flatten, dedupe by headline, keep newest first
  const seen = new Set();
  const items = [];
  for (const arr of results) for (const it of arr) {
    const key = it.headline.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key); items.push(it);
  }
  items.sort((a, b) => (b.date || '').localeCompare(a.date || ''));
  return Response.json({ items: items.slice(0, 40) });
}
