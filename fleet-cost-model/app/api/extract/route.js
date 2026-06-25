import OpenAI from 'openai';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

const MODEL = process.env.OPENAI_MODEL || 'gpt-4.1-mini';
const WEB_SEARCH_MODEL = process.env.OPENAI_WEB_SEARCH_MODEL || MODEL;

// Keep this list in sync with SIM_DRIVERS in components/FleetCostModel.jsx.
const DRIVER_META = [
  { id: 'fuelPrice', unit: '%', hint: 'diesel / fuel price' },
  { id: 'revPerBcm', unit: '%', hint: 'revenue rate $/BCM (proxy for coal-price pass-through)' },
  { id: 'productivity', unit: '%', hint: 'loader productivity BCM/hr' },
  { id: 'labor', unit: '%', hint: 'labor cost' },
  { id: 'parts', unit: '%', hint: 'spare-parts cost' },
  { id: 'capex', unit: '%', hint: 'equipment capex' },
  { id: 'quota', unit: '%', hint: 'production quota / volume cap, e.g. RKAB (negative = cut)' },
  { id: 'rainfall', unit: '%', hint: 'rainfall / weather severity (positive = wetter)' },
  { id: 'arDays', unit: 'days', hint: 'receivable days / payment terms (positive = slower)' },
  { id: 'fxIdr', unit: '%', hint: 'IDR/USD depreciation (positive = rupiah weakens)' },
];

const driverDoc = DRIVER_META.map(d => `${d.id} (${d.unit}, ${d.hint})`).join('; ');

function extractJson(text) {
  const cleaned = (text || '').replace(/```json|```/g, '').trim();
  const m = cleaned.match(/\{[\s\S]*\}/);
  return JSON.parse(m ? m[0] : cleaned);
}

function textOf(resp) {
  if (typeof resp.output_text === 'string' && resp.output_text.trim()) return resp.output_text;
  const chunks = [];
  for (const item of resp.output || []) {
    if (item.type !== 'message') continue;
    for (const block of item.content || []) {
      if (block.type === 'output_text' && block.text) chunks.push(block.text);
    }
  }
  return chunks.join('\n');
}

export async function POST(req) {
  if (!process.env.OPENAI_API_KEY) {
    return Response.json({ error: 'OPENAI_API_KEY is not set on the server (.env.local).' }, { status: 500 });
  }
  let body = {};
  try { body = await req.json(); } catch { /* ignore */ }
  const mode = body.mode === 'search' ? 'search' : 'map';
  const client = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });

  const rules =
    `You are a mining-cost analyst for an Indonesian coal overburden (OB) contractor. ` +
    `Translate news into quantitative levers for a fleet cost model. ` +
    `Allowed driver ids: ${driverDoc}. ` +
    `For percentage drivers, "value" is a signed percent change (e.g. 12 means +12%); for arDays it is a number of days. ` +
    `Map each headline to 0-3 of the MOST relevant drivers with realistic magnitudes; if a headline has no clear cost/revenue/production impact, return an empty impacts array. ` +
    `Respond with ONLY a JSON object, no prose and no markdown fences.`;

  try {
    if (mode === 'map') {
      const items = Array.isArray(body.items) ? body.items.slice(0, 30) : [];
      if (!items.length) return Response.json({ items: [] });
      const list = items.map((it, i) => `${i + 1}. ${it.headline}${it.source ? '  [' + it.source + ']' : ''}`).join('\n');
      const content =
        rules +
        `\nReturn shape: {"items":[{"note":"one-line rationale","impacts":[{"driver":"","value":0}]}]} ` +
        `with EXACTLY one object per input headline, in the same order.\n\nHeadlines:\n${list}`;
      const resp = await client.responses.create({
        model: MODEL,
        input: content,
      });
      const parsed = extractJson(textOf(resp));
      const out = (parsed.items || []).map(it => ({
        note: it.note || '',
        impacts: (it.impacts || []).filter(x => DRIVER_META.some(d => d.id === x.driver)).map(x => ({ driver: x.driver, value: Number(x.value) || 0 })),
      }));
      return Response.json({ items: out });
    }

    // search mode: let OpenAI find the news itself using the topic queries
    const sources = Array.isArray(body.sources) ? body.sources : [];
    const queries = sources.map(s => s.query).filter(Boolean).join('; ');
    const content =
      rules +
      `\nUse web search to find the most recent, material headlines for these topics: ${body.prompt || queries || 'Indonesian coal mining cost drivers'}. ` +
      `Prioritise these queries: ${queries}. Return 5-8 items. ` +
      `Return shape: {"items":[{"source":"","headline":"","date":"YYYY-MM-DD","link":"","note":"one-line rationale","impacts":[{"driver":"","value":0}]}]}.`;
    const resp = await client.responses.create({
      model: WEB_SEARCH_MODEL,
      input: content,
      tools: [{ type: 'web_search_preview' }],
      tool_choice: 'auto',
    });
    const parsed = extractJson(textOf(resp));
    const out = (parsed.items || []).map(it => ({
      source: it.source || 'Web',
      headline: it.headline || '',
      date: (it.date || '').slice(0, 10),
      link: it.link || '',
      note: it.note || '',
      impacts: (it.impacts || []).filter(x => DRIVER_META.some(d => d.id === x.driver)).map(x => ({ driver: x.driver, value: Number(x.value) || 0 })),
    })).filter(x => x.headline);
    return Response.json({ items: out });
  } catch (e) {
    return Response.json({ error: String(e && e.message || e) }, { status: 500 });
  }
}
