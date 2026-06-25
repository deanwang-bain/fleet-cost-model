# Fleet O&O Cost Model

A mining fleet **owning & operating (O&O) cost model** for Indonesian coal overburden contractors — daily cost engine, multi-year cash flow, scenario comparison — with a **live News → Impact → Scenario simulation layer**.

The simulation tab is the headline feature: pull real market news (or load a demo set), translate headlines into quantitative levers, tune the net effect, and push the result straight into the existing Compare / Multi-year / cash-flow analysis.

---

## Quick start

```bash
npm install
cp fleet-cost-model/.env.example fleet-cost-model/.env.local   # optional — only needed for AI buttons
npm run dev
```

Open **http://localhost:3000** and click the **Simulation** tab.

| Step | Needs API key? |
|------|----------------|
| Demo set, manual entry, fetch live headlines | No |
| AI map impacts, AI web-search extract | Yes (`OPENAI_API_KEY` in `.env.local`) |

---

## 5-minute demo (no API key)

Use this path to show the simulation pipeline end-to-end without OpenAI.

### 1. Open Simulation

Click **Simulation** in the top nav. You will see five panels: sources → fetch/map → news items → net impact → preview & build.

### 2. Load the demo news set

Click **↻ Demo set**. Six illustrative headlines appear, each already mapped to model drivers:

| Headline (demo) | Drivers affected |
|-----------------|------------------|
| OPEC+ extends supply cuts | Diesel / fuel price **+12%** |
| BMKG La Niña rain forecast | Rainfall **+25%**, productivity **−6%** |
| Newcastle coal eases | Revenue rate **−8%** |
| Rupiah slips past 16,500/USD | IDR/USD depreciation **+6%** |
| RKAB output quotas tightened | Production quota **−10%** |
| Import tariffs on spare parts | Spare parts **+15%**, equipment capex **+8%** |

Toggle checkboxes to include/exclude items. Edit any headline, driver, or magnitude inline.

### 3. Review net impact (panel 4)

The **From news** column shows the compounded effect across all included items:

- **Percent drivers** (fuel, revenue, labor, etc.) **multiply** — two +10% shocks become +21%, not +20%.
- **Day drivers** (receivable days) **add**.

Type an **Override** to pin any driver to your own figure (e.g. force fuel to +8% instead of the news-implied +12%).

### 4. Preview & build (panel 5)

Panel 5 shows a live preview vs **Base case**: revenue, all-in cost, gross profit, and cost/BCM.

Click **→ Build scenario & compare**. The tool:

1. Clones the base-case data and applies every net driver (same mechanics as the built-in one-click presets).
2. Saves a new scenario (e.g. `News scenario - 6/25/2026`).
3. Jumps to **Compare** with Base vs the news scenario pre-selected.

From there, use the variance bridge, management options, and **Multi-year** tab — all unchanged from the original model.

### 5. (Optional) Fetch live headlines

With the dev server running, click **↓ Fetch live headlines**. The server pulls RSS from your configured sources (Google News topic queries and/or direct feed URLs) — no API key required. Then map impacts manually, or click **⚙ AI map impacts** if you have a key set.

---

## Simulation deep dive

### The pipeline

```
Trusted sources          Headlines + impacts           Net effect              Scenario
─────────────────   →   ─────────────────────   →   ────────────────   →   Compare / Multi-year
Google News RSS          AI or manual mapping          compound + override      full cost engine
Direct RSS feeds         10 quantitative drivers       live preview           cash flow
```

### 10 drivers

Every headline maps to one or more of these levers. Each driver mutates a clone of the base-case data the same way the built-in presets do, so the output is a normal scenario the rest of the tool already understands.

| Driver | Unit | What it moves |
|--------|------|---------------|
| Diesel / fuel price | % | Fuel price globally and per site → fuel cost & reimbursement |
| Revenue rate ($/BCM) | % | OB price earned per BCM (proxy for coal-price pass-through) |
| Productivity (BCM/hr) | % | Loader productivity across burn rates |
| Labor cost | % | PM labor rate and all manpower role costs |
| Spare-parts cost | % | Parts markup (supply-chain / tariff shock) |
| Equipment capex | % | Owned-unit acquisition cost → depreciation & replacement |
| Production quota / volume cap | % | RKAB-style output cap (negative = throttle) |
| Rainfall / weather severity | % | Rain frequency, rain hours, slippery losses per pit |
| Receivable days | days | Customer payment terms → working capital in cash flow |
| IDR/USD depreciation | % | Rupiah weakening: labor cheaper in USD, parts dearer |

### Three ways to populate news

1. **↓ Fetch live headlines** — server-side RSS fetch from your source list (no CORS, no key).
2. **⚙ AI map impacts** — OpenAI translates included headlines into driver values (`POST /api/extract`, mode `map`).
3. **⚡ AI web-search extract** — OpenAI searches the web using your topic queries and returns mapped items in one step (mode `search`).

Plus **↻ Demo set** (offline) and **+ Add manually** for full control without any network call.

### Default news sources

Out of the box, sources cover diesel, thermal coal, FX, BMKG weather, RKAB quotas, spare-part tariffs, and Mining.com direct RSS. Toggle sources on/off, edit queries, or add direct RSS URLs.

---

## The cost model (brief)

Behind the simulation tab sits a full fleet O&O engine:

- **Results** — daily operating cost, revenue, margin, cost/BCM from fleet, utilization, burn rates, and rates.
- **Compare** — side-by-side scenarios with variance bridge and management options.
- **Multi-year** — rolls meters forward, replacement capex, working-capital cash flow.
- **Equipment, Production & Fuel, Ownership, Utilization, Sites, Manpower, Rates** — editable assumptions.
- **Data I/O** — Excel templates for bulk upload/export.

The simulation layer does not replace any of this — it **feeds** it by creating scenarios from external news.

---

## Architecture

```
Browser (React)                         Server (Next.js route handlers)
─────────────────                       ──────────────────────────────
components/FleetCostModel.jsx           app/api/news/route.js
  • cost engine (runModel / runMulti)     • fetches RSS per source
  • Simulation tab                          (Google News query OR direct feed)
      ├── Fetch live headlines  ───────▶  • returns normalized headlines
      ├── AI map impacts        ───────▶ app/api/extract/route.js
      ├── AI web-search extract ───────▶   • OpenAI → driver mapping
      └── builds a Scenario              • OPENAI_API_KEY stays server-side
            ▼
  feeds existing scenario system
   (Compare, Multi-year, options)
```

Key files for the simulation feature:

- `fleet-cost-model/components/FleetCostModel.jsx` — search for `SIM_DRIVERS`, `tab === 'sim'`
- `fleet-cost-model/app/api/news/route.js` — RSS fetching
- `fleet-cost-model/app/api/extract/route.js` — AI mapping (`DRIVER_META` must stay in sync with `SIM_DRIVERS`)

---

## Environment variables

Create `fleet-cost-model/.env.local`:

```
OPENAI_API_KEY=sk-proj-...
# OPENAI_MODEL=gpt-4.1-mini              # optional
# OPENAI_WEB_SEARCH_MODEL=gpt-4.1-mini   # optional
```

The key is never shipped to the browser — all AI calls run in Next.js route handlers.

---

## Deploying

Standard Next.js App Router project. Deploy to **Vercel** (or any Node host running `next build && next start`):

1. Push to Git and import in Vercel.
2. Add `OPENAI_API_KEY` as an environment variable.
3. AI buttons work in production; fetch-headlines works without a key.

---

## Limitations

- **News quality depends on the feed.** Google News RSS is broad; direct RSS from a trusted outlet is cleaner. Some publishers block automated fetching.
- **Driver mapping is a first-pass economic model**, not a fitted econometric model. FX assumes labor fully local and parts half-imported; coal price is proxied through $/BCM. Always sanity-check panel 4 before trusting a scenario.
- **AI mapping is a judgement aid**, not ground truth. Review and override. Not investment advice.
- **State is in-memory** (plus JSON export/import). Sources and news are not persisted unless you add storage.
- **Cost.** Each AI call uses OpenAI tokens; web-search mode uses more. Default model: `gpt-4.1-mini`.
