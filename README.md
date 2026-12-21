<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/slidecrafter-wordmark-dark.svg">
  <img src="docs/assets/slidecrafter-wordmark-light.svg" alt="SlideCrafter AI Logo" width="440">
</picture>

<br/>
<br/>

**An open-source, browser-native AI presentation compiler that turns raw briefs, PDFs, spreadsheets, and chart images into editable widescreen `.pptx` decks.**  
Dual-provider LLM code generation · Client-side document & Vision extraction · Sandboxed AABB visual QA self-healing loop · Zero backend storage.

[![Live Application](https://img.shields.io/badge/Live_App-slidecrafter--ai.vercel.app-C73E21?style=for-the-badge&logo=vercel&logoColor=white)](https://slidecrafter-ai.vercel.app)

<br/>

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg?style=flat-square)](LICENSE)
[![React 19](https://img.shields.io/badge/React-19.2-20232A?style=flat-square&logo=react&logoColor=61DAFB)](https://react.dev/)
[![TypeScript](https://img.shields.io/badge/TypeScript-6.0-3178C6?style=flat-square&logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![Vite 8](https://img.shields.io/badge/Vite-8.0-646CFF?style=flat-square&logo=vite&logoColor=white)](https://vite.dev/)
[![PptxGenJS](https://img.shields.io/badge/Compiler-PptxGenJS_4-D24726?style=flat-square&logo=microsoftpowerpoint&logoColor=white)](https://gitbrent.github.io/PptxGenJS/)
[![BYOK Zero Retention](https://img.shields.io/badge/Security-BYOK_%C2%B7_Zero_Backend-059669?style=flat-square)](#security--byok-privacy-model)

<br/>

[Overview](#what-problem-does-slidecrafter-ai-solve) · [Architecture](#system-architecture) · [File & Vision Ingestion](#multi-format-document--vision-ingestion) · [Supported Models](#supported-ai-models) · [Themes](#visual-style-presets--design-variety) · [Quick Start](#getting-started) · [Deployment](#deployment-vercel) · [License](#license)

</div>

---

<div align="center">
  <img src="docs/assets/slidecrafter-ai-preview.png" alt="SlideCrafter AI Web Workspace Preview" width="880" />
  <br/>
  <sub><i>SlideCrafter AI v2.0 — Browser-native presentation compiler workspace with multi-format context ingestion and live 16:9 preview.</i></sub>
</div>

---

## What Problem Does SlideCrafter AI Solve?

Most AI slide generators treat presentations as flat bullet templates or locked proprietary web canvases. In real technical, executive, and research workflows, that fails in four predictable ways:

- **Uneditable or Locked Exports**: SaaS slide tools trap your deck behind paywalls or export flattened PDFs/images instead of native PowerPoint charts, vector shapes, and text layers.
- **Silent Layout Collisions**: Raw LLM-generated coordinates frequently place text blocks outside the `13.33" × 7.5"` widescreen canvas or stack headings directly on top of body cards with no automated validation.
- **Generic, Hallucinated Filler**: Short topic prompts produce vague slides ("significant growth", "many industries") instead of mining real numbers from your PDFs, spreadsheets, and screenshots.
- **Server-Side Document Exposure**: Uploading confidential reports or quarterly spreadsheets to hosted SaaS slide platforms forces sensitive data onto third-party servers.

**SlideCrafter AI** frames deck generation as a **deterministic, client-side compiler pipeline**:

1. Extracts text, tables, and chart metrics from your PDFs, Word docs, Excel/CSV files, and screenshots **directly inside your browser**.
2. Compiles an executable `PptxGenJS` drawing script via **Google Gemini 3.1 Flash-Lite** or **GitHub Models** (13 models supported).
3. Executes the script inside a dry-run **`MockPptxGen` sandbox**, runs **Axis-Aligned Bounding Box (AABB)** collision and overflow checks, and automatically triggers up to **3 self-healing repair passes** on crashes or overlaps.
4. Renders an interactive 16:9 preview and compiles a **100% native, editable `.pptx`** directly in your browser.

> [!NOTE]
> **v2.0 Open-Source Release:** All former Pro features — multi-format document extraction (`pdfjs-dist`, `mammoth`, `xlsx`), multimodal Vision extraction, 38-icon Lucide PNG cache, procedural Design Variety engine, and the AABB self-healing QA sandbox — are merged into this repository free for everyone under the **MIT License**.

---

## Key Capabilities

- **Sandboxed Visual QA & Self-Healing Compiler (`script-runner.ts`)**:
  - Dry-runs generated `async function build(pptx, brand, utils)` scripts against `MockPptxGen` before touching real export.
  - Audits every shape, image, and text box against the `13.33" × 7.5"` widescreen canvas (`[-0.5, W+0.5]` / `[-0.5, H+0.5]`), flags text blocks exceeding 150 characters inside boxes `< 1.0"` tall, and computes AABB intersections with a `0.15"` margin tolerance.
  - Automatically feeds runtime exceptions or coordinate collisions back to the active LLM for up to **3 bounded repair passes**.
- **Client-Side Document & Multimodal Vision Pipeline (`file-processor.ts`)**:
  - Parses PDFs via a **Vite-bundled `pdfjs-dist` worker** (zero external CDN dependency), `.docx` via `mammoth`, and `.xlsx/.xls/.csv` into structured Markdown tables via `xlsx`.
  - Extracts numbers, labels, and tables from uploaded chart screenshots via **Gemini Vision** (`gemini-3.1-flash-lite`) or **GitHub Models Vision** (`openai/gpt-4o-mini`) depending on your active provider.
- **Synchronous Pre-Warmed Lucide PNG Icon Cache (`icons.ts`)**:
  - Pre-renders 38 Lucide vector icons onto theme-matched circular/rounded badges before script execution so `utils.iconPng()` works identically whether called synchronously or with `await`.
  - Custom-color SVG icon data URIs are automatically rasterized to PNG via offscreen canvas before `pptx.writeFile()`.
- **Native Editable PowerPoint Charts & Imagery (`engine-js.ts`)**:
  - Exports real Microsoft PowerPoint chart objects (`BAR`, `LINE`, `PIE`, `DOUGHNUT`, `AREA`) with multi-series data alongside interactive SVG/CSS chart previews in the browser.
- **Procedural Design Variety + 8 Curated Presets (`design-variety.ts`, `theme-presets.ts`)**:
  - Prevents repetitive "same-looking AI deck" syndrome by injecting randomized color strategy, visual mood, layout architecture, and geometric motif directives when `Auto-Detect` is active.

---

## System Architecture

```mermaid
graph TD
    subgraph Browser ["Client Browser (Zero Backend · Volatile Memory)"]
        Brief["Topic / Long Research Brief"] --> PromptAsm["Prompt Assembler + Design Variety / Theme Preset"]
        Files["Uploads: PDF · DOCX · XLSX/CSV · Images"] --> FileProc["file-processor.ts (pdfjs-dist worker · mammoth · xlsx)"]
        FileProc -->|Structured Markdown & Text Context| PromptAsm
        PromptAsm --> Controller["App.tsx Compiler Coordinator"]

        Controller --> Sandbox["MockPptxGen Dry-Run Sandbox (script-runner.ts)"]
        Sandbox --> Validator["validateLayout() — Canvas Bounds · Overflow · AABB Collisions"]
        Validator -->|Pass| Preview["PreviewPane.tsx (Interactive 16:9 Canvas & SVG Charts)"]
        Preview -->|Download PPTX| Compiler["engine-js.ts (PptxGenJS + Prewarmed PNG Icon Cache)"]
        Compiler --> Output(["Editable Widescreen .pptx"])
    end

    subgraph Providers ["External AI Providers (Direct BYOK Requests)"]
        Controller -->|Google AI Studio Key| Gemini["Gemini 3.1 Flash-Lite (1M Context / 65K Output)"]
        Controller -->|GitHub PAT| GHModels["GitHub Models API (GPT-4.1 · o4-mini · Llama 4 · DeepSeek R1)"]
        FileProc -->|Image Vision Analysis| Gemini
        FileProc -->|Image Vision Analysis| GHModels
        Gemini -->|JSON + build() Script| Sandbox
        GHModels -->|JSON + build() Script| Sandbox
        Validator -->|Crash / Overlap Repair Pass 1..3| Gemini
        Validator -->|Crash / Overlap Repair Pass 1..3| GHModels
    end

    subgraph Media ["Contextual Photography (Export-Time Only)"]
        Compiler -->|CORS Base64 Pre-Fetch| Pollinations["image.pollinations.ai"]
    end
```

### Operational Pipeline

```mermaid
flowchart LR
    A["1. Brief & Files"] --> B["2. Local Parse / Vision"]
    B --> C["3. LLM Script Compile"]
    C --> D["4. Sandbox Dry-Run"]
    D --> E["5. AABB QA Audit"]
    E -->|Issues <= 3x| C
    E -->|Clean| F["6. Live 16:9 Preview"]
    F --> G["7. Native .pptx Export"]
```

---

## Multi-Format Document & Vision Ingestion

Drop up to **10 reference files** directly onto the brief panel. All non-image parsing happens 100% locally in browser memory.

| Format | Extensions | Client Parser / Engine | Extracted Output | Limits |
| :--- | :--- | :--- | :--- | :--- |
| **PDF** | `.pdf` | `pdfjs-dist` (bundled Vite worker) | Page-delimited full text (`--- Page N of M ---`) | 10 MB/file |
| **Word Document** | `.docx`, `.doc` | `mammoth` | Clean raw paragraph & section text | 10 MB/file |
| **Spreadsheets** | `.xlsx`, `.xls`, `.csv` | `xlsx` (SheetJS) | Structured Markdown tables per sheet (capped at 100 rows/sheet) | 10 MB/file |
| **Images & Charts** | `.png`, `.jpg`, `.jpeg`, `.webp`, `.gif` | Gemini `gemini-3.1-flash-lite` or GitHub `openai/gpt-4o-mini` Vision | Extracted labels, chart values, tables, citations, and key metrics (info extraction only) | 10 MB/file · 50 MB total |

---

## Supported AI Models

### Provider 1: Google AI Studio (Default)

| Model ID | Context Window | Max Output | Vision Ingestion | Ideal For |
| :--- | :---: | :---: | :---: | :--- |
| **`gemini-3.1-flash-lite`** | 1,048,576 tokens | 65,536 tokens | Native | Fast, high-volume full-deck compilation & long research briefs |

### Provider 2: GitHub Models Inference (`models.github.ai`)

| Provider | Model ID | Label | Best Use Case |
| :--- | :--- | :--- | :--- |
| **OpenAI** | `openai/gpt-4.1` | GPT-4.1 | Highest overall script quality & complex multi-slide layouts |
| **OpenAI** | `openai/gpt-4.1-mini` | GPT-4.1 Mini | Fast, reliable JSON + code generation |
| **OpenAI** | `openai/gpt-4o` | GPT-4o | Strong multimodal & narrative structure |
| **OpenAI** | `openai/gpt-4o-mini` | GPT-4o Mini | Default lightweight GitHub model & Vision extractor |
| **OpenAI** | `openai/o4-mini` | o4 Mini | Mathematical layout precision & reasoning |
| **OpenAI** | `openai/o3-mini` | o3 Mini | Structured analytical decks |
| **Meta** | `meta/llama-4-maverick-17b-128e-instruct-fp8` | Llama 4 Maverick | Open-weights flagship synthesis |
| **Meta** | `meta/llama-4-scout-17b-16e-instruct` | Llama 4 Scout | Ultra-long brief ingestion (10M context) |
| **xAI** | `xai/grok-3` / `xai/grok-3-mini` | Grok 3 / Mini | Large-scale synthesis & fast reasoning |
| **DeepSeek** | `deepseek/deepseek-r1` | DeepSeek R1 | Deep analytical & technical architecture decks |
| **Mistral** | `mistral-ai/mistral-medium-2505` | Mistral Medium 3 | Balanced multilingual & European enterprise decks |

---

## Visual Style Presets & Design Variety

Choose **Auto-Detect** to invoke `generateDesignDirective()` (which randomizes across 12 color strategies, 8 visual moods, 6 layout styles, and 8 decorative motifs so no two runs look identical), or lock onto one of the 7 deterministic presets:

| Preset | Primary BG | Secondary | Accent | Typography (Title / Body) | Mode |
| :--- | :---: | :---: | :---: | :--- | :---: |
| **Auto-Detect** | Dynamic | Dynamic | Dynamic | Procedural per-topic pairing | Adaptive |
| **Deep Tech** | `#0A0E27` | `#1B2FFF` | `#00F5C4` | `Arial` / `Calibri` | Dark |
| **Luxury Finance** | `#1A0A00` | `#C9A84C` | `#F5EDD6` | `Georgia` / `Calibri` | Dark |
| **Clean SaaS** | `#0A0F2C` | `#3D5AF1` | `#00D4FF` | `Calibri` / `Calibri` | Dark |
| **Climate/ESG** | `#0B3D2E` | `#3CB371` | `#E8F5E9` | `Garamond` / `Calibri` | Dark |
| **Creative Agency** | `#FF6B6B` | `#4ECDC4` | `#F7FFF7` | `Trebuchet MS` / `Calibri` | Dark |
| **Cyber Neon** | `#0F172A` | `#EC4899` | `#3B82F6` | `Arial Black` / `Arial` | Dark |
| **Minimal Light** | `#F8FAFC` | `#64748B` | `#0F172A` | `Arial` / `Calibri` | Light |

---

## Getting Started

### Prerequisites

- **Node.js 20+** and `npm`
- One BYOK credential:
  - **Google Gemini:** Generate a free API key at [aistudio.google.com/apikey](https://aistudio.google.com/apikey)
  - **GitHub Models:** Generate a classic Personal Access Token at [github.com/settings/tokens](https://github.com/settings/tokens) (no repository scopes required)

### Step 1: Clone & Install

```bash
git clone https://github.com/syedmahi-dev/slidecrafter-ai.git
cd slidecrafter-ai/web
npm install
```

### Step 2: Launch Local Dev Server

```bash
npm run dev
```

Open the URL printed by Vite (typically `http://localhost:5173`), paste your Gemini API key or GitHub token, enter a brief (or drop PDF/DOCX/XLSX/Image files), and generate your deck.

### Step 3: Verification Commands

```bash
cd web
npx tsc --noEmit   # Strict TypeScript check
npm run lint       # ESLint (React 19 + TypeScript rules)
npm run build      # Production Vite + TypeScript bundle
npm run preview    # Preview the compiled production dist/ locally
```

### Optional: Local `python-pptx` Bridge

When running `npm run dev` on `localhost`, `web/vite.config.ts` exposes a local middleware route (`POST /api/build-python`) for teams that prefer compiling via Python:

```bash
# From the repository root
pip install -r requirements.txt
```

> In production deployments (Vercel / static hosting), the `python-pptx` option is automatically disabled and all exports run via the zero-backend browser `pptxgenjs` engine.

---

## Deployment (Vercel)

SlideCrafter AI builds as a pure static Vite SPA inside `web/` with **zero required server environment variables**:

1. Import `syedmahi-dev/slidecrafter-ai` in the [Vercel Dashboard](https://vercel.com/new).
2. Set **Root Directory** to `web`.
3. Keep the auto-detected **Vite** preset (`Build Command: npm run build`, `Output Directory: dist`).
4. Click **Deploy**.

---

## Project Structure

```text
slidecrafter-ai/
├── docs/assets/
│   ├── slidecrafter-ai-preview.png      # Web workspace screenshot
│   ├── slidecrafter-wordmark-dark.svg   # Dark-mode README wordmark
│   └── slidecrafter-wordmark-light.svg  # Light-mode README wordmark
├── web/                                 # React 19 + TypeScript + Vite 8 + Tailwind CSS v4 app
│   ├── index.html
│   ├── package.json
│   ├── vite.config.ts                   # Vite build config + local /api/build-python middleware
│   └── src/
│       ├── App.tsx                      # Pipeline coordinator, 3-pass QA healer, PPTX export
│       ├── index.css                    # Tailwind v4 design tokens & loading stage animations
│       ├── components/
│       │   ├── ConfigurationPanel.tsx   # Brief editor, provider/model grid, presets, BYOK auth
│       │   ├── FileUploadZone.tsx       # Drag-and-drop uploader, file validation & token readout
│       │   ├── PreviewPane.tsx          # Responsive 16:9 slide renderer & SVG chart visualizer
│       │   └── LoadingOverlay.tsx       # Multi-stage compilation progress view
│       └── lib/
│           ├── gemini.ts                # Gemini 3.1 Flash-Lite compiler, healer & golden scripts
│           ├── github-models.ts         # GitHub Models multi-model compiler & healer
│           ├── file-processor.ts        # Bundled pdfjs-dist, mammoth, xlsx & dual Vision pipeline
│           ├── script-runner.ts         # MockPptxGen sandbox & AABB validateLayout() auditor
│           ├── engine-js.ts             # Browser PptxGenJS compiler & SVG-to-PNG rasterizer
│           ├── icons.ts                 # 38 Lucide stroke icons + synchronous PNG cache
│           ├── design-variety.ts        # 4-axis procedural design randomizer
│           ├── theme-presets.ts         # 8 theme presets & hex/font tokens
│           └── types.ts                 # Strict TypeScript interfaces for slides & sandbox utils
├── elite_ppt_system_prompt.md           # Master system prompt & reference design specs
├── design-system/                       # Typography and layout design specifications
├── engine.js / engine.py                # Standalone CLI compilers (Node.js / Python)
├── generate.js / generate.py            # Standalone CLI generation scripts
└── LICENSE                              # Official MIT License
```

---

## Security & BYOK Privacy Model

> [!IMPORTANT]
> **Zero Server Persistence & Direct Provider Calls**
> - **Credentials stay on your device:** API keys and GitHub tokens are stored only in browser `localStorage` (`slidecraft_api_key`) and transmitted directly from your browser to `generativelanguage.googleapis.com` or `models.github.ai`.
> - **Client-side document parsing:** PDFs, Word documents, and spreadsheets are parsed inside volatile browser memory. Only extracted text snippets are forwarded inside your LLM prompt.
> - **No intermediate proxy or database:** SlideCrafter AI operates no backend database, never logs your prompts, and never stores generated `.pptx` files.

---

## Troubleshooting

| Symptom | Cause | Fix |
| :--- | :--- | :--- |
| Image upload returns *"Enter your API key below..."* | Vision extraction requires an active Gemini key or GitHub PAT | Paste your key in **API Authentication** before dropping chart/image files |
| `401 Invalid GitHub token` | Expired or malformed PAT | Generate a fresh classic token at `github.com/settings/tokens` (no scopes needed) |
| `Sandbox compilation failed after 3 healing passes` | Model returned truncated JSON on very high slide counts | Reduce slide count (8–12 slides) or switch to `gemini-3.1-flash-lite` or `openai/gpt-4.1` |
| External stock images missing in exported `.pptx` | Upstream `image.pollinations.ai` rate limit or network block | Shapes, typography, native charts, and Lucide PNG icons still export cleanly without crashing |

---

## Contributing

Contributions are welcome — especially new Lucide icon paths in `web/src/lib/icons.ts`, additional layout primitives in `PreviewPane.tsx`, or unit tests for `validateLayout()`.

1. Fork the repository and create a feature branch (`git checkout -b feat/your-change`).
2. Run `cd web && npx tsc --noEmit && npm run lint && npm run build` to verify zero errors.
3. Open a pull request describing the motivation and verification steps.

---

## License

This project is licensed under the **[MIT License](LICENSE)**.

```text
Copyright (c) 2026 Syed Mahi
```

Developed by **[Syed Mahi](https://github.com/syedmahi-dev)** · **[syedmahi.me](https://syedmahi.me)**
