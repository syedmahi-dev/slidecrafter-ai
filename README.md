# SlideCrafter AI

[![Live Demo](https://img.shields.io/badge/Live%20App-slidecrafter--ai.vercel.app-C73E21?style=flat-square)](https://slidecrafter-ai.vercel.app)
[![License: MIT](https://img.shields.io/badge/License-MIT-111827?style=flat-square)](LICENSE)
[![React 19](https://img.shields.io/badge/React-19-2563EB?style=flat-square)](https://react.dev)
[![TypeScript](https://img.shields.io/badge/TypeScript-6-3178C6?style=flat-square)](https://www.typescriptlang.org/)
[![Vite 8](https://img.shields.io/badge/Vite-8-646CFF?style=flat-square)](https://vite.dev/)

An open-source, browser-native AI presentation compiler that transforms short prompts, long research briefs, and uploaded documents (PDF, DOCX, XLSX/CSV, and chart screenshots) into fully editable widescreen `.pptx` decks.

All v2.0 engine features — including multi-format document extraction, multimodal Vision data mining, Lucide icon rasterization, randomized design variety, and the self-healing layout QA sandbox — are completely free and MIT-licensed.

---

## Key Capabilities

- **Dual-Provider LLM Compiler**
  - **Google Gemini (`gemini-3.1-flash-lite`)** via Google AI Studio (1M context window, 65K output tokens).
  - **GitHub Models Inference API** supporting OpenAI (`gpt-4.1`, `gpt-4.1-mini`, `gpt-4o`, `gpt-4o-mini`, `o4-mini`, `o3-mini`), Meta (`Llama 4 Maverick`, `Llama 4 Scout`), xAI (`Grok 3`, `Grok 3 Mini`), DeepSeek (`DeepSeek R1`), and Mistral (`Mistral Medium 3`).
- **Multi-Format Document & Vision Ingestion (Client-Side)**
  - **PDF** text extraction via bundled `pdfjs-dist` worker (zero external CDN dependency).
  - **Word (`.docx`)** extraction via `mammoth`.
  - **Spreadsheets (`.xlsx`, `.xls`, `.csv`)** converted into structured Markdown tables via `xlsx`.
  - **Images & Chart Screenshots** analyzed via Gemini Vision (`gemini-3.1-flash-lite`) or GitHub Models Vision (`openai/gpt-4o-mini`) to extract numbers, labels, and tables directly into slide context.
- **Sandboxed Visual QA & Self-Healing Loop**
  - Generated `PptxGenJS` scripts execute inside a dry-run `MockPptxGen` sandbox before rendering.
  - `validateLayout()` performs widescreen (`13.33" × 7.5"`) canvas bounds checks, text overflow detection, and Axis-Aligned Bounding Box (AABB) text-collision detection.
  - Runtime exceptions or coordinate collisions automatically trigger up to 3 self-healing repair passes with the selected model.
- **100% Client-Side `.pptx` Compilation & BYOK Privacy**
  - Exports native, editable PowerPoint decks directly in the browser with `pptxgenjs`, including editable native charts (`BAR`, `LINE`, `PIE`, `DOUGHNUT`, `AREA`), rasterized Lucide PNG icons, and contextual photography.
  - Bring-Your-Own-Key (BYOK) architecture: API keys stay in `localStorage` and communicate directly with Google AI Studio or GitHub Models with zero intermediate backend.
- **8 Theme Presets + Procedural Design Variety**
  - Select from curated palettes (`Deep Tech`, `Luxury Finance`, `Clean SaaS`, `Climate/ESG`, `Creative Agency`, `Cyber Neon`, `Minimal Light`) or `Auto-Detect` powered by a randomized color/mood/layout/motif directive engine.

---

## Architecture

```mermaid
flowchart TD
    A["Brief + Reference Files (PDF / DOCX / XLSX / Image)"] --> B["Client File Processor (pdfjs-dist, mammoth, xlsx, Vision API)"]
    B --> C["Prompt Assembler + Design Variety / Theme Preset"]
    C --> D{"LLM Provider"}
    D -->|Google AI Studio| E["Gemini 3.1 Flash-Lite"]
    D -->|GitHub Models| F["GPT-4.1 / Llama 4 / DeepSeek R1 / Grok 3"]
    E --> G["Generated PptxGenJS Builder Script"]
    F --> G
    G --> H["MockPptxGen Dry-Run Sandbox"]
    H --> I["validateLayout() Bounds & AABB Collision Audit"]
    I -->|Crash or Overlap <= 3 passes| D
    I -->|Pass| J["Interactive 16:9 Preview Pane"]
    J --> K["Browser PptxGenJS Compiler + Prewarmed PNG Icons"]
    K --> L["Downloadable Editable .pptx"]
```

---

## Quick Start

### Prerequisites

- **Node.js 20+** and `npm`
- Either a [Google AI Studio API Key](https://aistudio.google.com/apikey) or a [GitHub Personal Access Token](https://github.com/settings/tokens) (classic token with no scopes required for GitHub Models)

### Run Locally

```bash
git clone https://github.com/syedmahi-dev/slidecrafter-ai.git
cd slidecrafter-ai/web
npm install
npm run dev
```

Open the local URL printed by Vite (typically `http://localhost:5173`).

### Build & Lint Verification

```bash
cd web
npm run lint
npm run build
```

### Optional: Local `python-pptx` Bridge

When running `npm run dev` on `localhost`, the Vite dev server also exposes `/api/build-python` (configured in `web/vite.config.ts`) if you have Python 3 and `requirements.txt` installed:

```bash
pip install -r requirements.txt
```

In production deployments (such as Vercel), SlideCrafter AI uses the browser-native `pptxgenjs` compiler exclusively so no Python server is required.

---

## Deployment (Vercel)

1. Import `syedmahi-dev/slidecrafter-ai` in the [Vercel Dashboard](https://vercel.com/new).
2. Set **Root Directory** to `web`.
3. Keep the auto-detected **Vite** preset (`Build Command: npm run build`, `Output Directory: dist`).
4. No server environment variables are required — users supply their own API key in the browser session.

---

## Project Structure

```text
slidecrafter-ai/
├── web/                              # React 19 + TypeScript + Vite 8 + Tailwind CSS v4 app
│   ├── index.html
│   ├── package.json
│   ├── vite.config.ts                # Vite config + optional local python-pptx dev bridge
│   └── src/
│       ├── App.tsx                   # Generation pipeline, self-healing QA loop, PPTX export
│       ├── index.css                 # Tailwind v4 theme tokens & loading animations
│       ├── components/
│       │   ├── ConfigurationPanel.tsx # Brief input, provider/model picker, presets, BYOK key
│       │   ├── FileUploadZone.tsx     # Drag-and-drop multi-file uploader with token counter
│       │   ├── PreviewPane.tsx        # 16:9 interactive slide preview & native chart preview
│       │   └── LoadingOverlay.tsx     # Multi-stage compilation progress view
│       └── lib/
│           ├── gemini.ts              # Gemini 3.1 Flash-Lite compiler & healer + golden scripts
│           ├── github-models.ts       # GitHub Models multi-model compiler & healer
│           ├── file-processor.ts      # PDF, DOCX, XLSX/CSV, and Vision extraction pipeline
│           ├── script-runner.ts       # MockPptxGen sandbox & AABB validateLayout() auditor
│           ├── engine-js.ts           # Browser PptxGenJS compiler & SVG-to-PNG rasterizer
│           ├── icons.ts               # Lucide stroke icon library with sync PNG cache
│           ├── design-variety.ts      # Procedural color, mood, layout & motif randomizer
│           ├── theme-presets.ts       # 8 curated presentation themes
│           └── types.ts               # Shared TypeScript interfaces
├── elite_ppt_system_prompt.md         # Master system prompt & golden script architecture
├── design-system/                     # Presentation typography & palette specifications
├── engine.js / engine.py              # Standalone CLI compilers (Node.js / Python)
├── generate.js / generate.py          # Standalone CLI generation scripts
└── LICENSE                            # MIT License
```

---

## Security & Privacy Model

- **Zero server-side credential storage:** API keys and GitHub tokens are stored only in browser `localStorage` and sent directly to `generativelanguage.googleapis.com` or `models.github.ai`.
- **Client-side document parsing:** PDFs, Word documents, and spreadsheets are parsed entirely inside your browser; only extracted text is included in the LLM prompt.

---

## License

MIT License — Copyright (c) 2026 [Syed Mahi](https://syedmahi.me). See [LICENSE](LICENSE) for details.
