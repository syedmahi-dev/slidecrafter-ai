import { SYSTEM_PROMPT } from './gemini';
import { THEME_PRESETS } from './theme-presets';
import { AVAILABLE_ICONS } from './icons';
import { generateDesignDirective } from './design-variety';
import type { SlideData } from './types';

export const GITHUB_MODELS = [
  // OpenAI — Best for JSON generation
  { id: 'openai/gpt-4.1', name: 'GPT-4.1', provider: 'OpenAI', description: 'Latest & best quality' },
  { id: 'openai/gpt-4.1-mini', name: 'GPT-4.1 Mini', provider: 'OpenAI', description: 'Fast & smart' },
  { id: 'openai/gpt-4o', name: 'GPT-4o', provider: 'OpenAI', description: 'Multimodal flagship' },
  { id: 'openai/gpt-4o-mini', name: 'GPT-4o Mini', provider: 'OpenAI', description: 'Budget friendly' },
  { id: 'openai/o4-mini', name: 'o4 Mini', provider: 'OpenAI', description: 'Latest reasoning' },
  { id: 'openai/o3-mini', name: 'o3 Mini', provider: 'OpenAI', description: 'Reasoning model' },
  // Meta
  { id: 'meta/llama-4-maverick-17b-128e-instruct-fp8', name: 'Llama 4 Maverick', provider: 'Meta', description: 'Best open-source' },
  { id: 'meta/llama-4-scout-17b-16e-instruct', name: 'Llama 4 Scout', provider: 'Meta', description: '10M context window' },
  // xAI
  { id: 'xai/grok-3', name: 'Grok 3', provider: 'xAI', description: 'Supermassive scale' },
  { id: 'xai/grok-3-mini', name: 'Grok 3 Mini', provider: 'xAI', description: 'Fast reasoning' },
  // DeepSeek
  { id: 'deepseek/deepseek-r1', name: 'DeepSeek R1', provider: 'DeepSeek', description: 'Deep reasoning' },
  // Mistral
  { id: 'mistral-ai/mistral-medium-2505', name: 'Mistral Medium 3', provider: 'Mistral', description: 'Vision + reasoning' },
] as const;

export type GitHubModelId = typeof GITHUB_MODELS[number]['id'];

export async function generateSlideContentGitHub(
  token: string,
  topic: string,
  slideCount: number = 8,
  model: GitHubModelId = 'openai/gpt-4.1-mini',
  themePreset: string = 'auto',
  extractedText?: string
) {
  const API_URL = 'https://models.github.ai/inference/chat/completions';

  let styleGuideline = '';
  if (themePreset !== 'auto') {
    const preset = THEME_PRESETS.find(p => p.id === themePreset);
    if (preset) {
      styleGuideline = `\nSTYLING REQUIREMENT: You MUST strictly use the "${preset.name}" preset theme.
Set primaryColor to exactly "${(preset.primary || '').replace('#', '')}", secondaryColor to exactly "${(preset.secondary || '').replace('#', '')}",  and accentColor to exactly "${(preset.accent || '').replace('#', '')}".
Set fontTitle to exactly "${preset.fontTitle}" and fontBody to exactly "${preset.fontBody}".
Set darkBackground to exactly ${preset.darkBackground ?? true}.`;
    }
  }

  // Inject random design direction for visual variety (only when no preset is selected)
  const designDirective = themePreset === 'auto' ? generateDesignDirective() : '';

  // Smart context structuring: detect if user provided a short topic or a long research brief
  const isLongContext = topic.length > 500;
  const contextSection = isLongContext
    ? `\n\nUSER-PROVIDED RESEARCH CONTEXT (mine this for real data, stats, quotes, and structure — prioritize this over generic data):\n"""\n${topic}\n"""\n\nIMPORTANT: Extract and use specific numbers, company names, sources, and data points from the user's context above. If the user provided stats, use those exact stats on the slides instead of inventing generic ones.`
    : '';

  const topicLabel = isLongContext
    ? topic.split(/[.\n]/)[0].trim().substring(0, 200)
    : topic;

  // File upload context (from PDFs, DOCX, images, spreadsheets)
  const fileContextSection = extractedText
    ? `\n\nEXTRACTED FILE CONTEXT (from user-uploaded documents and images — use this data in your slides):\n"""\n${extractedText}\n"""\n\nIMPORTANT: Incorporate data, statistics, quotes, and insights from these uploaded documents into the presentation slides. Prioritize this real data over generic or invented data.`
    : '';

  const userPrompt = `Generate a ${slideCount}-slide presentation on the topic: "${topicLabel}"
${styleGuideline}${designDirective}${contextSection}${fileContextSection}

CRITICAL REQUIREMENTS:
1. The "script" field must contain a COMPLETE async function build(pptx, brand, utils) that programmatically draws ALL ${slideCount} slides
2. FIRST LINE must define const C = { bg, bgAlt, card, accent, accent2, accent3, text, textMuted, border, surface } with topic-appropriate colors
3. Each slide MUST have at least 60 lines of drawing code with shapes, icons, text, and visual elements
4. Use utils.iconPng() on at least 5 slides — stat cards, feature grids, timeline nodes
5. Use utils.makeShadow() on all card/panel shapes
6. Use programmatic loops for grids, stat cards, timelines — never hardcode repetitive layouts
7. Include at least 3 image fetches using await utils.fetchImageBase64()
8. Include at least 2 chart slides using pptx.charts.BAR/LINE/PIE with multi-series realistic data
9. ALL hex colors WITHOUT "#" prefix (e.g. "0A0E27" not "#0A0E27")
10. Research-grade data density: include specific numbers, percentages, year-over-year comparisons, and cited statistics on every data slide${isLongContext ? '\n11. PRIORITIZE user-provided data and stats from the research context above over generic data.' : ''}
11. NEVER abbreviate or shorten content — every bullet, stat, and paragraph must be fully expanded with complete sentences
12. Target 45K+ tokens of output — maximize detail, annotations, and visual richness across all slides
13. Follow the GOLDEN REFERENCE SCRIPT quality — match or exceed it

Available icons for utils.iconPng(): ${AVAILABLE_ICONS.join(', ')}

Output a single JSON object with this exact schema:
{
  "title": "Active Specific Title — Never Generic",
  "theme": {
    "primaryColor": "HEX without # — topic-appropriate dark color",
    "secondaryColor": "HEX without # — complementary",
    "accentColor": "HEX without # — vibrant high-contrast",
    "fontTitle": "System font name (e.g. Calibri, Georgia, Trebuchet MS, Arial Black)",
    "fontBody": "System font name (e.g. Calibri, Arial, Garamond)",
    "darkBackground": true
  },
  "slides": [
    { "index": 1, "title": "Active Claim Title for Navigation", "type": "title" },
    { "index": 2, "title": "...", "type": "stats" }
  ],
  "script": "async function build(pptx, brand, utils) {\\n  const totalSlides = ${slideCount};\\n  const P = brand.primaryColor;\\n  const S = brand.secondaryColor;\\n  const A = brand.accentColor;\\n  const FT = brand.fontTitle;\\n  const FB = brand.fontBody;\\n\\n  // Helper: Draw dot motif\\n  function drawMotif(slide, sx, sy, rows, cols, color) {\\n    for (let r = 0; r < rows; r++) {\\n      for (let c = 0; c < cols; c++) {\\n        slide.addShape('ellipse', { x: sx+c*0.22, y: sy+r*0.22, w: 0.06, h: 0.06, fill: { color: color, transparency: 70 } });\\n      }\\n    }\\n  }\\n\\n  // ═══ SLIDE 1: TITLE ═══\\n  const s1 = pptx.addSlide();\\n  s1.background = { color: P };\\n  const bg1 = await utils.fetchImageBase64('topic specific background');\\n  if (bg1) s1.addImage({ data: bg1, x: 0, y: 0, w: 13.33, h: 7.5 });\\n  s1.addShape('rect', { x: 0, y: 0, w: 13.33, h: 7.5, fill: { color: P, transparency: 50 } });\\n  // ... 20+ more lines building rich title layout ...\\n  utils.addSlideNumber(s1, 1, totalSlides, true);\\n\\n  // ═══ SLIDE 2-${slideCount}: BUILD EACH WITH SAME RICHNESS ═══\\n  // ... Complete implementation for every slide ...\\n}"
}`;

  const body = {
    model,
    messages: [
      { role: 'system', content: SYSTEM_PROMPT },
      { role: 'user', content: userPrompt }
    ],
    temperature: 0.85,
    max_tokens: 65536,
    response_format: { type: 'json_object' },
  };

  const res = await fetch(API_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': `Bearer ${token}`,
    },
    body: JSON.stringify(body),
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    const msg = err.error?.message || err.message || res.statusText;
    if (res.status === 401) {
      throw new Error('Invalid GitHub token. Generate one at github.com/settings/tokens');
    }
    throw new Error(`GitHub Models API error: ${msg}`);
  }

  const data = await res.json();
  const rawText = data.choices?.[0]?.message?.content;

  if (!rawText) throw new Error('GitHub Models returned empty content');

  // Strip markdown fences if present
  const cleaned = rawText.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();

  return JSON.parse(cleaned);
}

/**
 * Sends execution exceptions and visual out-of-bounds warnings back to GitHub Models to self-heal.
 * Now includes the full SYSTEM_PROMPT so the AI retains design knowledge during healing.
 */
export async function healPresentationScript(
  token: string,
  modelId: string,
  brokenScript: string,
  errorMsg: string,
  warnings: string[],
  topic: string
): Promise<SlideData> {
  const API_URL = 'https://models.github.ai/inference/chat/completions';

  const warningsText = warnings.length > 0
    ? `Additionally, the following visual graphic overlaps or out-of-bounds layout warning violations were found during coordinates checking:\n${warnings.map(w => `- ${w}`).join('\n')}`
    : '';

  const userPrompt = `You are a professional PowerPoint script compiler. Your previously generated presentation script for the topic "${topic}" failed during runtime sandbox execution.

FAILED JAVASCRIPT BUILDER CODE:
\`\`\`javascript
${brokenScript}
\`\`\`

COMPILE RUNTIME EXCEPTION / ERROR MESSAGE:
${errorMsg}

${warningsText}

CRITICAL DIRECTIVE:
Identify the crash reason, recalculate coordinates, fix the JavaScript syntax or variable references, resolve element canvas bounds overlaps, and output the corrected script.
The repaired script must maintain the same visual richness and quality level — do NOT simplify or remove visual elements.
You must output a single JSON object — no markdown, no explanation — with this exact repaired schema:
{
  "title": "Topic Title",
  "theme": {
    "primaryColor": "Hex code WITHOUT # (e.g. 0D0D1E)",
    "secondaryColor": "Hex code WITHOUT # (e.g. 2D3748)",
    "accentColor": "Hex code WITHOUT # (e.g. 00F0FF)",
    "fontTitle": "Font family",
    "fontBody": "Font family",
    "darkBackground": true
  },
  "slides": [{ "index": 1, "title": "...", "type": "..." }],
  "script": "REPAIRED PURE JAVASCRIPT CODE"
}`;

  const body = {
    model: modelId || 'openai/gpt-4.1',
    messages: [
      { role: 'system', content: SYSTEM_PROMPT },
      { role: 'user', content: userPrompt }
    ],
    temperature: 0.2,
    max_tokens: 65536,
    response_format: { type: 'json_object' },
  };

  const res = await fetch(API_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': `Bearer ${token}`,
    },
    body: JSON.stringify(body),
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    const msg = err.error?.message || err.message || res.statusText;
    throw new Error(`GitHub Models API Error during self-healing: ${msg}`);
  }

  const data = await res.json();
  const rawText = data.choices?.[0]?.message?.content;
  if (!rawText) throw new Error('GitHub Models self-healing returned empty content');

  const cleaned = rawText.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();
  return JSON.parse(cleaned);
}
