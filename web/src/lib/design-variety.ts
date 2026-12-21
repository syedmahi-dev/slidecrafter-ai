/**
 * Design Variety System
 * Randomizes visual direction for each generation so no two presentations
 * on the same topic look alike. Produces a directive string injected into the user prompt.
 */

const pick = (arr: string[]) => arr[Math.floor(Math.random() * arr.length)];

const COLOR_STRATEGIES = [
  'Monochromatic — use shades/tints of ONE dominant hue (e.g. deep teal, mid teal, light teal, near-white teal)',
  'Complementary — two opposite hues for high contrast (e.g. deep purple + warm gold, or forest green + coral)',
  'Analogous — 3 neighboring hues on the color wheel (e.g. blue → teal → green, or red → orange → yellow)',
  'Split-complementary — one dominant + two adjacent complements (e.g. navy + coral + amber)',
  'Triadic — three evenly-spaced hues (e.g. red-orange + blue-green + yellow-violet)',
  'Warm dominant — reds, oranges, ambers, warm browns, terracotta with ONE cool accent',
  'Cool dominant — teals, blues, purples, slate grays with ONE warm accent',
  'Earth tones — olive, terracotta, sand, charcoal, forest green, burnt sienna',
  'Neon-on-dark — dark backgrounds with electric/neon accent colors (electric cyan, hot magenta, lime green)',
  'Pastel-on-light — soft pastels (lavender, mint, peach, baby blue) on white/cream backgrounds',
  'Jewel tones — rich saturated colors like emerald, sapphire, ruby, amethyst on dark backgrounds',
  'Sunset gradient — warm oranges → pinks → purples transitioning across slides',
];

const VISUAL_MOODS = [
  'Minimalist clean — generous whitespace, thin lines, restrained color use, understated elegance',
  'Bold maximalist — large type, saturated colors, full-bleed images, dramatic contrast, confident',
  'Elegant premium — dark backgrounds, gold/silver accents, refined typography, luxury feel',
  'Playful creative — rounded shapes, vibrant colors, asymmetric layouts, fun icon badges',
  'Corporate professional — structured grids, neutral tones, clean data visualization, trustworthy',
  'Futuristic tech — dark mode, gradient meshes, glowing accents, geometric patterns, sci-fi feel',
  'Academic scholarly — light backgrounds, serif headings, structured content, muted palette, formal',
  'Startup pitch — high contrast, bold CTAs, dynamic charts, energetic color pops, ambitious',
];

const LAYOUT_STYLES = [
  'Asymmetric splits — unequal column divisions (60/40 or 70/30) for visual tension and hierarchy',
  'Card grid heavy — content organized in 2x2, 2x3, or 3x3 card layouts with shadows and spacing',
  'Full-bleed imagery — large background images with text overlays and dark gradient scrim',
  'Data dashboard — stat cards + charts dominating the visual hierarchy, dense but organized',
  'Magazine editorial — mixed media, pull quotes, varied image sizes, editorial whitespace',
  'Timeline-centric — horizontal/vertical timelines as the primary visual structure for flow',
];

const MOTIF_STYLES = [
  'Dot-matrix grids in corners for subtle texture and depth',
  'Diagonal accent stripes on section headers and dividers',
  'Concentric circles/rings as decorative background elements',
  'Gradient accent bars along card edges and section breaks',
  'Corner bracket decorations framing key content blocks',
  'Thin horizontal accent lines between content sections',
  'Small square/diamond patterns as repeating background texture',
  'Vertical sidebar accent strips on alternating slides',
];

/**
 * Generates a random design directive string that forces the AI
 * to use a unique visual combination for each generation.
 * Returns empty string if a preset theme is selected (user chose specific look).
 */
export function generateDesignDirective(): string {
  return `
DESIGN DIRECTION (YOU MUST FOLLOW — this ensures visual uniqueness):
- Color strategy: ${pick(COLOR_STRATEGIES)}
- Visual mood: ${pick(VISUAL_MOODS)}
- Layout preference: ${pick(LAYOUT_STYLES)}
- Decorative motif: ${pick(MOTIF_STYLES)}
IMPORTANT: Pick colors that MATCH this specific direction. DO NOT default to navy+cyan or any "safe" tech palette. Be creative and match the mood above.`;
}
