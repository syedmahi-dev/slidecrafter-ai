import type { CleanSlideTheme, SandboxUtils } from './types';

export interface MockShape {
  type: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  fill?: { color?: string; transparency?: number } | string;
  line?: { color?: string; width?: number; dashType?: string };
  rectRadius?: number;
  transparency?: number;
  x1?: number;
  y1?: number;
  x2?: number;
  y2?: number;
}

export interface MockText {
  text: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  fontSize?: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  align?: string;
  valign?: string;
  fontFace?: string;
  transparency?: number;
  lineSpacing?: number;
  wrap?: boolean;
  letterSpacing?: number;
}

export interface MockImage {
  data?: string;
  x?: number;
  y?: number;
  w?: number;
  h?: number;
}

export interface MockChartSeries {
  name?: string;
  labels?: string[];
  values?: number[];
}

export interface MockChartOpts {
  x?: number;
  y?: number;
  w?: number;
  h?: number;
  title?: string;
  [key: string]: unknown;
}

export interface MockChart {
  type: string;
  data: MockChartSeries[];
  opts: MockChartOpts;
}

export type MockBackground = { color?: string } | string | null;

export class MockSlideInstance {
  background: MockBackground = null;
  shapes: MockShape[] = [];
  texts: MockText[] = [];
  images: MockImage[] = [];
  charts: MockChart[] = [];

  addShape(type: string, opts: Record<string, unknown> = {}) {
    this.shapes.push({ type, ...(opts as Partial<MockShape>) });
    return this;
  }

  addText(text: unknown, opts: Record<string, unknown> = {}) {
    let textStr: string;
    if (Array.isArray(text)) {
      textStr = text
        .map((t: unknown) => {
          if (typeof t === 'string') return t;
          if (t && typeof t === 'object' && 'text' in t) {
            return String((t as { text?: unknown }).text || '');
          }
          return '';
        })
        .join('');
    } else {
      textStr = String(text || '');
    }
    this.texts.push({ text: textStr, ...(opts as Partial<MockText>) });
    return this;
  }

  addImage(opts: Record<string, unknown> = {}) {
    this.images.push(opts as MockImage);
    return this;
  }

  addChart(type: string, data: unknown, opts: Record<string, unknown> = {}) {
    const series = Array.isArray(data) ? (data as MockChartSeries[]) : [];
    this.charts.push({ type, data: series, opts: opts as MockChartOpts });
    return this;
  }
}

export class MockPptxGen {
  slides: MockSlideInstance[] = [];
  charts = {
    BAR: 'bar',
    LINE: 'line',
    PIE: 'pie',
    AREA: 'area',
    SCATTER: 'scatter',
    RADAR: 'radar',
    DOUGHNUT: 'doughnut',
  };
  shapes = {
    RECTANGLE: 'rect',
    ROUNDED_RECTANGLE: 'roundRect',
    OVAL: 'ellipse',
    LINE: 'line',
  };

  addSlide() {
    const slide = new MockSlideInstance();
    this.slides.push(slide);
    return slide;
  }
}

/**
 * Safely executes the AI-generated JavaScript drawing script in a browser sandbox.
 */
export async function executePresentationScript(
  jsCode: string,
  pptxContext: unknown,
  brand: CleanSlideTheme,
  utils: SandboxUtils
): Promise<void> {
  const cleanCode = jsCode
    .replace(/^```javascript\s*/i, '')
    .replace(/^```js\s*/i, '')
    .replace(/```\s*$/i, '')
    .trim();

  if (cleanCode.includes('function build') || cleanCode.includes('async function build')) {
    const evaluator = new Function(
      'pptx',
      'brand',
      'utils',
      `
      ${cleanCode}
      return build(pptx, brand, utils);
      `
    );
    await evaluator(pptxContext, brand, utils);
  } else {
    const evaluator = new Function(
      'pptx',
      'brand',
      'utils',
      `const execute = async () => {
        ${cleanCode}
      };
      return execute();`
    );
    await evaluator(pptxContext, brand, utils);
  }
}

interface PositionedElement {
  x?: number;
  y?: number;
  w?: number;
  h?: number;
}

/**
 * Runs a visual grid and bounds audit on slide coordinates to identify layout errors.
 */
export function validateLayout(mockPptx: MockPptxGen): string[] {
  const warnings: string[] = [];
  const W = 13.33;
  const H = 7.5;

  mockPptx.slides.forEach((slide, idx) => {
    const slideNum = idx + 1;

    const checkBounds = (el: PositionedElement, type: string, name: string) => {
      const x = typeof el.x === 'number' ? el.x : 0;
      const y = typeof el.y === 'number' ? el.y : 0;
      const w = typeof el.w === 'number' ? el.w : 0;
      const h = typeof el.h === 'number' ? el.h : 0;

      if (x < -0.5 || x > W + 0.5) {
        warnings.push(`Slide ${slideNum}: ${type} "${name}" is horizontally out of widescreen canvas bounds (x: ${x}). Canvas width is ${W} inches.`);
      }
      if (y < -0.5 || y > H + 0.5) {
        warnings.push(`Slide ${slideNum}: ${type} "${name}" is vertically out of widescreen canvas bounds (y: ${y}). Canvas height is ${H} inches.`);
      }
      if (w < 0 || h < 0) {
        warnings.push(`Slide ${slideNum}: ${type} "${name}" has invalid negative dimensions (w: ${w}, h: ${h}).`);
      }
    };

    slide.shapes.forEach((s) => checkBounds(s, 'Shape', s.type));
    slide.images.forEach((i) => checkBounds(i, 'Image', 'Base64Image'));

    slide.texts.forEach((t) => {
      checkBounds(t, 'Text Block', t.text.substring(0, 15));

      const textLen = t.text.length;
      const h = typeof t.h === 'number' ? t.h : 0;
      if (textLen > 150 && h > 0 && h < 1.0) {
        warnings.push(`Slide ${slideNum}: Text Block containing "${t.text.substring(0, 25)}..." is long (${textLen} characters) but its bounding height is too small (h: ${h} inches). Increase text height h to at least 1.5 to prevent text overflow.`);
      }

      if (t.fontSize && t.fontSize >= 13 && t.h && t.h >= 0.4) {
        slide.texts.forEach((otherT) => {
          if (t !== otherT && otherT.fontSize && otherT.fontSize >= 13 && otherT.h && otherT.h >= 0.4) {
            const tX = typeof t.x === 'number' ? t.x : 0;
            const tY = typeof t.y === 'number' ? t.y : 0;
            const tW = typeof t.w === 'number' ? t.w : 1.0;
            const tH = typeof t.h === 'number' ? t.h : 0.5;

            const oX = typeof otherT.x === 'number' ? otherT.x : 0;
            const oY = typeof otherT.y === 'number' ? otherT.y : 0;
            const oW = typeof otherT.w === 'number' ? otherT.w : 1.0;
            const oH = typeof otherT.h === 'number' ? otherT.h : 0.5;

            const xOverlap = tX < oX + oW - 0.15 && tX + tW - 0.15 > oX;
            const yOverlap = tY < oY + oH - 0.15 && tY + tH - 0.15 > oY;

            if (xOverlap && yOverlap) {
              warnings.push(`Slide ${slideNum}: Text Block "${t.text.substring(0, 15)}..." overlaps with "${otherT.text.substring(0, 15)}..." bounds (rect1: x=${tX.toFixed(2)}, y=${tY.toFixed(2)}, w=${tW.toFixed(2)}, h=${tH.toFixed(2)} vs rect2: x=${oX.toFixed(2)}, y=${oY.toFixed(2)}, w=${oW.toFixed(2)}, h=${oH.toFixed(2)}). Please increase coordinate spacing.`);
            }
          }
        });
      }
    });
  });

  return warnings;
}
