/**
 * Icon Library — Browser-based SVG → PNG renderer for PptxGenJS slides.
 * Renders Lucide-style stroke icons on colored circle/rounded-rect backgrounds.
 * Produces base64 PNG data URIs compatible with pptx.addImage({ data }).
 */

// ═══════════════════════════════════════════════════════════════
// ICON SVG PATH DEFINITIONS (Lucide Icons — MIT License)
// viewBox: 0 0 24 24, stroke-based, stroke-width 2
// ═══════════════════════════════════════════════════════════════

const ICON_PATHS: Record<string, string> = {
  // ─── Business & Finance ───
  'briefcase':
    '<rect x="2" y="7" width="20" height="14" rx="2" ry="2"/><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"/>',
  'trending-up':
    '<polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/><polyline points="16 7 22 7 22 13"/>',
  'bar-chart':
    '<line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/>',
  'bar-chart-2':
    '<line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/>',
  'dollar-sign':
    '<line x1="12" y1="1" x2="12" y2="23"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/>',
  'pie-chart':
    '<path d="M21.21 15.89A10 10 0 1 1 8 2.83"/><path d="M22 12A10 10 0 0 0 12 2v10z"/>',
  'target':
    '<circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/>',

  // ─── Technology ───
  'cpu':
    '<rect x="4" y="4" width="16" height="16" rx="2"/><rect x="9" y="9" width="6" height="6"/><line x1="9" y1="1" x2="9" y2="4"/><line x1="15" y1="1" x2="15" y2="4"/><line x1="9" y1="20" x2="9" y2="23"/><line x1="15" y1="20" x2="15" y2="23"/><line x1="20" y1="9" x2="23" y2="9"/><line x1="20" y1="14" x2="23" y2="14"/><line x1="1" y1="9" x2="4" y2="9"/><line x1="1" y1="14" x2="4" y2="14"/>',
  'code':
    '<polyline points="16 18 22 12 16 6"/><polyline points="8 6 2 12 8 18"/>',
  'database':
    '<ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M21 12c0 1.66-4 3-9 3s-9-1.34-9-3"/><path d="M3 5v14c0 1.66 4 3 9 3s9-1.34 9-3V5"/>',
  'cloud':
    '<path d="M18 10h-1.26A8 8 0 1 0 9 20h9a5 5 0 0 0 0-10z"/>',
  'shield':
    '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>',
  'globe':
    '<circle cx="12" cy="12" r="10"/><line x1="2" y1="12" x2="22" y2="12"/><path d="M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z"/>',
  'server':
    '<rect x="2" y="2" width="20" height="8" rx="2" ry="2"/><rect x="2" y="14" width="20" height="8" rx="2" ry="2"/><line x1="6" y1="6" x2="6.01" y2="6"/><line x1="6" y1="18" x2="6.01" y2="18"/>',
  'wifi':
    '<path d="M5 12.55a11 11 0 0 1 14.08 0"/><path d="M1.42 9a16 16 0 0 1 21.16 0"/><path d="M8.53 16.11a6 6 0 0 1 6.95 0"/><line x1="12" y1="20" x2="12.01" y2="20"/>',
  'lock':
    '<rect x="3" y="11" width="18" height="11" rx="2" ry="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/>',
  'network':
    '<rect x="16" y="16" width="6" height="6" rx="1"/><rect x="2" y="16" width="6" height="6" rx="1"/><rect x="9" y="2" width="6" height="6" rx="1"/><path d="M5 16v-3a1 1 0 0 1 1-1h12a1 1 0 0 1 1 1v3"/><line x1="12" y1="12" x2="12" y2="8"/>',
  'eye':
    '<path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/>',
  'message-circle':
    '<path d="M7.9 20A9 9 0 1 0 4 16.1L2 22Z"/>',

  // ─── Science & Research ───
  'beaker':
    '<path d="M4.5 3h15"/><path d="M6 3v16a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V3"/><path d="M6 14h12"/>',
  'atom':
    '<circle cx="12" cy="12" r="1"/><path d="M20.2 20.2c2.04-2.03.02-7.36-4.5-11.9-4.54-4.52-9.87-6.54-11.9-4.5-2.04 2.03-.02 7.36 4.5 11.9 4.54 4.52 9.87 6.54 11.9 4.5Z"/><path d="M15.7 15.7c4.52-4.54 6.54-9.87 4.5-11.9-2.03-2.04-7.36-.02-11.9 4.5-4.52 4.54-6.54 9.87-4.5 11.9 2.03 2.04 7.36.02 11.9-4.5Z"/>',

  // ─── General Purpose ───
  'lightbulb':
    '<path d="M15 14c.2-1 .7-1.7 1.5-2.5 1-.9 1.5-2.2 1.5-3.5A6 6 0 0 0 6 8c0 1 .2 2.2 1.5 3.5.7.7 1.3 1.5 1.5 2.5"/><line x1="9" y1="18" x2="15" y2="18"/><line x1="10" y1="22" x2="14" y2="22"/>',
  'rocket':
    '<path d="M4.5 16.5c-1.5 1.26-2 5-2 5s3.74-.5 5-2c.71-.84.7-2.13-.09-2.91a2.18 2.18 0 0 0-2.91-.09z"/><path d="m12 15-3-3a22 22 0 0 1 2-3.95A12.88 12.88 0 0 1 22 2c0 2.72-.78 7.5-6 11a22.35 22.35 0 0 1-4 2z"/><path d="M9 12H4s.55-3.03 2-4c1.62-1.08 5 0 5 0"/><path d="M12 15v5s3.03-.55 4-2c1.08-1.62 0-5 0-5"/>',
  'user':
    '<path d="M19 21v-2a4 4 0 0 0-4-4H9a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/>',
  'users':
    '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
  'heart':
    '<path d="M19 14c1.49-1.46 3-3.21 3-5.5A5.5 5.5 0 0 0 16.5 3c-1.76 0-3 .5-4.5 2-1.5-1.5-2.74-2-4.5-2A5.5 5.5 0 0 0 2 8.5c0 2.3 1.5 4.05 3 5.5l7 7Z"/>',
  'star':
    '<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/>',
  'check-circle':
    '<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/>',
  'clock':
    '<circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>',
  'calendar':
    '<rect x="3" y="4" width="18" height="18" rx="2" ry="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>',
  'award':
    '<circle cx="12" cy="8" r="7"/><polyline points="8.21 13.89 7 23 12 20 17 23 15.79 13.88"/>',
  'zap':
    '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>',
  'layers':
    '<polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/>',
  'search':
    '<circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>',
  'flag':
    '<path d="M4 15s1-1 4-1 5 2 8 2 4-1 4-1V3s-1 1-4 1-5-2-8-2-4 1-4 1z"/><line x1="4" y1="22" x2="4" y2="15"/>',
  'activity':
    '<polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/>',
  'arrow-right':
    '<line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/>',
  'book-open':
    '<path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"/><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"/>',
};

// ═══════════════════════════════════════════════════════════════
// PUBLIC API
// ═══════════════════════════════════════════════════════════════

/** List of all available icon names */
export const AVAILABLE_ICONS = Object.keys(ICON_PATHS);

const iconPngCache = new Map<string, string>();

function cacheKey(
  iconName: string,
  fgColor: string,
  bgColor: string,
  size: number,
  bgShape: string
): string {
  return `${iconName}|${fgColor.replace('#', '').toUpperCase()}|${bgColor.replace('#', '').toUpperCase()}|${size}|${bgShape}`;
}

function utf8ToBase64(input: string): string {
  const bytes = new TextEncoder().encode(input);
  let binary = '';
  for (let i = 0; i < bytes.length; i++) {
    binary += String.fromCharCode(bytes[i]);
  }
  return btoa(binary);
}

/**
 * Builds a self-contained SVG data URI synchronously for a Lucide icon.
 */
export function renderIconSvgDataUri(
  iconName: string,
  fgColor: string = 'FFFFFF',
  bgColor: string = '7C3AED',
  size: number = 128,
  bgShape: string = 'circle'
): string {
  const iconSvg = ICON_PATHS[iconName];
  if (!iconSvg) {
    console.warn(`Icon "${iconName}" not found. Available: ${AVAILABLE_ICONS.join(', ')}`);
    return '';
  }

  const fg = fgColor.replace('#', '');
  const bg = bgColor.replace('#', '');

  const padding = size * 0.22;
  const iconArea = size - padding * 2;
  const scale = iconArea / 24;

  let bgSvg: string;
  if (bgShape === 'roundedRect') {
    const r = size * 0.15;
    bgSvg = `<rect x="0" y="0" width="${size}" height="${size}" rx="${r}" ry="${r}" fill="#${bg}"/>`;
  } else {
    bgSvg = `<circle cx="${size / 2}" cy="${size / 2}" r="${size / 2}" fill="#${bg}"/>`;
  }

  const fullSvg = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}">
    ${bgSvg}
    <g transform="translate(${padding}, ${padding}) scale(${scale})"
       fill="none" stroke="#${fg}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
      ${iconSvg}
    </g>
  </svg>`;

  return 'data:image/svg+xml;base64,' + utf8ToBase64(fullSvg);
}

/**
 * Converts an SVG data URI to a raster PNG base64 data URI via an offscreen HTML canvas.
 */
export async function svgDataUriToPngBase64(svgDataUri: string, size: number = 128): Promise<string> {
  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    return svgDataUri;
  }

  return new Promise<string>((resolve) => {
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement('canvas');
        canvas.width = size;
        canvas.height = size;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve('');
          return;
        }
        ctx.drawImage(img, 0, 0, size, size);
        resolve(canvas.toDataURL('image/png'));
      } catch {
        resolve('');
      }
    };
    img.onerror = () => resolve('');
    img.src = svgDataUri;
  });
}

/**
 * Renders a Lucide icon on a colored background circle/rounded-rect as a PNG base64 data URI.
 * Compatible with PptxGenJS `addImage({ data: ... })`.
 */
export async function renderIconBase64(
  iconName: string,
  fgColor: string = 'FFFFFF',
  bgColor: string = '7C3AED',
  size: number = 128,
  bgShape: string = 'circle'
): Promise<string> {
  const key = cacheKey(iconName, fgColor, bgColor, size, bgShape);
  const cached = iconPngCache.get(key);
  if (cached) return cached;

  const svgUri = renderIconSvgDataUri(iconName, fgColor, bgColor, size, bgShape);
  if (!svgUri) return '';

  const pngUri = await svgDataUriToPngBase64(svgUri, size);
  if (pngUri) {
    iconPngCache.set(key, pngUri);
  }
  return pngUri;
}

/**
 * Pre-renders all icons for a given palette into the PNG cache so synchronous
 * `utils.iconPng(name)` calls inside AI-generated slide scripts return real PNG data URIs immediately.
 */
export async function prewarmIconCache(
  fgColor: string = 'FFFFFF',
  bgColor: string = '7C3AED',
  size: number = 128,
  bgShape: string = 'circle'
): Promise<void> {
  await Promise.all(
    AVAILABLE_ICONS.map((name) => renderIconBase64(name, fgColor, bgColor, size, bgShape))
  );
}

/**
 * Synchronous icon lookup used by `utils.iconPng(...)` inside generated scripts.
 * Returns a pre-rendered PNG base64 URI when cached, or a valid SVG data URI fallback
 * (which the PPTX exporter automatically rasterizes to PNG before download).
 */
export function getIconPngSync(
  iconName: string,
  fgColor: string = 'FFFFFF',
  bgColor: string = '7C3AED',
  size: number = 128,
  bgShape: string = 'circle'
): string {
  if (!ICON_PATHS[iconName]) {
    console.warn(`Icon "${iconName}" not found. Available: ${AVAILABLE_ICONS.join(', ')}`);
    return '';
  }

  const key = cacheKey(iconName, fgColor, bgColor, size, bgShape);
  const cached = iconPngCache.get(key);
  if (cached) return cached;

  return renderIconSvgDataUri(iconName, fgColor, bgColor, size, bgShape);
}

/**
 * Returns a PptxGenJS-compatible shadow options object.
 * Use with: shape({ ..., shadow: makeShadow() })
 */
export function makeShadow(
  color: string = '000000',
  blur: number = 8,
  offset: number = 3,
  opacity: number = 0.35,
  angle: number = 270
): Record<string, unknown> {
  return {
    type: 'outer',
    color: color.replace('#', ''),
    blur,
    offset,
    angle,
    opacity,
  };
}
