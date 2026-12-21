import pptxgen from 'pptxgenjs';
import { executePresentationScript } from './script-runner';
import { getIconPngSync, prewarmIconCache, svgDataUriToPngBase64, makeShadow } from './icons';
import type { CleanSlideTheme, SandboxSlide, SandboxUtils, SlideData } from './types';

interface GlobalWithBuffer {
  Buffer?: {
    from(input: ArrayBuffer): { toString(encoding: string): string };
  };
  btoa?: (input: string) => string;
}

// Asynchronously download external image and convert it to Base64 (supporting both Browser and Node.js)
export async function urlToBase64(url: string): Promise<string> {
  try {
    const res = await fetch(url);
    if (!res.ok) throw new Error(`Fetch failed with status ${res.status}`);

    if (typeof window === 'undefined' || typeof FileReader === 'undefined') {
      const arrayBuffer = await res.arrayBuffer();
      const contentType = res.headers.get('content-type') || 'image/png';

      const globalObj = globalThis as unknown as GlobalWithBuffer;
      if (globalObj.Buffer) {
        return `data:${contentType};base64,${globalObj.Buffer.from(arrayBuffer).toString('base64')}`;
      }

      const bytes = new Uint8Array(arrayBuffer);
      let binary = '';
      for (let i = 0; i < bytes.byteLength; i++) {
        binary += String.fromCharCode(bytes[i]);
      }
      const encodeBase64 = typeof btoa !== 'undefined' ? btoa : globalObj.btoa;
      const base64 = encodeBase64 ? encodeBase64(binary) : '';
      return `data:${contentType};base64,${base64}`;
    } else {
      const blob = await res.blob();
      return new Promise((resolve) => {
        const reader = new FileReader();
        reader.onloadend = () => {
          resolve(reader.result as string);
        };
        reader.onerror = () => {
          resolve('');
        };
        reader.readAsDataURL(blob);
      });
    }
  } catch (error) {
    console.error('Failed to pre-fetch image as base64:', error);
    return '';
  }
}

/**
 * Compiles and executes the AI script directly on a new PptxGenJS instance and downloads it.
 */
export async function buildPresentationBrowser(slideData: SlideData, filename: string = 'presentation') {
  const pptx = new pptxgen();
  pptx.layout = 'LAYOUT_WIDE';

  const theme = slideData.theme || {};
  const cleanTheme: CleanSlideTheme = {
    primaryColor: (theme.primaryColor || '1B2A4A').replace('#', ''),
    secondaryColor: (theme.secondaryColor || '64748B').replace('#', ''),
    accentColor: (theme.accentColor || 'F59E0B').replace('#', ''),
    fontTitle: theme.fontTitle || 'Montserrat',
    fontBody: theme.fontBody || 'Open Sans',
    darkBackground: theme.darkBackground ?? true,
  };

  // Pre-render all Lucide icons to PNG so synchronous utils.iconPng() returns crisp raster PNGs
  await prewarmIconCache('FFFFFF', cleanTheme.accentColor);

  // Track any custom-color SVG icon data URIs passed to slide.addImage and rasterize them to PNG
  const pendingImageConversions: Promise<void>[] = [];
  const originalAddSlide = pptx.addSlide.bind(pptx);
  pptx.addSlide = ((...args: Parameters<typeof pptx.addSlide>) => {
    const slide = originalAddSlide(...args);
    const originalAddImage = slide.addImage.bind(slide);
    slide.addImage = ((opts: pptxgen.ImageProps) => {
      if (opts && typeof opts.data === 'string' && opts.data.startsWith('data:image/svg+xml')) {
        const svgUri = opts.data;
        const job = svgDataUriToPngBase64(svgUri).then((pngUri) => {
          if (pngUri) {
            originalAddImage({ ...opts, data: pngUri });
          }
        });
        pendingImageConversions.push(job);
        return slide;
      }
      return originalAddImage(opts);
    }) as typeof slide.addImage;
    return slide;
  }) as typeof pptx.addSlide;

  const sandboxUtils: SandboxUtils = {
    fetchImageBase64: async (keywords: string) => {
      try {
        const url = `https://image.pollinations.ai/prompt/${encodeURIComponent(keywords)}`;
        return await urlToBase64(url);
      } catch (e) {
        console.error('Download pre-fetch image failed:', e);
        return '';
      }
    },
    iconPng: (name: string, fgColor?: string, bgColor?: string, size?: number, bgShape?: string) => {
      return getIconPngSync(name, fgColor ?? 'FFFFFF', bgColor ?? cleanTheme.accentColor, size, bgShape);
    },
    makeShadow: (color?: string, blur?: number, offset?: number, opacity?: number) => {
      return makeShadow(color, blur, offset, opacity);
    },
    addSlideNumber: (slide: SandboxSlide, num: number, total: number, light: boolean) => {
      slide.addText(`${String(num).padStart(2, '0')} / ${String(total).padStart(2, '0')}`, {
        x: 12.0,
        y: 7.0,
        w: 1.0,
        h: 0.3,
        fontSize: 9,
        bold: true,
        color: light ? 'FFFFFF' : '64748B',
        align: 'right',
      });
    },
    safeText: (val: unknown) => String(val || ''),
  };

  await executePresentationScript(slideData.script, pptx, cleanTheme, sandboxUtils);
  await Promise.all(pendingImageConversions);

  await pptx.writeFile({ fileName: filename });
}
