import type { MockSlideInstance } from './script-runner';

export interface SlideTheme {
  primaryColor?: string;
  secondaryColor?: string;
  accentColor?: string;
  fontTitle?: string;
  fontBody?: string;
  darkBackground?: boolean;
}

export interface CleanSlideTheme {
  primaryColor: string;
  secondaryColor: string;
  accentColor: string;
  fontTitle: string;
  fontBody: string;
  darkBackground: boolean;
}

export interface SlideMeta {
  index: number;
  title: string;
  type: string;
}

export interface SlideData {
  title?: string;
  theme?: SlideTheme;
  slides?: SlideMeta[];
  script: string;
  recordedSlides?: MockSlideInstance[];
}

export interface SandboxSlide {
  background?: unknown;
  addShape: (type: string, opts?: Record<string, unknown>) => unknown;
  addText: (text: unknown, opts?: Record<string, unknown>) => unknown;
  addImage: (opts?: Record<string, unknown>) => unknown;
  addChart: (type: string, data: unknown, opts?: Record<string, unknown>) => unknown;
}

export interface SandboxUtils {
  fetchImageBase64: (keywords: string) => Promise<string>;
  iconPng: (
    name: string,
    fgColor?: string,
    bgColor?: string,
    size?: number,
    bgShape?: string
  ) => string;
  makeShadow: (
    color?: string,
    blur?: number,
    offset?: number,
    opacity?: number
  ) => Record<string, unknown>;
  addSlideNumber: (slide: SandboxSlide, num: number, total: number, light: boolean) => void;
  safeText: (val: unknown) => string;
}
