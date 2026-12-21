import { Sparkles, Download } from 'lucide-react';
import type { SlideData } from '../lib/types';
import type { MockChart, MockImage, MockShape, MockSlideInstance, MockText } from '../lib/script-runner';

interface PreviewPaneProps {
  slideData: SlideData | null;
  onDownload: () => void;
  isDownloading: boolean;
  engine: string;
}

const cssColor = (c: unknown): string => {
  if (!c) return 'transparent';
  if (typeof c === 'object' && c !== null && 'color' in c) {
    return cssColor((c as { color?: unknown }).color);
  }
  const str = String(c).trim();
  if (str.startsWith('#')) return str;
  if (/^[0-9A-Fa-f]{3,6}$/.test(str)) return `#${str}`;
  return str;
};

export function PreviewPane({ slideData, onDownload, isDownloading }: PreviewPaneProps) {
  const slidesToRender = slideData?.recordedSlides || [];
  const theme = slideData?.theme || {};
  const primaryColor = cssColor(theme?.primaryColor || '1B2A4A');
  const secondaryColor = cssColor(theme?.secondaryColor || '64748B');
  const accentColor = cssColor(theme?.accentColor || 'F59E0B');
  const total = slidesToRender.length;

  if (!slideData || total === 0) return null;

  return (
    <div className="w-full max-w-5xl mx-auto mt-8 flex flex-col gap-6 slide-preview-container pb-24">
      {/* Header & Export Controls */}
      <div className="glass-panel flex flex-col md:flex-row items-center justify-between gap-6 mb-8 p-8 relative overflow-hidden group">
        <div className="absolute inset-0 bg-gradient-to-r from-accent/0 via-accent/5 to-accent/0 opacity-0 group-hover:opacity-100 transition-opacity duration-700 pointer-events-none rounded-2xl" />
        <div className="absolute -top-12 -right-12 w-44 h-44 rounded-full opacity-20 blur-3xl pointer-events-none"
          style={{ background: accentColor }} />
        <div className="flex-1 relative z-10">
          <h2 className="text-3xl font-black text-text tracking-tight flex items-center gap-3">
            <Sparkles className="w-6 h-6 animate-pulse" style={{ color: accentColor }} />
            {slideData.title || 'Bespoke AI Sandbox Presentation'}
          </h2>
          <div className="flex flex-wrap gap-3 mt-4">
            <div className="flex items-center gap-2 bg-background/50 backdrop-blur-sm px-4 py-2 rounded-xl border border-white/5 shadow-sm">
              <span className="text-xs font-bold text-text-muted tracking-wide uppercase">AI Palette</span>
              <div className="flex gap-1 ml-1">
                {[primaryColor, secondaryColor, accentColor].map((c, i) => (
                  <div key={i} className="w-4 h-4 rounded-full shadow-inner ring-1 ring-white/10" style={{ backgroundColor: c }} />
                ))}
              </div>
            </div>
            <div className="bg-background/50 backdrop-blur-sm px-4 py-2 rounded-xl border border-white/5 shadow-sm flex items-center gap-2">
              <span className="text-xs font-bold text-text-muted tracking-wide uppercase">Core Font</span>
              <span className="text-xs font-semibold text-text">{theme?.fontTitle || 'System Default'}</span>
            </div>
            <div className="bg-background/50 backdrop-blur-sm px-4 py-2 rounded-xl border border-white/5 shadow-sm flex items-center gap-2">
              <span className="text-xs font-bold text-text-muted tracking-wide uppercase">Total Length</span>
              <span className="text-xs font-semibold text-text">{total} custom pages</span>
            </div>
          </div>
        </div>
        <button
          onClick={onDownload}
          disabled={isDownloading}
          className="px-8 py-4 text-white rounded-2xl font-bold flex items-center gap-3 transition-all hover:scale-[1.02] active:scale-[0.98] disabled:opacity-30 disabled:scale-100 shadow-[0_0_20px_rgba(255,255,255,0.1)] hover:shadow-[0_0_30px_rgba(255,255,255,0.2)] relative z-10 border border-white/10"
          style={{ backgroundColor: accentColor }}
        >
          {isDownloading ? (
            <div className="animate-spin rounded-full h-5 w-5 border-b-2 border-white" />
          ) : (
            <Download className="w-5 h-5" />
          )}
          Download Master PPTX
        </button>
      </div>

      {/* Responsive Slide Canvas Grid (16:9 aspect ratios) */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
        {slidesToRender.map((slide: MockSlideInstance, idx: number) => {
          const bgCol = typeof slide.background === 'object' && slide.background?.color
            ? cssColor(slide.background.color)
            : typeof slide.background === 'string'
            ? cssColor(slide.background)
            : '#FAFBFC';

          return (
            <div
              key={idx}
              className="relative overflow-hidden aspect-video rounded-2xl shadow-xl border border-white/5 transition-all duration-300 hover:shadow-2xl hover:-translate-y-1 group select-none"
              style={{ backgroundColor: bgCol }}
            >
              {/* Captured program images */}
              {slide.images?.map((img: MockImage, i: number) => {
                if (!img.data) return null;
                const x = ((img.x ?? 0) / 13.33) * 100;
                const y = ((img.y ?? 0) / 7.5) * 100;
                const w = ((img.w ?? 0) / 13.33) * 100;
                const h = ((img.h ?? 0) / 7.5) * 100;
                return (
                  <img
                    key={`img-${i}`}
                    src={img.data}
                    alt="dynamic element"
                    className="absolute object-cover rounded-lg shadow-sm"
                    style={{
                      left: `${x}%`,
                      top: `${y}%`,
                      width: `${w}%`,
                      height: `${h}%`,
                    }}
                  />
                );
              })}

              {/* Captured vector shapes */}
              {slide.shapes?.map((sh: MockShape, i: number) => {
                const fill = cssColor(sh.fill);
                const stroke = sh.line?.color ? cssColor(sh.line.color) : 'transparent';
                const strokeW = sh.line?.width || 0;
                const isLine = sh.type === 'line';
                // Map PptxGenJS transparency (0-100) to CSS opacity (1-0)
                const fillTransparency = typeof sh.fill === 'object' && sh.fill?.transparency != null
                  ? 1 - (sh.fill.transparency / 100)
                  : (typeof sh.transparency === 'number' ? 1 - (sh.transparency / 100) : 1);

                if (isLine) {
                  // Coordinate conversion for programmatic lines (supports diagonals cleanly)
                  const lx = sh.x || 0;
                  const ly = sh.y || 0;
                  const lw = sh.w || 0;
                  const lh = sh.h || 0;

                  const left = (lx / 13.33) * 100;
                  const top = (ly / 7.5) * 100;
                  const width = (Math.abs(lw) / 13.33) * 100;
                  const height = (Math.abs(lh) / 7.5) * 100;

                  const x1 = lw >= 0 ? "0%" : "100%";
                  const y1 = lh >= 0 ? "0%" : "100%";
                  const x2 = lw >= 0 ? "100%" : "0%";
                  const y2 = lh >= 0 ? "100%" : "0%";

                  const color = sh.line?.color ? cssColor(sh.line.color) : accentColor;
                  const widthPx = sh.line?.width || 2;

                  return (
                    <svg
                      key={`shape-${i}`}
                      className="absolute overflow-visible pointer-events-none"
                      style={{
                        left: `${left}%`,
                        top: `${top}%`,
                        width: `${width}%`,
                        height: `${height}%`,
                      }}
                    >
                      <line
                        x1={x1}
                        y1={y1}
                        x2={x2}
                        y2={y2}
                        stroke={color}
                        strokeWidth={widthPx}
                        strokeDasharray={sh.line?.dashType === 'dash' ? '4' : undefined}
                      />
                    </svg>
                  );
                }

                // Rounded or absolute rects/ellipses
                const x = ((sh.x ?? 0) / 13.33) * 100;
                const y = ((sh.y ?? 0) / 7.5) * 100;
                const w = ((sh.w ?? 0) / 13.33) * 100;
                const h = ((sh.h ?? 0) / 7.5) * 100;

                const isEllipse = sh.type === 'ellipse' || sh.type === 'circle';
                const radius = sh.type === 'roundRect' ? (sh.rectRadius ? `${sh.rectRadius * 100}%` : '8px') : isEllipse ? '9999px' : '0px';

                return (
                  <div
                    key={`shape-${i}`}
                    className="absolute border-solid"
                    style={{
                      left: `${x}%`,
                      top: `${y}%`,
                      width: `${w}%`,
                      height: `${h}%`,
                      backgroundColor: fill,
                      opacity: fillTransparency,
                      borderColor: stroke,
                      borderWidth: strokeW ? `${strokeW}px` : undefined,
                      borderRadius: radius,
                    }}
                  />
                );
              })}

              {/* Captured layout text boxes */}
              {slide.texts?.map((t: MockText, i: number) => {
                const x = ((t.x ?? 0) / 13.33) * 100;
                const y = ((t.y ?? 0) / 7.5) * 100;
                const w = ((t.w ?? 0) / 13.33) * 100;
                const h = ((t.h ?? 0) / 7.5) * 100;

                // Scale font size dynamically against widescreen viewport width to keep layout fully responsive
                const fs = t.fontSize ? `${(t.fontSize / 32) * 1.1}rem` : '0.9rem';
                const col = cssColor(t.color || '334155');

                const flexAlign = t.valign === 'middle' ? 'center' : t.valign === 'bottom' ? 'flex-end' : 'flex-start';
                const textAlign = (t.align || 'left') as 'left' | 'center' | 'right' | 'justify';

                return (
                  <div
                    key={`text-${i}`}
                    className="absolute flex flex-col pointer-events-none"
                    style={{
                      left: `${x}%`,
                      top: `${y}%`,
                      width: `${w}%`,
                      height: `${h}%`,
                      justifyContent: flexAlign,
                      alignItems: textAlign === 'center' ? 'center' : textAlign === 'right' ? 'flex-end' : 'flex-start',
                      fontFamily: t.fontFace || ((t.fontSize ?? 14) > 18 ? theme?.fontTitle : theme?.fontBody) || 'sans-serif',
                      color: col,
                      textAlign: textAlign,
                      fontSize: fs,
                      fontWeight: t.bold ? 'bold' : 'normal',
                      fontStyle: t.italic ? 'italic' : 'normal',
                      opacity: typeof t.transparency === 'number' ? 1 - (t.transparency / 100) : 1,
                      lineHeight: t.lineSpacing ? `${t.lineSpacing}px` : '1.25',
                      whiteSpace: 'pre-wrap',
                      wordBreak: 'break-word',
                    }}
                  >
                    <span>{t.text}</span>
                  </div>
                );
              })}

              {/* Captured dynamic visual charts */}
              {slide.charts?.map((ch: MockChart, i: number) => {
                const x = ((ch.opts.x ?? 0) / 13.33) * 100;
                const y = ((ch.opts.y ?? 0) / 7.5) * 100;
                const w = ((ch.opts.w ?? 0) / 13.33) * 100;
                const h = ((ch.opts.h ?? 0) / 7.5) * 100;

                const series = ch.data || [];
                const labels = series[0]?.labels || [];
                const values = series[0]?.values || [];
                const maxVal = Math.max(...values, 1);
                const totalVal = values.reduce((a: number, b: number) => a + b, 0) || 1;
                const title = ch.opts.title || series[0]?.name || '';

                const isBar = String(ch.type).toLowerCase().includes('bar');
                const isLine = String(ch.type).toLowerCase().includes('line');
                const isPie = String(ch.type).toLowerCase().includes('pie');

                return (
                  <div
                    key={`chart-${i}`}
                    className="absolute bg-white/5 backdrop-blur-sm rounded-xl border border-white/10 p-2 flex flex-col pointer-events-none"
                    style={{
                      left: `${x}%`,
                      top: `${y}%`,
                      width: `${w}%`,
                      height: `${h}%`,
                    }}
                  >
                    {title && (
                      <h4 className="text-[8px] font-bold text-text-muted uppercase tracking-wider mb-1 text-center truncate">
                        {title}
                      </h4>
                    )}
                    
                    <div className="flex-grow relative flex items-center justify-center overflow-hidden">
                      {isBar && (
                        <div className="w-full h-full flex items-end justify-around gap-1.5 px-1 pt-3 pb-1">
                          {values.map((val: number, vIdx: number) => {
                            const barHeight = (val / maxVal) * 75; // keep 25% breathing room
                            return (
                              <div key={vIdx} className="flex-1 flex flex-col items-center justify-end h-full relative">
                                <div className="text-[7px] font-bold text-text mb-0.5" style={{ color: accentColor }}>
                                  {val}
                                </div>
                                <div
                                  className="w-full rounded-t-sm shadow-sm transition-all duration-500 origin-bottom"
                                  style={{
                                    height: `${barHeight}%`,
                                    background: `linear-gradient(to top, ${primaryColor}, ${accentColor})`,
                                    boxShadow: `0 0 8px ${accentColor}33`,
                                  }}
                                />
                                <div className="text-[6px] text-text-muted mt-0.5 truncate max-w-full font-semibold">
                                  {labels[vIdx] || ''}
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      )}

                      {isLine && (
                        <svg className="w-full h-full p-1 overflow-visible" viewBox="0 0 100 100" preserveAspectRatio="none">
                          {/* Grid lines */}
                          <line x1="0" y1="20" x2="100" y2="20" stroke="rgba(255,255,255,0.05)" strokeWidth="0.5" />
                          <line x1="0" y1="50" x2="100" y2="50" stroke="rgba(255,255,255,0.05)" strokeWidth="0.5" />
                          <line x1="0" y1="80" x2="100" y2="80" stroke="rgba(255,255,255,0.05)" strokeWidth="0.5" />
                          
                          {/* Line pathway */}
                          {(() => {
                            const points = values.map((val: number, vIdx: number) => {
                              const lx = (vIdx / (values.length - 1 || 1)) * 100;
                              const ly = 90 - (val / maxVal) * 75; // map to SVG coords
                              return { x: lx, y: ly };
                            });
                            const dAttr = points.map((p: { x: number; y: number }, idx: number) => 
                              `${idx === 0 ? 'M' : 'L'} ${p.x} ${p.y}`
                            ).join(' ');

                            return (
                              <>
                                <path
                                  d={dAttr}
                                  fill="none"
                                  stroke={accentColor}
                                  strokeWidth="2.5"
                                  strokeLinecap="round"
                                  strokeLinejoin="round"
                                  style={{ filter: `drop-shadow(0px 0px 4px ${accentColor})` }}
                                />
                                {points.map((p: { x: number; y: number }, vIdx: number) => (
                                  <circle
                                    key={vIdx}
                                    cx={p.x}
                                    cy={p.y}
                                    r="2.5"
                                    fill="#FFFFFF"
                                    stroke={accentColor}
                                    strokeWidth="1.5"
                                  />
                                ))}
                              </>
                            );
                          })()}
                        </svg>
                      )}

                      {isPie && (
                        <div className="w-full h-full flex items-center justify-center gap-3 p-1">
                          <div
                            className="w-12 h-12 rounded-full relative shadow-md flex-shrink-0"
                            style={{
                              background: (() => {
                                let accumPercent = 0;
                                const gradientParts = values.map((val: number, vIdx: number) => {
                                  const percent = (val / totalVal) * 100;
                                  const start = accumPercent;
                                  const end = accumPercent + percent;
                                  accumPercent = end;
                                  const col = vIdx === 0 ? accentColor : vIdx === 1 ? secondaryColor : primaryColor;
                                  return `${col} ${start.toFixed(1)}% ${end.toFixed(1)}%`;
                                });
                                return `conic-gradient(${gradientParts.join(', ')})`;
                              })()
                            }}
                          >
                            <div className="absolute inset-[25%] rounded-full bg-[#0E1527] flex items-center justify-center border border-white/5">
                              <span className="text-[6px] font-black text-text uppercase tracking-widest">{values[0]}</span>
                            </div>
                          </div>
                          {/* Chart Legend */}
                          <div className="flex flex-col gap-0.5 overflow-hidden">
                            {labels.slice(0, 3).map((l: string, lIdx: number) => {
                              const col = lIdx === 0 ? accentColor : lIdx === 1 ? secondaryColor : primaryColor;
                              return (
                                <div key={lIdx} className="flex items-center gap-1 truncate max-w-[80px]">
                                  <div className="w-1.5 h-1.5 rounded-full flex-shrink-0" style={{ backgroundColor: col }} />
                                  <span className="text-[6px] text-text font-bold truncate">{l}</span>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          );
        })}
      </div>
    </div>
  );
}
