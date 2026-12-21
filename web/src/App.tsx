import { useRef, useState } from 'react';
import gsap from 'gsap';
import { useGSAP } from '@gsap/react';
import { Presentation } from 'lucide-react';
import { Analytics } from '@vercel/analytics/react';
import { ConfigurationPanel, type GenerateConfig } from './components/ConfigurationPanel';
import { PreviewPane } from './components/PreviewPane';
import { LoadingOverlay } from './components/LoadingOverlay';
import { generateSlideContent, healPresentationScript as healPresentationScriptGemini } from './lib/gemini';
import { generateSlideContentGitHub, healPresentationScript as healPresentationScriptGitHub } from './lib/github-models';
import { buildPresentationBrowser } from './lib/engine-js';
import { MockPptxGen, executePresentationScript, validateLayout } from './lib/script-runner';
import { getIconPngSync, prewarmIconCache, makeShadow } from './lib/icons';
import type { CleanSlideTheme, SandboxSlide, SandboxUtils, SlideData } from './lib/types';

gsap.registerPlugin(useGSAP);

function App() {
  const containerRef = useRef<HTMLDivElement>(null);

  const [isGenerating, setIsGenerating] = useState(false);
  const [slideData, setSlideData] = useState<SlideData | null>(null);
  const [isDownloading, setIsDownloading] = useState(false);
  const [selectedEngine, setSelectedEngine] = useState<string>('pptxgenjs');
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [progress, setProgress] = useState({ percent: 0, status: '' });

  useGSAP(() => {
    const tl = gsap.timeline();
    tl.from('.hero-content', { y: 30, opacity: 0, duration: 0.8, ease: 'power3.out' })
      .from('.bento-item', { y: 40, opacity: 0, duration: 0.6, stagger: 0.1, ease: 'back.out(1.2)' }, '-=0.4');
  }, { scope: containerRef });

  const handleGenerate = async (config: GenerateConfig) => {
    setIsGenerating(true);
    setSlideData(null);
    setErrorMsg(null);
    setSelectedEngine(config.engine);
    setProgress({ percent: 5, status: 'Connecting to AI...' });

    try {
      setProgress({ percent: 15, status: config.extractedText ? 'Sending content + file context to AI...' : 'Generating slide content...' });

      let data: SlideData | null = null;
      if (config.provider === 'github') {
        data = await generateSlideContentGitHub(config.apiKey, config.topic, config.slides, config.githubModel, config.themePreset, config.extractedText);
      } else {
        data = await generateSlideContent(config.apiKey, config.topic, config.slides, config.themePreset, config.extractedText);
      }

      setProgress({ percent: 50, status: 'AI content received! Initiating Sandboxed Visual QA Loop...' });

      if (!data || !data.script) {
        throw new Error('AI returned invalid data (builder script is missing). Try generating again.');
      }

      // Recursive Sandbox Compile & Overlap Audit Self-Healing Loop (Max 3 retries)
      let iteration = 0;
      const maxRetries = 3;
      let mockPptx = new MockPptxGen();

      while (iteration < maxRetries) {
        mockPptx = new MockPptxGen();
        const theme = data.theme || {};
        const cleanTheme: CleanSlideTheme = {
          primaryColor: (theme.primaryColor || '1B2A4A').replace('#', ''),
          secondaryColor: (theme.secondaryColor || '64748B').replace('#', ''),
          accentColor: (theme.accentColor || 'F59E0B').replace('#', ''),
          fontTitle: theme.fontTitle || 'Montserrat',
          fontBody: theme.fontBody || 'Open Sans',
          darkBackground: theme.darkBackground ?? true,
        };

        // Pre-warm Lucide icon PNG cache so synchronous utils.iconPng() renders immediately in preview
        await prewarmIconCache('FFFFFF', cleanTheme.accentColor);

        const sandboxUtils: SandboxUtils = {
          fetchImageBase64: async () => '',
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

        try {
          await executePresentationScript(data.script, mockPptx, cleanTheme, sandboxUtils);

          const warnings = validateLayout(mockPptx);
          if (warnings.length > 0) {
            console.warn(`Visual QA Audit warnings caught on Iteration ${iteration + 1}:`, warnings);

            if (iteration + 1 < maxRetries) {
              setProgress({
                percent: 60 + iteration * 10,
                status: `QA Warning: Layout collision. Self-correcting coordinates (Pass ${iteration + 1})...`,
              });

              if (config.provider === 'github') {
                data = await healPresentationScriptGitHub(
                  config.apiKey,
                  config.githubModel,
                  data.script,
                  'Visual Layout Warnings: Coordinates or bounding elements are overlapping or out-of-bounds.',
                  warnings,
                  config.topic
                );
              } else {
                data = await healPresentationScriptGemini(
                  config.apiKey,
                  data.script,
                  'Visual Layout Warnings: Coordinates or bounding elements are overlapping or out-of-bounds.',
                  warnings,
                  config.topic
                );
              }
              iteration++;
              continue;
            }
          }

          break;
        } catch (compileErr: unknown) {
          const crashMsg = compileErr instanceof Error ? compileErr.message : String(compileErr);
          console.error(`Compilation Crash caught on Iteration ${iteration + 1}:`, crashMsg);

          if (iteration + 1 < maxRetries) {
            setProgress({
              percent: 60 + iteration * 10,
              status: `Script crashed: ${crashMsg.substring(0, 30)}... Self-healing compiler (Pass ${iteration + 1})...`,
            });

            if (config.provider === 'github') {
              data = await healPresentationScriptGitHub(
                config.apiKey,
                config.githubModel,
                data.script,
                `Runtime Sandbox Crash: ${crashMsg}`,
                [],
                config.topic
              );
            } else {
              data = await healPresentationScriptGemini(
                config.apiKey,
                data.script,
                `Runtime Sandbox Crash: ${crashMsg}`,
                [],
                config.topic
              );
            }
            iteration++;
          } else {
            throw new Error(`Sandbox compilation failed after 3 healing passes: ${crashMsg}`, { cause: compileErr });
          }
        }
      }

      data.recordedSlides = mockPptx.slides;

      if (!Array.isArray(data.slides)) {
        data.slides = mockPptx.slides.map((_, idx) => ({
          index: idx + 1,
          title: `Slide ${idx + 1}`,
          type: 'content',
        }));
      }

      setProgress({ percent: 95, status: 'Finalizing presentation preview...' });
      setSlideData(data);

      setProgress({ percent: 100, status: 'Done!' });

      setTimeout(() => {
        gsap.from('.slide-preview-container', { y: 50, opacity: 0, duration: 0.6, ease: 'power3.out' });
      }, 100);
    } catch (err: unknown) {
      console.error(err);
      setErrorMsg(err instanceof Error ? err.message : 'An error occurred during generation.');
    } finally {
      setTimeout(() => {
        setIsGenerating(false);
        setProgress({ percent: 0, status: '' });
      }, 600);
    }
  };

  const handleDownload = async () => {
    if (!slideData) return;
    setIsDownloading(true);
    setErrorMsg(null);

    try {
      if (selectedEngine === 'pptxgenjs') {
        await buildPresentationBrowser(slideData, slideData.title?.replace(/[^a-z0-9]/gi, '_').toLowerCase() || 'presentation');
      } else {
        const response = await fetch('/api/build-python', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(slideData),
        });
        if (!response.ok) {
          let errorText = 'Python build failed';
          try {
            const err = await response.json();
            errorText = err.error || errorText;
          } catch {
            errorText = 'Python compilation engine is only available in local development. Please select the browser "pptxgenjs" engine under Parameters to download your slides in production.';
          }
          throw new Error(errorText);
        }
        const blob = await response.blob();
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = (slideData.title?.replace(/[^a-z0-9]/gi, '_').toLowerCase() || 'presentation') + '.pptx';
        document.body.appendChild(a);
        a.click();
        window.URL.revokeObjectURL(url);
        document.body.removeChild(a);
      }
    } catch (err: unknown) {
      console.error(err);
      setErrorMsg(err instanceof Error ? err.message : 'An error occurred during download.');
    } finally {
      setIsDownloading(false);
    }
  };

  return (
    <>
      <Analytics />
      <div ref={containerRef} className="min-h-screen p-6 md:p-12 lg:p-24 flex flex-col bg-background text-text selection:bg-accent selection:text-white relative overflow-hidden">
        {/* Background ambient glow */}
        <div className="absolute top-[-10%] left-[-10%] w-[40%] h-[40%] bg-accent/10 rounded-full blur-[120px] pointer-events-none" />
        <div className="absolute bottom-[-10%] right-[-10%] w-[30%] h-[30%] bg-blue-500/10 rounded-full blur-[100px] pointer-events-none" />

        <header className="hero-content flex items-center justify-between w-full max-w-5xl mx-auto mb-16 relative z-10">
          <div className="flex items-center gap-4">
            <div className="bg-surface p-3 rounded-xl border border-white/5 shadow-xl text-accent relative group overflow-hidden">
              <div className="absolute inset-0 bg-accent/20 translate-y-full group-hover:translate-y-0 transition-transform duration-300" />
              <Presentation className="w-8 h-8 relative z-10" />
            </div>
            <div>
              <h1 className="text-2xl font-bold tracking-tight text-text">
                SlideCrafter <span className="text-accent">AI</span>{' '}
                <span className="text-[10px] px-2 py-0.5 rounded-full bg-accent/15 text-accent font-bold tracking-wider uppercase border border-accent/20 ml-1 relative -top-0.5">
                  v2.0
                </span>
              </h1>
              <p className="text-sm font-medium text-text-muted uppercase tracking-widest text-[10px] mt-1">
                Open-Source Presentation Engine
              </p>
            </div>
          </div>
        </header>

        <main className="flex-grow flex flex-col w-full items-center relative z-10">
          <div className="hero-content text-center max-w-3xl mb-8">
            <h2 className="text-4xl md:text-6xl font-black tracking-tight leading-tight mb-6 text-transparent bg-clip-text bg-gradient-to-br from-gray-900 to-gray-600">
              Generate presentations that <br />
              <span className="text-accent bg-none bg-transparent drop-shadow-[0_4px_15px_rgba(199,62,33,0.3)]">
                command the room.
              </span>
            </h2>
            <p className="text-lg text-text-muted font-medium max-w-2xl mx-auto leading-relaxed">
              Describe your topic or drop PDFs, spreadsheets, and charts — SlideCrafter AI compiles a fully editable widescreen PPTX deck directly in your browser.
            </p>
          </div>

          <ConfigurationPanel onGenerate={handleGenerate} isGenerating={isGenerating} />

          {/* Progress Loading Animation */}
          {isGenerating && (
            <div className="w-full max-w-5xl mx-auto mt-8 mb-4">
              <LoadingOverlay progress={progress.percent} />
            </div>
          )}

          {errorMsg && (
            <div className="w-full max-w-5xl mx-auto mt-4 p-4 bg-red-100 text-red-700 rounded-xl border border-red-300 font-medium">
              ⚠️ {errorMsg}
            </div>
          )}

          <PreviewPane slideData={slideData} onDownload={handleDownload} isDownloading={isDownloading} engine={selectedEngine} />
        </main>

        <footer className="hero-content w-full max-w-5xl mx-auto mt-24 mb-8 text-center text-sm font-medium text-text-muted">
          SlideCrafter AI · Open Source (MIT) · Built by{' '}
          <a
            href="https://github.com/syedmahi-dev/slidecrafter-ai"
            target="_blank"
            rel="noreferrer"
            className="font-bold text-accent hover:underline"
          >
            syedmahi-dev
          </a>
        </footer>
      </div>
    </>
  );
}

export default App;
