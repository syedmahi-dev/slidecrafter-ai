/**
 * file-processor.ts
 *
 * Client-side file processing pipeline for extracting text/data from
 * user-uploaded files (PDFs, DOCX, images, spreadsheets).
 *
 * Images are processed for INFO EXTRACTION ONLY (via Gemini Vision or GitHub Models Vision),
 * NOT for embedding into slides.
 */

import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

// ─── Types ───────────────────────────────────────────────────────

export interface ProcessedFile {
  id: string;
  name: string;
  type: 'pdf' | 'docx' | 'image' | 'spreadsheet';
  extractedText: string;
  previewSnippet: string;
  sizeBytes: number;
  status: 'processing' | 'done' | 'error';
  error?: string;
  meta?: {
    pageCount?: number;
    rowCount?: number;
    colCount?: number;
    dimensions?: { width: number; height: number };
  };
}

export type FileType = ProcessedFile['type'];
export type VisionProvider = 'gemini' | 'github';

// ─── Helpers ─────────────────────────────────────────────────────

let _idCounter = 0;
function genId(): string {
  return `file-${Date.now()}-${++_idCounter}`;
}

export function detectFileType(file: File): FileType | null {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  const mime = file.type.toLowerCase();

  if (ext === 'pdf' || mime === 'application/pdf') return 'pdf';
  if (['docx', 'doc'].includes(ext) || mime.includes('wordprocessingml') || mime.includes('msword')) return 'docx';
  if (['csv', 'xlsx', 'xls'].includes(ext) || mime.includes('spreadsheet') || mime === 'text/csv') return 'spreadsheet';
  if (['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'].includes(ext) || mime.startsWith('image/')) return 'image';
  return null;
}

function truncate(text: string, maxLen: number): string {
  if (text.length <= maxLen) return text;
  return text.substring(0, maxLen) + '…';
}

function getErrorMessage(err: unknown, fallback: string): string {
  return err instanceof Error ? err.message : fallback;
}

function fileToArrayBuffer(file: File): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(new Error(`Failed to read ${file.name}`));
    reader.readAsArrayBuffer(file);
  });
}

function fileToBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = reader.result as string;
      const base64 = result.split(',')[1] || result;
      resolve(base64);
    };
    reader.onerror = () => reject(new Error(`Failed to read ${file.name}`));
    reader.readAsDataURL(file);
  });
}

const VISION_EXTRACTION_PROMPT = `You are a data extraction assistant. Extract ALL useful information from this image:
- All visible text, numbers, percentages, and labels
- Chart/graph data points and values
- Table contents (format as markdown table)
- Key insights, trends, or conclusions visible
- Source citations if any are visible

Format your extraction as structured bullet points. Be thorough — every number and data point matters.
If this is a chart or graph, estimate the data values from the visual representation.
Do NOT describe the visual appearance — focus only on the INFORMATION CONTENT.`;

// ─── PDF Processor ───────────────────────────────────────────────

export async function processPDF(file: File): Promise<ProcessedFile> {
  const result: ProcessedFile = {
    id: genId(),
    name: file.name,
    type: 'pdf',
    extractedText: '',
    previewSnippet: '',
    sizeBytes: file.size,
    status: 'processing',
  };

  try {
    const pdfjsLib = await import('pdfjs-dist');

    // Use Vite-bundled PDF.js worker so extraction works reliably offline and in production
    pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

    const arrayBuffer = await fileToArrayBuffer(file);
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    const pageCount = pdf.numPages;
    const textParts: string[] = [];

    for (let i = 1; i <= pageCount; i++) {
      const page = await pdf.getPage(i);
      const content = await page.getTextContent();
      const pageText = content.items
        .map((item) => ('str' in item && typeof item.str === 'string' ? item.str : ''))
        .join(' ')
        .trim();
      if (pageText) {
        textParts.push(`--- Page ${i} of ${pageCount} ---\n${pageText}`);
      }
    }

    result.extractedText = textParts.join('\n\n');
    result.previewSnippet = truncate(result.extractedText.replace(/--- Page \d+ of \d+ ---\n/g, ''), 200);
    result.meta = { pageCount };
    result.status = 'done';
  } catch (err: unknown) {
    result.status = 'error';
    result.error = getErrorMessage(err, 'Failed to extract PDF text');
  }

  return result;
}

// ─── DOCX Processor ──────────────────────────────────────────────

export async function processDOCX(file: File): Promise<ProcessedFile> {
  const result: ProcessedFile = {
    id: genId(),
    name: file.name,
    type: 'docx',
    extractedText: '',
    previewSnippet: '',
    sizeBytes: file.size,
    status: 'processing',
  };

  try {
    const mammoth = await import('mammoth');
    const arrayBuffer = await fileToArrayBuffer(file);
    const { value } = await mammoth.extractRawText({ arrayBuffer });

    result.extractedText = value.trim();
    result.previewSnippet = truncate(result.extractedText, 200);
    result.status = 'done';
  } catch (err: unknown) {
    result.status = 'error';
    result.error = getErrorMessage(err, 'Failed to extract DOCX text');
  }

  return result;
}

// ─── Spreadsheet Processor ───────────────────────────────────────

export async function processSpreadsheet(file: File): Promise<ProcessedFile> {
  const result: ProcessedFile = {
    id: genId(),
    name: file.name,
    type: 'spreadsheet',
    extractedText: '',
    previewSnippet: '',
    sizeBytes: file.size,
    status: 'processing',
  };

  try {
    const XLSX = await import('xlsx');
    const arrayBuffer = await fileToArrayBuffer(file);
    const workbook = XLSX.read(arrayBuffer, { type: 'array' });

    const allSheets: string[] = [];

    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1 });

      if (!jsonData || jsonData.length === 0) continue;

      const headers = (jsonData[0] || []).map((h) => String(h ?? ''));
      const rows = jsonData.slice(1).filter((row) => row.some((cell) => cell != null && cell !== ''));

      if (headers.length === 0) continue;

      let table = `### Sheet: ${sheetName}\n\n`;
      table += '| ' + headers.join(' | ') + ' |\n';
      table += '| ' + headers.map(() => '---').join(' | ') + ' |\n';
      for (const row of rows.slice(0, 100)) {
        const cells = headers.map((_, idx) => String(row[idx] ?? ''));
        table += '| ' + cells.join(' | ') + ' |\n';
      }
      if (rows.length > 100) {
        table += `\n_(${rows.length - 100} more rows truncated)_\n`;
      }

      allSheets.push(table);
      result.meta = {
        rowCount: rows.length,
        colCount: headers.length,
      };
    }

    result.extractedText = allSheets.join('\n\n');
    result.previewSnippet = truncate(result.extractedText.replace(/[#|_-]/g, '').trim(), 200);
    result.status = 'done';
  } catch (err: unknown) {
    result.status = 'error';
    result.error = getErrorMessage(err, 'Failed to parse spreadsheet');
  }

  return result;
}

// ─── Image Processor (Gemini Vision / GitHub Models Vision) ──────

export async function processImage(
  file: File,
  apiKey: string,
  provider: VisionProvider = 'gemini'
): Promise<ProcessedFile> {
  const result: ProcessedFile = {
    id: genId(),
    name: file.name,
    type: 'image',
    extractedText: '',
    previewSnippet: '',
    sizeBytes: file.size,
    status: 'processing',
  };

  try {
    if (!apiKey.trim()) {
      throw new Error(
        provider === 'github'
          ? 'Enter your GitHub token below before uploading images for vision analysis.'
          : 'Enter your Google AI Studio API key below before uploading images for vision analysis.'
      );
    }

    const base64 = await fileToBase64(file);
    const mimeType = file.type || 'image/png';

    const img = new Image();
    const dimensionsPromise = new Promise<{ width: number; height: number }>((resolve) => {
      img.onload = () => resolve({ width: img.naturalWidth, height: img.naturalHeight });
      img.onerror = () => resolve({ width: 0, height: 0 });
      img.src = `data:${mimeType};base64,${base64}`;
    });
    const dimensions = await dimensionsPromise;
    result.meta = { dimensions };

    let extractedText: string | undefined;

    if (provider === 'github') {
      const res = await fetch('https://models.github.ai/inference/chat/completions', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${apiKey}`,
        },
        body: JSON.stringify({
          model: 'openai/gpt-4o-mini',
          messages: [
            {
              role: 'user',
              content: [
                { type: 'text', text: VISION_EXTRACTION_PROMPT },
                { type: 'image_url', image_url: { url: `data:${mimeType};base64,${base64}` } },
              ],
            },
          ],
          temperature: 0.1,
          max_tokens: 4096,
        }),
      });

      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(`GitHub Models Vision error: ${err.error?.message || err.message || res.statusText}`);
      }

      const data = await res.json();
      extractedText = data.choices?.[0]?.message?.content;
    } else {
      const GEMINI_URL = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.1-flash-lite:generateContent?key=${apiKey}`;

      const res = await fetch(GEMINI_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [
            {
              role: 'user',
              parts: [
                { inlineData: { mimeType, data: base64 } },
                { text: VISION_EXTRACTION_PROMPT },
              ],
            },
          ],
          generationConfig: {
            temperature: 0.1,
            maxOutputTokens: 4096,
          },
        }),
      });

      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(`Gemini Vision error: ${err.error?.message || res.statusText}`);
      }

      const data = await res.json();
      extractedText = data.candidates?.[0]?.content?.parts?.[0]?.text;
    }

    if (!extractedText) {
      throw new Error('Vision API returned empty analysis');
    }

    result.extractedText = extractedText.trim();
    result.previewSnippet = truncate(result.extractedText, 200);
    result.status = 'done';
  } catch (err: unknown) {
    result.status = 'error';
    result.error = getErrorMessage(err, 'Failed to analyze image');
  }

  return result;
}

// ─── File Router ─────────────────────────────────────────────────

export async function processFile(
  file: File,
  apiKey: string,
  provider: VisionProvider = 'gemini'
): Promise<ProcessedFile> {
  const fileType = detectFileType(file);

  if (!fileType) {
    return {
      id: genId(),
      name: file.name,
      type: 'pdf',
      extractedText: '',
      previewSnippet: '',
      sizeBytes: file.size,
      status: 'error',
      error: `Unsupported file type: ${file.name.split('.').pop() || 'unknown'}`,
    };
  }

  switch (fileType) {
    case 'pdf': return processPDF(file);
    case 'docx': return processDOCX(file);
    case 'spreadsheet': return processSpreadsheet(file);
    case 'image': return processImage(file, apiKey, provider);
  }
}

// ─── Context Aggregator ──────────────────────────────────────────

export function buildExtractedContext(files: ProcessedFile[]): string {
  const doneFiles = files.filter(f => f.status === 'done' && f.extractedText);
  if (doneFiles.length === 0) return '';

  const sections = doneFiles.map(f => {
    let typeLabel = '';
    switch (f.type) {
      case 'pdf':
        typeLabel = `PDF${f.meta?.pageCount ? `, ${f.meta.pageCount} pages` : ''}`;
        break;
      case 'docx':
        typeLabel = 'Word Document';
        break;
      case 'spreadsheet':
        typeLabel = `Spreadsheet${f.meta?.rowCount ? `, ${f.meta.rowCount} rows × ${f.meta.colCount} columns` : ''}`;
        break;
      case 'image':
        typeLabel = `Image Analysis${f.meta?.dimensions ? ` (${f.meta.dimensions.width}×${f.meta.dimensions.height}px)` : ''}`;
        break;
    }
    return `=== EXTRACTED FROM: ${f.name} (${typeLabel}) ===\n${f.extractedText}`;
  });

  return sections.join('\n\n');
}

// ─── Validation ──────────────────────────────────────────────────

export const MAX_FILE_SIZE = 10 * 1024 * 1024;  // 10MB per file
export const MAX_TOTAL_SIZE = 50 * 1024 * 1024;  // 50MB total
export const MAX_FILES = 10;
export const SUPPORTED_EXTENSIONS = ['pdf', 'docx', 'doc', 'csv', 'xlsx', 'xls', 'png', 'jpg', 'jpeg', 'webp', 'gif'];

export function validateFile(file: File, existingFiles: ProcessedFile[]): string | null {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';

  if (!SUPPORTED_EXTENSIONS.includes(ext)) {
    return `Unsupported file type: .${ext}. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`;
  }

  if (file.size > MAX_FILE_SIZE) {
    return `File too large: ${(file.size / 1024 / 1024).toFixed(1)}MB. Maximum: 10MB per file.`;
  }

  const totalSize = existingFiles.reduce((sum, f) => sum + f.sizeBytes, 0) + file.size;
  if (totalSize > MAX_TOTAL_SIZE) {
    return `Total upload size would exceed 50MB limit.`;
  }

  if (existingFiles.length >= MAX_FILES) {
    return `Maximum ${MAX_FILES} files allowed.`;
  }

  return null;
}
