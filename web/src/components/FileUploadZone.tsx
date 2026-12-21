import { useState, useRef, useCallback } from 'react';
import { Upload, FileText, Image, Table, X, CheckCircle, AlertCircle, Loader2 } from 'lucide-react';
import {
  type ProcessedFile,
  type VisionProvider,
  detectFileType,
  processFile,
  validateFile,
  buildExtractedContext,
  SUPPORTED_EXTENSIONS,
} from '../lib/file-processor';

interface FileUploadZoneProps {
  apiKey: string;
  provider: VisionProvider;
  onContextChange: (extractedText: string, files: ProcessedFile[]) => void;
}

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function FileTypeIcon({ type }: { type: ProcessedFile['type'] }) {
  switch (type) {
    case 'pdf': return <FileText className="w-4 h-4 text-red-400" />;
    case 'docx': return <FileText className="w-4 h-4 text-blue-400" />;
    case 'image': return <Image className="w-4 h-4 text-purple-400" />;
    case 'spreadsheet': return <Table className="w-4 h-4 text-emerald-400" />;
  }
}

function StatusIcon({ status }: { status: ProcessedFile['status'] }) {
  switch (status) {
    case 'processing': return <Loader2 className="w-4 h-4 text-accent animate-spin" />;
    case 'done': return <CheckCircle className="w-4 h-4 text-emerald-400" />;
    case 'error': return <AlertCircle className="w-4 h-4 text-red-400" />;
  }
}

export function FileUploadZone({ apiKey, provider, onContextChange }: FileUploadZoneProps) {
  const [files, setFiles] = useState<ProcessedFile[]>([]);
  const [isDragOver, setIsDragOver] = useState(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const inputRef = useRef<HTMLInputElement>(null);

  const updateContext = useCallback((updatedFiles: ProcessedFile[]) => {
    const context = buildExtractedContext(updatedFiles);
    onContextChange(context, updatedFiles);
  }, [onContextChange]);

  const handleFiles = useCallback(async (fileList: FileList | File[]) => {
    setUploadError(null);
    const newFiles = Array.from(fileList);
    let cumulativeFiles = [...files];

    for (const file of newFiles) {
      const error = validateFile(file, cumulativeFiles);
      if (error) {
        setUploadError(error);
        continue;
      }

      const detectedType = detectFileType(file) ?? 'pdf';
      const placeholder: ProcessedFile = {
        id: `pending-${Date.now()}-${Math.random()}`,
        name: file.name,
        type: detectedType,
        extractedText: '',
        previewSnippet: '',
        sizeBytes: file.size,
        status: 'processing',
      };

      cumulativeFiles = [...cumulativeFiles, placeholder];
      setFiles(prev => [...prev, placeholder]);

      try {
        const processed = await processFile(file, apiKey, provider);
        setFiles(prev => {
          const next = prev.map(f => f.id === placeholder.id ? processed : f);
          updateContext(next);
          return next;
        });
      } catch (err: unknown) {
        const message = err instanceof Error ? err.message : 'Processing failed';
        setFiles(prev =>
          prev.map(f =>
            f.id === placeholder.id
              ? { ...f, status: 'error' as const, error: message }
              : f
          )
        );
      }
    }
  }, [files, apiKey, provider, updateContext]);

  const removeFile = useCallback((id: string) => {
    setFiles(prev => {
      const next = prev.filter(f => f.id !== id);
      updateContext(next);
      return next;
    });
  }, [updateContext]);

  const handleDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(true);
  }, []);

  const handleDragLeave = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(false);
  }, []);

  const handleDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(false);
    if (e.dataTransfer.files.length > 0) {
      handleFiles(e.dataTransfer.files);
    }
  }, [handleFiles]);

  const handleClick = () => inputRef.current?.click();

  const doneFiles = files.filter(f => f.status === 'done' && f.extractedText);
  const totalTokens = doneFiles.reduce((sum, f) => sum + Math.ceil(f.extractedText.length / 4), 0);

  return (
    <div className="flex flex-col gap-3 mt-2">
      {/* Drop Zone */}
      <div
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        onDrop={handleDrop}
        onClick={handleClick}
        className={`
          relative flex flex-col items-center justify-center gap-2 py-5 px-4
          border-2 border-dashed rounded-xl cursor-pointer
          transition-all duration-200 group
          ${isDragOver
            ? 'border-accent bg-accent/5 scale-[1.01]'
            : 'border-border/60 hover:border-accent/50 hover:bg-accent/[0.02]'
          }
        `}
      >
        <input
          ref={inputRef}
          type="file"
          multiple
          accept={SUPPORTED_EXTENSIONS.map(e => `.${e}`).join(',')}
          onChange={(e) => e.target.files && handleFiles(e.target.files)}
          className="hidden"
        />

        <Upload className={`w-5 h-5 transition-colors ${isDragOver ? 'text-accent' : 'text-text-muted/40 group-hover:text-accent/60'}`} />

        <div className="text-xs font-medium text-text-muted/60 text-center">
          <span className={`transition-colors ${isDragOver ? 'text-accent' : ''}`}>
            {isDragOver ? 'Drop files here' : 'Drop reference files or click to browse'}
          </span>
        </div>

        {/* Format pills */}
        <div className="flex flex-wrap justify-center gap-1.5 mt-1">
          {['PDF', 'DOCX', 'CSV', 'XLSX', 'PNG', 'JPG'].map(ext => (
            <span
              key={ext}
              className="text-[9px] px-1.5 py-0.5 rounded bg-border/40 text-text-muted/50 font-bold tracking-wider uppercase"
            >
              {ext}
            </span>
          ))}
        </div>

        <p className="text-[10px] text-text-muted/40 mt-0.5">
          Images analyzed for data extraction · Max 10MB/file · 10 files max
        </p>
      </div>

      {/* Upload Error */}
      {uploadError && (
        <div className="flex items-center gap-2 px-3 py-2 rounded-lg bg-red-50 border border-red-200 text-red-600 text-xs font-medium">
          <AlertCircle className="w-3.5 h-3.5 flex-shrink-0" />
          {uploadError}
          <button onClick={() => setUploadError(null)} className="ml-auto text-red-400 hover:text-red-600">
            <X className="w-3 h-3" />
          </button>
        </div>
      )}

      {/* File List */}
      {files.length > 0 && (
        <div className="flex flex-col gap-2">
          {files.map(file => (
            <div
              key={file.id}
              className={`
                flex items-start gap-3 px-3 py-2.5 rounded-lg border transition-all
                ${file.status === 'error'
                  ? 'border-red-200 bg-red-50/50'
                  : file.status === 'done'
                    ? 'border-emerald-200/50 bg-emerald-50/30'
                    : 'border-border/50 bg-background/50'
                }
              `}
            >
              <div className="flex-shrink-0 mt-0.5">
                <FileTypeIcon type={file.type} />
              </div>

              <div className="flex-grow min-w-0">
                <div className="flex items-center gap-2">
                  <span className="text-xs font-semibold text-text truncate">{file.name}</span>
                  <span className="text-[10px] text-text-muted/50 flex-shrink-0">{formatFileSize(file.sizeBytes)}</span>
                </div>

                {file.status === 'done' && file.previewSnippet && (
                  <p className="text-[10px] text-text-muted/60 mt-1 line-clamp-2 leading-relaxed">
                    {file.previewSnippet}
                  </p>
                )}

                {file.status === 'error' && (
                  <p className="text-[10px] text-red-500 mt-1 font-medium">{file.error}</p>
                )}

                {file.status === 'processing' && (
                  <p className="text-[10px] text-accent/70 mt-1 font-medium animate-pulse">
                    {file.type === 'image' ? `Analyzing with ${provider === 'github' ? 'GitHub Models' : 'Gemini'} Vision...` : 'Extracting text...'}
                  </p>
                )}
              </div>

              <div className="flex items-center gap-2 flex-shrink-0">
                <StatusIcon status={file.status} />
                <button
                  onClick={(e) => { e.stopPropagation(); removeFile(file.id); }}
                  className="text-text-muted/30 hover:text-red-400 transition-colors p-0.5"
                  title="Remove file"
                >
                  <X className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          ))}

          {/* Context summary */}
          {doneFiles.length > 0 && (
            <div className="text-[10px] text-text-muted/50 font-medium font-mono text-right">
              ~{totalTokens.toLocaleString()} tokens extracted from {doneFiles.length} file{doneFiles.length !== 1 ? 's' : ''}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
