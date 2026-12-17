import {
  Download,
  FileText,
  Layers,
  Moon,
  Presentation,
  Settings2,
  Sun,
  Upload,
} from 'lucide-react';
import type { DocumentMode } from '../core/types';

interface TopHeaderProps {
  mode: DocumentMode;
  onModeChange: (mode: DocumentMode) => void;
  onImportClick: () => void;
  onExportClick: () => void;
  onOpenIntegrations: () => void;
  onOpenArchitecture: () => void;
  theme: 'light' | 'dark';
  onToggleTheme: () => void;
  isExporting: boolean;
}

export function TopHeader({
  mode,
  onModeChange,
  onImportClick,
  onExportClick,
  onOpenIntegrations,
  onOpenArchitecture,
  theme,
  onToggleTheme,
  isExporting,
}: TopHeaderProps) {
  return (
    <header className="flex h-14 shrink-0 items-center justify-between gap-2 border-b border-slate-200 bg-white px-3 dark:border-slate-800 dark:bg-slate-950 sm:gap-4 sm:px-6">
      {/* Zone 1: Brand Wordmark */}
      <div className="flex min-w-0 items-center gap-2 shrink-0">
        <span className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md bg-blue-700 text-xs font-bold text-white">
          AD
        </span>
        <span className="font-display text-sm font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 sm:text-base dark:text-slate-100">
          AI-docmention-Studio
        </span>
      </div>

      {/* Zone 2: Mode Switch & Document Actions */}
      <nav
        aria-label="Workspace controls"
        className="hidden md:flex items-center gap-6 text-sm font-medium text-slate-600 dark:text-slate-400"
      >
        <div
          role="group"
          aria-label="Document format mode"
          className="flex items-center gap-1 rounded-lg bg-slate-100 p-1 dark:bg-slate-900"
        >
          <button
            type="button"
            onClick={() => onModeChange('docx')}
            className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
              mode === 'docx'
                ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-slate-100'
                : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
            }`}
          >
            <FileText className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Word .docx</span>
          </button>
          <button
            type="button"
            onClick={() => onModeChange('pptx')}
            className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
              mode === 'pptx'
                ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-slate-100'
                : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
            }`}
          >
            <Presentation className="h-3.5 w-3.5" aria-hidden="true" />
            <span>PowerPoint .pptx</span>
          </button>
        </div>

        <button
          type="button"
          onClick={onImportClick}
          className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline underline-offset-4 whitespace-nowrap shrink-0 dark:text-slate-300 dark:hover:text-white"
        >
          <Upload className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Open File</span>
        </button>

        <button
          type="button"
          onClick={onExportClick}
          disabled={isExporting}
          className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline underline-offset-4 disabled:opacity-50 whitespace-nowrap shrink-0 dark:text-slate-300 dark:hover:text-white"
        >
          <Download className="h-3.5 w-3.5" aria-hidden="true" />
          <span>{isExporting ? 'Exporting...' : `Export .${mode}`}</span>
        </button>

        <button
          type="button"
          onClick={onOpenArchitecture}
          className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 hover:underline underline-offset-4 whitespace-nowrap shrink-0 dark:text-slate-300 dark:hover:text-white"
        >
          <Layers className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Architecture</span>
        </button>
      </nav>

      {/* Zone 3: Primary Actions */}
      <div className="flex items-center gap-1.5 shrink-0 sm:gap-2">
        <button
          type="button"
          onClick={onToggleTheme}
          aria-label={theme === 'dark' ? 'Switch to light theme' : 'Switch to dark theme'}
          className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-700 hover:bg-slate-50 transition-colors dark:border-slate-800 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800"
        >
          {theme === 'dark' ? (
            <Sun className="h-4 w-4" aria-hidden="true" />
          ) : (
            <Moon className="h-4 w-4" aria-hidden="true" />
          )}
        </button>

        <button
          type="button"
          onClick={onOpenIntegrations}
          className="inline-flex h-9 items-center gap-1.5 rounded-lg bg-slate-900 px-2.5 text-xs font-medium text-white hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 sm:px-3.5 dark:bg-blue-600 dark:hover:bg-blue-500"
        >
          <Settings2 className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Integrations</span>
        </button>
      </div>
    </header>
  );
}
