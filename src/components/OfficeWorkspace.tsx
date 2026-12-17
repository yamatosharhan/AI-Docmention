import { useState } from 'react';
import { Code2, Download, FileText, Presentation, X } from 'lucide-react';
import type {
  DocBlock,
  DocBlockType,
  DocumentMode,
  EditorEngineMode,
  OfficeDocumentState,
  OnlyOfficeBuilderCommand,
  SlideLayout,
  SlideNode,
} from '../core/types';
import { OnlyOfficeFrame } from './OnlyOfficeFrame';
import { SlideCanvas } from './SlideCanvas';
import { WordCanvas } from './WordCanvas';

interface OfficeWorkspaceProps {
  documentState: OfficeDocumentState;
  engineMode: EditorEngineMode;
  onEngineModeChange: (engine: EditorEngineMode) => void;
  onTitleChange: (title: string) => void;
  onModeChange: (mode: DocumentMode) => void;
  onSelectBlock: (block: DocBlock) => void;
  onUpdateBlock: (blockId: string, patch: Partial<DocBlock>) => void;
  onAddBlock: (type: DocBlockType) => void;
  onDeleteBlock: (blockId: string) => void;
  onSelectSlide: (index: number) => void;
  onUpdateSlide: (index: number, patch: Partial<SlideNode>) => void;
  onAddSlide: (layout?: SlideLayout) => void;
  onDeleteSlide: (index: number) => void;
  onExport: () => void;
  isExporting: boolean;
  builderQueue: OnlyOfficeBuilderCommand[];
}

export function OfficeWorkspace({
  documentState,
  engineMode,
  onEngineModeChange,
  onTitleChange,
  onModeChange,
  onSelectBlock,
  onUpdateBlock,
  onAddBlock,
  onDeleteBlock,
  onSelectSlide,
  onUpdateSlide,
  onAddSlide,
  onDeleteSlide,
  onExport,
  isExporting,
  builderQueue,
}: OfficeWorkspaceProps) {
  const [showBuilderDrawer, setShowBuilderDrawer] = useState(false);

  return (
    <section
      aria-label="Live Interactive Office Workspace"
      className="relative flex h-full flex-col overflow-hidden bg-slate-50 dark:bg-slate-900"
    >
      {/* Workspace Ribbon */}
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-white px-4 py-2.5 dark:border-slate-800 dark:bg-slate-950">
        <div className="flex min-w-0 flex-1 items-center gap-2.5">
          <div className="flex md:hidden items-center gap-1 rounded-md bg-slate-100 p-0.5 dark:bg-slate-900">
            <button
              type="button"
              onClick={() => onModeChange('docx')}
              aria-label="Word mode"
              className={`rounded px-2 py-1 text-xs font-medium ${
                documentState.mode === 'docx'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                  : 'text-slate-500'
              }`}
            >
              <FileText className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
            <button
              type="button"
              onClick={() => onModeChange('pptx')}
              aria-label="PowerPoint mode"
              className={`rounded px-2 py-1 text-xs font-medium ${
                documentState.mode === 'pptx'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-white'
                  : 'text-slate-500'
              }`}
            >
              <Presentation className="h-3.5 w-3.5" aria-hidden="true" />
            </button>
          </div>

          <label htmlFor="workspace-doc-title" className="sr-only">
            Document Title
          </label>
          <input
            id="workspace-doc-title"
            type="text"
            value={documentState.title}
            onChange={(e) => onTitleChange(e.target.value)}
            className="min-w-0 flex-1 truncate rounded border border-transparent bg-transparent px-1.5 py-1 font-display text-sm font-semibold text-slate-900 hover:border-slate-200 focus:border-blue-500 focus:outline-none dark:text-slate-100 dark:hover:border-slate-700"
          />
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <div
            role="group"
            aria-label="Office rendering engine"
            className="flex items-center gap-1 rounded-lg bg-slate-100 p-0.5 dark:bg-slate-900"
          >
            <button
              type="button"
              onClick={() => onEngineModeChange('canvas')}
              className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                engineMode === 'canvas'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-slate-100'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
              }`}
            >
              Live Canvas
            </button>
            <button
              type="button"
              onClick={() => onEngineModeChange('onlyoffice')}
              className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                engineMode === 'onlyoffice'
                  ? 'bg-white text-slate-900 shadow-xs dark:bg-slate-800 dark:text-slate-100'
                  : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
              }`}
            >
              ONLYOFFICE
            </button>
          </div>

          <button
            type="button"
            onClick={() => setShowBuilderDrawer((v) => !v)}
            aria-expanded={showBuilderDrawer}
            className="inline-flex h-8 items-center gap-1.5 rounded-md border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 tabular-nums whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
          >
            <Code2 className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Builder API ({builderQueue.length})</span>
          </button>

          <button
            type="button"
            onClick={onExport}
            disabled={isExporting}
            className="inline-flex md:hidden h-8 items-center gap-1 rounded-md bg-blue-700 px-2.5 text-xs font-medium text-white"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>.{documentState.mode}</span>
          </button>
        </div>
      </div>

      {/* Editor Surface */}
      <div className="relative flex-1 overflow-hidden">
        {engineMode === 'onlyoffice' ? (
          <OnlyOfficeFrame
            mode={documentState.mode}
            docId={documentState.id}
            title={documentState.title}
            builderQueue={builderQueue}
            onSwitchToCanvas={() => onEngineModeChange('canvas')}
          />
        ) : documentState.mode === 'docx' ? (
          <WordCanvas
            title={documentState.title}
            blocks={documentState.wordBlocks}
            selectedBlockId={documentState.selectedBlockId}
            onSelectBlock={onSelectBlock}
            onUpdateBlock={onUpdateBlock}
            onAddBlock={onAddBlock}
            onDeleteBlock={onDeleteBlock}
          />
        ) : (
          <SlideCanvas
            slides={documentState.slides}
            activeSlideIndex={documentState.activeSlideIndex}
            onSelectSlide={onSelectSlide}
            onUpdateSlide={onUpdateSlide}
            onAddSlide={onAddSlide}
            onDeleteSlide={onDeleteSlide}
          />
        )}

        {/* ONLYOFFICE Document Builder API Inspector Drawer */}
        {showBuilderDrawer && (
          <div
            aria-label="ONLYOFFICE Document Builder Command Queue"
            className="absolute inset-y-0 right-0 z-20 flex w-full max-w-md flex-col border-l border-slate-200 bg-white shadow-lg dark:border-slate-800 dark:bg-slate-950"
          >
            <div className="flex items-center justify-between border-b border-slate-200 px-4 py-3 dark:border-slate-800">
              <div>
                <h3 className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
                  ONLYOFFICE Document Builder Stream
                </h3>
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  Live JS API commands translated from incremental AI ops
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowBuilderDrawer(false)}
                aria-label="Close Builder API inspector"
                className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
              >
                <X className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto p-4 space-y-3">
              {builderQueue.length === 0 ? (
                <p className="text-xs text-slate-500 dark:text-slate-400">
                  No commands dispatched yet. Stream an AI edit to inspect live ONLYOFFICE Document
                  Builder scripts.
                </p>
              ) : (
                builderQueue.map((cmd) => (
                  <div
                    key={cmd.id}
                    className="rounded-lg border border-slate-200 bg-slate-50 p-3 dark:border-slate-800 dark:bg-slate-900"
                  >
                    <div className="flex items-center justify-between gap-2 text-xs">
                      <span className="font-mono font-semibold text-blue-700 dark:text-blue-400">
                        {cmd.method}
                      </span>
                      <span className="font-mono text-[11px] text-slate-400 tabular-nums">
                        {new Date(cmd.timestamp).toLocaleTimeString()}
                      </span>
                    </div>
                    <div className="mt-1 text-xs text-slate-700 dark:text-slate-300">
                      {cmd.summary}
                    </div>
                    <pre className="mt-2 overflow-x-auto rounded bg-slate-950 p-2.5 font-mono text-[11px] leading-relaxed text-slate-200">
                      {cmd.script}
                    </pre>
                  </div>
                ))
              )}
            </div>
          </div>
        )}
      </div>
    </section>
  );
}
