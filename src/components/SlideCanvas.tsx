import { Plus, Trash2 } from 'lucide-react';
import type { SlideLayout, SlideNode } from '../core/types';

interface SlideCanvasProps {
  slides: SlideNode[];
  activeSlideIndex: number;
  onSelectSlide: (index: number) => void;
  onUpdateSlide: (index: number, patch: Partial<SlideNode>) => void;
  onAddSlide: (layout?: SlideLayout) => void;
  onDeleteSlide: (index: number) => void;
}

export function SlideCanvas({
  slides,
  activeSlideIndex,
  onSelectSlide,
  onUpdateSlide,
  onAddSlide,
  onDeleteSlide,
}: SlideCanvasProps) {
  const safeIndex = Math.min(Math.max(0, activeSlideIndex), Math.max(0, slides.length - 1));
  const activeSlide = slides[safeIndex];

  return (
    <div className="flex h-full flex-col overflow-hidden bg-slate-100/80 dark:bg-slate-900/70 lg:flex-row">
      {/* Slide Filmstrip (presentation-ai style) */}
      <div className="flex shrink-0 items-center gap-2 overflow-x-auto border-b border-slate-200 bg-white p-3 dark:border-slate-800 dark:bg-slate-950 lg:w-52 lg:flex-col lg:items-stretch lg:overflow-y-auto lg:border-r lg:border-b-0">
        <div className="hidden lg:flex items-center justify-between pb-1 text-xs font-medium text-slate-500 dark:text-slate-400">
          <span className="tabular-nums">Slides ({slides.length})</span>
          <button
            type="button"
            onClick={() => onAddSlide('title_bullets')}
            className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-xs font-medium text-blue-700 hover:bg-blue-50 dark:text-blue-400 dark:hover:bg-blue-950"
          >
            <Plus className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Add</span>
          </button>
        </div>

        {slides.map((slide, idx) => {
          const isActive = idx === safeIndex;
          return (
            <button
              key={slide.id}
              type="button"
              onClick={() => onSelectSlide(idx)}
              aria-current={isActive ? 'true' : undefined}
              className={`group flex w-40 shrink-0 flex-col rounded-lg border p-2.5 text-left transition-colors lg:w-full ${
                slide.isStreaming
                  ? 'border-blue-500 bg-blue-50/70 ring-1 ring-blue-500/40 dark:bg-blue-950/40'
                  : isActive
                    ? 'border-blue-600 bg-blue-50/40 dark:border-blue-500 dark:bg-slate-900'
                    : 'border-slate-200 bg-white hover:border-slate-300 dark:border-slate-800 dark:bg-slate-950 dark:hover:border-slate-700'
              }`}
            >
              <div className="flex items-center justify-between text-[11px] font-mono text-slate-400 tabular-nums">
                <span>{String(idx + 1).padStart(2, '0')}</span>
                <span className="truncate text-[10px] uppercase">{slide.layout.replace('_', ' ')}</span>
              </div>
              <div className="mt-1 line-clamp-2 text-xs font-semibold text-slate-900 dark:text-slate-100">
                {slide.title}
              </div>
            </button>
          );
        })}

        <button
          type="button"
          onClick={() => onAddSlide('title_bullets')}
          className="inline-flex h-10 shrink-0 items-center justify-center gap-1 rounded-lg border border-dashed border-slate-300 px-3 text-xs font-medium text-slate-600 hover:border-blue-400 hover:text-blue-700 lg:hidden dark:border-slate-700 dark:text-slate-400"
        >
          <Plus className="h-3.5 w-3.5" aria-hidden="true" />
          <span>New Slide</span>
        </button>
      </div>

      {/* Main 16:9 Presentation Stage + Speaker Notes */}
      <div className="flex flex-1 flex-col overflow-y-auto p-4 sm:p-6">
        {!activeSlide ? (
          <div className="flex flex-1 flex-col items-center justify-center rounded-xl border border-dashed border-slate-300 bg-white p-12 text-center dark:border-slate-700 dark:bg-slate-950">
            <h3 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              No slides in deck
            </h3>
            <p className="mt-1 max-w-md text-sm text-slate-500 dark:text-slate-400">
              Ask the PowerPoint Slide Designer to build a presentation or click Add to create your
              first 16:9 slide.
            </p>
          </div>
        ) : (
          <div className="mx-auto flex w-full max-w-[920px] flex-col gap-4">
            {/* Slide Layout Controls */}
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2 text-slate-500 dark:text-slate-400 tabular-nums">
                <span className="font-semibold text-slate-800 dark:text-slate-200">
                  Slide {safeIndex + 1} of {slides.length}
                </span>
                <span aria-hidden="true">·</span>
                <label htmlFor="slide-layout-select" className="sr-only">
                  Slide layout
                </label>
                <select
                  id="slide-layout-select"
                  value={activeSlide.layout}
                  onChange={(e) =>
                    onUpdateSlide(safeIndex, { layout: e.target.value as SlideLayout })
                  }
                  className="rounded border border-slate-200 bg-white px-2 py-1 text-xs font-medium text-slate-700 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                >
                  <option value="title">Title Cover</option>
                  <option value="title_bullets">Title & Bullets</option>
                  <option value="two_column">Two-Column Split</option>
                  <option value="metrics">KPI Metrics Grid</option>
                  <option value="table_focus">Data Table Focus</option>
                  <option value="closing">Closing Summary</option>
                </select>
              </div>

              {slides.length > 1 && (
                <button
                  type="button"
                  onClick={() => onDeleteSlide(safeIndex)}
                  aria-label={`Delete slide ${safeIndex + 1}`}
                  className="inline-flex items-center gap-1 rounded px-2 py-1 text-xs font-medium text-slate-500 hover:bg-red-50 hover:text-red-600 dark:text-slate-400 dark:hover:bg-red-950/50 dark:hover:text-red-400"
                >
                  <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Delete Slide</span>
                </button>
              )}
            </div>

            {/* 16:9 Slide Viewport */}
            <div
              data-testid="active-slide-stage"
              className={`relative aspect-video w-full overflow-hidden rounded-lg border bg-white p-6 shadow-xs sm:p-10 dark:bg-slate-950 ${
                activeSlide.isStreaming
                  ? 'border-blue-500 ring-2 ring-blue-500/30'
                  : 'border-slate-200 dark:border-slate-800'
              }`}
            >
              {/* Top Accent Bar */}
              <div
                className="absolute inset-x-0 top-0 h-1.5"
                style={{ backgroundColor: activeSlide.accentHex || '#1D4ED8' }}
              />

              {activeSlide.layout === 'title' || activeSlide.layout === 'closing' ? (
                <div className="flex h-full flex-col justify-center">
                  <textarea
                    aria-label="Slide title"
                    rows={Math.max(1, Math.ceil((activeSlide.title?.length ?? 20) / 34))}
                    value={activeSlide.title}
                    onChange={(e) => onUpdateSlide(safeIndex, { title: e.target.value })}
                    className="w-full resize-none overflow-hidden border-0 bg-transparent font-display text-2xl leading-tight font-bold tracking-tight text-slate-900 focus:outline-none sm:text-4xl dark:text-slate-50"
                  />
                  <textarea
                    aria-label="Slide subtitle"
                    rows={2}
                    value={activeSlide.subtitle ?? ''}
                    placeholder="Add subtitle or executive takeaway..."
                    onChange={(e) => onUpdateSlide(safeIndex, { subtitle: e.target.value })}
                    className="mt-3 w-full resize-none overflow-hidden border-0 bg-transparent text-base text-slate-600 focus:outline-none sm:text-lg dark:text-slate-400"
                  />
                </div>
              ) : (
                <div className="flex h-full flex-col">
                  <textarea
                    aria-label="Slide title"
                    rows={Math.max(1, Math.ceil((activeSlide.title?.length ?? 20) / 52))}
                    value={activeSlide.title}
                    onChange={(e) => onUpdateSlide(safeIndex, { title: e.target.value })}
                    className="w-full resize-none overflow-hidden border-0 bg-transparent font-display text-xl leading-snug font-bold tracking-tight text-slate-900 focus:outline-none sm:text-2xl dark:text-slate-50"
                  />
                  {activeSlide.subtitle && (
                    <textarea
                      aria-label="Slide subtitle"
                      rows={Math.max(1, Math.ceil((activeSlide.subtitle?.length ?? 40) / 78))}
                      value={activeSlide.subtitle}
                      onChange={(e) => onUpdateSlide(safeIndex, { subtitle: e.target.value })}
                      className="mt-1 w-full resize-none overflow-hidden border-0 bg-transparent text-sm text-slate-500 focus:outline-none dark:text-slate-400"
                    />
                  )}

                  <div className="mt-5 flex-1 overflow-y-auto">
                    {activeSlide.layout === 'metrics' && activeSlide.metrics?.length ? (
                      <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
                        {activeSlide.metrics.map((metric, mIdx) => (
                          <div
                            key={mIdx}
                            className="rounded-lg border border-slate-200 bg-slate-50 p-4 dark:border-slate-800 dark:bg-slate-900"
                          >
                            <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
                              {metric.label}
                            </div>
                            <div className="mt-2 font-display text-2xl font-bold text-blue-700 tabular-nums sm:text-3xl dark:text-blue-400">
                              {metric.value}
                            </div>
                            {metric.delta && (
                              <div className="mt-1.5 text-xs text-slate-600 dark:text-slate-300">
                                {metric.delta}
                              </div>
                            )}
                          </div>
                        ))}
                      </div>
                    ) : activeSlide.layout === 'two_column' ? (
                      <div className="grid grid-cols-1 gap-6 sm:grid-cols-2">
                        <div className="rounded-lg border border-slate-200 bg-slate-50/60 p-4 dark:border-slate-800 dark:bg-slate-900/50">
                          <h4 className="font-display text-sm font-semibold text-blue-700 dark:text-blue-400">
                            {activeSlide.leftTitle || 'Left Column'}
                          </h4>
                          <ul className="mt-2.5 list-disc space-y-1.5 pl-4 text-sm text-slate-700 dark:text-slate-300">
                            {(activeSlide.leftBullets ?? []).map((b, i) => (
                              <li key={i}>{b}</li>
                            ))}
                          </ul>
                        </div>
                        <div className="rounded-lg border border-slate-200 bg-slate-50/60 p-4 dark:border-slate-800 dark:bg-slate-900/50">
                          <h4 className="font-display text-sm font-semibold text-blue-700 dark:text-blue-400">
                            {activeSlide.rightTitle || 'Right Column'}
                          </h4>
                          <ul className="mt-2.5 list-disc space-y-1.5 pl-4 text-sm text-slate-700 dark:text-slate-300">
                            {(activeSlide.rightBullets ?? []).map((b, i) => (
                              <li key={i}>{b}</li>
                            ))}
                          </ul>
                        </div>
                      </div>
                    ) : activeSlide.layout === 'table_focus' && activeSlide.table ? (
                      <div className="overflow-x-auto rounded-lg border border-slate-200 dark:border-slate-800">
                        <table className="w-full border-collapse text-left text-xs sm:text-sm tabular-nums">
                          <thead>
                            <tr className="border-b border-slate-200 bg-slate-50 dark:border-slate-800 dark:bg-slate-900">
                              {activeSlide.table.headers.map((h, i) => (
                                <th
                                  key={i}
                                  className="px-3 py-2 font-semibold text-slate-900 dark:text-slate-100"
                                >
                                  {h}
                                </th>
                              ))}
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
                            {activeSlide.table.rows.map((row, rIdx) => (
                              <tr key={rIdx}>
                                {row.map((cell, cIdx) => (
                                  <td
                                    key={cIdx}
                                    className="px-3 py-2 text-slate-700 dark:text-slate-300"
                                  >
                                    {cell}
                                  </td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    ) : (
                      <ul className="list-disc space-y-2.5 pl-5 text-sm leading-relaxed text-slate-700 sm:text-base dark:text-slate-300">
                        {(activeSlide.bullets ?? []).map((bullet, bIdx) => (
                          <li key={bIdx}>
                            <textarea
                              aria-label={`Slide bullet ${bIdx + 1}`}
                              rows={Math.max(1, Math.ceil(bullet.length / 72))}
                              value={bullet}
                              onChange={(e) => {
                                const next = [...(activeSlide.bullets ?? [])];
                                next[bIdx] = e.target.value;
                                onUpdateSlide(safeIndex, { bullets: next });
                              }}
                              className="w-full resize-none overflow-hidden border-0 bg-transparent align-top focus:outline-none"
                            />
                          </li>
                        ))}
                      </ul>
                    )}
                  </div>
                </div>
              )}

              <div className="absolute right-4 bottom-3 font-mono text-[11px] text-slate-400 tabular-nums">
                {String(safeIndex + 1).padStart(2, '0')}
              </div>
            </div>

            {/* Speaker Notes */}
            <div className="rounded-lg border border-slate-200 bg-white p-3.5 dark:border-slate-800 dark:bg-slate-950">
              <label
                htmlFor="speaker-notes-input"
                className="block text-xs font-semibold text-slate-700 dark:text-slate-300"
              >
                Speaker Notes
              </label>
              <textarea
                id="speaker-notes-input"
                rows={2}
                value={activeSlide.speakerNotes ?? ''}
                placeholder="Add presenter talking points..."
                onChange={(e) => onUpdateSlide(safeIndex, { speakerNotes: e.target.value })}
                className="mt-1.5 w-full resize-none border-0 bg-transparent text-xs leading-relaxed text-slate-600 focus:outline-none dark:text-slate-400"
              />
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
