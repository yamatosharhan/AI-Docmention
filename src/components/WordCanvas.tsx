import { Plus, Target, Trash2 } from 'lucide-react';
import type { DocBlock, DocBlockType } from '../core/types';

interface WordCanvasProps {
  title: string;
  blocks: DocBlock[];
  selectedBlockId: string | null;
  onSelectBlock: (block: DocBlock) => void;
  onUpdateBlock: (blockId: string, patch: Partial<DocBlock>) => void;
  onAddBlock: (type: DocBlockType) => void;
  onDeleteBlock: (blockId: string) => void;
}

export function WordCanvas({
  title,
  blocks,
  selectedBlockId,
  onSelectBlock,
  onUpdateBlock,
  onAddBlock,
  onDeleteBlock,
}: WordCanvasProps) {
  return (
    <div className="flex h-full flex-col overflow-y-auto bg-slate-100/80 px-4 py-6 dark:bg-slate-900/70 sm:px-8">
      {/* Compact Formatting Strip */}
      <div className="mx-auto mb-4 flex w-full max-w-[816px] flex-wrap items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs dark:border-slate-800 dark:bg-slate-950">
        <span className="font-medium text-slate-600 dark:text-slate-400">
          Word Document Layout · A4 / US Letter
        </span>
        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={() => onAddBlock('heading2')}
            className="inline-flex h-7 items-center gap-1 rounded border border-slate-200 px-2 font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
          >
            <Plus className="h-3 w-3" aria-hidden="true" />
            <span>Heading</span>
          </button>
          <button
            type="button"
            onClick={() => onAddBlock('paragraph')}
            className="inline-flex h-7 items-center gap-1 rounded border border-slate-200 px-2 font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
          >
            <Plus className="h-3 w-3" aria-hidden="true" />
            <span>Paragraph</span>
          </button>
          <button
            type="button"
            onClick={() => onAddBlock('bullet_list')}
            className="inline-flex h-7 items-center gap-1 rounded border border-slate-200 px-2 font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
          >
            <Plus className="h-3 w-3" aria-hidden="true" />
            <span>List</span>
          </button>
          <button
            type="button"
            onClick={() => onAddBlock('table')}
            className="inline-flex h-7 items-center gap-1 rounded border border-slate-200 px-2 font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
          >
            <Plus className="h-3 w-3" aria-hidden="true" />
            <span>Table</span>
          </button>
        </div>
      </div>

      {/* Document Page Sheet */}
      <article
        aria-label={`Word document ${title}`}
        data-testid="word-document-sheet"
        className="mx-auto w-full max-w-[816px] flex-1 rounded-sm border border-slate-200 bg-white px-8 py-10 shadow-xs dark:border-slate-800 dark:bg-slate-950 sm:px-14 sm:py-12"
      >
        {blocks.length === 0 ? (
          <div className="flex flex-col items-center justify-center py-20 text-center">
            <h3 className="font-display text-lg font-semibold text-slate-900 dark:text-slate-100">
              Empty Word Document
            </h3>
            <p className="mt-1.5 max-w-md text-sm text-slate-500 dark:text-slate-400">
              Send a prompt in the chat sidebar or add a block above to start authoring your .docx
              file.
            </p>
          </div>
        ) : (
          <div className="space-y-4">
            {blocks.map((block) => {
              const isSelected = selectedBlockId === block.id;
              return (
                <div
                  key={block.id}
                  data-block-id={block.id}
                  className={`group relative rounded-md px-2.5 py-1.5 transition-colors ${
                    block.isStreaming
                      ? 'bg-blue-50/70 ring-1 ring-blue-500/60 dark:bg-blue-950/30'
                      : isSelected
                        ? 'bg-slate-50 ring-1 ring-blue-600/50 dark:bg-slate-900'
                        : 'hover:bg-slate-50/60 dark:hover:bg-slate-900/40'
                  }`}
                >
                  {/* Block Action Controls */}
                  <div className="mb-1 flex items-center justify-end gap-1 opacity-0 transition-opacity group-hover:opacity-100 focus-within:opacity-100">
                    <button
                      type="button"
                      onClick={() => onSelectBlock(block)}
                      aria-label={`Focus block ${block.id} for AI editing`}
                      className="inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[11px] font-medium text-blue-700 hover:bg-blue-50 dark:text-blue-300 dark:hover:bg-blue-950"
                    >
                      <Target className="h-3 w-3" aria-hidden="true" />
                      <span>{isSelected ? 'Focused' : 'Focus AI'}</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeleteBlock(block.id)}
                      aria-label={`Delete block ${block.id}`}
                      className="inline-flex items-center rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/50 dark:hover:text-red-400"
                    >
                      <Trash2 className="h-3 w-3" aria-hidden="true" />
                    </button>
                  </div>

                  {block.type === 'heading1' && (
                    <textarea
                      aria-label="Heading 1"
                      rows={Math.max(1, Math.ceil((block.text?.length ?? 20) / 48))}
                      value={block.text ?? ''}
                      onChange={(e) => onUpdateBlock(block.id, { text: e.target.value })}
                      className="w-full resize-none overflow-hidden border-0 bg-transparent font-display text-2xl leading-snug font-bold tracking-tight text-slate-900 focus:outline-none dark:text-slate-50"
                    />
                  )}

                  {block.type === 'heading2' && (
                    <textarea
                      aria-label="Heading 2"
                      rows={Math.max(1, Math.ceil((block.text?.length ?? 20) / 56))}
                      value={block.text ?? ''}
                      onChange={(e) => onUpdateBlock(block.id, { text: e.target.value })}
                      className="w-full resize-none overflow-hidden border-0 bg-transparent font-display text-xl leading-snug font-semibold text-slate-900 focus:outline-none dark:text-slate-100"
                    />
                  )}

                  {block.type === 'heading3' && (
                    <textarea
                      aria-label="Heading 3"
                      rows={Math.max(1, Math.ceil((block.text?.length ?? 20) / 68))}
                      value={block.text ?? ''}
                      onChange={(e) => onUpdateBlock(block.id, { text: e.target.value })}
                      className="w-full resize-none overflow-hidden border-0 bg-transparent font-display text-base leading-snug font-semibold text-slate-800 focus:outline-none dark:text-slate-200"
                    />
                  )}

                  {block.type === 'paragraph' && (
                    <textarea
                      aria-label="Paragraph text"
                      rows={Math.max(2, Math.ceil((block.text?.length ?? 60) / 82))}
                      value={block.text ?? ''}
                      onChange={(e) => onUpdateBlock(block.id, { text: e.target.value })}
                      className="w-full resize-none border-0 bg-transparent text-[15px] leading-relaxed text-slate-700 focus:outline-none dark:text-slate-300"
                    />
                  )}

                  {block.type === 'callout' && (
                    <div className="rounded-lg border border-blue-200 bg-blue-50/70 p-4 dark:border-blue-900/60 dark:bg-blue-950/30">
                      {block.calloutTitle && (
                        <input
                          type="text"
                          aria-label="Callout title"
                          value={block.calloutTitle}
                          onChange={(e) => onUpdateBlock(block.id, { calloutTitle: e.target.value })}
                          className="mb-1 w-full border-0 bg-transparent font-display text-sm font-semibold text-blue-900 focus:outline-none dark:text-blue-200"
                        />
                      )}
                      <textarea
                        aria-label="Callout text"
                        rows={2}
                        value={block.text ?? ''}
                        onChange={(e) => onUpdateBlock(block.id, { text: e.target.value })}
                        className="w-full resize-none border-0 bg-transparent text-sm leading-relaxed text-slate-800 focus:outline-none dark:text-slate-200"
                      />
                    </div>
                  )}

                  {(block.type === 'bullet_list' || block.type === 'numbered_list') && (
                    <ul
                      className={`space-y-1.5 pl-5 text-[15px] leading-relaxed text-slate-700 dark:text-slate-300 ${
                        block.type === 'bullet_list' ? 'list-disc' : 'list-decimal'
                      }`}
                    >
                      {(block.items ?? []).map((item, idx) => (
                        <li key={idx}>
                          <textarea
                            aria-label={`List item ${idx + 1}`}
                            rows={Math.max(1, Math.ceil(item.length / 72))}
                            value={item}
                            onChange={(e) => {
                              const nextItems = [...(block.items ?? [])];
                              nextItems[idx] = e.target.value;
                              onUpdateBlock(block.id, { items: nextItems });
                            }}
                            className="w-full resize-none overflow-hidden border-0 bg-transparent align-top focus:outline-none"
                          />
                        </li>
                      ))}
                    </ul>
                  )}

                  {block.type === 'table' && block.table && (
                    <div className="overflow-x-auto rounded-lg border border-slate-200 dark:border-slate-800">
                      <table className="w-full border-collapse text-left text-sm tabular-nums">
                        <thead>
                          <tr className="border-b border-slate-200 bg-slate-50 dark:border-slate-800 dark:bg-slate-900">
                            {block.table.headers.map((h, hIdx) => (
                              <th
                                key={hIdx}
                                className="px-3 py-2 font-semibold text-slate-900 dark:text-slate-100"
                              >
                                {h}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
                          {block.table.rows.map((row, rIdx) => (
                            <tr key={rIdx} className="hover:bg-slate-50/70 dark:hover:bg-slate-900/50">
                              {row.map((cell, cIdx) => (
                                <td
                                  key={cIdx}
                                  className="px-3 py-2 text-slate-700 dark:text-slate-300"
                                >
                                  <input
                                    type="text"
                                    aria-label={`Row ${rIdx + 1} column ${cIdx + 1}`}
                                    value={cell}
                                    onChange={(e) => {
                                      const nextRows = block.table!.rows.map((r, ri) =>
                                        ri === rIdx
                                          ? r.map((c, ci) => (ci === cIdx ? e.target.value : c))
                                          : r
                                      );
                                      onUpdateBlock(block.id, {
                                        table: { headers: block.table!.headers, rows: nextRows },
                                      });
                                    }}
                                    className="w-full border-0 bg-transparent focus:outline-none"
                                  />
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}

                  {block.type === 'divider' && (
                    <hr className="my-2 border-slate-200 dark:border-slate-800" />
                  )}
                </div>
              );
            })}
          </div>
        )}
      </article>
    </div>
  );
}
