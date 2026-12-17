import type { DocBlock, OfficeOp, SlideNode } from './types';

/**
 * IncrementalOfficeStreamParser
 *
 * Parses token-by-token streamed text containing structured line-delimited
 * directives (`<<<OP {...} >>>` or JSON lines) interleaved with conversational
 * assistant prose. Emits typed `OfficeOp` patches immediately as lines complete,
 * enabling real-time live Word & PowerPoint generation without waiting for EOF.
 */
export class IncrementalOfficeStreamParser {
  private buffer = '';
  private opCounter = 0;

  pushChunk(chunk: string): { ops: OfficeOp[]; chatChunks: string[] } {
    this.buffer += chunk;
    const ops: OfficeOp[] = [];
    const chatChunks: string[] = [];

    while (true) {
      const startIdx = this.buffer.indexOf('<<<OP ');
      if (startIdx === -1) {
        // Check if buffer might contain a partial '<<<OP ' prefix at the tail
        const possiblePrefixIdx = findPartialTagPrefix(this.buffer, '<<<OP ');
        if (possiblePrefixIdx !== -1) {
          const safeText = this.buffer.slice(0, possiblePrefixIdx);
          if (safeText) chatChunks.push(safeText);
          this.buffer = this.buffer.slice(possiblePrefixIdx);
        } else if (this.buffer.length > 0) {
          chatChunks.push(this.buffer);
          this.buffer = '';
        }
        break;
      }

      if (startIdx > 0) {
        const leadingText = this.buffer.slice(0, startIdx);
        if (leadingText) chatChunks.push(leadingText);
        this.buffer = this.buffer.slice(startIdx);
      }

      const endIdx = this.buffer.indexOf('>>>');
      if (endIdx === -1) {
        // Wait for closing '>>>'
        break;
      }

      const rawJson = this.buffer.slice(6, endIdx).trim();
      this.buffer = this.buffer.slice(endIdx + 3);
      // Consume immediate trailing newline after >>> for cleaner chat output
      if (this.buffer.startsWith('\r\n')) {
        this.buffer = this.buffer.slice(2);
      } else if (this.buffer.startsWith('\n')) {
        this.buffer = this.buffer.slice(1);
      }

      const parsed = this.parseOpJson(rawJson);
      if (parsed) {
        ops.push(parsed);
      }
    }

    return { ops, chatChunks };
  }

  flush(): { ops: OfficeOp[]; chatChunks: string[] } {
    const ops: OfficeOp[] = [];
    const chatChunks: string[] = [];

    const trimmed = this.buffer.trim();
    if (trimmed.startsWith('<<<OP ')) {
      const candidate = trimmed.slice(6).replace(/>>>$/, '').trim();
      const parsed = this.parseOpJson(candidate);
      if (parsed) {
        ops.push(parsed);
      } else if (trimmed) {
        chatChunks.push(this.buffer);
      }
    } else if (this.buffer.length > 0) {
      chatChunks.push(this.buffer);
    }

    this.buffer = '';
    return { ops, chatChunks };
  }

  private parseOpJson(raw: string): OfficeOp | null {
    try {
      const obj = JSON.parse(raw) as Record<string, unknown>;
      const opType = typeof obj.op === 'string' ? obj.op : typeof obj.type === 'string' ? obj.type : '';

      if (opType === 'doc_title' && typeof obj.title === 'string') {
        return { type: 'doc_title', title: obj.title };
      }

      if (opType === 'doc_reset') {
        const mode = obj.mode === 'docx' || obj.mode === 'pptx' ? obj.mode : undefined;
        return { type: 'doc_reset', mode };
      }

      if (opType === 'upsert_block') {
        const blockRaw = (obj.block as Record<string, unknown> | undefined) ?? obj;
        const id =
          typeof blockRaw.id === 'string' && blockRaw.id.trim()
            ? blockRaw.id.trim()
            : `blk-gen-${++this.opCounter}`;
        const blockType = normalizeBlockType(blockRaw.type);
        const block: DocBlock = {
          id,
          type: blockType,
          text: typeof blockRaw.text === 'string' ? blockRaw.text : undefined,
          items: Array.isArray(blockRaw.items)
            ? blockRaw.items.filter((i): i is string => typeof i === 'string')
            : undefined,
          calloutTitle:
            typeof blockRaw.calloutTitle === 'string' ? blockRaw.calloutTitle : undefined,
          table: normalizeTable(blockRaw.table),
        };
        return {
          type: 'upsert_block',
          block,
          afterBlockId: typeof obj.afterBlockId === 'string' ? obj.afterBlockId : undefined,
        };
      }

      if (opType === 'upsert_slide') {
        const slideRaw = (obj.slide as Record<string, unknown> | undefined) ?? obj;
        const index =
          typeof slideRaw.index === 'number' && Number.isFinite(slideRaw.index)
            ? Math.max(0, Math.floor(slideRaw.index))
            : this.opCounter;
        const id =
          typeof slideRaw.id === 'string' && slideRaw.id.trim()
            ? slideRaw.id.trim()
            : `slide-gen-${index + 1}`;
        this.opCounter++;
        const slide: SlideNode = {
          id,
          index,
          layout: normalizeSlideLayout(slideRaw.layout),
          title: typeof slideRaw.title === 'string' ? slideRaw.title : `Slide ${index + 1}`,
          subtitle: typeof slideRaw.subtitle === 'string' ? slideRaw.subtitle : undefined,
          bullets: Array.isArray(slideRaw.bullets)
            ? slideRaw.bullets.filter((b): b is string => typeof b === 'string')
            : undefined,
          leftTitle: typeof slideRaw.leftTitle === 'string' ? slideRaw.leftTitle : undefined,
          leftBullets: Array.isArray(slideRaw.leftBullets)
            ? slideRaw.leftBullets.filter((b): b is string => typeof b === 'string')
            : undefined,
          rightTitle: typeof slideRaw.rightTitle === 'string' ? slideRaw.rightTitle : undefined,
          rightBullets: Array.isArray(slideRaw.rightBullets)
            ? slideRaw.rightBullets.filter((b): b is string => typeof b === 'string')
            : undefined,
          table: normalizeTable(slideRaw.table),
          metrics: Array.isArray(slideRaw.metrics)
            ? slideRaw.metrics
                .filter((m): m is Record<string, unknown> => Boolean(m && typeof m === 'object'))
                .map((m) => ({
                  label: typeof m.label === 'string' ? m.label : 'Metric',
                  value: typeof m.value === 'string' ? m.value : '—',
                  delta: typeof m.delta === 'string' ? m.delta : undefined,
                }))
            : undefined,
          speakerNotes:
            typeof slideRaw.speakerNotes === 'string' ? slideRaw.speakerNotes : undefined,
          accentHex: typeof slideRaw.accentHex === 'string' ? slideRaw.accentHex : '#1D4ED8',
        };
        return { type: 'upsert_slide', slide };
      }

      if (opType === 'chat_note' && typeof obj.text === 'string') {
        return { type: 'chat_note', text: obj.text };
      }

      return null;
    } catch {
      return null;
    }
  }
}

function findPartialTagPrefix(text: string, tag: string): number {
  const maxCheck = Math.min(text.length, tag.length - 1);
  for (let len = maxCheck; len >= 1; len--) {
    const tail = text.slice(text.length - len);
    if (tag.startsWith(tail)) {
      return text.length - len;
    }
  }
  return -1;
}

function normalizeBlockType(raw: unknown): DocBlock['type'] {
  const valid: DocBlock['type'][] = [
    'heading1',
    'heading2',
    'heading3',
    'paragraph',
    'bullet_list',
    'numbered_list',
    'table',
    'callout',
    'divider',
  ];
  return typeof raw === 'string' && valid.includes(raw as DocBlock['type'])
    ? (raw as DocBlock['type'])
    : 'paragraph';
}

function normalizeSlideLayout(raw: unknown): SlideNode['layout'] {
  const valid: SlideNode['layout'][] = [
    'title',
    'title_bullets',
    'two_column',
    'table_focus',
    'metrics',
    'closing',
  ];
  return typeof raw === 'string' && valid.includes(raw as SlideNode['layout'])
    ? (raw as SlideNode['layout'])
    : 'title_bullets';
}

function normalizeTable(raw: unknown): DocBlock['table'] | undefined {
  if (!raw || typeof raw !== 'object') return undefined;
  const obj = raw as Record<string, unknown>;
  if (!Array.isArray(obj.headers) || !Array.isArray(obj.rows)) return undefined;
  const headers = obj.headers.map((h) => String(h ?? ''));
  const rows = obj.rows.map((r) => (Array.isArray(r) ? r.map((cell) => String(cell ?? '')) : []));
  return { headers, rows };
}
