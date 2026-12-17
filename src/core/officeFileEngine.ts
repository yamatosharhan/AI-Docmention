import {
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import type { DocBlock, OfficeDocumentState, SlideNode } from './types';

/**
 * Exports the live OfficeDocumentState to a native Microsoft Word (.docx) Blob.
 */
export async function exportToDocxBlob(state: OfficeDocumentState): Promise<Blob> {
  const blocks = state.wordBlocks.length > 0 ? state.wordBlocks : convertSlidesToDocBlocks(state);

  const children: Array<Paragraph | Table> = [
    new Paragraph({
      text: state.title || 'Untitled Document',
      heading: HeadingLevel.TITLE,
      spacing: { after: 240 },
    }),
  ];

  for (const block of blocks) {
    if (block.type === 'heading1') {
      children.push(
        new Paragraph({
          text: block.text ?? '',
          heading: HeadingLevel.HEADING_1,
          spacing: { before: 280, after: 120 },
        })
      );
    } else if (block.type === 'heading2') {
      children.push(
        new Paragraph({
          text: block.text ?? '',
          heading: HeadingLevel.HEADING_2,
          spacing: { before: 220, after: 100 },
        })
      );
    } else if (block.type === 'heading3') {
      children.push(
        new Paragraph({
          text: block.text ?? '',
          heading: HeadingLevel.HEADING_3,
          spacing: { before: 180, after: 80 },
        })
      );
    } else if (block.type === 'paragraph') {
      children.push(
        new Paragraph({
          children: [new TextRun({ text: block.text ?? '', size: 22 })],
          spacing: { after: 140 },
        })
      );
    } else if (block.type === 'callout') {
      if (block.calloutTitle) {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: block.calloutTitle, bold: true, size: 22, color: '1D4ED8' })],
            shading: { type: ShadingType.CLEAR, fill: 'EFF6FF' },
            spacing: { before: 120, after: 40 },
          })
        );
      }
      children.push(
        new Paragraph({
          children: [new TextRun({ text: block.text ?? '', size: 21, color: '1E293B' })],
          shading: { type: ShadingType.CLEAR, fill: 'EFF6FF' },
          spacing: { after: 160 },
        })
      );
    } else if (block.type === 'bullet_list') {
      for (const item of block.items ?? []) {
        children.push(
          new Paragraph({
            text: item,
            bullet: { level: 0 },
            spacing: { after: 60 },
          })
        );
      }
    } else if (block.type === 'numbered_list') {
      (block.items ?? []).forEach((item, idx) => {
        children.push(
          new Paragraph({
            children: [new TextRun({ text: `${idx + 1}. ${item}`, size: 22 })],
            spacing: { after: 60 },
          })
        );
      });
    } else if (block.type === 'table' && block.table) {
      const headerRow = new TableRow({
        tableHeader: true,
        children: block.table.headers.map(
          (header) =>
            new TableCell({
              shading: { type: ShadingType.CLEAR, fill: 'F1F5F9' },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: header, bold: true, size: 20 })],
                }),
              ],
            })
        ),
      });

      const bodyRows = block.table.rows.map(
        (row) =>
          new TableRow({
            children: row.map(
              (cell) =>
                new TableCell({
                  children: [
                    new Paragraph({
                      children: [new TextRun({ text: cell, size: 20 })],
                    }),
                  ],
                })
            ),
          })
      );

      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: {
            top: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
            bottom: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
            left: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
            right: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
            insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: 'E2E8F0' },
            insideVertical: { style: BorderStyle.SINGLE, size: 4, color: 'E2E8F0' },
          },
          rows: [headerRow, ...bodyRows],
        })
      );
      children.push(new Paragraph({ text: '', spacing: { after: 120 } }));
    } else if (block.type === 'divider') {
      children.push(new Paragraph({ text: '────────────────────────────────────────', spacing: { after: 120 } }));
    }
  }

  const doc = new Document({
    title: state.title,
    creator: 'AI-docmention-Studio',
    sections: [{ children }],
  });

  return Packer.toBlob(doc);
}

/**
 * Exports the live OfficeDocumentState to a native Microsoft PowerPoint (.pptx) Blob
 * using presentation-ai inspired 16:9 structured layouts.
 */
export async function exportToPptxBlob(state: OfficeDocumentState): Promise<Blob> {
  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_16x9';
  pptx.title = state.title || 'Untitled Presentation';
  pptx.author = 'AI-docmention-Studio';

  const slidesToRender: SlideNode[] =
    state.slides.length > 0 ? state.slides : convertDocBlocksToSlides(state);

  for (const slideNode of slidesToRender) {
    const slide = pptx.addSlide();
    const accent = (slideNode.accentHex || '#1D4ED8').replace('#', '');
    slide.background = { color: 'FFFFFF' };

    // Top subtle accent bar
    slide.addShape(pptx.ShapeType.rect, {
      x: 0,
      y: 0,
      w: 10,
      h: 0.08,
      fill: { color: accent },
      line: { color: accent, width: 0 },
    });

    if (slideNode.layout === 'title' || slideNode.layout === 'closing') {
      slide.addText(slideNode.title, {
        x: 0.8,
        y: 1.8,
        w: 8.4,
        h: 1.3,
        fontSize: 34,
        bold: true,
        color: '0F172A',
        fontFace: 'Plus Jakarta Sans',
      });
      if (slideNode.subtitle) {
        slide.addText(slideNode.subtitle, {
          x: 0.8,
          y: 3.2,
          w: 8.2,
          h: 0.9,
          fontSize: 16,
          color: '475569',
          fontFace: 'DM Sans',
        });
      }
    } else {
      slide.addText(slideNode.title, {
        x: 0.6,
        y: 0.4,
        w: 8.8,
        h: 0.6,
        fontSize: 24,
        bold: true,
        color: '0F172A',
        fontFace: 'Plus Jakarta Sans',
      });

      if (slideNode.subtitle) {
        slide.addText(slideNode.subtitle, {
          x: 0.6,
          y: 0.98,
          w: 8.8,
          h: 0.4,
          fontSize: 13,
          color: '64748B',
          fontFace: 'DM Sans',
        });
      }

      if (slideNode.layout === 'two_column') {
        if (slideNode.leftTitle) {
          slide.addText(slideNode.leftTitle, {
            x: 0.6,
            y: 1.55,
            w: 4.1,
            h: 0.4,
            fontSize: 15,
            bold: true,
            color: accent,
          });
        }
        if (slideNode.leftBullets?.length) {
          slide.addText(
            slideNode.leftBullets.map((b) => ({ text: b, options: { bullet: true, breakLine: true } })),
            { x: 0.6, y: 2.0, w: 4.1, h: 3.1, fontSize: 14, color: '1E293B', valign: 'top' }
          );
        }
        if (slideNode.rightTitle) {
          slide.addText(slideNode.rightTitle, {
            x: 5.2,
            y: 1.55,
            w: 4.1,
            h: 0.4,
            fontSize: 15,
            bold: true,
            color: accent,
          });
        }
        if (slideNode.rightBullets?.length) {
          slide.addText(
            slideNode.rightBullets.map((b) => ({ text: b, options: { bullet: true, breakLine: true } })),
            { x: 5.2, y: 2.0, w: 4.1, h: 3.1, fontSize: 14, color: '1E293B', valign: 'top' }
          );
        }
      } else if (slideNode.layout === 'metrics' && slideNode.metrics?.length) {
        const count = Math.min(slideNode.metrics.length, 4);
        const colW = 8.8 / count;
        slideNode.metrics.slice(0, 4).forEach((m, i) => {
          const x = 0.6 + i * colW;
          slide.addShape(pptx.ShapeType.rect, {
            x,
            y: 1.8,
            w: colW - 0.2,
            h: 2.3,
            fill: { color: 'F8FAFC' },
            line: { color: 'E2E8F0', width: 1 },
          });
          slide.addText(m.label, {
            x: x + 0.15,
            y: 2.0,
            w: colW - 0.5,
            h: 0.4,
            fontSize: 12,
            color: '64748B',
          });
          slide.addText(m.value, {
            x: x + 0.15,
            y: 2.5,
            w: colW - 0.5,
            h: 0.7,
            fontSize: 28,
            bold: true,
            color: accent,
          });
          if (m.delta) {
            slide.addText(m.delta, {
              x: x + 0.15,
              y: 3.3,
              w: colW - 0.5,
              h: 0.4,
              fontSize: 11,
              color: '334155',
            });
          }
        });
      } else if (slideNode.layout === 'table_focus' && slideNode.table) {
        const rows = [
          slideNode.table.headers.map((h) => ({
            text: h,
            options: { bold: true, fill: { color: 'F1F5F9' }, color: '0F172A' },
          })),
          ...slideNode.table.rows.map((r) =>
            r.map((cell) => ({ text: cell, options: { color: '334155' } }))
          ),
        ];
        slide.addTable(rows, {
          x: 0.6,
          y: 1.6,
          w: 8.8,
          fontSize: 12,
          border: { pt: 1, color: 'CBD5E1' },
        });
      } else if (slideNode.bullets?.length) {
        slide.addText(
          slideNode.bullets.map((b) => ({ text: b, options: { bullet: true, breakLine: true } })),
          { x: 0.6, y: 1.6, w: 8.8, h: 3.6, fontSize: 16, color: '1E293B', valign: 'top' }
        );
      }
    }

    if (slideNode.speakerNotes) {
      slide.addNotes(slideNode.speakerNotes);
    }

    slide.addText(`${slideNode.index + 1}`, {
      x: 9.1,
      y: 5.2,
      w: 0.4,
      h: 0.3,
      fontSize: 10,
      color: '94A3B8',
      align: 'right',
    });
  }

  const output = await pptx.write({ outputType: 'blob' });
  return output as Blob;
}

/**
 * Parses uploaded .docx or .pptx OOXML archives using JSZip into structured
 * OfficeDocumentState blocks/slides so existing Office files can be edited via AI.
 */
export async function importOfficeArchive(
  file: File
): Promise<{ mode: 'docx' | 'pptx'; title: string; wordBlocks?: DocBlock[]; slides?: SlideNode[]; summaryText: string }> {
  const lower = file.name.toLowerCase();
  const baseTitle = file.name.replace(/\.(docx|pptx)$/i, '');
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  if (lower.endsWith('.docx')) {
    const docXmlFile = zip.file('word/document.xml');
    if (!docXmlFile) {
      throw new Error('Invalid .docx archive: missing word/document.xml');
    }
    const xmlStr = await docXmlFile.async('text');
    const blocks = parseDocxXmlToBlocks(xmlStr, baseTitle);
    const summaryText = blocks
      .map((b) => b.text || b.items?.join('; ') || '')
      .filter(Boolean)
      .join('\n')
      .slice(0, 6000);
    return { mode: 'docx', title: baseTitle, wordBlocks: blocks, summaryText };
  }

  if (lower.endsWith('.pptx')) {
    const slideEntries = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
      .sort((a, b) => extractSlideNum(a) - extractSlideNum(b));

    if (slideEntries.length === 0) {
      throw new Error('Invalid .pptx archive: no slides found');
    }

    const slides: SlideNode[] = [];
    for (let i = 0; i < slideEntries.length; i++) {
      const xmlStr = await zip.file(slideEntries[i])!.async('text');
      const texts = extractXmlTexts(xmlStr);
      const title = texts[0] || `Slide ${i + 1}`;
      const rest = texts.slice(1).filter((t) => t.trim().length > 0);
      slides.push({
        id: `slide-imp-${i + 1}`,
        index: i,
        layout: i === 0 ? 'title' : 'title_bullets',
        title,
        subtitle: i === 0 ? rest[0] : undefined,
        bullets: i === 0 ? rest.slice(1) : rest,
        accentHex: '#1D4ED8',
      });
    }

    const summaryText = slides
      .map((s) => `Slide ${s.index + 1}: ${s.title}\n${(s.bullets ?? []).join('\n')}`)
      .join('\n\n')
      .slice(0, 6000);
    return { mode: 'pptx', title: baseTitle, slides, summaryText };
  }

  throw new Error('Unsupported Office archive format. Expected .docx or .pptx.');
}

function parseDocxXmlToBlocks(xmlStr: string, fallbackTitle: string): DocBlock[] {
  const blocks: DocBlock[] = [];
  const paragraphMatches = xmlStr.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) ?? [];
  let idx = 0;

  for (const pXml of paragraphMatches) {
    const textRuns = extractTagTexts(pXml, 'w:t');
    const fullText = textRuns.join('').trim();
    if (!fullText) continue;

    idx++;
    const styleMatch = pXml.match(/<w:pStyle\s+w:val="([^"]+)"/i);
    const styleVal = styleMatch?.[1]?.toLowerCase() ?? '';

    let type: DocBlock['type'] = 'paragraph';
    if (styleVal.includes('title') || (idx === 1 && fullText.length < 90)) {
      type = 'heading1';
    } else if (styleVal.includes('heading1')) {
      type = 'heading1';
    } else if (styleVal.includes('heading2')) {
      type = 'heading2';
    } else if (styleVal.includes('heading3')) {
      type = 'heading3';
    } else if (pXml.includes('<w:numPr>')) {
      type = 'bullet_list';
    }

    if (type === 'bullet_list') {
      const prev = blocks[blocks.length - 1];
      if (prev && prev.type === 'bullet_list' && prev.items) {
        prev.items.push(fullText);
        continue;
      }
      blocks.push({ id: `blk-imp-${idx}`, type: 'bullet_list', items: [fullText] });
    } else {
      blocks.push({ id: `blk-imp-${idx}`, type, text: fullText });
    }
  }

  if (blocks.length === 0) {
    blocks.push({ id: 'blk-imp-1', type: 'heading1', text: fallbackTitle });
  }
  return blocks;
}

function extractXmlTexts(xmlStr: string): string[] {
  return extractTagTexts(xmlStr, 'a:t').map((s) => s.trim()).filter(Boolean);
}

function extractTagTexts(xml: string, tagName: string): string[] {
  const escaped = tagName.replace(':', '\\:');
  const regex = new RegExp(`<${escaped}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/${escaped}>`, 'g');
  const results: string[] = [];
  let match: RegExpExecArray | null;
  while ((match = regex.exec(xml)) !== null) {
    const decoded = match[1]
      .replace(/&amp;/g, '&')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&#39;/g, "'");
    results.push(decoded);
  }
  return results;
}

function extractSlideNum(path: string): number {
  const match = path.match(/slide(\d+)\.xml/i);
  return match ? Number(match[1]) : 0;
}

function convertSlidesToDocBlocks(state: OfficeDocumentState): DocBlock[] {
  return state.slides.flatMap((s, i) => {
    const items: DocBlock[] = [
      { id: `conv-h-${i}`, type: 'heading2', text: s.title },
    ];
    if (s.subtitle) {
      items.push({ id: `conv-sub-${i}`, type: 'paragraph', text: s.subtitle });
    }
    if (s.bullets?.length) {
      items.push({ id: `conv-bul-${i}`, type: 'bullet_list', items: s.bullets });
    }
    if (s.table) {
      items.push({ id: `conv-tbl-${i}`, type: 'table', table: s.table });
    }
    return items;
  });
}

function convertDocBlocksToSlides(state: OfficeDocumentState): SlideNode[] {
  const slides: SlideNode[] = [
    {
      id: 'conv-slide-0',
      index: 0,
      layout: 'title',
      title: state.title,
      subtitle: 'Converted from Word Document Workspace',
      accentHex: '#1D4ED8',
    },
  ];
  state.wordBlocks.forEach((b, idx) => {
    if (b.type === 'table' && b.table) {
      slides.push({
        id: `conv-slide-${idx + 1}`,
        index: slides.length,
        layout: 'table_focus',
        title: 'Structured Data Table',
        table: b.table,
        accentHex: '#1D4ED8',
      });
    } else if (b.type === 'bullet_list' || b.type === 'numbered_list') {
      slides.push({
        id: `conv-slide-${idx + 1}`,
        index: slides.length,
        layout: 'title_bullets',
        title: state.title,
        bullets: b.items ?? [],
        accentHex: '#1D4ED8',
      });
    }
  });
  return slides;
}
