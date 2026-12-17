import type {
  DocBlock,
  OfficeDocumentState,
  OfficeOp,
  OnlyOfficeBuilderCommand,
  SlideNode,
} from './types';

/**
 * Applies an incremental OfficeOp onto the immutable OfficeDocumentState
 * and returns both the next document state and an ONLYOFFICE Document Builder API
 * JS command ready for live execution inside ONLYOFFICE Connector / Builder.
 */
export function applyOfficeOp(
  state: OfficeDocumentState,
  op: OfficeOp
): { nextState: OfficeDocumentState; builderCommand: OnlyOfficeBuilderCommand | null } {
  const now = new Date().toISOString();

  if (op.type === 'doc_title') {
    const nextState: OfficeDocumentState = {
      ...state,
      title: op.title,
      updatedAt: now,
    };
    return {
      nextState,
      builderCommand: {
        id: `cmd-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        target: state.mode,
        method: 'Api.SetDocumentTitle',
        summary: `Set document title to "${op.title}"`,
        script: `// ONLYOFFICE Document Builder API\nvar oDoc = Api.GetDocument();\noDoc.SetTitle(${JSON.stringify(op.title)});`,
        timestamp: now,
      },
    };
  }

  if (op.type === 'doc_reset') {
    const nextMode = op.mode ?? state.mode;
    const nextState: OfficeDocumentState = {
      ...state,
      mode: nextMode,
      wordBlocks: nextMode === 'docx' ? [] : state.wordBlocks,
      slides: nextMode === 'pptx' ? [] : state.slides,
      activeSlideIndex: 0,
      selectedBlockId: null,
      selectionSummary: null,
      updatedAt: now,
    };
    return {
      nextState,
      builderCommand: {
        id: `cmd-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        target: nextMode,
        method: 'Api.ResetWorkspace',
        summary: `Cleared ${nextMode.toUpperCase()} canvas for fresh generation`,
        script:
          nextMode === 'docx'
            ? `var oDocument = Api.GetDocument();\noDocument.RemoveAllElements();`
            : `var oPresentation = Api.GetPresentation();\nwhile (oPresentation.GetSlidesCount() > 0) { oPresentation.GetSlideByIndex(0).Delete(); }`,
        timestamp: now,
      },
    };
  }

  if (op.type === 'upsert_block') {
    const cleared = state.wordBlocks.map((b) => (b.isStreaming ? { ...b, isStreaming: false } : b));
    const existingIdx = cleared.findIndex((b) => b.id === op.block.id);
    const nextBlock: DocBlock = { ...op.block, isStreaming: true };
    let nextBlocks: DocBlock[];

    if (existingIdx >= 0) {
      nextBlocks = [...cleared];
      nextBlocks[existingIdx] = nextBlock;
    } else if (op.afterBlockId) {
      const anchorIdx = cleared.findIndex((b) => b.id === op.afterBlockId);
      if (anchorIdx >= 0) {
        nextBlocks = [
          ...cleared.slice(0, anchorIdx + 1),
          nextBlock,
          ...cleared.slice(anchorIdx + 1),
        ];
      } else {
        nextBlocks = [...cleared, nextBlock];
      }
    } else {
      nextBlocks = [...cleared, nextBlock];
    }

    const nextState: OfficeDocumentState = {
      ...state,
      mode: 'docx',
      wordBlocks: nextBlocks,
      selectedBlockId: nextBlock.id,
      updatedAt: now,
    };

    return {
      nextState,
      builderCommand: buildOnlyOfficeWordCommand(nextBlock, now),
    };
  }

  if (op.type === 'upsert_slide') {
    const cleared = state.slides.map((s) => (s.isStreaming ? { ...s, isStreaming: false } : s));
    const nextSlide: SlideNode = { ...op.slide, isStreaming: true };
    const existingIdx = cleared.findIndex(
      (s) => s.id === nextSlide.id || s.index === nextSlide.index
    );

    let nextSlides: SlideNode[];
    let activeSlideIndex = state.activeSlideIndex;
    if (existingIdx >= 0) {
      nextSlides = [...cleared];
      nextSlides[existingIdx] = nextSlide;
      activeSlideIndex = existingIdx;
    } else {
      nextSlides = [...cleared, nextSlide].sort((a, b) => a.index - b.index);
      activeSlideIndex = nextSlides.findIndex((s) => s.id === nextSlide.id);
    }

    const nextState: OfficeDocumentState = {
      ...state,
      mode: 'pptx',
      slides: nextSlides,
      activeSlideIndex: Math.max(0, activeSlideIndex),
      updatedAt: now,
    };

    return {
      nextState,
      builderCommand: buildOnlyOfficeSlideCommand(nextSlide, now),
    };
  }

  return { nextState: state, builderCommand: null };
}

export function clearStreamingHighlights(state: OfficeDocumentState): OfficeDocumentState {
  return {
    ...state,
    wordBlocks: state.wordBlocks.map((b) => (b.isStreaming ? { ...b, isStreaming: false } : b)),
    slides: state.slides.map((s) => (s.isStreaming ? { ...s, isStreaming: false } : s)),
  };
}

function buildOnlyOfficeWordCommand(block: DocBlock, timestamp: string): OnlyOfficeBuilderCommand {
  let script = '';
  let method = 'Api.CreateParagraph';
  let summary = '';

  if (block.type === 'heading1' || block.type === 'heading2' || block.type === 'heading3') {
    const styleName =
      block.type === 'heading1' ? 'Heading 1' : block.type === 'heading2' ? 'Heading 2' : 'Heading 3';
    method = `oDoc.Push(${styleName})`;
    summary = `Insert ${styleName}: "${(block.text ?? '').slice(0, 42)}"`;
    script = `var oDoc = Api.GetDocument();\nvar oPara = Api.CreateParagraph();\noPara.SetStyle(oDoc.GetStyle(${JSON.stringify(styleName)}));\noPara.AddText(${JSON.stringify(block.text ?? '')});\noDoc.Push(oPara);`;
  } else if (block.type === 'table' && block.table) {
    method = 'Api.CreateTable';
    const rowsCount = block.table.rows.length + 1;
    const colsCount = block.table.headers.length;
    summary = `Insert ${colsCount}x${rowsCount} Word table`;
    script = `var oDoc = Api.GetDocument();\nvar oTable = Api.CreateTable(${colsCount}, ${rowsCount});\noTable.SetStyle(oDoc.GetStyle("Grid Table 4 - Accent 1"));\n// Populate headers & ${block.table.rows.length} data rows\noDoc.Push(oTable);`;
  } else if (block.type === 'bullet_list' || block.type === 'numbered_list') {
    method = 'oPara.SetNumbering';
    summary = `Insert ${block.items?.length ?? 0} ${block.type === 'bullet_list' ? 'bullet' : 'numbered'} items`;
    script = `var oDoc = Api.GetDocument();\nvar oNum = oDoc.CreateNumbering(${JSON.stringify(block.type === 'bullet_list' ? 'bullet' : 'numbered')});\n// Push ${(block.items ?? []).length} list paragraphs`;
  } else {
    summary = `Insert ${block.type} block`;
    script = `var oDoc = Api.GetDocument();\nvar oPara = Api.CreateParagraph();\noPara.AddText(${JSON.stringify(block.text ?? '')});\noDoc.Push(oPara);`;
  }

  return {
    id: `cmd-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    target: 'docx',
    method,
    summary,
    script,
    timestamp,
  };
}

function buildOnlyOfficeSlideCommand(slide: SlideNode, timestamp: string): OnlyOfficeBuilderCommand {
  const summary = `Slide ${slide.index + 1} (${slide.layout}): "${slide.title.slice(0, 40)}"`;
  const script = `var oPres = Api.GetPresentation();\nvar oSlide = Api.CreateSlide();\noPres.AddSlide(oSlide);\nvar oShape = Api.CreateShape("rect", 8200000, 900000);\noShape.GetDocContent().GetElement(0).AddText(${JSON.stringify(slide.title)});\noSlide.AddObject(oShape);`;

  return {
    id: `cmd-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    target: 'pptx',
    method: 'oPresentation.AddSlide',
    summary,
    script,
    timestamp,
  };
}
