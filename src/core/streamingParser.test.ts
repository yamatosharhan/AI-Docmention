import test from 'node:test';
import assert from 'node:assert/strict';
import { IncrementalOfficeStreamParser } from './streamingParser';
import { applyOfficeOp } from './officeBridge';
import { INITIAL_DOCUMENT_STATE } from './presets';

test('IncrementalOfficeStreamParser handles split OP tags across arbitrary token chunks', () => {
  const parser = new IncrementalOfficeStreamParser();

  const chunks = [
    'Generating deck now.\n<<<OP {"op":"doc_',
    'title","title":"Cloud Modernization"} >>>\n',
    '<<<OP {"op":"upsert_slide","slide":{"id":"s1","index":0,"layout":"title","title":"Cloud',
    ' Modernization","subtitle":"2026 Plan"}} >>>\nDone!',
  ];

  const allOps = [];
  let allText = '';

  for (const chunk of chunks) {
    const { ops, chatChunks } = parser.pushChunk(chunk);
    allOps.push(...ops);
    allText += chatChunks.join('');
  }
  const flushed = parser.flush();
  allOps.push(...flushed.ops);
  allText += flushed.chatChunks.join('');

  assert.equal(allOps.length, 2);
  assert.equal(allOps[0].type, 'doc_title');
  if (allOps[0].type === 'doc_title') {
    assert.equal(allOps[0].title, 'Cloud Modernization');
  }
  assert.equal(allOps[1].type, 'upsert_slide');
  if (allOps[1].type === 'upsert_slide') {
    assert.equal(allOps[1].slide.title, 'Cloud Modernization');
    assert.equal(allOps[1].slide.layout, 'title');
  }
  assert.equal(allText.trim(), 'Generating deck now.\nDone!');
});

test('applyOfficeOp updates Word blocks and generates ONLYOFFICE Document Builder script', () => {
  const { nextState, builderCommand } = applyOfficeOp(
    { ...INITIAL_DOCUMENT_STATE, mode: 'docx', wordBlocks: [] },
    {
      type: 'upsert_block',
      block: {
        id: 'blk-test-1',
        type: 'table',
        table: {
          headers: ['Service', 'SLA'],
          rows: [['API Gateway', '99.99%']],
        },
      },
    }
  );

  assert.equal(nextState.mode, 'docx');
  assert.equal(nextState.wordBlocks.length, 1);
  assert.equal(nextState.wordBlocks[0].type, 'table');
  assert.ok(builderCommand);
  assert.equal(builderCommand.method, 'Api.CreateTable');
  assert.match(builderCommand.script, /Api\.CreateTable\(2, 2\)/);
});
