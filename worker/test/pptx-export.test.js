import assert from 'node:assert/strict';
import test from 'node:test';
import { createPresentationPptx } from '../../pptx-export.js';

test('creates a downloadable PowerPoint archive with editable slide content', async () => {
  const pptx = await createPresentationPptx({
    name: 'Test deck',
    width: 1280,
    height: 720,
    theme: { name: 'Office', accent: '#4472c4', background: '#ffffff', font: 'Aptos' },
    slides: [{
      background: { type: 'solid', color: '#ffffff' },
      notes: 'Presenter notes',
      objects: [
        { type: 'text', x: 80, y: 60, w: 600, h: 100, text: 'Editable title', fontSize: 48, color: '#1f1f1f' },
        { type: 'shape', shape: 'rectangle', x: 80, y: 200, w: 240, h: 120, fill: '#4472c4' },
        { type: 'table', x: 80, y: 360, w: 400, h: 160, rows: 2, cols: 2, data: [['Header', 'Value'], ['A', '1']] },
        { type: 'chart', x: 400, y: 200, w: 400, h: 300, title: 'Zero values', values: [0, 0], labels: ['A', 'B'] }
      ]
    }]
  });
  const buffer = await pptx.write({ outputType: 'nodebuffer' });
  assert.equal(buffer.readUInt32LE(0), 0x04034b50);
  assert.ok(buffer.includes(Buffer.from('ppt/slides/slide1.xml')));
  assert.ok(buffer.includes(Buffer.from('ppt/notesSlides/notesSlide1.xml')));
});

test('rejects invalid presentations instead of creating a broken file', async () => {
  await assert.rejects(createPresentationPptx({ slides: [] }), /no slides to export/);
});

test('reports unsupported objects instead of silently omitting slide content', async () => {
  await assert.rejects(createPresentationPptx({
    width: 1280,
    height: 720,
    slides: [{ objects: [{ type: 'unknown' }] }]
  }), /unsupported content: unknown/);
});

test('embeds image data using the production image-size dependency', async () => {
  const previousImage = globalThis.Image;
  globalThis.Image = class {
    naturalWidth = 1;
    naturalHeight = 1;
    set src(value) {
      if (value) this.onload();
    }
  };
  try {
    const pptx = await createPresentationPptx({
      width: 1280,
      height: 720,
      slides: [{
        objects: [{
          type: 'image',
          x: 0,
          y: 0,
          w: 100,
          h: 100,
          src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aOWQAAAAASUVORK5CYII='
        }]
      }]
    });
    const buffer = await pptx.write({ outputType: 'nodebuffer' });
    assert.ok(buffer.includes(Buffer.from('ppt/media/image-1-1.png')));
  } finally {
    globalThis.Image = previousImage;
  }
});
