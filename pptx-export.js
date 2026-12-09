import PptxGenJS from 'pptxgenjs';

const pxToInches = (value) => Number(value) / 96;

function colorValue(value, fallback = 'FFFFFF') {
  const color = String(value || '').replace(/^#/, '');
  return /^[\da-f]{6}$/i.test(color) ? color.toUpperCase() : fallback;
}

function imageSource(source) {
  if (!source) throw new Error('An image on this slide has no source.');
  return source.startsWith('data:') ? { data: source } : { path: source };
}

function loadImageSize(source) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve({ width: image.naturalWidth, height: image.naturalHeight });
    image.onerror = () => reject(new Error('A slide image could not be loaded for PowerPoint export.'));
    image.src = source;
  });
}

async function addImage(slide, source, object, slideWidth, slideHeight) {
  const size = await loadImageSize(source);
  if (!size.width || !size.height) throw new Error('A slide image has invalid dimensions.');

  const box = {
    x: pxToInches(object.x || 0),
    y: pxToInches(object.y || 0),
    w: pxToInches(object.w || slideWidth),
    h: pxToInches(object.h || slideHeight)
  };
  if (object.fit !== 'cover') {
    const scale = Math.min(box.w / size.width, box.h / size.height);
    box.w = size.width * scale;
    box.h = size.height * scale;
    box.x += (pxToInches(object.w || slideWidth) - box.w) / 2;
    box.y += (pxToInches(object.h || slideHeight) - box.h) / 2;
  }
  const imageOptions = { ...imageSource(source), ...box, altText: object.alt || '' };
  if (object.fit === 'cover') imageOptions.sizing = { type: 'cover', ...box };
  slide.addImage(imageOptions);
}

function addShape(pptx, slide, object) {
  const shapeNames = {
    rectangle: pptx.ShapeType.rect,
    rounded: pptx.ShapeType.roundRect,
    circle: pptx.ShapeType.ellipse,
    ellipse: pptx.ShapeType.ellipse,
    triangle: pptx.ShapeType.triangle,
    star: pptx.ShapeType.star5,
    arrow: pptx.ShapeType.rightArrow
  };
  slide.addShape(shapeNames[object.shape] || pptx.ShapeType.rect, {
    x: pxToInches(object.x),
    y: pxToInches(object.y),
    w: pxToInches(object.w),
    h: pxToInches(object.h),
    rotate: Number(object.rotation) || 0,
    fill: { color: colorValue(object.fill, '4472C4') },
    line: {
      color: colorValue(object.outline, '2F5597'),
      width: Math.max(0.25, (Number(object.outlineWidth) || 1) * 0.75)
    }
  });
}

function addText(slide, object, text = object.text, options = {}) {
  slide.addText(String(text ?? ''), {
    x: pxToInches(object.x),
    y: pxToInches(object.y),
    w: pxToInches(object.w),
    h: pxToInches(object.h),
    fontFace: object.fontFamily || 'Aptos',
    fontSize: Math.max(6, (Number(object.fontSize) || 24) * 0.75),
    color: colorValue(object.color, '222222'),
    bold: Boolean(object.bold),
    italic: Boolean(object.italic),
    underline: object.underline ? { style: 'sng' } : undefined,
    strike: Boolean(object.strikethrough),
    align: ['left', 'center', 'right', 'justify'].includes(object.align) ? object.align : 'left',
    valign: 'top',
    margin: 0,
    breakLine: false,
    wrap: true,
    fit: 'shrink',
    rotate: Number(object.rotation) || 0,
    ...options
  });
}

function addTable(pptx, slide, object) {
  const rows = Math.max(1, Math.floor(Number(object.rows) || 1));
  const cols = Math.max(1, Math.floor(Number(object.cols) || 1));
  const cellWidth = pxToInches(object.w) / cols;
  const cellHeight = pxToInches(object.h) / rows;

  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < cols; col++) {
      const x = pxToInches(object.x) + col * cellWidth;
      const y = pxToInches(object.y) + row * cellHeight;
      slide.addShape(pptx.ShapeType.rect, {
        x, y, w: cellWidth, h: cellHeight,
        fill: { color: colorValue(row === 0 ? object.headerFill : object.fill, row === 0 ? '4472C4' : 'FFFFFF') },
        line: { color: colorValue(object.border, 'B8C2CF'), width: 0.6 }
      });
      addText(slide, {
        ...object,
        x: object.x + col * object.w / cols + 5,
        y: object.y + row * object.h / rows + 3,
        w: object.w / cols - 10,
        h: object.h / rows - 6,
        color: row === 0 ? 'FFFFFF' : object.textColor,
        fontSize: Math.min(16, 22 / rows)
      }, object.data?.[row]?.[col] ?? '', {
        fontSize: Math.max(6, Math.min(12, 20 / rows)),
        bold: row === 0,
        color: colorValue(row === 0 ? '#FFFFFF' : object.textColor, row === 0 ? 'FFFFFF' : '1F1F1F')
      });
    }
  }
}

function addChart(pptx, slide, object) {
  const values = Array.isArray(object.values) ? object.values.map(Number).filter(Number.isFinite) : [];
  if (!values.length) throw new Error('A chart has no numeric values and cannot be exported.');
  const labels = Array.isArray(object.labels) ? object.labels : [];
  const x = pxToInches(object.x);
  const y = pxToInches(object.y);
  const w = pxToInches(object.w);
  const h = pxToInches(object.h);
  const top = y + h * 0.2;
  const base = y + h * 0.83;
  const chartHeight = base - top;
  const maxValue = Math.max(1, ...values);
  const slot = w / values.length;
  const barWidth = slot * 0.55;

  addText(slide, { ...object, x: object.x, y: object.y, w: object.w, h: object.h * 0.16, fontSize: 20, bold: true }, object.title || 'Chart');
  slide.addShape(pptx.ShapeType.line, { x, y: base, w, h: 0, line: { color: 'AAB4C0', width: 0.8 } });
  values.forEach((value, index) => {
    const barHeight = Math.max(0, value / maxValue * chartHeight);
    if (barHeight > 0) {
      slide.addShape(pptx.ShapeType.rect, {
        x: x + slot * index + (slot - barWidth) / 2,
        y: base - barHeight,
        w: barWidth,
        h: barHeight,
        fill: { color: colorValue(object.color, '4472C4') },
        line: { color: colorValue(object.color, '4472C4'), transparency: 100 }
      });
    }
    addText(slide, {
      ...object,
      x: object.x + slot * index * 96,
      y: object.y + object.h * 0.84,
      w: slot * 96,
      h: object.h * 0.14,
      fontSize: 12
    }, labels[index] || '');
  });
}

export async function createPresentationPptx(presentation) {
  if (!Array.isArray(presentation?.slides) || presentation.slides.length === 0) {
    throw new Error('This presentation has no slides to export.');
  }
  const width = Number(presentation.width);
  const height = Number(presentation.height);
  if (!Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height <= 0) {
    throw new Error('The presentation has invalid slide dimensions.');
  }

  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: 'SLIDE_FLOW_CUSTOM', width: pxToInches(width), height: pxToInches(height) });
  pptx.layout = 'SLIDE_FLOW_CUSTOM';
  pptx.author = 'Slide Flow';
  pptx.subject = 'Presentation exported from Slide Flow';
  pptx.title = presentation.name || 'Presentation';
  pptx.theme = {
    headFontFace: presentation.theme?.titleFont || 'Aptos Display',
    bodyFontFace: presentation.theme?.font || 'Aptos',
    lang: 'en-US'
  };

  for (const [slideIndex, sourceSlide] of presentation.slides.entries()) {
    if (!Array.isArray(sourceSlide.objects)) {
      throw new Error(`Slide ${slideIndex + 1} has invalid content.`);
    }
    const slide = pptx.addSlide();
    if (sourceSlide.background?.type === 'image' && sourceSlide.background.src) {
      await addImage(slide, sourceSlide.background.src, { x: 0, y: 0, w: width, h: height, fit: 'cover' }, width, height);
    } else {
      slide.background = { color: colorValue(sourceSlide.background?.color, colorValue(presentation.theme?.background)) };
    }

    for (const object of sourceSlide.objects) {
      if (object.type === 'text') {
        addText(slide, object);
      } else if (object.type === 'shape') {
        addShape(pptx, slide, object);
      } else if (object.type === 'image') {
        await addImage(slide, object.src, object, width, height);
      } else if (object.type === 'table') {
        addTable(pptx, slide, object);
      } else if (object.type === 'chart') {
        addChart(pptx, slide, object);
      } else if (object.type === 'picturePlaceholder') {
        slide.addShape(pptx.ShapeType.rect, {
          x: pxToInches(object.x), y: pxToInches(object.y), w: pxToInches(object.w), h: pxToInches(object.h),
          fill: { color: 'F3F6F9' }, line: { color: '829BB1', width: 1.2, dash: 'dash' }
        });
        addText(slide, { ...object, fontSize: 18, color: '#486176', align: 'center' }, 'Add a picture');
      } else if (object.type === 'video' || object.type === 'audio') {
        if (!object.src) throw new Error(`Slide ${slideIndex + 1} contains ${object.type} without media data.`);
        slide.addMedia({
          type: object.type,
          data: object.src,
          x: pxToInches(object.x), y: pxToInches(object.y), w: pxToInches(object.w), h: pxToInches(object.h)
        });
      } else {
        throw new Error(`Slide ${slideIndex + 1} contains unsupported content: ${object.type || 'unknown object'}.`);
      }
    }
    if (sourceSlide.notes?.trim()) slide.addNotes(sourceSlide.notes);
  }
  return pptx;
}
