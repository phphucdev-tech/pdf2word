import * as pdfjsLib from '../vendor/pdf.min.mjs';
import {
  AlignmentType,
  Document,
  HeadingLevel,
  ImageRun,
  LineRuleType,
  Packer,
  PageOrientation,
  Paragraph,
  SectionType,
  TextRun,
} from '../vendor/docx.mjs';

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdf.worker.min.mjs', import.meta.url).href;

const { OPS, Util, ImageKind, PasswordResponses } = pdfjsLib;

export const CONVERT_MODE = Object.freeze({ EDITABLE: 'editable', LAYOUT: 'layout' });

const PT_TO_TWIP = 20;
const PT_TO_PX = 96 / 72;
const RENDER_SCALE = 2;
const JPEG_QUALITY = 0.88;
const MAX_IMAGE_PX = 2400;
const IMAGE_RESOLVE_TIMEOUT_MS = 4000;

// A page with fewer real characters than this is treated as a scan and kept as a picture.
const MIN_TEXT_CHARS_PER_PAGE = 12;
const MIN_IMAGE_SIDE_PT = 14;
const BACKGROUND_IMAGE_COVERAGE = 0.8;

const MIN_MARGIN_PT = 14;
const MAX_MARGIN_PT = 144;
// Word's font metrics differ slightly from the PDF's; extra width avoids surprise line wraps.
const WRAP_SLACK_PT = 6;
const MAX_SPACE_BEFORE_PT = 72;

const ASCENT_RATIO = 0.8;
const DESCENT_RATIO = 0.22;
const SAME_LINE_TOLERANCE = 0.5;
const WORD_GAP_RATIO = 0.18;
const PARAGRAPH_GAP_RATIO = 1.3;
const HEADING_1_RATIO = 1.45;
const HEADING_2_RATIO = 1.18;
const MAX_HEADING_CHARS = 160;
const LIST_MARKER = /^\s*([•●▪■◦○\-–—*]|\d{1,3}[.)]|[a-zA-Z][.)]|[IVXivx]{1,4}\.)\s/;

const FONT_FAMILY_RULES = [
  [/times/i, 'Times New Roman'],
  [/arial|helvetica|liberationsans/i, 'Arial'],
  [/calibri/i, 'Calibri'],
  [/cambria/i, 'Cambria'],
  [/courier|consolas|mono/i, 'Courier New'],
  [/georgia/i, 'Georgia'],
  [/verdana/i, 'Verdana'],
  [/tahoma/i, 'Tahoma'],
  [/segoe/i, 'Segoe UI'],
  [/garamond/i, 'Garamond'],
  [/roboto/i, 'Roboto'],
];
const GENERIC_FAMILY_FALLBACK = { serif: 'Times New Roman', monospace: 'Courier New', 'sans-serif': 'Arial' };
const DEFAULT_FONT = 'Arial';

export class PasswordRequiredError extends Error {
  constructor(isIncorrect) {
    super(isIncorrect ? 'Mật khẩu chưa đúng.' : 'File này có mật khẩu.');
    this.name = 'PasswordRequiredError';
    this.isIncorrect = isIncorrect;
  }
}

/**
 * Converts PDF bytes into a .docx Blob entirely in the browser.
 * @param {ArrayBuffer} pdfBytes
 * @param {{ mode: string, password?: string, signal?: AbortSignal, onProgress?: (p: {page: number, total: number}) => void }} options
 * @returns {Promise<{ blob: Blob, pageCount: number }>}
 */
export async function convertPdfToDocx(pdfBytes, options) {
  const { mode, password, signal, onProgress } = options;
  const loadingTask = pdfjsLib.getDocument({ data: new Uint8Array(pdfBytes), password, isEvalSupported: false });

  try {
    const pdf = await openDocument(loadingTask);
    const sections = [];
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
      throwIfAborted(signal);
      const page = await pdf.getPage(pageNumber);
      sections.push(await buildPageSection(page, mode));
      page.cleanup();
      onProgress?.({ page: pageNumber, total: pdf.numPages });
    }
    throwIfAborted(signal);
    const blob = await Packer.toBlob(createDocument(sections));
    return { blob, pageCount: pdf.numPages };
  } finally {
    await loadingTask.destroy();
  }
}

async function openDocument(loadingTask) {
  try {
    return await loadingTask.promise;
  } catch (error) {
    if (error?.name === 'PasswordException') {
      throw new PasswordRequiredError(error.code === PasswordResponses.INCORRECT_PASSWORD);
    }
    throw error;
  }
}

function throwIfAborted(signal) {
  if (signal?.aborted) throw new DOMException('Đã hủy', 'AbortError');
}

function createDocument(sections) {
  const blackHeading = (id, name, sizePt) => ({
    id,
    name,
    basedOn: 'Normal',
    next: 'Normal',
    quickFormat: true,
    run: { color: '000000', size: sizePt * 2 },
    paragraph: { keepNext: true },
  });
  return new Document({
    creator: 'Xưởng Chữ',
    styles: {
      default: {
        document: {
          run: { font: DEFAULT_FONT, size: 22 },
          paragraph: { spacing: { after: 0, before: 0 } },
        },
      },
      paragraphStyles: [blackHeading('Heading1', 'Heading 1', 20), blackHeading('Heading2', 'Heading 2', 15)],
    },
    sections,
  });
}

function buildPageSection(page, mode) {
  return mode === CONVERT_MODE.LAYOUT ? buildPictureSection(page) : buildEditableSection(page);
}

/* ---------- Layout mode: each page becomes one picture ---------- */

async function buildPictureSection(page) {
  const pageViewport = page.getViewport({ scale: 1 });
  const renderViewport = page.getViewport({ scale: RENDER_SCALE });
  const canvas = createCanvas(renderViewport.width, renderViewport.height);
  try {
    const context = canvas.getContext('2d');
    context.fillStyle = '#ffffff';
    context.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: context, viewport: renderViewport }).promise;
    const jpegBytes = await canvasToBytes(canvas, 'image/jpeg', JPEG_QUALITY);
    // 99.5% keeps Word from pushing the picture's paragraph mark onto a blank extra page.
    const picture = new ImageRun({
      type: 'jpg',
      data: jpegBytes,
      transformation: {
        width: Math.floor(pageViewport.width * PT_TO_PX * 0.995),
        height: Math.floor(pageViewport.height * PT_TO_PX * 0.995),
      },
    });
    return {
      properties: sectionProperties(pageViewport, { top: 0, right: 0, bottom: 0, left: 0 }),
      children: [new Paragraph({ children: [picture], alignment: AlignmentType.CENTER })],
    };
  } finally {
    releaseCanvas(canvas);
  }
}

/* ---------- Editable mode: rebuild text flow, keep styling and pictures ---------- */

async function buildEditableSection(page) {
  const viewport = page.getViewport({ scale: 1 });
  const operatorList = await page.getOperatorList();
  const textContent = await page.getTextContent();
  const textItems = collectTextItems(textContent, viewport, page.commonObjs);
  const realCharCount = textItems.reduce((sum, item) => sum + item.str.trim().length, 0);
  if (realCharCount < MIN_TEXT_CHARS_PER_PAGE) return buildPictureSection(page);

  const images = await collectImages(page, operatorList, viewport);
  const lines = groupIntoLines(textItems);
  const bounds = computeContentBounds(lines, images, viewport);
  const metrics = computeTextMetrics(lines);
  const blocks = [...groupIntoParagraphs(lines, bounds, metrics), ...images].sort((a, b) => a.top - b.top);

  return {
    properties: sectionProperties(viewport, bounds.margins),
    children: blocksToParagraphs(blocks, bounds, metrics),
  };
}

function sectionProperties(viewport, margins) {
  const isLandscape = viewport.width > viewport.height;
  const toTwip = (pt) => Math.round(pt * PT_TO_TWIP);
  return {
    type: SectionType.NEXT_PAGE,
    page: {
      // docx swaps width/height itself when orientation is landscape.
      size: {
        width: toTwip(isLandscape ? viewport.height : viewport.width),
        height: toTwip(isLandscape ? viewport.width : viewport.height),
        orientation: isLandscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
      },
      margin: {
        top: toTwip(margins.top),
        right: toTwip(margins.right),
        bottom: toTwip(margins.bottom),
        left: toTwip(margins.left),
        header: 0,
        footer: 0,
      },
    },
  };
}

function collectTextItems(textContent, viewport, commonObjs) {
  const fontCache = new Map();
  const items = [];
  for (const item of textContent.items) {
    if (!item.str) continue;
    const matrix = Util.transform(viewport.transform, item.transform);
    const size = Math.hypot(matrix[2], matrix[3]);
    if (size < 1) continue;
    if (!fontCache.has(item.fontName)) {
      fontCache.set(item.fontName, resolveFontStyle(item.fontName, commonObjs, textContent.styles));
    }
    items.push({
      str: item.str,
      x: matrix[4],
      y: matrix[5],
      width: item.width,
      size,
      ...fontCache.get(item.fontName),
    });
  }
  return items;
}

function resolveFontStyle(fontName, commonObjs, styles) {
  const genericFamily = styles[fontName]?.fontFamily ?? 'sans-serif';
  const loadedFont = readLoadedFont(fontName, commonObjs);
  const realName = (loadedFont?.name ?? '').replace(/^[A-Z]{6}\+/, '');
  const familyRule = FONT_FAMILY_RULES.find(([pattern]) => pattern.test(realName));
  return {
    font: familyRule?.[1] ?? GENERIC_FAMILY_FALLBACK[genericFamily] ?? DEFAULT_FONT,
    bold: Boolean(loadedFont?.bold || loadedFont?.black || /bold|black|heavy|semibold|demi/i.test(realName)),
    italic: Boolean(loadedFont?.italic || /italic|oblique/i.test(realName)),
  };
}

function readLoadedFont(fontName, commonObjs) {
  // Fonts land in commonObjs once getOperatorList() resolves; a font that failed to load
  // simply has no metadata and falls back to the generic family.
  if (!commonObjs.has(fontName)) return null;
  try {
    return commonObjs.get(fontName);
  } catch (error) {
    return null;
  }
}

function groupIntoLines(textItems) {
  const sorted = [...textItems].sort((a, b) => a.y - b.y || a.x - b.x);
  const lines = [];
  for (const item of sorted) {
    const current = lines.at(-1);
    const tolerance = Math.max(item.size, current?.size ?? 0) * SAME_LINE_TOLERANCE;
    if (current && Math.abs(item.y - current.baseline) <= tolerance) {
      current.items.push(item);
      current.size = Math.max(current.size, item.size);
    } else {
      lines.push({ items: [item], baseline: item.y, size: item.size });
    }
  }
  return lines.map(finalizeLine).filter((line) => line.text.trim().length > 0);
}

function finalizeLine(line) {
  const items = [...line.items].sort((a, b) => a.x - b.x);
  const dominantSize = pickDominantSize(items);
  const left = items[0].x;
  const right = Math.max(...items.map((item) => item.x + item.width));
  const runs = buildRuns(items);
  return {
    runs,
    text: runs.map((run) => run.text).join(''),
    size: dominantSize,
    baseline: line.baseline,
    top: line.baseline - line.size * ASCENT_RATIO,
    bottom: line.baseline + line.size * DESCENT_RATIO,
    left,
    right,
  };
}

function pickDominantSize(items) {
  const charsBySize = new Map();
  for (const { size, str } of items) {
    const key = Math.round(size * 2) / 2;
    charsBySize.set(key, (charsBySize.get(key) ?? 0) + str.length);
  }
  return [...charsBySize.entries()].sort((a, b) => b[1] - a[1])[0][0];
}

function buildRuns(items) {
  const runs = [];
  let previousEnd = null;
  for (const item of items) {
    const lastRun = runs.at(-1);
    const gap = previousEnd === null ? 0 : item.x - previousEnd;
    const needsSpace = previousEnd !== null && gap > item.size * WORD_GAP_RATIO
      && !lastRun?.text.endsWith(' ') && !item.str.startsWith(' ');
    const text = (needsSpace ? ' ' : '') + item.str;
    const style = { font: item.font, bold: item.bold, italic: item.italic, size: Math.round(item.size * 2) / 2 };
    if (lastRun && isSameStyle(lastRun, style)) {
      lastRun.text += text;
    } else {
      runs.push({ ...style, text });
    }
    previousEnd = item.x + item.width;
  }
  return runs;
}

function isSameStyle(a, b) {
  return a.font === b.font && a.bold === b.bold && a.italic === b.italic && Math.abs(a.size - b.size) < 0.6;
}

function computeTextMetrics(lines) {
  const charsBySize = new Map();
  for (const line of lines) {
    charsBySize.set(line.size, (charsBySize.get(line.size) ?? 0) + line.text.length);
  }
  const bodySize = [...charsBySize.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 11;
  const baselineSteps = [];
  for (let i = 1; i < lines.length; i += 1) {
    const step = lines[i].baseline - lines[i - 1].baseline;
    if (Math.abs(lines[i].size - bodySize) < 1 && step > 0 && step < bodySize * 3) baselineSteps.push(step);
  }
  baselineSteps.sort((a, b) => a - b);
  // Lower quartile, not median: paragraph gaps are also steps and can outnumber in-paragraph ones.
  const lineStep = baselineSteps[Math.floor(baselineSteps.length / 4)] ?? bodySize * 1.2;
  return { bodySize, lineStep };
}

function computeContentBounds(lines, images, viewport) {
  const blocks = [...lines, ...images];
  const left = Math.min(...blocks.map((block) => block.left));
  const right = Math.max(...blocks.map((block) => block.right));
  const top = Math.min(...blocks.map((block) => block.top));
  const clampMargin = (value) => Math.min(MAX_MARGIN_PT, Math.max(MIN_MARGIN_PT, value));
  const margins = {
    left: clampMargin(left),
    right: clampMargin(viewport.width - right - WRAP_SLACK_PT),
    top: clampMargin(top),
    bottom: MIN_MARGIN_PT,
  };
  return {
    margins,
    contentLeft: margins.left,
    contentRight: viewport.width - margins.right,
    contentWidth: viewport.width - margins.left - margins.right,
    contentTop: margins.top,
  };
}

function startsNewParagraph(previous, line, bounds, metrics) {
  const step = line.baseline - previous.baseline;
  if (step > metrics.lineStep * PARAGRAPH_GAP_RATIO + 1 || step <= 0) return true;
  if (Math.abs(line.size - previous.size) > 1.5) return true;
  if (LIST_MARKER.test(line.text)) return true;
  if (line.left > previous.left + line.size * 1.2) return true;
  // A line that stops well short of the right edge ends its paragraph.
  return previous.right < bounds.contentRight - previous.size * 5;
}

function groupIntoParagraphs(lines, bounds, metrics) {
  const paragraphs = [];
  for (const line of lines) {
    const current = paragraphs.at(-1);
    if (current && !startsNewParagraph(current.lines.at(-1), line, bounds, metrics)) {
      current.lines.push(line);
      current.bottom = line.bottom;
    } else {
      paragraphs.push({ kind: 'text', lines: [line], top: line.top, bottom: line.bottom });
    }
  }
  return paragraphs;
}

/* ---------- Pictures embedded in the page ---------- */

async function collectImages(page, operatorList, viewport) {
  const placements = findImagePlacements(operatorList, viewport);
  const images = [];
  const bytesCache = new Map();
  for (const placement of placements) {
    const { width, height } = placement;
    if (width < MIN_IMAGE_SIDE_PT || height < MIN_IMAGE_SIDE_PT) continue;
    if ((width * height) / (viewport.width * viewport.height) > BACKGROUND_IMAGE_COVERAGE) continue;
    const cacheKey = typeof placement.source === 'string' ? placement.source : null;
    let pngBytes = cacheKey ? bytesCache.get(cacheKey) : undefined;
    if (pngBytes === undefined) {
      const imageObject = cacheKey ? await resolveImageObject(page, cacheKey) : placement.source;
      pngBytes = imageObject ? await imageObjectToPng(imageObject) : null;
      if (cacheKey) bytesCache.set(cacheKey, pngBytes);
    }
    if (pngBytes) images.push({ kind: 'image', pngBytes, ...placement });
  }
  return images;
}

function findImagePlacements(operatorList, viewport) {
  const { fnArray, argsArray } = operatorList;
  const stateStack = [];
  const placements = [];
  let matrix = viewport.transform.slice();
  for (let i = 0; i < fnArray.length; i += 1) {
    const args = argsArray[i];
    switch (fnArray[i]) {
      case OPS.save:
        stateStack.push(matrix);
        break;
      case OPS.restore:
        matrix = stateStack.pop() ?? matrix;
        break;
      case OPS.transform:
        matrix = Util.transform(matrix, args);
        break;
      case OPS.paintFormXObjectBegin:
        stateStack.push(matrix);
        if (Array.isArray(args?.[0]) || ArrayBuffer.isView(args?.[0])) matrix = Util.transform(matrix, args[0]);
        break;
      case OPS.paintFormXObjectEnd:
        matrix = stateStack.pop() ?? matrix;
        break;
      case OPS.paintImageXObject:
      case OPS.paintInlineImageXObject:
        placements.push({ source: args[0], ...unitSquareBounds(matrix) });
        break;
      default:
        break;
    }
  }
  return placements;
}

function unitSquareBounds(matrix) {
  const corners = [[0, 0], [1, 0], [0, 1], [1, 1]].map((point) => Util.applyTransform(point, matrix));
  const xs = corners.map(([x]) => x);
  const ys = corners.map(([, y]) => y);
  const left = Math.min(...xs);
  const top = Math.min(...ys);
  const right = Math.max(...xs);
  const bottom = Math.max(...ys);
  return { left, top, right, bottom, width: right - left, height: bottom - top };
}

function resolveImageObject(page, objectId) {
  const store = objectId.startsWith('g_') ? page.commonObjs : page.objs;
  return new Promise((resolve) => {
    const timer = setTimeout(() => resolve(null), IMAGE_RESOLVE_TIMEOUT_MS);
    store.get(objectId, (imageObject) => {
      clearTimeout(timer);
      resolve(imageObject);
    });
  });
}

async function imageObjectToPng(imageObject) {
  const { width, height, bitmap } = imageObject;
  if (!width || !height) return null;
  const source = createCanvas(width, height);
  const scale = Math.min(1, MAX_IMAGE_PX / Math.max(width, height));
  const target = scale < 1 ? createCanvas(width * scale, height * scale) : source;
  try {
    const sourceContext = source.getContext('2d');
    if (bitmap) {
      sourceContext.drawImage(bitmap, 0, 0);
    } else if (imageObject.data) {
      sourceContext.putImageData(toImageData(imageObject), 0, 0);
    } else {
      return null;
    }
    if (target !== source) target.getContext('2d').drawImage(source, 0, 0, target.width, target.height);
    return await canvasToBytes(target, 'image/png');
  } finally {
    releaseCanvas(source);
    releaseCanvas(target);
  }
}

function toImageData({ width, height, data, kind }) {
  const pixelCount = width * height;
  if (kind === ImageKind.RGBA_32BPP) return new ImageData(new Uint8ClampedArray(data), width, height);
  const rgba = new Uint8ClampedArray(pixelCount * 4);
  if (kind === ImageKind.RGB_24BPP) {
    for (let src = 0, dst = 0; dst < rgba.length; src += 3, dst += 4) {
      rgba[dst] = data[src];
      rgba[dst + 1] = data[src + 1];
      rgba[dst + 2] = data[src + 2];
      rgba[dst + 3] = 255;
    }
  } else {
    expandOneBitGray(data, width, height, rgba);
  }
  return new ImageData(rgba, width, height);
}

function expandOneBitGray(data, width, height, rgba) {
  const rowBytes = (width + 7) >> 3;
  for (let row = 0; row < height; row += 1) {
    for (let col = 0; col < width; col += 1) {
      const isWhite = (data[row * rowBytes + (col >> 3)] >> (7 - (col & 7))) & 1;
      const offset = (row * width + col) * 4;
      const value = isWhite ? 255 : 0;
      rgba[offset] = value;
      rgba[offset + 1] = value;
      rgba[offset + 2] = value;
      rgba[offset + 3] = 255;
    }
  }
}

/* ---------- docx output ---------- */

function blocksToParagraphs(blocks, bounds, metrics) {
  const paragraphs = [];
  let previousBottom = bounds.contentTop;
  for (const block of blocks) {
    const gapPt = Math.max(0, block.top - previousBottom);
    paragraphs.push(block.kind === 'image'
      ? imageParagraph(block, bounds, gapPt)
      : textParagraph(block, bounds, metrics, gapPt));
    previousBottom = Math.max(previousBottom, block.bottom);
  }
  return paragraphs;
}

function imageParagraph(image, bounds, gapPt) {
  const scale = Math.min(1, bounds.contentWidth / image.width);
  const isCentered = Math.abs((image.left + image.right) / 2 - (bounds.contentLeft + bounds.contentRight) / 2) < 12;
  return new Paragraph({
    alignment: isCentered ? AlignmentType.CENTER : AlignmentType.LEFT,
    indent: isCentered ? undefined : { left: Math.max(0, Math.round((image.left - bounds.contentLeft) * PT_TO_TWIP)) },
    spacing: { before: Math.round(Math.min(gapPt, MAX_SPACE_BEFORE_PT) * PT_TO_TWIP) },
    children: [new ImageRun({
      type: 'png',
      data: image.pngBytes,
      transformation: {
        width: Math.round(image.width * scale * PT_TO_PX),
        height: Math.round(image.height * scale * PT_TO_PX),
      },
    })],
  });
}

function textParagraph(paragraph, bounds, metrics, gapPt) {
  const { lines } = paragraph;
  const firstLine = lines[0];
  const bodyLeft = lines.length > 1 ? Math.min(...lines.slice(1).map((line) => line.left)) : firstLine.left;
  const alignment = detectAlignment(lines, bounds);
  const usesIndent = alignment === AlignmentType.LEFT || alignment === AlignmentType.JUSTIFIED;
  // Space before is measured from the previous block; subtract the normal inter-line leading.
  const ownLineStep = lines.length > 1 ? averageLineStep(lines) : metrics.lineStep;
  const leadingPt = Math.max(0, Math.min(ownLineStep, metrics.lineStep) - firstLine.size * (ASCENT_RATIO + DESCENT_RATIO));
  const spaceBeforePt = Math.min(Math.max(0, gapPt - leadingPt), MAX_SPACE_BEFORE_PT);

  return new Paragraph({
    heading: detectHeading(paragraph, metrics),
    alignment,
    indent: usesIndent ? {
      left: Math.max(0, Math.round((bodyLeft - bounds.contentLeft) * PT_TO_TWIP)),
      firstLine: lines.length > 1 ? Math.max(0, Math.round((firstLine.left - bodyLeft) * PT_TO_TWIP)) : undefined,
    } : undefined,
    spacing: {
      before: Math.round(spaceBeforePt * PT_TO_TWIP),
      line: lines.length > 1 ? Math.round(ownLineStep * PT_TO_TWIP) : undefined,
      lineRule: lines.length > 1 ? LineRuleType.AT_LEAST : undefined,
    },
    children: mergeLineRuns(lines).map(toTextRun),
  });
}

function averageLineStep(lines) {
  return (lines.at(-1).baseline - lines[0].baseline) / (lines.length - 1);
}

function detectAlignment(lines, bounds) {
  const contentCenter = (bounds.contentLeft + bounds.contentRight) / 2;
  const tolerance = lines[0].size * 1.5;
  const isCentered = lines.every((line) => Math.abs((line.left + line.right) / 2 - contentCenter) < tolerance
    && line.right - line.left < bounds.contentWidth * 0.85);
  if (isCentered) return AlignmentType.CENTER;
  const isRight = lines.every((line) => line.left > contentCenter
    && Math.abs(line.right - bounds.contentRight) < tolerance + WRAP_SLACK_PT);
  if (isRight) return AlignmentType.RIGHT;
  const fullLines = lines.slice(0, -1);
  const isJustified = fullLines.length > 0
    && fullLines.every((line) => line.right > bounds.contentRight - WRAP_SLACK_PT - tolerance);
  return isJustified ? AlignmentType.JUSTIFIED : AlignmentType.LEFT;
}

function detectHeading(paragraph, metrics) {
  const { lines } = paragraph;
  const textLength = lines.reduce((sum, line) => sum + line.text.length, 0);
  if (textLength > MAX_HEADING_CHARS || lines.length > 3) return undefined;
  const ratio = lines[0].size / metrics.bodySize;
  if (ratio >= HEADING_1_RATIO) return HeadingLevel.HEADING_1;
  if (ratio >= HEADING_2_RATIO) return HeadingLevel.HEADING_2;
  return undefined;
}

function mergeLineRuns(lines) {
  const runs = [];
  lines.forEach((line, index) => {
    line.runs.forEach((run, runIndex) => {
      const lastRun = runs.at(-1);
      let { text } = run;
      if (index > 0 && runIndex === 0 && lastRun) {
        const joinsHyphenated = /[A-Za-z]-$/.test(lastRun.text) && /^[a-z]/.test(text);
        if (joinsHyphenated) lastRun.text = lastRun.text.slice(0, -1);
        else if (!lastRun.text.endsWith(' ') && !text.startsWith(' ')) text = ` ${text}`;
      }
      if (lastRun && isSameStyle(lastRun, run)) lastRun.text += text;
      else runs.push({ ...run, text });
    });
  });
  return runs;
}

function toTextRun({ text, font, bold, italic, size }) {
  return new TextRun({ text, font, bold, italics: italic, size: Math.max(2, Math.round(size * 2)) });
}

/* ---------- Canvas helpers ---------- */

function createCanvas(width, height) {
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(width));
  canvas.height = Math.max(1, Math.round(height));
  return canvas;
}

function releaseCanvas(canvas) {
  // Zero-size frees the backing store immediately instead of waiting for GC (matters on iOS).
  canvas.width = 0;
  canvas.height = 0;
}

async function canvasToBytes(canvas, mimeType, quality) {
  const blob = await new Promise((resolve, reject) => {
    canvas.toBlob((result) => (result ? resolve(result) : reject(new Error('Không xuất được ảnh từ canvas.'))), mimeType, quality);
  });
  return new Uint8Array(await blob.arrayBuffer());
}
