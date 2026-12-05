import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { CONVERT_MODE, convertPdfToDocx } from '../js/convert.js';
import { buildTextPdf, paragraphTexts, readZipEntry } from './helpers.mjs';

const A4 = { width: 595, height: 842 };
const LANDSCAPE = { width: 842, height: 595 };
const BODY_LINES = [
  { font: 'F2', size: 22, x: 72, y: 520, text: 'Bao cao quy 3' },
  // The first body line is the widest, so it defines the right edge and reads as wrapped.
  { font: 'F1', size: 11, x: 72, y: 480, text: 'Doanh thu tang 12 phan tram so voi quy truoc, dat 8,6 ty dong trong ba thang,' },
  { font: 'F1', size: 11, x: 72, y: 466, text: 'chu yeu nho kenh ban le truc tuyen.' },
  { font: 'F1', size: 11, x: 72, y: 420, text: 'Chi phi van hanh giu nguyen o muc 4,2 ty dong.' },
];

async function convertToXml(lines, page = A4) {
  const result = await convertPdfToDocx(buildTextPdf(lines, page), { mode: CONVERT_MODE.EDITABLE });
  const documentXml = readZipEntry(new Uint8Array(await result.blob.arrayBuffer()), 'word/document.xml');
  return { result, documentXml };
}

describe('convertPdfToDocx — editable mode', () => {
  test('keeps every line of text and reports the page count', async () => {
    const { result, documentXml } = await convertToXml(BODY_LINES);

    assert.equal(result.pageCount, 1);
    const fullText = paragraphTexts(documentXml).join(' ');
    for (const { text } of BODY_LINES) assert.ok(fullText.includes(text), `missing: ${text}`);
  });

  test('joins wrapped lines into one paragraph and splits on a blank gap', async () => {
    const { documentXml } = await convertToXml(BODY_LINES);

    const paragraphs = paragraphTexts(documentXml);
    assert.equal(paragraphs.length, 3);
    assert.match(paragraphs[1], /trong ba thang,\s?chu yeu/);
    assert.equal(paragraphs[2], BODY_LINES[3].text);
  });

  test('marks the large bold first line as a heading', async () => {
    const { documentXml } = await convertToXml(BODY_LINES);

    const headingParagraph = documentXml.match(/<w:p[ >][\s\S]*?<\/w:p>/g).find((xml) => xml.includes('Bao cao quy 3'));
    assert.match(headingParagraph, /<w:pStyle w:val="Heading1"\/>/);
    assert.match(headingParagraph, /<w:b\/>|<w:b w:val="true"\/>/);
  });

  test('keeps the page size and orientation of the source', async () => {
    const portrait = await convertToXml(BODY_LINES, A4);
    const landscape = await convertToXml(BODY_LINES, LANDSCAPE);

    assert.match(portrait.documentXml, /<w:pgSz w:w="11900" w:h="16840"/);
    assert.match(landscape.documentXml, /<w:pgSz w:w="16840" w:h="11900" w:orient="landscape"/);
  });
});

describe('convertPdfToDocx — failures', () => {
  test('rejects bytes that are not a PDF', async () => {
    const notPdf = new TextEncoder().encode('hello, this is not a pdf');

    await assert.rejects(convertPdfToDocx(notPdf, { mode: CONVERT_MODE.EDITABLE }));
  });

  test('stops with AbortError when the job is cancelled', async () => {
    const controller = new AbortController();
    controller.abort();

    await assert.rejects(
      convertPdfToDocx(buildTextPdf(BODY_LINES), { mode: CONVERT_MODE.EDITABLE, signal: controller.signal }),
      { name: 'AbortError' },
    );
  });
});
