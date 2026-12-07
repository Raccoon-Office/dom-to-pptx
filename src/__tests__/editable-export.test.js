import { describe, expect, it, vi } from 'vitest';
import { JSDOM } from 'jsdom';
import JSZip from 'jszip';
import PptxGenJS from '../../vendor/pptxgenjs/src/pptxgen';
import { collectTextParts } from '../utils';
import { exportToPptx } from '../index';

const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';

async function readSlide(pptx) {
  const zip = await JSZip.loadAsync(await pptx.write({ outputType: 'nodebuffer' }));
  const xml = await zip.file('ppt/slides/slide1.xml').async('string');
  return new JSDOM(xml, { contentType: 'text/xml' }).window.document;
}

function paragraphProperties(document) {
  return [...document.getElementsByTagNameNS(drawing, 'p')].map(paragraph => {
    const properties = [...paragraph.children].filter(child => child.localName === 'pPr');
    expect(properties, paragraph.outerHTML).toHaveLength(1);
    expect(paragraph.firstElementChild).toBe(properties[0]);
    return properties[0];
  });
}

describe('editable rich text uses one paragraph setting', () => {
  it('exports HTML breaks within one paragraph without repeating its margins', async () => {
    const html = new JSDOM('<p style="font:24px Arial;color:#111;margin-top:20px">第一行<br><strong>第二行<br>第三行</strong></p>');
    vi.stubGlobal('window', html.window);
    vi.stubGlobal('document', html.window.document);
    // This fixture has no painted canvas or pseudo-elements. JSDOM supplies
    // the real text styles; only its unsupported drawing surface is stubbed.
    const getStyle = html.window.getComputedStyle.bind(html.window);
    vi.spyOn(html.window, 'getComputedStyle').mockImplementation(element => getStyle(element));
    vi.spyOn(html.window.HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ fillStyle: '#111111' });
    try {
      const element = html.window.document.querySelector('p');
      const parts = collectTextParts(element, html.window.getComputedStyle(element), 1);
      const pptx = new PptxGenJS();
      pptx.addSlide().addText(parts, { x: 1, y: 1, w: 6, h: 2 });
      const document = await readSlide(pptx);
      expect(paragraphProperties(document)).toHaveLength(1);
      const before = document.getElementsByTagNameNS(drawing, 'spcBef');
      expect(before).toHaveLength(1);
      expect(before[0].firstElementChild.getAttribute('val')).toBe('1500');
      expect(document.getElementsByTagNameNS(drawing, 'br')).toHaveLength(2);
      expect([...document.getElementsByTagNameNS(drawing, 't')].map(t => t.textContent).join(''))
        .toBe('第一行第二行第三行');
    } finally {
      vi.restoreAllMocks();
      vi.unstubAllGlobals();
      html.window.close();
    }
  });

  it('retains mixed text styles without duplicate paragraph properties', async () => {
    const pptx = new PptxGenJS();
    pptx.addSlide().addText([
      { text: '第一段', options: { bold: true } },
      { text: '彩色文字', options: { color: '244C80' } },
      { text: '结尾', options: { italic: true } },
    ], { x: 1, y: 1, w: 6, h: 1, align: 'center' });
    const document = await readSlide(pptx);
    const properties = paragraphProperties(document);
    expect(properties).toHaveLength(1);
    expect(properties[0].getAttribute('algn')).toBe('ctr');
    expect([...document.getElementsByTagNameNS(drawing, 't')].map(t => t.textContent).join(''))
      .toBe('第一段彩色文字结尾');
    expect(document.getElementsByTagNameNS(drawing, 'srgbClr').length).toBeGreaterThan(0);
  });

  it('keeps the leading bullet when subsequent runs have no bullet', async () => {
    const pptx = new PptxGenJS();
    pptx.addSlide().addText([
      { text: '条目', options: { bullet: { indent: 18 }, bold: true, paraSpaceAfter: 17.5 } },
      { text: '：完整说明', options: { bullet: false, color: '244C80' } },
    ], { x: 1, y: 1, w: 6, h: 1 });
    const document = await readSlide(pptx);
    const [properties] = paragraphProperties(document);
    expect(properties.getElementsByTagNameNS(drawing, 'buChar')).toHaveLength(1);
    expect(properties.getElementsByTagNameNS(drawing, 'buNone')).toHaveLength(0);
    expect(properties.getElementsByTagNameNS(drawing, 'spcPts')[0].getAttribute('val')).toBe('1750');
  });

  it('starts a fresh paragraph setting after a rich text line break', async () => {
    const pptx = new PptxGenJS();
    pptx.addSlide().addText([
      { text: '第一项', options: { bullet: { indent: 18 }, bold: true } },
      { text: '说明', options: { breakLine: true } },
      { text: '第二项', options: { bullet: { indent: 18 } } },
      { text: '补充', options: { italic: true } },
    ], { x: 1, y: 1, w: 6, h: 2 });
    const properties = paragraphProperties(await readSlide(pptx));
    expect(properties).toHaveLength(2);
    expect(properties.every(p => p.getElementsByTagNameNS(drawing, 'buChar').length === 1)).toBe(true);
  });

  it('keeps rich table cells valid as well as ordinary text shapes', async () => {
    const pptx = new PptxGenJS();
    pptx.addSlide().addTable([[
      { text: [{ text: '科目', options: { bold: true } }, { text: '说明' }] },
      { text: [{ text: '18', options: { color: '244C80' } }, { text: ' 项' }] },
    ]], { x: 1, y: 1, w: 6, h: 1 });
    expect(paragraphProperties(await readSlide(pptx))).toHaveLength(2);
  });

  it('preserves leading HTML breaks before text while keeping paragraph properties', async () => {
    for (const [markup, expectedBreaks, expectMargin] of [
      ['<p style="font:24px Arial;color:#111;margin-top:20px"><br>标题</p>', 1, true],
      ['<p style="font:24px Arial;color:#111"><br><br>标题</p>', 2, false],
    ]) {
      const html = new JSDOM(markup);
      vi.stubGlobal('window', html.window);
      vi.stubGlobal('document', html.window.document);
      const getStyle = html.window.getComputedStyle.bind(html.window);
      vi.spyOn(html.window, 'getComputedStyle').mockImplementation(element => getStyle(element));
      vi.spyOn(html.window.HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ fillStyle: '#111111' });
      try {
        const element = html.window.document.querySelector('p');
        const parts = collectTextParts(element, html.window.getComputedStyle(element), 1);
        const pptx = new PptxGenJS();
        pptx.addSlide().addText(parts, { x: 1, y: 1, w: 6, h: 2 });
        const document = await readSlide(pptx);
        const [properties] = paragraphProperties(document);
        const paragraph = properties.parentElement;
        const children = [...paragraph.children].map(child => child.localName);
        const firstRun = children.indexOf('r');
        expect(firstRun).toBeGreaterThan(expectedBreaks);
        expect(children.slice(1, 1 + expectedBreaks)).toEqual(Array(expectedBreaks).fill('br'));
        expect(document.getElementsByTagNameNS(drawing, 'br')).toHaveLength(expectedBreaks);
        if (expectMargin) {
          const before = document.getElementsByTagNameNS(drawing, 'spcBef');
          expect(before).toHaveLength(1);
          expect(before[0].firstElementChild.getAttribute('val')).toBe('1500');
        }
        expect([...document.getElementsByTagNameNS(drawing, 't')].map(t => t.textContent).join(''))
          .toBe('标题');
      } finally {
        vi.restoreAllMocks();
        vi.unstubAllGlobals();
        html.window.close();
      }
    }
  });

  it('does not duplicate leading HTML breaks on bulleted or numbered list items', async () => {
    const html = new JSDOM(`
      <section class="slide" style="position:relative;width:1920px;height:1080px;background:#fff">
        <ul style="font:24px Arial;color:#111;margin:0;padding-left:24px;list-style-type:disc">
          <li><br>LeadingBullet</li>
          <li>NormalBullet</li>
        </ul>
        <ol style="font:24px Arial;color:#111;margin:0;padding-left:24px;list-style-type:decimal">
          <li><br>LeadingNumber</li>
          <li>NormalNumber</li>
        </ol>
      </section>
    `);
    vi.stubGlobal('window', html.window);
    vi.stubGlobal('document', html.window.document);
    vi.stubGlobal('Node', html.window.Node);
    const slideEl = html.window.document.querySelector('.slide');
    const ulEl = html.window.document.querySelector('ul');
    const olEl = html.window.document.querySelector('ol');
    const rectFor = (el) => {
      if (el === slideEl) return { left: 0, top: 0, width: 1920, height: 1080, right: 1920, bottom: 1080 };
      if (el === ulEl) return { left: 80, top: 80, width: 600, height: 160, right: 680, bottom: 240 };
      if (el === olEl) return { left: 80, top: 300, width: 600, height: 160, right: 680, bottom: 460 };
      if (el.tagName === 'LI') return { left: 104, top: 80, width: 576, height: 40, right: 680, bottom: 120 };
      return { left: 0, top: 0, width: 0, height: 0, right: 0, bottom: 0 };
    };
    vi.spyOn(html.window.HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function () {
      return rectFor(this);
    });
    const getStyle = html.window.getComputedStyle.bind(html.window);
    vi.spyOn(html.window, 'getComputedStyle').mockImplementation((element, pseudo) => getStyle(element, pseudo));
    vi.spyOn(html.window.HTMLCanvasElement.prototype, 'getContext').mockReturnValue({ fillStyle: '#111111' });
    try {
      const blob = await exportToPptx(slideEl, { skipDownload: true, width: 13.333, height: 7.5 });
      const zip = await JSZip.loadAsync(await blob.arrayBuffer());
      const xml = await zip.file('ppt/slides/slide1.xml').async('string');
      const doc = new JSDOM(xml, { contentType: 'text/xml' }).window.document;
      const paragraphs = [...doc.getElementsByTagNameNS(drawing, 'p')];
      const byText = (needle) =>
        paragraphs.find((p) =>
          [...p.getElementsByTagNameNS(drawing, 't')].map((t) => t.textContent).join('').includes(needle)
        );

      for (const [needle, markerTag, expectedBreaks] of [
        ['LeadingBullet', 'buChar', 1],
        ['NormalBullet', 'buChar', 0],
        ['LeadingNumber', 'buAutoNum', 1],
        ['NormalNumber', 'buAutoNum', 0],
      ]) {
        const p = byText(needle);
        expect(p, needle).toBeTruthy();
        const children = [...p.children].map((c) => c.localName);
        expect(children[0]).toBe('pPr');
        expect(p.getElementsByTagNameNS(drawing, markerTag)).toHaveLength(1);
        expect(p.getElementsByTagNameNS(drawing, 'br')).toHaveLength(expectedBreaks);
        if (expectedBreaks > 0) {
          expect(children.slice(0, 4), p.outerHTML).toEqual(['pPr', 'r', 'br', 'r']);
        }
      }
    } finally {
      vi.restoreAllMocks();
      vi.unstubAllGlobals();
      html.window.close();
    }
  });
});
