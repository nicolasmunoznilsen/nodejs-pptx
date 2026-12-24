import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { Presentation } from '../src/index.js';

/** Frozen acceptance harness for the slide background color setter (6 reference tests). */

function freshSlide(): { pptx: Presentation; slide: ReturnType<Presentation['slides']['add']> } {
  const pptx = Presentation.create();
  const slide = pptx.slides.add();
  return { pptx, slide };
}

async function slide1Xml(pptx: Presentation): Promise<string> {
  const zip = await JSZip.loadAsync(await pptx.toBuffer());
  const file = zip.file('ppt/slides/slide1.xml');
  expect(file, 'ppt/slides/slide1.xml must exist').not.toBeNull();
  return (file as JSZip.JSZipObject).async('string');
}

describe('slide background color (frozen acceptance harness)', () => {
  it('R2: accepts exactly six hex digits with optional "#", preserves case, strips prefix when storing', () => {
    const { slide } = freshSlide();
    slide.background.color = 'aB12Cd';
    expect(slide.background.color).toBe('aB12Cd');
    slide.background.color = '#FF0000';
    expect(slide.background.color).toBe('FF0000');
    slide.background.color = '#00aA12';
    expect(slide.background.color).toBe('00aA12');
  });

  it('R2: stores the color without the "#" prefix in the slide XML', async () => {
    const { pptx, slide } = freshSlide();
    slide.background.color = '#aB12Cd';
    const xml = await slide1Xml(pptx);
    expect(xml).toContain('a:srgbClr');
    expect(xml).toContain('"aB12Cd"');
    expect(xml).not.toContain('#aB12Cd');
  });

  it('R3: preserves existing cleanup behavior for undefined and the empty string', async () => {
    const { pptx, slide } = freshSlide();
    slide.background.color = 'FF0000';
    expect(slide.background.color).toBe('FF0000');
    expect(await slide1Xml(pptx)).toContain('a:srgbClr');

    slide.background.color = undefined;
    expect(slide.background.color).toBeUndefined();
    expect(await slide1Xml(pptx)).not.toContain('p:bg');

    slide.background.color = '00FF00';
    expect(slide.background.color).toBe('00FF00');
    slide.background.color = '';
    expect(slide.background.color).toBeUndefined();
    expect(await slide1Xml(pptx)).not.toContain('p:bg');
  });

  it('R4: rejects any other non-empty string with a TypeError mentioning "background color"', () => {
    const { slide } = freshSlide();
    const invalid = ['12345', '1234567', '#12345', '#1234567', 'GGGGGG', '12 345', '123456 ', ' 123456', '123456\n', 'xyz789', '#FF0000FF'];
    for (const value of invalid) {
      expect(() => { slide.background.color = value; }, `expected "${value}" to be rejected`).toThrow(TypeError);
      try {
        slide.background.color = value;
      } catch (error) {
        expect(error).toBeInstanceOf(TypeError);
        expect((error as Error).message).toContain('background color');
      }
    }
  });

  it('R4: rejects non-string runtime values other than undefined (null, false, 0, etc.)', () => {
    const { slide } = freshSlide();
    const invalid: unknown[] = [null, false, 0, 123, true, {}, [], Symbol('c'), 1.5, NaN];
    for (const value of invalid) {
      expect(() => { slide.background.color = value as string; }, `expected ${String(value)} to be rejected`).toThrow(TypeError);
      try {
        slide.background.color = value as string;
      } catch (error) {
        expect(error).toBeInstanceOf(TypeError);
        expect((error as Error).message).toContain('background color');
      }
    }
  });

  it('R5/R6: getter and followMasterBackground intact; failed validation mutates neither XML nor dirty', async () => {
    const { pptx, slide } = freshSlide();
    expect(slide.background.followMasterBackground).toBe(true);
    expect(slide.background.color).toBeUndefined();

    slide.background.color = 'FF0000';
    expect(slide.background.followMasterBackground).toBe(false);
    expect(slide.background.color).toBe('FF0000');

    slide.background.followMasterBackground = true;
    expect(slide.background.followMasterBackground).toBe(true);
    expect(slide.background.color).toBeUndefined();

    // R6: a failed assignment must not touch XML or dirty, regardless of prior state.
    const pristine = freshSlide();
    pristine.slide.background.color = 'FF0000'; // establish a known mutated state
    const dirtyBefore = pristine.slide.dirty;
    const beforeXml = JSON.stringify(pristine.slide.xmlNode);
    expect(() => { pristine.slide.background.color = 'zzz'; }).toThrow(TypeError);
    expect(pristine.slide.dirty).toBe(dirtyBefore);
    expect(JSON.stringify(pristine.slide.xmlNode)).toBe(beforeXml);
    expect(pristine.slide.background.color).toBe('FF0000');

    // And on a slide that never had a background set, a failed assignment leaves no p:bg behind.
    const neverSet = freshSlide();
    const dirtyNever = neverSet.slide.dirty;
    const xmlNever = JSON.stringify(neverSet.slide.xmlNode);
    expect(() => { neverSet.slide.background.color = null as unknown as string; }).toThrow(TypeError);
    expect(neverSet.slide.dirty).toBe(dirtyNever);
    expect(JSON.stringify(neverSet.slide.xmlNode)).toBe(xmlNever);
    expect(neverSet.slide.background.color).toBeUndefined();
  });
});
