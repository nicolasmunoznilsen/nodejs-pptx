import { describe, expect, it } from 'vitest';
import { Presentation } from '../src/index.js';

function newSlide() {
  const pptx = Presentation.create();
  return pptx.slides.add();
}

describe('SlideBackground.color (acceptance)', () => {
  it('round-trips valid hex values, stripping an optional # prefix and preserving case', () => {
    const slide = newSlide();
    const bg = slide.background;
    const cases: Array<[string, string]> = [
      ['#aB12fF', 'aB12fF'],
      ['123456', '123456'],
      ['#ABCDEF', 'ABCDEF'],
      ['abcdef', 'abcdef'],
      ['#000000', '000000'],
      ['FF00AA', 'FF00AA'],
    ];
    for (const [input, expected] of cases) {
      bg.color = input;
      expect(bg.color).toBe(expected);
      expect(bg.followMasterBackground).toBe(false);
    }
  });

  it('rejects invalid values with TypeError without mutating XML or dirty state', () => {
    const slide = newSlide();
    const bg = slide.background;
    const invalid: unknown[] = ['red', '#123', '1234567', '12ZZ34', '123456\n', '\n123456', '#aB12fF\n', ' 123456', '12345 6', null, 123456, true, false, {}, [], () => undefined];

    // Fresh slide (no background): invalid values must not create p:bg, change the XML, or mark dirty.
    slide.dirty = false;
    const xmlBefore = JSON.stringify(slide.xmlNode);
    for (const bad of invalid) {
      expect(() => { (bg as unknown as { color: unknown }).color = bad; }).toThrow(TypeError);
      expect(() => { (bg as unknown as { color: unknown }).color = bad; }).toThrow(/background color/i);
      expect(bg.color).toBeUndefined();
      expect(bg.followMasterBackground).toBe(true);
      expect(JSON.stringify(slide.xmlNode)).toBe(xmlBefore);
      expect(slide.dirty).toBe(false);
    }

    // Existing state: a valid color is set; invalid values must leave color, XML, and dirty untouched.
    bg.color = '#aB12fF';
    const colorBefore = bg.color;
    const dirtyBefore = slide.dirty;
    const xmlWithBg = JSON.stringify(slide.xmlNode);
    expect(colorBefore).toBe('aB12fF');
    expect(dirtyBefore).toBe(true);
    slide.dirty = false; // isolate: any markDirty() call from an invalid set would flip this back to true
    for (const bad of invalid) {
      expect(() => { (bg as unknown as { color: unknown }).color = bad; }).toThrow(TypeError);
      expect(bg.color).toBe(colorBefore);
      expect(JSON.stringify(slide.xmlNode)).toBe(xmlWithBg);
      expect(slide.dirty).toBe(false);
      expect(bg.followMasterBackground).toBe(false);
    }
  });

  it('clears the background with undefined or empty string', () => {
    const slide = newSlide();
    const bg = slide.background;

    bg.color = '#aB12fF';
    expect(bg.color).toBe('aB12fF');
    bg.color = undefined;
    expect(bg.color).toBeUndefined();
    expect(bg.followMasterBackground).toBe(true);

    bg.color = '123456';
    expect(bg.color).toBe('123456');
    bg.color = '';
    expect(bg.color).toBeUndefined();
    expect(bg.followMasterBackground).toBe(true);
  });
});
