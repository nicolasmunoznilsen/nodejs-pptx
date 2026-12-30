import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { Presentation, verticalAnchorFromOoxml, verticalAnchorToOoxml } from '../src/index.js';

async function slideXml(source: Presentation | Buffer): Promise<string> {
  const zip = await JSZip.loadAsync(source instanceof Presentation ? await source.toBuffer() : source);
  return zip.file('ppt/slides/slide1.xml')!.async('string');
}

describe('local vertical anchor checks', () => {
  it('maps, creates, reads, edits, and clears anchors', async () => {
    expect(verticalAnchorToOoxml('top')).toBe('t');
    expect(verticalAnchorToOoxml('middle')).toBe('ctr');
    expect(verticalAnchorToOoxml('bottom')).toBe('b');
    expect(verticalAnchorFromOoxml('ctr')).toBe('middle');
    const pptx = Presentation.create();
    const slide = pptx.slides.add();
    const created = slide.addTextBox('anchor', { name: 'Box', verticalAnchor: 'top' });
    expect(created.verticalAnchor).toBe('top');
    const frame = slide.shapes.findByName('Box')!.textFrame;
    expect(frame.verticalAnchor).toBe('top');
    expect(await slideXml(pptx)).toContain('anchor="t"');
    frame.verticalAnchor = 'middle';
    expect(frame.verticalAnchor).toBe('middle');
    expect(slide.getTextBoxes()[0].verticalAnchor).toBe('middle');
    expect(await slideXml(pptx)).toContain('anchor="ctr"');
    frame.verticalAnchor = undefined;
    expect(frame.verticalAnchor).toBeUndefined();
    expect(await slideXml(pptx)).not.toContain('anchor=');
  });

  it('rejects invalid values without mutation and preserves unknown OOXML', async () => {
    const pptx = Presentation.create();
    const slide = pptx.slides.add();
    slide.addTextBox('external', { name: 'External' });
    const zip = await JSZip.loadAsync(await pptx.toBuffer());
    let xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    xml = xml.replace(/<a:bodyPr[^>]*\/>/, '<a:bodyPr wrap="square" anchor="future" rtlCol="0"><a:normAutofit/></a:bodyPr>');
    zip.file('ppt/slides/slide1.xml', xml);
    const opened = await Presentation.open(await zip.generateAsync({ type: 'nodebuffer' }));
    const openedSlide = opened.slides.get(0);
    const frame = openedSlide.shapes.findByName('External')!.textFrame;
    expect(frame.verticalAnchor).toBeUndefined();
    const before = await slideXml(opened);
    expect(() => { frame.verticalAnchor = 'center' as never; }).toThrow(TypeError);
    expect(() => { frame.verticalAnchor = null as never; }).toThrow(TypeError);
    expect(() => openedSlide.addTextBox('bad', { verticalAnchor: 'center' as never })).toThrow(TypeError);
    expect(await slideXml(opened)).toBe(before);
    expect(openedSlide.dirty).toBe(false);
    expect(before).toContain('anchor="future"');
    expect(before).toContain('rtlCol="0"');
    expect(before).toContain('<a:normAutofit/>');
  });

  it('keeps no-op writes clean and round-trips foreign bodyPr markup', async () => {
    const pptx = Presentation.create();
    const slide = pptx.slides.add();
    slide.addTextBox('round trip', { name: 'Box', verticalAnchor: 'middle', alignment: 'center', marginLeft: 0.25, marginTop: 0.5 });
    const before = await pptx.toBuffer();
    const opened = await Presentation.open(before);
    const openedSlide = opened.slides.get(0);
    const frame = openedSlide.shapes.findByName('Box')!.textFrame;
    expect(frame.verticalAnchor).toBe('middle');
    frame.verticalAnchor = 'middle';
    expect(openedSlide.dirty).toBe(false);
    expect(await opened.toBuffer()).toEqual(before);
    const zip = await JSZip.loadAsync(before);
    let xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    xml = xml.replace(/<a:bodyPr([^>]*)\/>/, '<a:bodyPr$1 rtlCol="0"><a:normAutofit/></a:bodyPr>');
    zip.file('ppt/slides/slide1.xml', xml);
    const withForeign = await Presentation.open(await zip.generateAsync({ type: 'nodebuffer' }));
    const foreignFrame = withForeign.slides.get(0).shapes.findByName('Box')!.textFrame;
    foreignFrame.verticalAnchor = 'bottom';
    const output = await slideXml(withForeign);
    expect(output).toContain('anchor="b"');
    expect(output).toContain('rtlCol="0"');
    expect(output).toContain('<a:normAutofit/>');
    expect(output).toContain('lIns="228600"');
    expect(output).toContain('tIns="457200"');
    expect(output).toContain('algn="ctr"');
    const reopened = await Presentation.open(await withForeign.toBuffer());
    expect(reopened.slides.get(0).getTextBoxes()[0]).toMatchObject({ verticalAnchor: 'bottom', alignment: 'center', marginLeft: 0.25, marginTop: 0.5 });
  });
});
