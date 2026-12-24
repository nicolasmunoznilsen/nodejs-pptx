import JSZip from 'jszip';
import { deflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { Presentation } from '../src/index.js';
import { validatePictureGeometry } from '../src/shapes/picture.js';
import { EMU_PER_INCH } from '../src/ooxml/constants.js';

/** Minimal valid PNG with a given pixel size, matching the fixtures in test/picture.test.ts. */
function png(width: number, height: number): Buffer {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; ihdr[9] = 2;
  const raw = Buffer.alloc(height * (1 + width * 3));
  for (let row = 0; row < height; row += 1) raw[row * (1 + width * 3)] = 0;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

function chunk(type: string, data: Buffer): Buffer {
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length, 0);
  const body = Buffer.concat([Buffer.from(type, 'ascii'), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body), 0);
  return Buffer.concat([length, body, crc]);
}

function crc32(data: Buffer): number {
  let crc = -1;
  for (const byte of data) {
    crc ^= byte;
    for (let i = 0; i < 8; i += 1) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
  }
  return ~crc >>> 0;
}

/** Every entry of a package buffer as raw bytes, so a later snapshot can be compared byte for byte. */
async function snapshot(buffer: Buffer): Promise<Map<string, Buffer>> {
  const zip = await JSZip.loadAsync(buffer);
  const entries = new Map<string, Buffer>();
  for (const name of Object.keys(zip.files).sort()) {
    const file = zip.files[name];
    if (file.dir) continue;
    entries.set(name, await file.async('nodebuffer'));
  }
  return entries;
}

function expectIdentical(before: Map<string, Buffer>, after: Map<string, Buffer>): void {
  expect([...after.keys()]).toEqual([...before.keys()]);
  for (const [name, bytes] of before) {
    const current = after.get(name);
    expect(current, name).toBeDefined();
    expect(current!.equals(bytes), name).toBe(true);
  }
}

/** One inch is 914400 EMU; these inch values are chosen so their EMU rounding is exact. */
const HALF_EMU_INCHES = 0.5 / EMU_PER_INCH;
const ONE_EMU_INCHES = 1 / EMU_PER_INCH;

describe('issue #41: dimensions whose EMU rounds to zero are rejected', () => {
  it('rejects tiny positive widths and heights naming the offending field', () => {
    expect(Math.round(1e-9 * EMU_PER_INCH)).toBe(0);
    expect(Math.round(Number.MIN_VALUE * EMU_PER_INCH)).toBe(0);
    expect(() => validatePictureGeometry({ width: 1e-9 })).toThrow(TypeError);
    expect(() => validatePictureGeometry({ width: 1e-9 }))
      .toThrow(/^Invalid picture width: expected a finite number greater than 0 whose rounded EMU value is at least 1, got 1e-9\./);
    expect(() => validatePictureGeometry({ height: 1e-9 })).toThrow(/^Invalid picture height: .*got 1e-9\./);
    expect(() => validatePictureGeometry({ width: Number.MIN_VALUE })).toThrow(/^Invalid picture width: /);
    expect(() => validatePictureGeometry({ height: Number.MIN_VALUE })).toThrow(/^Invalid picture height: /);
  });

  it('rejects below the 0.5 EMU rounding threshold and accepts values that round to 1 EMU', () => {
    // Below the threshold: 0.49 EMU rounds to 0 and must be rejected.
    expect(Math.round(0.49 / EMU_PER_INCH * EMU_PER_INCH)).toBe(0);
    expect(() => validatePictureGeometry({ width: 0.49 / EMU_PER_INCH })).toThrow(/^Invalid picture width: /);
    expect(() => validatePictureGeometry({ height: 0.49 / EMU_PER_INCH })).toThrow(/^Invalid picture height: /);
    // At the threshold: 0.5 EMU rounds up to 1 and must be accepted.
    expect(Math.round(HALF_EMU_INCHES * EMU_PER_INCH)).toBe(1);
    expect(() => validatePictureGeometry({ width: HALF_EMU_INCHES })).not.toThrow();
    expect(() => validatePictureGeometry({ height: HALF_EMU_INCHES })).not.toThrow();
    // Unambiguously above the threshold: 1 EMU and 1e-6 inches both round to at least 1.
    expect(Math.round(ONE_EMU_INCHES * EMU_PER_INCH)).toBe(1);
    expect(Math.round(1e-6 * EMU_PER_INCH)).toBe(1);
    expect(() => validatePictureGeometry({ width: ONE_EMU_INCHES, height: 1e-6 })).not.toThrow();
  });
});

describe('issue #41: previous validatePictureGeometry checks are unchanged', () => {
  it('still rejects non-numbers, null, NaN, infinities, non-positive and non-representable values', () => {
    expect(() => validatePictureGeometry({ x: '1' as unknown as number })).toThrow(/^Invalid picture x: expected a finite number, got "1"\./);
    expect(() => validatePictureGeometry({ x: null as unknown as number })).toThrow(/^Invalid picture x: expected a finite number, got null\./);
    expect(() => validatePictureGeometry({ y: NaN })).toThrow(/^Invalid picture y: expected a finite number, got NaN\./);
    expect(() => validatePictureGeometry({ x: Infinity })).toThrow(/^Invalid picture x: expected a finite number, got Infinity\./);
    expect(() => validatePictureGeometry({ y: -Infinity })).toThrow(/^Invalid picture y: expected a finite number, got -Infinity\./);
    expect(() => validatePictureGeometry({ width: 0 })).toThrow(/^Invalid picture width: expected a finite number greater than 0, got 0\./);
    expect(() => validatePictureGeometry({ height: -3 })).toThrow(/^Invalid picture height: expected a finite number greater than 0, got -3\./);
    expect(() => validatePictureGeometry({ width: 1e13 })).toThrow(/^Invalid picture width: expected a finite number greater than 0 whose EMU value is a safe integer/);
    expect(() => validatePictureGeometry({ x: 1e300 })).toThrow(/^Invalid picture x: /);
  });

  it('still accepts absent options, zero and negative positions, and normal sizes', () => {
    expect(() => validatePictureGeometry()).not.toThrow();
    expect(() => validatePictureGeometry({})).not.toThrow();
    expect(() => validatePictureGeometry({ x: 0, y: 0, width: 0.001, height: 1e6 })).not.toThrow();
    expect(() => validatePictureGeometry({ x: -12.5, y: -0.25 })).not.toThrow();
    expect(() => validatePictureGeometry({ x: 2, y: 3, width: 4, height: 3 })).not.toThrow();
  });

  it('keeps x=0, y=0 and small negative positions legal even when their EMU rounds to 0', () => {
    expect(Math.round(1e-9 * EMU_PER_INCH)).toBe(0);
    expect(() => validatePictureGeometry({ x: 0, y: 0 })).not.toThrow();
    expect(() => validatePictureGeometry({ x: 1e-9, y: 1e-9 })).not.toThrow();
    expect(() => validatePictureGeometry({ x: -1e-9, y: -1e-9 })).not.toThrow();
    expect(() => validatePictureGeometry({ x: -0.25, y: 0 })).not.toThrow();
  });
});

describe('issue #41: addPicture rejects zero-EMU dimensions before touching the package', () => {
  it('leaves media, slide rels, [Content_Types].xml and spTree byte-identical', async () => {
    const pptx = Presentation.create();
    const slide = pptx.slides.add();
    slide.addTextBox('keep me', { name: 'Caption' });
    const before = await snapshot(await pptx.toBuffer());

    const invalid: Array<Record<string, unknown>> = [
      { width: 1e-9 },
      { height: 1e-9 },
      { width: Number.MIN_VALUE },
      { height: Number.MIN_VALUE },
      { width: 0.49 / EMU_PER_INCH },
      { height: 0.49 / EMU_PER_INCH },
    ];
    for (const options of invalid) {
      expect(() => slide.addPicture(png(96, 48), options as never), JSON.stringify(options)).toThrow(TypeError);
      expect(() => slide.addPicture(png(96, 48), options as never), JSON.stringify(options))
        .toThrow(/^Invalid picture (width|height): /);
    }

    const after = await snapshot(await pptx.toBuffer());
    expectIdentical(before, after);
    expect([...after.keys()].filter(name => name.startsWith('ppt/media/'))).toEqual([]);
    expect((after.get('[Content_Types].xml') ?? Buffer.alloc(0)).toString())
      .not.toMatch(/image\/(png|jpeg)/);
    expect((after.get('ppt/slides/_rels/slide1.xml.rels') ?? Buffer.alloc(0)).toString())
      .not.toContain('/image');
    const slideXml = (after.get('ppt/slides/slide1.xml') ?? Buffer.alloc(0)).toString();
    expect(slideXml).not.toContain('<p:pic>');
    expect(slideXml).toContain('keep me');
    expect(slide.getPictures()).toHaveLength(0);
    expect(slide.shapes.all.map(shape => shape.type)).toEqual(['textBox']);
  });

  it('keeps natural sizes, normal PNG/JPEG insertions and the toBuffer/open round-trip working', async () => {
    const pptx = Presentation.create();
    const slide = pptx.slides.add();

    // Rejected zero-EMU attempts must not disturb later valid insertions.
    expect(() => slide.addPicture(png(96, 48), { width: 1e-9 })).toThrow(/^Invalid picture width: /);

    // Omitted width/height keep the natural image size.
    const natural = slide.addPicture(png(96, 48));
    expect(natural.width).toBeCloseTo(1, 6);
    expect(natural.height).toBeCloseTo(0.5, 6);

    // Explicit normal dimensions still work, including the smallest accepted size (1 EMU).
    const sized = slide.addPicture(png(32, 16), { x: 2, y: 3, width: ONE_EMU_INCHES, height: ONE_EMU_INCHES });
    expect(sized).toMatchObject({ x: 2, y: 3, width: ONE_EMU_INCHES, height: ONE_EMU_INCHES });

    const zip = await JSZip.loadAsync(await pptx.toBuffer());
    const slideXml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect(slideXml).toContain('<a:ext cx="914400" cy="457200"/>');
    expect(slideXml).toContain('<a:ext cx="1" cy="1"/>');

    const reopened = await Presentation.open(await pptx.toBuffer());
    const pictures = reopened.slides.get(0).getPictures();
    expect(pictures).toHaveLength(2);
    expect(pictures[0]).toMatchObject({ width: 1, height: 0.5 });
    expect(pictures[1]).toMatchObject({ x: 2, y: 3, width: ONE_EMU_INCHES, height: ONE_EMU_INCHES });
  });
});
