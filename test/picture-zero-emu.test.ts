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

/** Minimal valid JPEG with a given pixel size, matching the fixture in test/picture.test.ts. */
function jpeg(width: number, height: number): Buffer {
  const sof = Buffer.alloc(17);
  sof[0] = 8; sof.writeUInt16BE(height, 1); sof.writeUInt16BE(width, 3); sof[5] = 3;
  for (let component = 0; component < 3; component += 1) {
    sof[6 + component * 3] = component + 1;
    sof[7 + component * 3] = component === 0 ? 0x22 : 0x11;
    sof[8 + component * 3] = component === 0 ? 0 : 1;
  }
  const app0 = Buffer.concat([Buffer.from('JFIF\0', 'ascii'), Buffer.alloc(9)]);
  return Buffer.concat([
    Buffer.from([0xff, 0xd8, 0xff]),
    Buffer.from([0xe0, 0x00, 0x10]), app0,
    Buffer.from([0xff, 0xc0, 0x00, sof.length + 2]), sof,
    Buffer.from([0xff, 0xd9]),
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

describe('issue #41: positive width/height that round to zero EMU are rejected', () => {
  it('rejects width: 1e-9 and height: 1e-9 with an error naming the invalid field', () => {
    // Positive but rounds to 0 EMU: Math.round(1e-9 * 914400) === 0.
    expect(Math.round(1e-9 * EMU_PER_INCH)).toBe(0);
    expect(() => validatePictureGeometry({ width: 1e-9 })).toThrow(TypeError);
    expect(() => validatePictureGeometry({ width: 1e-9 })).toThrow(/width/);
    expect(() => validatePictureGeometry({ height: 1e-9 })).toThrow(TypeError);
    expect(() => validatePictureGeometry({ height: 1e-9 })).toThrow(/height/);
  });

  it('rejects Number.MIN_VALUE for width and height', () => {
    // Number.MIN_VALUE is positive but its EMU product rounds to 0.
    expect(Number.MIN_VALUE).toBeGreaterThan(0);
    expect(Math.round(Number.MIN_VALUE * EMU_PER_INCH)).toBe(0);
    expect(() => validatePictureGeometry({ width: Number.MIN_VALUE })).toThrow(TypeError);
    expect(() => validatePictureGeometry({ width: Number.MIN_VALUE })).toThrow(/width/);
    expect(() => validatePictureGeometry({ height: Number.MIN_VALUE })).toThrow(TypeError);
    expect(() => validatePictureGeometry({ height: Number.MIN_VALUE })).toThrow(/height/);
  });

  it('rejects inches below the 1-EMU rounding threshold and accepts values that round to 1 EMU', () => {
    // Threshold documented without float ambiguity: 0.4/914400 rounds to 0 EMU (reject),
    // 0.5/914400 and 0.75/914400 round to 1 EMU (accept).
    expect(Math.round((0.4 / EMU_PER_INCH) * EMU_PER_INCH)).toBe(0);
    expect(Math.round((0.5 / EMU_PER_INCH) * EMU_PER_INCH)).toBe(1);
    expect(Math.round((0.75 / EMU_PER_INCH) * EMU_PER_INCH)).toBe(1);
    expect(() => validatePictureGeometry({ width: 0.4 / EMU_PER_INCH })).toThrow(TypeError);
    expect(() => validatePictureGeometry({ width: 0.4 / EMU_PER_INCH })).toThrow(/width/);
    expect(() => validatePictureGeometry({ height: 0.4 / EMU_PER_INCH })).toThrow(TypeError);
    expect(() => validatePictureGeometry({ height: 0.4 / EMU_PER_INCH })).toThrow(/height/);
    expect(() => validatePictureGeometry({ width: 0.5 / EMU_PER_INCH })).not.toThrow();
    expect(() => validatePictureGeometry({ width: 0.75 / EMU_PER_INCH })).not.toThrow();
    expect(() => validatePictureGeometry({ height: 0.5 / EMU_PER_INCH })).not.toThrow();
    expect(() => validatePictureGeometry({ height: 0.75 / EMU_PER_INCH })).not.toThrow();
  });

  it('rejects zero-EMU dimensions through Slide.addPicture before touching the package', () => {
    const slide = Presentation.create().slides.add();
    expect(() => slide.addPicture(png(16, 8), { width: 1e-9 })).toThrow(TypeError);
    expect(() => slide.addPicture(png(16, 8), { width: 1e-9 })).toThrow(/width/);
    expect(() => slide.addPicture(png(16, 8), { height: Number.MIN_VALUE })).toThrow(TypeError);
    expect(() => slide.addPicture(png(16, 8), { height: Number.MIN_VALUE })).toThrow(/height/);
  });
});

describe('issue #41: zero and negative positions remain valid', () => {
  it('accepts x: 0 and y: 0', () => {
    expect(() => validatePictureGeometry({ x: 0 })).not.toThrow();
    expect(() => validatePictureGeometry({ y: 0 })).not.toThrow();
    expect(() => validatePictureGeometry({ x: 0, y: 0 })).not.toThrow();
  });

  it('accepts small negative positions even when they round to zero EMU', () => {
    // The EMU > 0 restriction applies ONLY to width and height, never to x/y.
    expect(Math.round((-0.4 / EMU_PER_INCH) * EMU_PER_INCH)).toBe(-0);
    expect(() => validatePictureGeometry({ x: -0.4 / EMU_PER_INCH })).not.toThrow();
    expect(() => validatePictureGeometry({ y: -1e-9 })).not.toThrow();
    expect(() => validatePictureGeometry({ x: -1, y: -2 })).not.toThrow();
  });

  it('inserts a picture at x: 0, y: 0 end to end', () => {
    const slide = Presentation.create().slides.add();
    const info = slide.addPicture(png(8, 8), { x: 0, y: 0 });
    expect(info.x).toBe(0);
    expect(info.y).toBe(0);
  });
});

describe('issue #41: a failed validation does not modify the PPTX package', () => {
  it('leaves media parts, slide XML, relationships, content types and picture count untouched, and the package still round-trips', async () => {
    const pptx = Presentation.create();
    const slide = pptx.slides.add();
    slide.addPicture(png(16, 8), { name: 'Existing' });
    const before = await snapshot(await pptx.toBuffer());
    const picturesBefore = slide.getPictures().length;

    expect(() => slide.addPicture(png(16, 8), { width: 1e-9 })).toThrow(TypeError);
    expect(() => slide.addPicture(png(16, 8), { height: Number.MIN_VALUE })).toThrow(TypeError);
    expect(() => slide.addPicture(png(16, 8), { width: 0.4 / EMU_PER_INCH })).toThrow(TypeError);

    const after = await snapshot(await pptx.toBuffer());
    expectIdentical(before, after);
    expect(slide.getPictures().length).toBe(picturesBefore);

    // The untouched package still opens and keeps its single picture.
    const reopened = await Presentation.open(await pptx.toBuffer());
    expect(reopened.slides.get(0).getPictures()).toHaveLength(picturesBefore);
  });
});

describe('issue #41: normal PNG and JPEG insertion is preserved', () => {
  it('inserts PNG and JPEG with explicit positive dimensions', () => {
    const pngSlide = Presentation.create().slides.add();
    const pngInfo = pngSlide.addPicture(png(96, 48), { x: 1, y: 2, width: 3, height: 1.5, name: 'Logo' });
    expect(pngInfo).toMatchObject({ name: 'Logo', fileName: 'ppt/media/image1.png', contentType: 'image/png', format: 'png' });
    expect(pngInfo.width).toBe(3);
    expect(pngInfo.height).toBe(1.5);
    const jpgSlide = Presentation.create().slides.add();
    const jpgInfo = jpgSlide.addPicture(jpeg(300, 150), { width: 2, height: 1, name: 'Photo' });
    expect(jpgInfo).toMatchObject({ name: 'Photo', fileName: 'ppt/media/image1.jpg', contentType: 'image/jpeg', format: 'jpeg' });
    expect(jpgInfo.width).toBe(2);
    expect(jpgInfo.height).toBe(1);
  });

  it('keeps natural sizes when width/height are omitted', () => {
    const slide = Presentation.create().slides.add();
    const info = slide.addPicture(png(96, 48));
    expect(info.width).toBeCloseTo(1, 6);
    expect(info.height).toBeCloseTo(0.5, 6);
    const jpg = slide.addPicture(jpeg(300, 150), { name: 'Photo' });
    expect(jpg.width).toBeCloseTo(300 / 96, 6);
    expect(jpg.height).toBeCloseTo(150 / 96, 6);
  });
});
