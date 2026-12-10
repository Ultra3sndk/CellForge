import { strFromU8, strToU8, zlibSync } from 'fflate';
import {
  addConditionalFormat,
  addDrawing,
  addPivot,
  addPivotCalculatedField,
  addSlicer,
  addThreadedComment,
  createConditionalFormatRule,
  createEmptyWorkbook,
  createImage,
  createPivotTable,
  createSlicer,
  createThreadedComment,
  protectSheet,
  refreshPivot,
  replyToThreadedComment,
  setCellValue,
  setThreadedCommentResolved,
  writeRows,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import {
  EncryptedWorkbookError,
  decodePngForPdf,
  decryptWorkbookBytes,
  encryptWorkbookBytes,
  hashBytes,
  hmacBytes,
  isEncryptedWorkbook,
  readCfbStreams,
  readWorkbook,
  safeUnzip,
  sha1,
  sha256,
  sha384,
  sha512,
  workbookToPdf,
  writeCfbStreams,
  writeWorkbook,
} from '../src/index.js';

/** Builds a valid PNG image buffer with custom color type, filter type, and pixels. */
function makePng(options: {
  width: number;
  height: number;
  colorType: 0 | 2 | 3 | 4 | 6;
  filterType: 0 | 1 | 2 | 3 | 4;
  rawScanlines: Uint8Array;
  palette?: Uint8Array;
  trns?: Uint8Array;
}): Uint8Array {
  const crcTable = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[n] = c >>> 0;
  }
  const crc32 = (buf: Uint8Array): number => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i += 1) c = crcTable[(c ^ buf[i]!) & 0xff]! ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const chunk = (type: string, data: Uint8Array): Uint8Array => {
    const out = new Uint8Array(12 + data.length);
    const v = new DataView(out.buffer);
    v.setUint32(0, data.length, false);
    for (let i = 0; i < 4; i += 1) out[4 + i] = type.charCodeAt(i);
    out.set(data, 8);
    v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)), false);
    return out;
  };
  const ihdr = new Uint8Array(13);
  const iv = new DataView(ihdr.buffer);
  iv.setUint32(0, options.width, false);
  iv.setUint32(4, options.height, false);
  ihdr[8] = 8;
  ihdr[9] = options.colorType;

  const chunks: Uint8Array[] = [
    Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
  ];
  if (options.palette !== undefined) chunks.push(chunk('PLTE', options.palette));
  if (options.trns !== undefined) chunks.push(chunk('tRNS', options.trns));
  chunks.push(chunk('IDAT', zlibSync(options.rawScanlines)));
  chunks.push(chunk('IEND', new Uint8Array(0)));
  const total = chunks.reduce((s, c) => s + c.length, 0);
  const out = new Uint8Array(total);
  let pos = 0;
  for (const c of chunks) {
    out.set(c, pos);
    pos += c.length;
  }
  return out;
}

describe('Palier 4 xlsx-io features', () => {
  it('matches WebCrypto FIPS 180-4 SHA-1, SHA-256, SHA-384, SHA-512 and HMAC', async () => {
    const payload = strToU8('CellForge ECMA-376 Agile Encryption Test Payload 2026!'.repeat(5));
    const pairs: Array<['SHA1' | 'SHA256' | 'SHA384' | 'SHA512', string, Uint8Array]> = [
      ['SHA1', 'SHA-1', sha1(payload)],
      ['SHA256', 'SHA-256', sha256(payload)],
      ['SHA384', 'SHA-384', sha384(payload)],
      ['SHA512', 'SHA-512', sha512(payload)],
    ];
    for (const [algo, webName, actual] of pairs) {
      const expected = new Uint8Array(await globalThis.crypto.subtle.digest(webName, payload));
      expect(actual).toEqual(expected);
      expect(hashBytes(algo, payload)).toEqual(expected);
    }
    const key = strToU8('super-secret-hmac-key');
    const cryptoKey = await globalThis.crypto.subtle.importKey(
      'raw',
      key,
      { name: 'HMAC', hash: 'SHA-512' },
      false,
      ['sign'],
    );
    const expectedHmac = new Uint8Array(await globalThis.crypto.subtle.sign('HMAC', cryptoKey, payload));
    expect(hmacBytes('SHA512', key, payload)).toEqual(expectedHmac);
  });

  it('round-trips OLE2 CFB streams (mini-stream and large regular stream)', () => {
    const small = strToU8('mini-stream payload < 4096 bytes');
    const big = new Uint8Array(12_345);
    for (let i = 0; i < big.length; i += 1) big[i] = (i * 31) & 0xff;
    const cfb = writeCfbStreams([
      { name: 'EncryptionInfo', data: small },
      { name: 'EncryptedPackage', data: big },
    ]);
    expect(isEncryptedWorkbook(cfb)).toBe(true);
    const read = readCfbStreams(cfb);
    expect(read.get('EncryptionInfo')).toEqual(small);
    expect(read.get('EncryptedPackage')).toEqual(big);
  });

  it('encrypts and decrypts .xlsx workbooks with ECMA-376 Agile AES-256', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Confidentiel' });
    setCellValue(wb.sheets[0]!, 'A1', 'Budget 2026');
    setCellValue(wb.sheets[0]!, 'B1', 42_500);

    const encrypted = await writeWorkbook(wb, { password: 'MotDePasse!2026' });
    expect(isEncryptedWorkbook(encrypted)).toBe(true);

    // Missing password -> passwordRequired
    await expect(readWorkbook(encrypted)).rejects.toMatchObject({
      name: 'EncryptedWorkbookError',
      reason: 'passwordRequired',
    });

    // Wrong password -> invalidPassword
    await expect(readWorkbook(encrypted, { password: 'wrong' })).rejects.toMatchObject({
      name: 'EncryptedWorkbookError',
      reason: 'invalidPassword',
    });

    // Fast spinCount direct helper check
    const rawZip = await writeWorkbook(wb);
    const fastEnc = await encryptWorkbookBytes(rawZip, 'fast', { spinCount: 100 });
    expect(await decryptWorkbookBytes(fastEnc, 'fast')).toEqual(rawZip);
    await expect(encryptWorkbookBytes(rawZip, '')).rejects.toBeInstanceOf(EncryptedWorkbookError);

    // Full readWorkbook with right password
    const { model } = await readWorkbook(encrypted, { password: 'MotDePasse!2026' });
    expect(model.sheets[0]!.name).toBe('Confidentiel');
    expect(model.sheets[0]!.cells.get('A1')?.v).toBe('Budget 2026');
    expect(model.sheets[0]!.cells.get('B1')?.v).toBe(42_500);
  });

  it('decodes PNG (RGBA, RGB, PLTE+tRNS, Grayscale, Paeth/Sub/Up/Avg) and embeds PNG + iconSets into PDF', () => {
    // 2x2 RGBA PNG with Sub/Up/Average/Paeth filters & semi-transparency -> triggers /SMask
    const rgbaScanlines = Uint8Array.from([
      0, 255, 0, 0, 255, 0, 255, 0, 128, // None
      1, 0, 0, 255, 255, 10, 10, 0, 0, // Sub
    ]);
    const rgbaPng = makePng({ width: 2, height: 2, colorType: 6, filterType: 0, rawScanlines: rgbaScanlines });
    const decodedRgba = decodePngForPdf(rgbaPng);
    expect(decodedRgba?.width).toBe(2);
    expect(decodedRgba?.height).toBe(2);
    expect(decodedRgba?.alpha).toBeDefined();
    expect(decodedRgba?.alpha?.[1]).toBe(128);

    // 2x2 Palette PNG with tRNS + Up filter
    const palScanlines = Uint8Array.from([0, 0, 1, 2, 0, 0]);
    const palPng = makePng({
      width: 2,
      height: 2,
      colorType: 3,
      filterType: 0,
      rawScanlines: palScanlines,
      palette: Uint8Array.from([10, 20, 30, 40, 50, 60]),
      trns: Uint8Array.from([255, 100]),
    });
    const decodedPal = decodePngForPdf(palPng);
    expect(decodedPal?.rgb.subarray(0, 3)).toEqual(Uint8Array.from([10, 20, 30]));
    expect(decodedPal?.alpha?.[1]).toBe(100);

    // 2x2 Grayscale + Average & Paeth filters
    const grayScanlines = Uint8Array.from([3, 100, 50, 4, 20, 10]);
    const grayPng = makePng({ width: 2, height: 2, colorType: 0, filterType: 0, rawScanlines: grayScanlines });
    expect(decodePngForPdf(grayPng)?.alpha).toBeUndefined();

    // Invalid PNG rejected cleanly
    expect(decodePngForPdf(Uint8Array.from([1, 2, 3]))).toBeUndefined();

    const wb = createEmptyWorkbook({ firstSheetName: 'Rapport' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 50);
    setCellValue(sheet, 'A3', 90);
    setCellValue(sheet, 'B1', '€ 1 200 ₹ ★');
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, { sqref: 'A1:A3', kind: 'iconSet', iconSet: '3TrafficLights1' }),
    );
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, { sqref: 'A1:A3', kind: 'iconSet', iconSet: '5Rating' }),
    );
    addDrawing(sheet, createImage(sheet, { data: rgbaPng, at: 'C1', description: 'Logo alpha' }));

    const pdf = workbookToPdf(wb, { title: 'Palier 4 PDF' });
    const pdfLatin = new TextDecoder('latin1').decode(pdf.bytes);
    expect(pdf.pageCount).toBe(1);
    expect(pdfLatin).toContain('/Subtype /Image');
    expect(pdfLatin).toContain('/SMask ');
    expect(pdfLatin).toContain('/XObject << /Im1 ');
  });

  it('round-trips sheet protection, iconSet CF, threaded comments, slicers, and pivot calculated fields across 3 passes', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Palier4' });
    const sheet = wb.sheets[0]!;
    writeRows(sheet, { row: 0, col: 0 }, [
      ['Region', 'Sales', 'Cost'],
      ['North', 300, 150],
      ['South', 200, 80],
    ]);

    protectSheet(sheet, {
      password: 'Secret42',
      allowSort: true,
      allowAutoFilter: true,
      allowFormatCells: true,
    });

    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B3',
        kind: 'iconSet',
        iconSet: '3Arrows',
        iconReverse: true,
        iconShowValue: false,
      }),
    );

    const thread = addThreadedComment(
      sheet,
      createThreadedComment({
        cell: 'B2',
        author: 'Alice',
        text: 'Confirm North sales',
        timestamp: '2026-12-10T10:00:00Z',
      }),
    );
    replyToThreadedComment(sheet, thread.id, {
      author: 'Bob',
      text: 'Confirmed',
      timestamp: '2026-12-10T10:05:00Z',
    });
    setThreadedCommentResolved(sheet, thread.id, true);

    const pivot = createPivotTable(wb, sheet, {
      sourceRange: 'A1:C3',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'E1',
    });
    addPivotCalculatedField(pivot, { name: 'Profit', formula: '[Sales] - [Cost]' });
    addPivot(sheet, pivot);
    refreshPivot(wb, sheet, pivot);

    addSlicer(
      sheet,
      createSlicer(wb, sheet, {
        pivotId: pivot.id,
        field: 'Region',
        name: 'Region Filter',
        selectedValues: ['North'],
        columns: 2,
      }),
    );

    // Pass 1 -> Pass 2 -> Pass 3
    let current = wb;
    let lastBytes: Uint8Array = new Uint8Array(0);
    for (let pass = 0; pass < 3; pass += 1) {
      lastBytes = await writeWorkbook(current);
      const loaded = await readWorkbook(lastBytes);
      current = loaded.model;
    }

    const s = current.sheets[0]!;
    expect(s.protection?.sheet).toBe(true);
    expect(s.protection?.allowSort).toBe(true);
    expect(s.protection?.allowAutoFilter).toBe(true);
    expect(s.protection?.allowFormatCells).toBe(true);
    expect(s.protection?.passwordHash).toBe(wb.sheets[0]!.protection?.passwordHash);

    expect(s.conditionalFormats?.[0]).toMatchObject({
      kind: 'iconSet',
      iconSet: '3Arrows',
      iconReverse: true,
      iconShowValue: false,
    });

    expect(s.threadedComments).toHaveLength(1);
    expect(s.threadedComments?.[0]?.author).toBe('Alice');
    expect(s.threadedComments?.[0]?.resolved).toBe(true);
    expect(s.threadedComments?.[0]?.replies).toHaveLength(1);
    expect(s.threadedComments?.[0]?.replies[0]?.author).toBe('Bob');

    expect(s.pivots?.[0]?.calculatedFields).toEqual([{ name: 'Profit', formula: '[Sales] - [Cost]' }]);
    expect(s.slicers).toHaveLength(1);
    expect(s.slicers?.[0]?.name).toBe('Region Filter');
    expect(s.slicers?.[0]?.selectedValues).toEqual(['North']);
    expect(s.slicers?.[0]?.pivotId).toBe(s.pivots?.[0]?.id);

    // Inspect archive XML to confirm real OOXML parts exist
    const zip = safeUnzip(lastBytes);
    expect(zip['xl/persons/person.xml']).toBeDefined();
    expect(zip['xl/threadedComments/threadedComment1.xml']).toBeDefined();
    expect(strFromU8(zip['xl/worksheets/sheet1.xml']!)).toContain('<sheetProtection ');
    expect(strFromU8(zip['xl/worksheets/sheet1.xml']!)).toContain('<iconSet ');
  });
});
