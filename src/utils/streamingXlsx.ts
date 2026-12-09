import {Inflate} from 'fflate';
import {
  buildSearchIndex,
  detectColumnKind,
  type CellValue,
  type ColumnKind,
  type ParsedSheetView,
  type SliceableSource,
} from './excelParser';

interface ZipEntry {
  name: string;
  compression: number;
  compressedSize: number;
  uncompressedSize: number;
  localHeaderOffset: number;
}

const STREAM_CHUNK_SIZE = 256 * 1024;
const BUILTIN_DATE_FMT_IDS = new Set([
  14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51,
  52, 53, 54, 55, 56, 57, 58,
]);

function yieldToMain(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

async function readSliceArrayBuffer(
  blob: SliceableSource | Blob,
  start: number,
  end: number
): Promise<ArrayBuffer> {
  const slice = blob.slice(start, end);
  if (typeof slice.arrayBuffer === 'function') {
    try {
      const buf = await slice.arrayBuffer();
      if (buf.byteLength > 0 || end <= start) {
        return buf;
      }
    } catch {
      // Fallback to FileReader for iOS File Provider handles
    }
  }
  return new Promise((resolve, reject) => {
    if (typeof FileReader === 'undefined' || !(slice instanceof Blob)) {
      reject(new Error('FileReader unavailable'));
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      if (reader.result instanceof ArrayBuffer) {
        resolve(reader.result);
      } else {
        reject(new Error('Failed to read slice'));
      }
    };
    reader.onerror = () => reject(reader.error ?? new Error('Failed to read slice'));
    reader.readAsArrayBuffer(slice);
  });
}

function decodeXmlEntities(str: string): string {
  if (!str.includes('&')) return str;
  return str.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, entity: string) => {
    switch (entity) {
      case 'amp':
        return '&';
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
      default: {
        const cp =
          entity[1] === 'x' || entity[1] === 'X'
            ? parseInt(entity.slice(2), 16)
            : parseInt(entity.slice(1), 10);
        if (!Number.isFinite(cp) || cp <= 0) return '';
        try {
          return String.fromCodePoint(cp);
        } catch {
          return '';
        }
      }
    }
  });
}

const attrRegexCache = new Map<string, RegExp>();

function extractAttr(tag: string, attrName: string): string | null {
  let re = attrRegexCache.get(attrName);
  if (!re) {
    re = new RegExp(`(?:^|\\s)(?:\\w+:)?${attrName}=(["'])([^"']*)\\1`);
    attrRegexCache.set(attrName, re);
  }
  const match = tag.match(re);
  if (!match) return null;
  const raw = match[2];
  return raw.includes('&') ? decodeXmlEntities(raw) : raw;
}

function parseColIndex(ref: string): number {
  let col = 0;
  for (let i = 0; i < ref.length; i += 1) {
    const code = ref.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      col = col * 26 + (code - 64);
    } else if (code >= 97 && code <= 122) {
      col = col * 26 + (code - 96);
    } else {
      break;
    }
  }
  return col - 1;
}

async function readZipDirectory(file: SliceableSource | Blob): Promise<Map<string, ZipEntry> | null> {
  if (file.size < 22) return null;

  const tailLen = Math.min(file.size, 65557);
  const tailStart = file.size - tailLen;
  const tailBuf = await readSliceArrayBuffer(file, tailStart, file.size);
  const tailBytes = new Uint8Array(tailBuf);
  const tailView = new DataView(tailBuf);

  let eocdPos = -1;
  for (let i = tailBytes.length - 22; i >= 0; i -= 1) {
    if (
      tailBytes[i] === 0x50 &&
      tailBytes[i + 1] === 0x4b &&
      tailBytes[i + 2] === 0x05 &&
      tailBytes[i + 3] === 0x06
    ) {
      const commentLen = tailView.getUint16(i + 20, true);
      if (i + 22 + commentLen === tailBytes.length) {
        eocdPos = i;
        break;
      }
    }
  }
  if (eocdPos < 0) return null;

  const entryCount = tailView.getUint16(eocdPos + 10, true);
  const cdSize = tailView.getUint32(eocdPos + 12, true);
  const cdOffset = tailView.getUint32(eocdPos + 16, true);

  if (entryCount === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    return null;
  }
  if (cdOffset + cdSize > file.size) {
    return null;
  }

  const cdBuf = await readSliceArrayBuffer(file, cdOffset, cdOffset + cdSize);
  const cdView = new DataView(cdBuf);
  const cdBytes = new Uint8Array(cdBuf);
  const utf8 = new TextDecoder('utf-8');
  const entries = new Map<string, ZipEntry>();

  let offset = 0;
  for (let i = 0; i < entryCount && offset + 46 <= cdBytes.length; i += 1) {
    if (cdView.getUint32(offset, true) !== 0x02014b50) {
      return null;
    }
    const compression = cdView.getUint16(offset + 10, true);
    const compressedSize = cdView.getUint32(offset + 20, true);
    const uncompressedSize = cdView.getUint32(offset + 24, true);
    const nameLen = cdView.getUint16(offset + 28, true);
    const extraLen = cdView.getUint16(offset + 30, true);
    const commentLen = cdView.getUint16(offset + 32, true);
    const localHeaderOffset = cdView.getUint32(offset + 42, true);

    if (
      compressedSize === 0xffffffff ||
      uncompressedSize === 0xffffffff ||
      localHeaderOffset === 0xffffffff
    ) {
      return null;
    }

    const nameStart = offset + 46;
    const nameEnd = nameStart + nameLen;
    if (nameEnd > cdBytes.length) return null;

    const name = utf8.decode(cdBytes.subarray(nameStart, nameEnd));
    entries.set(name, {
      name,
      compression,
      compressedSize,
      uncompressedSize,
      localHeaderOffset,
    });
    offset = nameEnd + extraLen + commentLen;
  }

  return entries;
}

function findZipEntry(entries: Map<string, ZipEntry>, targetPath: string): ZipEntry | null {
  const exact = entries.get(targetPath);
  if (exact) return exact;
  const lower = targetPath.toLowerCase();
  for (const [key, entry] of entries) {
    if (key.toLowerCase() === lower) {
      return entry;
    }
  }
  return null;
}

async function streamZipEntry(
  file: SliceableSource | Blob,
  entry: ZipEntry,
  onChunk: (chunk: Uint8Array, isFinal: boolean) => Promise<void> | void
): Promise<void> {
  if (entry.compression !== 0 && entry.compression !== 8) {
    throw new Error(`Unsupported ZIP compression method: ${entry.compression}`);
  }

  const lfhBuf = await readSliceArrayBuffer(file, entry.localHeaderOffset, entry.localHeaderOffset + 30);
  const lfhView = new DataView(lfhBuf);
  if (lfhView.byteLength < 30 || lfhView.getUint32(0, true) !== 0x04034b50) {
    throw new Error('Invalid ZIP local file header');
  }

  const nameLen = lfhView.getUint16(26, true);
  const extraLen = lfhView.getUint16(28, true);
  const dataStart = entry.localHeaderOffset + 30 + nameLen + extraLen;
  const dataEnd = dataStart + entry.compressedSize;

  if (entry.compressedSize === 0) {
    await onChunk(new Uint8Array(0), true);
    return;
  }

  if (entry.compression === 0) {
    let pos = dataStart;
    while (pos < dataEnd) {
      const nextEnd = Math.min(pos + STREAM_CHUNK_SIZE, dataEnd);
      const buf = await readSliceArrayBuffer(file, pos, nextEnd);
      const isFinal = nextEnd >= dataEnd;
      await onChunk(new Uint8Array(buf), isFinal);
      pos = nextEnd;
    }
    return;
  }

  const pendingChunks: Array<{data: Uint8Array; final: boolean}> = [];
  const inflater = new Inflate((data, final) => {
    pendingChunks.push({data, final});
  });

  let pos = dataStart;
  while (pos < dataEnd) {
    const nextEnd = Math.min(pos + STREAM_CHUNK_SIZE, dataEnd);
    const buf = await readSliceArrayBuffer(file, pos, nextEnd);
    const isFinal = nextEnd >= dataEnd;
    inflater.push(new Uint8Array(buf), isFinal);
    pos = nextEnd;

    while (pendingChunks.length > 0) {
      const next = pendingChunks.shift()!;
      await onChunk(next.data, next.final);
    }
  }
}

async function readZipEntryText(file: SliceableSource | Blob, entry: ZipEntry): Promise<string> {
  const decoder = new TextDecoder('utf-8');
  let out = '';
  await streamZipEntry(file, entry, (chunk, final) => {
    out += decoder.decode(chunk, {stream: !final});
  });
  return out;
}

function resolveSheetTargetPath(rawTarget: string): string {
  const cleaned = rawTarget.replace(/^\/+/, '');
  if (cleaned.startsWith('xl/')) return cleaned;
  if (cleaned.startsWith('../')) return cleaned.replace(/^\.\.\//, '');
  return `xl/${cleaned}`;
}

function isDateFormatCode(formatCode: string): boolean {
  const stripped = formatCode
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\./g, '')
    .toLowerCase();
  return /[ymdh]/.test(stripped);
}

function parseStylesDateFlags(stylesXml: string): Uint8Array {
  const customDateFmtIds = new Set<number>();
  const fmtRegex = /<(?:\w+:)?numFmt\b([^>]*)\/?>/g;
  let fmtMatch: RegExpExecArray | null;
  while ((fmtMatch = fmtRegex.exec(stylesXml)) !== null) {
    const attrs = fmtMatch[1];
    const idStr = extractAttr(attrs, 'numFmtId');
    const code = extractAttr(attrs, 'formatCode');
    if (idStr && code) {
      const id = Number(idStr);
      if (Number.isFinite(id) && isDateFormatCode(code)) {
        customDateFmtIds.add(id);
      }
    }
  }

  const cellXfsMatch = stylesXml.match(/<(?:\w+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cellXfs>/);
  if (!cellXfsMatch) return new Uint8Array(0);

  const flags: number[] = [];
  const xfRegex = /<(?:\w+:)?xf\b([^>]*)(?:\/>|>[\s\S]*?<\/(?:\w+:)?xf>)/g;
  let xfMatch: RegExpExecArray | null;
  while ((xfMatch = xfRegex.exec(cellXfsMatch[1])) !== null) {
    const numFmtStr = extractAttr(xfMatch[1], 'numFmtId');
    const numFmtId = numFmtStr ? Number(numFmtStr) : 0;
    const isDate = BUILTIN_DATE_FMT_IDS.has(numFmtId) || customDateFmtIds.has(numFmtId);
    flags.push(isDate ? 1 : 0);
  }
  return Uint8Array.from(flags);
}

function extractTextRunsFromXml(xmlFragment: string): string {
  const withoutPhonetic = xmlFragment.includes('rPh')
    ? xmlFragment.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '')
    : xmlFragment;
  let combined = '';
  const tRegex = /<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g;
  let tMatch: RegExpExecArray | null;
  while ((tMatch = tRegex.exec(withoutPhonetic)) !== null) {
    combined += decodeXmlEntities(tMatch[1]);
  }
  return combined;
}

async function streamSharedStrings(file: SliceableSource | Blob, entry: ZipEntry): Promise<string[]> {
  const strings: string[] = [];
  const decoder = new TextDecoder('utf-8');
  let buffer = '';
  let processedSinceYield = 0;

  await streamZipEntry(file, entry, async (chunk, final) => {
    buffer += decoder.decode(chunk, {stream: !final});

    let cursor = 0;
    while (true) {
      const openIdx = buffer.indexOf('<si', cursor);
      if (openIdx < 0) {
        const nsOpen = buffer.indexOf(':si', cursor);
        if (nsOpen < 0) break;
        const tagStart = buffer.lastIndexOf('<', nsOpen);
        if (tagStart < cursor) break;
        const nextChar = buffer[nsOpen + 3];
        if (nextChar !== '>' && nextChar !== ' ' && nextChar !== '/') {
          cursor = nsOpen + 3;
          continue;
        }
        const closeTag = `</${buffer.slice(tagStart + 1, nsOpen + 3)}>`;
        const selfClose = buffer.indexOf('>', tagStart);
        if (selfClose < 0) break;
        if (buffer[selfClose - 1] === '/') {
          strings.push('');
          cursor = selfClose + 1;
          continue;
        }
        const closeIdx = buffer.indexOf(closeTag, selfClose + 1);
        if (closeIdx < 0) break;
        strings.push(extractTextRunsFromXml(buffer.slice(selfClose + 1, closeIdx)));
        cursor = closeIdx + closeTag.length;
        processedSinceYield += 1;
        continue;
      }

      const nextChar = buffer[openIdx + 3];
      if (nextChar !== '>' && nextChar !== ' ' && nextChar !== '/') {
        cursor = openIdx + 3;
        continue;
      }

      const openEnd = buffer.indexOf('>', openIdx);
      if (openEnd < 0) break;
      if (buffer[openEnd - 1] === '/') {
        strings.push('');
        cursor = openEnd + 1;
        continue;
      }

      const closeIdx = buffer.indexOf('</si>', openEnd + 1);
      if (closeIdx < 0) break;

      strings.push(extractTextRunsFromXml(buffer.slice(openEnd + 1, closeIdx)));
      cursor = closeIdx + 5;
      processedSinceYield += 1;

      if (processedSinceYield >= 20000) {
        processedSinceYield = 0;
        await yieldToMain();
      }
    }

    if (cursor > 0) {
      buffer = buffer.slice(cursor);
    } else if (
      buffer.length > 2 * 1024 * 1024 &&
      !buffer.includes('<si') &&
      !buffer.includes(':si')
    ) {
      buffer = buffer.slice(-64);
    }
  });

  return strings;
}

const scratchCols: number[] = [];
const scratchVals: CellValue[] = [];

function parseRowXmlIntoDenseRow(
  rowContent: string,
  sharedStrings: string[],
  xfIsDate: Uint8Array,
  trackColumns: boolean,
  colHasData: Set<number>,
  colHasDateFormat: Set<number>
): CellValue[] | null {
  scratchCols.length = 0;
  scratchVals.length = 0;
  let maxCol = -1;
  let fallbackCol = 0;
  let pos = 0;

  while (pos < rowContent.length) {
    const cStart = rowContent.indexOf('<c', pos);
    if (cStart < 0) break;
    const afterC = rowContent[cStart + 2];
    if (afterC !== ' ' && afterC !== '>' && afterC !== '/') {
      pos = cStart + 2;
      continue;
    }

    const tagEnd = rowContent.indexOf('>', cStart);
    if (tagEnd < 0) break;
    if (rowContent[tagEnd - 1] === '/') {
      const rAttr = extractAttr(rowContent.slice(cStart, tagEnd), 'r');
      fallbackCol = rAttr ? parseColIndex(rAttr) + 1 : fallbackCol + 1;
      pos = tagEnd + 1;
      continue;
    }

    const cClose = rowContent.indexOf('</c>', tagEnd + 1);
    if (cClose < 0) break;

    const attrs = rowContent.slice(cStart + 2, tagEnd);
    const body = rowContent.slice(tagEnd + 1, cClose);
    pos = cClose + 4;

    const rAttr = extractAttr(attrs, 'r');
    const colIdx = rAttr ? parseColIndex(rAttr) : fallbackCol;
    fallbackCol = colIdx + 1;
    if (colIdx < 0) continue;

    const tAttr = extractAttr(attrs, 't');
    let value: CellValue = '';

    if (tAttr === 'inlineStr') {
      value = extractTextRunsFromXml(body);
    } else {
      const vOpen = body.indexOf('<v');
      if (vOpen >= 0) {
        const vTagEnd = body.indexOf('>', vOpen);
        if (vTagEnd >= 0 && body[vTagEnd - 1] !== '/') {
          const vClose = body.indexOf('</v>', vTagEnd + 1);
          if (vClose >= 0) {
            const rawV = body.slice(vTagEnd + 1, vClose);
            if (tAttr === 's') {
              const sIdx = Number(rawV);
              value =
                Number.isInteger(sIdx) && sIdx >= 0 && sIdx < sharedStrings.length
                  ? sharedStrings[sIdx]
                  : '';
            } else if (tAttr === 'str' || tAttr === 'e' || tAttr === 'd') {
              value = decodeXmlEntities(rawV);
            } else if (tAttr === 'b') {
              value = rawV === '1' || rawV === 'true';
            } else if (rawV !== '') {
              const num = Number(rawV);
              value = Number.isFinite(num) ? num : decodeXmlEntities(rawV);
              if (typeof value === 'number' && trackColumns && xfIsDate.length > 0) {
                const sAttr = extractAttr(attrs, 's');
                if (sAttr) {
                  const sIdx = Number(sAttr);
                  if (sIdx >= 0 && sIdx < xfIsDate.length && xfIsDate[sIdx] === 1) {
                    colHasDateFormat.add(colIdx);
                  }
                }
              }
            }
          }
        }
      }
    }

    const nonEmpty =
      value !== '' &&
      value !== null &&
      value !== undefined &&
      (typeof value !== 'string' || value.trim() !== '');

    if (nonEmpty) {
      if (colIdx > 256) {
        throw new Error('FALLBACK_TO_XLSX');
      }
      scratchCols.push(colIdx);
      scratchVals.push(value);
      if (colIdx > maxCol) maxCol = colIdx;
      if (trackColumns) {
        colHasData.add(colIdx);
      }
    }
  }

  if (scratchCols.length === 0) return null;

  const row = new Array<CellValue>(maxCol + 1);
  row.fill('');
  for (let i = 0; i < scratchCols.length; i += 1) {
    row[scratchCols[i]] = scratchVals[i];
  }
  return row;
}

export async function tryParseStreamingXlsx(
  file: SliceableSource | Blob,
  targetSheet: string | null = null
): Promise<{view: ParsedSheetView; searchIndex: string[]} | null> {
  try {
    const magicBuf = await readSliceArrayBuffer(file, 0, 4);
    const magic = new Uint8Array(magicBuf);
    if (
      magic.length < 4 ||
      magic[0] !== 0x50 ||
      magic[1] !== 0x4b ||
      (magic[2] !== 0x03 && magic[2] !== 0x05)
    ) {
      return null;
    }

    const entries = await readZipDirectory(file);
    if (!entries) return null;

    const workbookEntry = findZipEntry(entries, 'xl/workbook.xml');
    const relsEntry = findZipEntry(entries, 'xl/_rels/workbook.xml.rels');
    if (!workbookEntry || !relsEntry) return null;

    const [workbookXml, relsXml] = await Promise.all([
      readZipEntryText(file, workbookEntry),
      readZipEntryText(file, relsEntry),
    ]);

    const relTargets = new Map<string, string>();
    const relRegex = /<(?:\w+:)?Relationship\b([^>]*)\/?>/g;
    let relMatch: RegExpExecArray | null;
    while ((relMatch = relRegex.exec(relsXml)) !== null) {
      const id = extractAttr(relMatch[1], 'Id');
      const target = extractAttr(relMatch[1], 'Target');
      if (id && target) {
        relTargets.set(id, resolveSheetTargetPath(target));
      }
    }

    const sheetsMeta: Array<{name: string; path: string}> = [];
    const sheetRegex = /<(?:\w+:)?sheet\b([^>]*)\/?>/g;
    let sheetMatch: RegExpExecArray | null;
    while ((sheetMatch = sheetRegex.exec(workbookXml)) !== null) {
      const attrs = sheetMatch[1];
      const name = extractAttr(attrs, 'name');
      const rId = extractAttr(attrs, 'id') ?? extractAttr(attrs, 'r:id');
      const targetPath = rId ? relTargets.get(rId) : null;
      if (name && targetPath) {
        sheetsMeta.push({name, path: targetPath});
      }
    }

    if (sheetsMeta.length === 0) return null;

    const sheetNames = sheetsMeta.map((s) => s.name);
    const chosenMeta =
      (targetSheet ? sheetsMeta.find((s) => s.name === targetSheet) : null) ?? sheetsMeta[0];
    const sheetEntry = findZipEntry(entries, chosenMeta.path);
    if (!sheetEntry) return null;

    const stylesEntry = findZipEntry(entries, 'xl/styles.xml');
    const xfIsDate = stylesEntry
      ? parseStylesDateFlags(await readZipEntryText(file, stylesEntry))
      : new Uint8Array(0);

    const sharedStringsEntry = findZipEntry(entries, 'xl/sharedStrings.xml');
    let sharedStrings = sharedStringsEntry
      ? await streamSharedStrings(file, sharedStringsEntry)
      : [];

    const decoder = new TextDecoder('utf-8');
    let xmlBuffer = '';
    let headerRow: CellValue[] | null = null;
    let rows: CellValue[][] = [];
    const colHasData = new Set<number>();
    const colHasDateFormat = new Set<number>();
    let rowsSinceYield = 0;

    await streamZipEntry(file, sheetEntry, async (chunk, final) => {
      xmlBuffer += decoder.decode(chunk, {stream: !final});

      let cursor = 0;
      while (true) {
        const rowOpen = xmlBuffer.indexOf('<row', cursor);
        if (rowOpen < 0) break;
        const afterRow = xmlBuffer[rowOpen + 4];
        if (afterRow !== ' ' && afterRow !== '>' && afterRow !== '/') {
          cursor = rowOpen + 4;
          continue;
        }

        const openTagEnd = xmlBuffer.indexOf('>', rowOpen);
        if (openTagEnd < 0) break;

        if (xmlBuffer[openTagEnd - 1] === '/') {
          cursor = openTagEnd + 1;
          continue;
        }

        const rowClose = xmlBuffer.indexOf('</row>', openTagEnd + 1);
        if (rowClose < 0) break;

        const rowBody = xmlBuffer.slice(openTagEnd + 1, rowClose);
        cursor = rowClose + 6;

        if (rowBody.includes(':c ') || rowBody.includes(':c>')) {
          throw new Error('FALLBACK_TO_XLSX');
        }

        const parsedRow = parseRowXmlIntoDenseRow(
          rowBody,
          sharedStrings,
          xfIsDate,
          headerRow !== null,
          colHasData,
          colHasDateFormat
        );

        if (!parsedRow) continue;

        if (!headerRow) {
          headerRow = parsedRow;
        } else {
          rows.push(parsedRow);
          rowsSinceYield += 1;
          if (rowsSinceYield >= 2500) {
            rowsSinceYield = 0;
            await yieldToMain();
          }
        }
      }

      if (cursor > 0) {
        xmlBuffer = xmlBuffer.slice(cursor);
      } else if (xmlBuffer.length > 4 * 1024 * 1024 && !xmlBuffer.includes('<row')) {
        xmlBuffer = xmlBuffer.slice(-64);
      }
    });

    sharedStrings = [];
    xmlBuffer = '';

    const resolvedHeader = headerRow as CellValue[] | null;
    if (!resolvedHeader) {
      return {
        view: {
          sheetName: chosenMeta.name,
          sheetNames,
          headers: [],
          rows: [],
          headerKinds: [],
        },
        searchIndex: [],
      };
    }

    let headers: string[] = [];
    let headerKinds: ColumnKind[] = [];

    if (rows.length === 0) {
      const singleCols: number[] = [];
      for (let c = 0; c < resolvedHeader.length; c += 1) {
        const val = resolvedHeader[c];
        if (val !== '' && val !== null && val !== undefined) {
          singleCols.push(c);
        }
      }
      const hasNumericOrDate = singleCols.some((c) => {
        const val = resolvedHeader[c];
        return typeof val === 'number' || val instanceof Date;
      });
      if (hasNumericOrDate) {
        headers = singleCols.map((c) => `حقل ${c + 1}`);
        rows = [singleCols.map((c) => resolvedHeader[c] ?? '')];
      } else {
        headers = singleCols.map((c) => String(resolvedHeader[c] ?? `عمود ${c + 1}`));
      }
      headerKinds = headers.map((h) => detectColumnKind(h));
    } else {
      const keepCols = Array.from(colHasData).sort((a, b) => a - b);
      headers = keepCols.map((colIdx) => {
        const val = resolvedHeader[colIdx];
        return val === '' || val === null || val === undefined
          ? `عمود ${colIdx + 1}`
          : String(val);
      });
      headerKinds = headers.map((header, idx) => {
        const detected = detectColumnKind(header);
        if (detected === 'general' && colHasDateFormat.has(keepCols[idx])) {
          return 'date';
        }
        return detected;
      });

      const width = keepCols.length;
      const isContiguousPrefix = keepCols.every((col, idx) => col === idx);

      for (let r = 0; r < rows.length; r += 1) {
        const row = rows[r];
        if (isContiguousPrefix) {
          if (row.length > width) {
            row.length = width;
          } else {
            while (row.length < width) {
              row.push('');
            }
          }
        } else {
          for (let k = 0; k < width; k += 1) {
            row[k] = row[keepCols[k]] ?? '';
          }
          row.length = width;
        }
        if (r > 0 && r % 25000 === 0) {
          await yieldToMain();
        }
      }
    }

    const searchIndex = buildSearchIndex(rows, headerKinds);
    return {
      view: {
        sheetName: chosenMeta.name,
        sheetNames,
        headers,
        rows,
        headerKinds,
      },
      searchIndex,
    };
  } catch (err) {
    console.warn('Streaming XLSX fallback to SheetJS:', err);
    return null;
  }
}

function detectCsvEncoding(head: Uint8Array): 'utf-16le' | 'utf-16be' | 'utf-8' | 'windows-1256' {
  if (head.length >= 2 && head[0] === 0xff && head[1] === 0xfe) return 'utf-16le';
  if (head.length >= 2 && head[0] === 0xfe && head[1] === 0xff) return 'utf-16be';
  try {
    new TextDecoder('utf-8', {fatal: true}).decode(head.subarray(0, Math.min(head.length, 4096)));
    return 'utf-8';
  } catch {
    return 'windows-1256';
  }
}

export async function tryParseStreamingCsv(
  file: SliceableSource | Blob,
  fileName: string
): Promise<{view: ParsedSheetView; searchIndex: string[]} | null> {
  try {
    if (file.size < 512 * 1024) return null;

    const headBuf = await readSliceArrayBuffer(file, 0, 8192);
    const headBytes = new Uint8Array(headBuf);
    // Reject binary formats (.xlsx, .xls, etc.)
    if (
      (headBytes[0] === 0x50 && headBytes[1] === 0x4b) ||
      (headBytes[0] === 0xd0 && headBytes[1] === 0xcf) ||
      (headBytes[0] === 0x09 && headBytes[1] <= 0x08)
    ) {
      return null;
    }

    const encoding = detectCsvEncoding(headBytes);
    const sampleText = new TextDecoder(encoding).decode(headBytes);
    const trimmed = sampleText.trimStart().toLowerCase();
    // Let SheetJS handle HTML-table .xls or XML 2003 spreadsheets
    if (
      trimmed.startsWith('<!doctype') ||
      trimmed.startsWith('<html') ||
      trimmed.startsWith('<table') ||
      trimmed.startsWith('<?xml') ||
      trimmed.startsWith('<workbook')
    ) {
      return null;
    }

    const firstLineEnd = sampleText.search(/\r?\n/);
    const firstLine = firstLineEnd >= 0 ? sampleText.slice(0, firstLineEnd) : sampleText;
    const commaCount = (firstLine.match(/,/g) ?? []).length;
    const semiCount = (firstLine.match(/;/g) ?? []).length;
    const tabCount = (firstLine.match(/\t/g) ?? []).length;
    const delimiter =
      tabCount >= commaCount && tabCount >= semiCount && tabCount > 0
        ? '\t'
        : semiCount > commaCount
          ? ';'
          : ',';

    const decoder = new TextDecoder(encoding);
    const allRows: CellValue[][] = [];
    let currentRow: CellValue[] = [];
    let currentCell = '';
    let inQuotes = false;
    let pendingQuote = false;
    let stripBom = true;
    let rowsSinceYield = 0;
    let isHeaderLine = true;

    const normalizeCsvValue = (rawVal: string, asHeader: boolean): CellValue => {
      if (asHeader || rawVal === '') return rawVal;
      const trimmedVal = rawVal.trim();
      if (trimmedVal !== '' && /^-?\d+(?:\.\d+)?$/.test(trimmedVal) && !/^0\d+/.test(trimmedVal)) {
        const num = Number(trimmedVal);
        if (Number.isFinite(num)) return num;
      }
      return rawVal;
    };

    const pushRow = () => {
      currentRow.push(normalizeCsvValue(currentCell, isHeaderLine));
      currentCell = '';
      let nonEmpty = false;
      for (let i = 0; i < currentRow.length; i += 1) {
        const cell = currentRow[i];
        if (typeof cell !== 'string' || cell.trim() !== '') {
          nonEmpty = true;
          break;
        }
      }
      if (nonEmpty) {
        allRows.push(currentRow);
        isHeaderLine = false;
      }
      currentRow = [];
    };

    let offset = 0;
    while (offset < file.size) {
      const nextEnd = Math.min(offset + STREAM_CHUNK_SIZE, file.size);
      const buf = await readSliceArrayBuffer(file, offset, nextEnd);
      const isFinal = nextEnd >= file.size;
      let text = decoder.decode(new Uint8Array(buf), {stream: !isFinal});
      if (stripBom) {
        stripBom = false;
        if (text.charCodeAt(0) === 0xfeff) {
          text = text.slice(1);
        }
      }
      offset = nextEnd;

      for (let i = 0; i < text.length; i += 1) {
        const ch = text[i];
        if (pendingQuote) {
          pendingQuote = false;
          if (ch === '"') {
            currentCell += '"';
            continue;
          }
          inQuotes = false;
        }

        if (inQuotes) {
          if (ch === '"') {
            pendingQuote = true;
          } else {
            currentCell += ch;
          }
          continue;
        }

        if (ch === '"' && currentCell === '') {
          inQuotes = true;
        } else if (ch === delimiter) {
          currentRow.push(normalizeCsvValue(currentCell, isHeaderLine));
          currentCell = '';
        } else if (ch === '\r') {
          if (text[i + 1] === '\n') {
            i += 1;
          }
          pushRow();
          rowsSinceYield += 1;
        } else if (ch === '\n') {
          pushRow();
          rowsSinceYield += 1;
        } else {
          currentCell += ch;
        }
      }

      if (rowsSinceYield >= 3000) {
        rowsSinceYield = 0;
        await yieldToMain();
      }
    }

    if (pendingQuote) {
      inQuotes = false;
    }
    if (currentCell !== '' || currentRow.length > 0) {
      pushRow();
    }

    if (allRows.length === 0) return null;

    const headerRaw = allRows.shift()!;
    let maxCol = headerRaw.length;
    for (let r = 0; r < allRows.length; r += 1) {
      if (allRows[r].length > maxCol) {
        maxCol = allRows[r].length;
      }
    }
    const finalColHasData = new Uint8Array(maxCol);
    for (let r = 0; r < allRows.length; r += 1) {
      const row = allRows[r];
      for (let c = 0; c < row.length; c += 1) {
        const cell = row[c];
        if (typeof cell !== 'string' || cell.trim() !== '') {
          finalColHasData[c] = 1;
        }
      }
    }

    const keepCols: number[] = [];
    if (allRows.length === 0) {
      for (let c = 0; c < headerRaw.length; c += 1) {
        if (String(headerRaw[c] ?? '').trim() !== '') keepCols.push(c);
      }
    } else {
      for (let c = 0; c < maxCol; c += 1) {
        if (finalColHasData[c] === 1) keepCols.push(c);
      }
    }

    const headers = keepCols.map((c) => {
      const val = String(headerRaw[c] ?? '').trim();
      return val || `عمود ${c + 1}`;
    });
    const headerKinds = headers.map(detectColumnKind);

    const width = keepCols.length;
    const isContiguousPrefix = keepCols.every((col, idx) => col === idx);
    for (let r = 0; r < allRows.length; r += 1) {
      const row = allRows[r];
      if (isContiguousPrefix) {
        if (row.length > width) {
          row.length = width;
        } else {
          while (row.length < width) row.push('');
        }
      } else {
        for (let k = 0; k < width; k += 1) {
          row[k] = row[keepCols[k]] ?? '';
        }
        row.length = width;
      }
      if (r > 0 && r % 25000 === 0) {
        await yieldToMain();
      }
    }

    const sheetTitle = fileName.replace(/\.[^.]+$/, '') || 'CSV';
    const searchIndex = buildSearchIndex(allRows, headerKinds);
    return {
      view: {
        sheetName: sheetTitle,
        sheetNames: [sheetTitle],
        headers,
        rows: allRows,
        headerKinds,
      },
      searchIndex,
    };
  } catch (err) {
    console.warn('Streaming CSV fallback:', err);
    return null;
  }
}
