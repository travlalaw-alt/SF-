import {
  formatCellDisplay,
  isDebtHighlightColumn,
  type CellValue,
  type ColumnKind,
} from './excelParser';

interface WrappedText {
  lines: string[];
  truncated: boolean;
}

function wrapText(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number,
  maxLines: number,
  font: string
): WrappedText {
  ctx.font = font;
  const words = String(text ?? '—')
    .replace(/\s+/g, ' ')
    .trim()
    .split(' ')
    .filter(Boolean);

  const lines: string[] = [];
  let current = '';
  let truncated = false;

  const pushWord = (word: string): boolean => {
    const candidate = current ? `${current} ${word}` : word;
    if (ctx.measureText(candidate).width <= maxWidth) {
      current = candidate;
      return true;
    }
    if (current) {
      lines.push(current);
      current = '';
    }
    if (lines.length >= maxLines) return false;
    if (ctx.measureText(word).width <= maxWidth) {
      current = word;
      return true;
    }

    let chunk = '';
    for (const ch of Array.from(word)) {
      if (chunk && ctx.measureText(chunk + ch).width > maxWidth) {
        lines.push(chunk);
        chunk = '';
        if (lines.length >= maxLines) return false;
      }
      chunk += ch;
    }
    current = chunk;
    return true;
  };

  for (const word of words.length ? words : ['—']) {
    if (!pushWord(word)) {
      truncated = true;
      break;
    }
  }

  if (current && lines.length < maxLines) {
    lines.push(current);
  } else if (current) {
    truncated = true;
  }

  if (!lines.length) lines.push('—');

  if (truncated) {
    let last = lines[lines.length - 1] ?? '';
    while (last && ctx.measureText(`${last}…`).width > maxWidth) {
      last = Array.from(last).slice(0, -1).join('');
    }
    lines[lines.length - 1] = `${last}…`;
  }

  return {lines, truncated};
}

function drawRoundedRect(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  width: number,
  height: number,
  radius: number
): void {
  ctx.beginPath();
  ctx.moveTo(x + radius, y);
  ctx.arcTo(x + width, y, x + width, y + height, radius);
  ctx.arcTo(x + width, y + height, x, y + height, radius);
  ctx.arcTo(x, y + height, x, y, radius);
  ctx.arcTo(x, y, x + width, y, radius);
  ctx.closePath();
}

export interface CaptureOptions {
  sheetHeading: string;
  fileMeta: string;
  searchQuery: string;
  headers: string[];
  headerKinds: ColumnKind[];
  rows: CellValue[][];
  rowIndices: number[];
}

export interface SnapshotPreview {
  blob: Blob;
  dataUrl: string;
  filename: string;
  included: number;
  loaded: number;
}

export async function generateDataSnapshotPng(
  options: CaptureOptions
): Promise<SnapshotPreview> {
  const {sheetHeading, fileMeta, searchQuery, headers, headerKinds, rows, rowIndices} = options;
  if (!rowIndices.length) {
    throw new Error('لا توجد صفوف بيانات لالتقاطها.');
  }

  await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
  if (document.fonts?.ready) {
    await document.fonts.ready;
  }

  const canvasWidth = 960;
  const scale = 1.5;
  const maxHeight = 7200;
  const maxRows = 30;
  const maxFields = 30;
  const marginX = 30;
  const cardWidth = canvasWidth - marginX * 2;
  const cardPad = 26;
  const textRightX = marginX + cardWidth - cardPad;
  const labelWidth = 220;
  const labelX = textRightX;
  const valueX = labelX - labelWidth - 20;
  const valueWidth = valueX - marginX - cardPad;

  const labelFont = '600 17px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
  const valueFont = '600 18px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';

  const measureCtx = document.createElement('canvas').getContext('2d');
  if (!measureCtx) {
    throw new Error('ميزة الرسم غير متاحة في هذا المتصفح.');
  }
  measureCtx.direction = 'rtl';

  const records = rowIndices.slice(0, maxRows).map((rowIndex) => {
    const row = rows[rowIndex] ?? [];
    let cardHeight = 50;
    const fields = headers.slice(0, maxFields).map((header, colIdx) => {
      const labelText = header || `عمود ${colIdx + 1}`;
      const valueText = formatCellDisplay(row[colIdx], labelText, headerKinds[colIdx]);
      const label = wrapText(measureCtx, labelText, labelWidth, 2, labelFont);
      const value = wrapText(measureCtx, valueText, valueWidth, 4, valueFont);
      const fieldHeight = Math.max(label.lines.length, value.lines.length) * 26 + 16;
      const isDebtHighlight = isDebtHighlightColumn(labelText);
      cardHeight += fieldHeight;
      return {label, value, fieldHeight, isDebtHighlight};
    });

    if (headers.length > maxFields) {
      const label = wrapText(measureCtx, 'تنبيه', labelWidth, 2, labelFont);
      const value = wrapText(
        measureCtx,
        `تم اختصار ${headers.length - maxFields} حقول إضافية في الصورة.`,
        valueWidth,
        4,
        valueFont
      );
      const fieldHeight = Math.max(label.lines.length, value.lines.length) * 26 + 16;
      cardHeight += fieldHeight;
      fields.push({label, value, fieldHeight, isDebtHighlight: false});
    }

    return {
      number: String(rowIndex + 1),
      fields,
      height: cardHeight,
    };
  });

  const topOffset = 174;
  const footerHeight = 82;
  const includedRecords: typeof records = [];
  let totalHeight = topOffset + footerHeight;

  for (const record of records) {
    const blockHeight = record.height + 18;
    if (totalHeight + blockHeight > maxHeight && includedRecords.length > 0) break;
    includedRecords.push(record);
    totalHeight += blockHeight;
  }

  const canvas = document.createElement('canvas');
  canvas.width = Math.round(canvasWidth * scale);
  canvas.height = Math.round(totalHeight * scale);
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    throw new Error('تعذر تجهيز الصورة في هذا المتصفح.');
  }

  ctx.scale(scale, scale);
  ctx.direction = 'rtl';
  ctx.textAlign = 'right';
  ctx.textBaseline = 'top';

  ctx.fillStyle = '#f5f7fa';
  ctx.fillRect(0, 0, canvasWidth, totalHeight);

  ctx.fillStyle = '#1976d2';
  ctx.font = '700 18px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
  ctx.fillText('استفسار · صورة البيانات', textRightX, 28, cardWidth - cardPad * 2);

  ctx.fillStyle = '#090909';
  ctx.font = '700 28px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
  ctx.fillText(sheetHeading || 'بيانات الملف', textRightX, 62, cardWidth - cardPad * 2);

  ctx.fillStyle = '#555555';
  ctx.font = '600 15px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
  ctx.fillText(fileMeta || '', textRightX, 111, cardWidth - cardPad * 2);

  const trimmedQuery = searchQuery.trim();
  if (trimmedQuery) {
    ctx.fillStyle = '#444444';
    ctx.font = '600 14px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
    ctx.fillText(`نتائج البحث عن: ${trimmedQuery}`, textRightX, 139, cardWidth - cardPad * 2);
  }

  let cursorY = topOffset;
  includedRecords.forEach((record, recIdx) => {
    drawRoundedRect(ctx, marginX, cursorY, cardWidth, record.height, 14);
    ctx.fillStyle = '#ffffff';
    ctx.fill();
    ctx.strokeStyle = '#e4e8ed';
    ctx.lineWidth = 1;
    ctx.stroke();

    ctx.fillStyle = '#1976d2';
    ctx.font = '700 16px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
    ctx.fillText(
      `السجل ${record.number || String(recIdx + 1)}`,
      textRightX,
      cursorY + 16,
      cardWidth - cardPad * 2
    );

    let fieldY = cursorY + 48;
    record.fields.forEach((field, fieldIdx) => {
      if (fieldIdx > 0) {
        ctx.strokeStyle = '#edf0f3';
        ctx.beginPath();
        ctx.moveTo(marginX + cardPad, fieldY);
        ctx.lineTo(textRightX, fieldY);
        ctx.stroke();
        fieldY += 10;
      }

      ctx.font = labelFont;
      ctx.fillStyle = field.isDebtHighlight ? '#c62828' : '#5c6570';
      field.label.lines.forEach((line, lineIdx) => {
        ctx.fillText(line, labelX, fieldY + lineIdx * 26, labelWidth);
      });

      ctx.font = valueFont;
      ctx.fillStyle = field.isDebtHighlight ? '#c62828' : '#090909';
      field.value.lines.forEach((line, lineIdx) => {
        ctx.fillText(line, valueX, fieldY + lineIdx * 26, valueWidth);
      });

      fieldY += field.fieldHeight - (fieldIdx > 0 ? 10 : 0);
    });

    cursorY += record.height + 18;
  });

  ctx.fillStyle = '#555e68';
  ctx.font = '600 14px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
  ctx.fillText(
    `الصورة تشمل ${includedRecords.length} من ${rowIndices.length} سجلاً محملاً.`,
    textRightX,
    totalHeight - 53,
    cardWidth - cardPad * 2
  );

  ctx.font = '500 12px "IBM Plex Sans Arabic", Tahoma, Arial, sans-serif';
  ctx.fillText(
    'تُختصر الخلايا الطويلة؛ وتُعرض حتى 30 حقلاً لكل سجل.',
    textRightX,
    totalHeight - 28,
    cardWidth - cardPad * 2
  );

  const blob = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob(
      (result) => (result ? resolve(result) : reject(new Error('تعذر إنشاء ملف الصورة.'))),
      'image/png'
    );
  });

  const dataUrl = canvas.toDataURL('image/png');

  const now = new Date();
  const stamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(
    now.getDate()
  ).padStart(2, '0')}-${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(
    2,
    '0'
  )}`;
  const filename = `istifsar-data-${stamp}.png`;

  return {
    blob,
    dataUrl,
    filename,
    included: includedRecords.length,
    loaded: rowIndices.length,
  };
}

interface NativeAndroidBridge {
  savePngBase64?: (name: string, base64Data: string) => void;
  sharePngBase64?: (name: string, base64Data: string) => void;
}

interface NativeIosBridge {
  postMessage?: (payload: {action: 'save' | 'share'; filename: string; base64: string}) => void;
}

function getAndroidBridge(): NativeAndroidBridge | undefined {
  return (window as unknown as {AndroidBridge?: NativeAndroidBridge}).AndroidBridge;
}

function getIosBridge(): NativeIosBridge | undefined {
  return (
    window as unknown as {webkit?: {messageHandlers?: {iosBridge?: NativeIosBridge}}}
  ).webkit?.messageHandlers?.iosBridge;
}

export function saveSnapshotPng(preview: SnapshotPreview): void {
  const base64 = preview.dataUrl.split(',')[1] ?? '';
  const androidBridge = getAndroidBridge();
  if (androidBridge?.savePngBase64) {
    androidBridge.savePngBase64(preview.filename, base64);
    return;
  }

  const iosBridge = getIosBridge();
  if (iosBridge?.postMessage) {
    iosBridge.postMessage({action: 'save', filename: preview.filename, base64});
    return;
  }

  const link = document.createElement('a');
  link.download = preview.filename;
  link.href = URL.createObjectURL(preview.blob);
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(link.href), 30000);
}

export async function shareSnapshotPng(preview: SnapshotPreview): Promise<'shared' | 'saved'> {
  const base64 = preview.dataUrl.split(',')[1] ?? '';
  const androidBridge = getAndroidBridge();
  if (androidBridge?.sharePngBase64) {
    androidBridge.sharePngBase64(preview.filename, base64);
    return 'shared';
  }

  const iosBridge = getIosBridge();
  if (iosBridge?.postMessage) {
    iosBridge.postMessage({action: 'share', filename: preview.filename, base64});
    return 'shared';
  }

  if (typeof navigator !== 'undefined' && typeof navigator.share === 'function') {
    const file = new File([preview.blob], preview.filename, {type: 'image/png'});
    const shareData: ShareData = {
      title: 'استفسار — صورة البيانات',
      files: [file],
    };
    if (!navigator.canShare || navigator.canShare(shareData)) {
      await navigator.share(shareData);
      return 'shared';
    }
  }

  saveSnapshotPng(preview);
  return 'saved';
}
