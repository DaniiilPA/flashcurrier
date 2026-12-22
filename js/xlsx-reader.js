// Zero-dependency .xlsx (ZIP + OOXML + theme/tint colors) and .csv (UTF-8 / Windows-1251) reader

const ZIP_LOCAL_HEADER = 0x04034b50;
const ZIP_CENTRAL_HEADER = 0x02014b50;
const ZIP_EOCD = 0x06054b50;

// OOXML indexed color fallback palette (subset of standard Excel colors 0..63)
const INDEXED_COLORS = {
  0: '#000000', 1: '#FFFFFF', 2: '#FF0000', 3: '#00FF00', 4: '#0000FF',
  5: '#FFFF00', 6: '#FF00FF', 7: '#00FFFF', 8: '#000000', 9: '#FFFFFF',
  10: '#FF0000', 11: '#00FF00', 12: '#0000FF', 13: '#FFFF00', 14: '#FF00FF',
  15: '#00FFFF', 16: '#800000', 17: '#008000', 18: '#000080', 19: '#808000',
  20: '#800080', 21: '#008080', 22: '#C0C0C0', 23: '#808080', 24: '#9999FF',
  25: '#993366', 26: '#FFFFCC', 27: '#CCFFFF', 28: '#660066', 29: '#FF8080',
  30: '#0066CC', 31: '#CCCCFF', 32: '#000080', 33: '#FF00FF', 34: '#FFFF00',
  35: '#00FFFF', 36: '#800080', 37: '#800000', 38: '#008080', 39: '#0000FF',
  40: '#00CCFF', 41: '#CCFFFF', 42: '#CCFFCC', 43: '#FFFF99', 44: '#99CCFF',
  45: '#FF99CC', 46: '#CC99FF', 47: '#FFCC99', 48: '#3366FF', 49: '#33CCCC',
  50: '#99CC00', 51: '#FFCC00', 52: '#FF9900', 53: '#FF6600', 54: '#666699',
  55: '#969696', 56: '#003366', 57: '#339966', 58: '#003300', 59: '#333300',
  60: '#993300', 61: '#993366', 62: '#333399', 63: '#333333'
};

// Default Office theme order (OOXML clrScheme indices 0..9)
const THEME_SLOTS = [
  'lt1', 'dk1', 'lt2', 'dk2',
  'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'
];

export async function readSpreadsheetFile(file) {
  const fileName = file?.name || 'import';
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);

  // Detect XLSX by ZIP magic bytes (critical for iOS Files / Telegram downloads)
  if (isZipBuffer(bytes)) {
    const sheets = await parseXlsxBytes(bytes);
    return { fileName, format: 'xlsx', sheets };
  }

  const sheet = parseCsvBytes(bytes, fileName);
  return { fileName, format: 'csv', sheets: [sheet] };
}

function isZipBuffer(bytes) {
  return (
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  );
}

// ---------- Minimal ZIP reader using Central Directory (handles Google Sheets data descriptors) ----------

function readZipDirectory(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const decoder = new TextDecoder('utf-8');

  // Scan backwards for End of Central Directory (max comment length 65535 + 22 bytes)
  const minPos = Math.max(0, bytes.length - 65557);
  let eocdOffset = -1;
  for (let i = bytes.length - 22; i >= minPos; i--) {
    if (view.getUint32(i, true) === ZIP_EOCD) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) {
    throw new Error('Повреждённый .xlsx файл: не найдено оглавление ZIP-архива.');
  }

  const totalEntries = view.getUint16(eocdOffset + 10, true);
  const cdOffset = view.getUint32(eocdOffset + 16, true);

  const entries = new Map();
  let pos = cdOffset;

  for (let i = 0; i < totalEntries; i++) {
    if (pos + 46 > bytes.length || view.getUint32(pos, true) !== ZIP_CENTRAL_HEADER) {
      throw new Error('Повреждённый .xlsx файл: ошибка чтения Central Directory.');
    }

    const compressionMethod = view.getUint16(pos + 10, true);
    const compressedSize = view.getUint32(pos + 20, true);
    const uncompressedSize = view.getUint32(pos + 24, true);
    const nameLen = view.getUint16(pos + 28, true);
    const extraLen = view.getUint16(pos + 30, true);
    const commentLen = view.getUint16(pos + 32, true);
    const localHeaderOffset = view.getUint32(pos + 42, true);

    const nameBytes = bytes.subarray(pos + 46, pos + 46 + nameLen);
    const name = decoder.decode(nameBytes);

    entries.set(name, {
      name,
      compressionMethod,
      compressedSize,
      uncompressedSize,
      localHeaderOffset
    });

    pos += 46 + nameLen + extraLen + commentLen;
  }

  return entries;
}

async function extractZipEntryText(bytes, entries, targetName) {
  const entry = entries.get(targetName);
  if (!entry) return null;

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const lh = entry.localHeaderOffset;

  if (lh + 30 > bytes.length || view.getUint32(lh, true) !== ZIP_LOCAL_HEADER) {
    throw new Error(`Повреждённый .xlsx файл: неверный заголовок для ${targetName}`);
  }

  const localNameLen = view.getUint16(lh + 26, true);
  const localExtraLen = view.getUint16(lh + 28, true);
  const dataStart = lh + 30 + localNameLen + localExtraLen;
  const compressed = bytes.subarray(dataStart, dataStart + entry.compressedSize);

  let raw;
  if (entry.compressionMethod === 0) {
    raw = compressed;
  } else if (entry.compressionMethod === 8) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error(
        'Ваш браузер не поддерживает распаковку .xlsx (нужен iOS 16.4+ или Chrome 80+). Сохраните таблицу как CSV.'
      );
    }
    const stream = new Blob([compressed])
      .stream()
      .pipeThrough(new DecompressionStream('deflate-raw'));
    raw = new Uint8Array(await new Response(stream).arrayBuffer());
  } else {
    throw new Error(`Неподдерживаемый метод сжатия ZIP (${entry.compressionMethod}) в файле .xlsx`);
  }

  return new TextDecoder('utf-8').decode(raw);
}

// ---------- OOXML helpers ----------

function parseXml(xmlText) {
  if (!xmlText) return null;
  const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0) {
    return null;
  }
  return doc;
}

function getElementsByLocalName(root, localName) {
  if (!root) return [];
  const all = root.getElementsByTagName('*');
  const out = [];
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) out.push(all[i]);
  }
  return out;
}

function getFirstChildByLocalName(node, localName) {
  if (!node) return null;
  for (let i = 0; i < node.childNodes.length; i++) {
    const child = node.childNodes[i];
    if (child.nodeType === 1 && child.localName === localName) return child;
  }
  return null;
}

function getChildrenByLocalName(node, localName) {
  if (!node) return [];
  const out = [];
  for (let i = 0; i < node.childNodes.length; i++) {
    const child = node.childNodes[i];
    if (child.nodeType === 1 && child.localName === localName) out.push(child);
  }
  return out;
}

function parseSharedStrings(xmlText) {
  const doc = parseXml(xmlText);
  if (!doc) return [];
  const sis = getElementsByLocalName(doc, 'si');
  return sis.map((si) => {
    // Concatenate all <t> elements, skipping phonetic runs (<rPh>)
    const parts = [];
    const walk = (node) => {
      for (let i = 0; i < node.childNodes.length; i++) {
        const ch = node.childNodes[i];
        if (ch.nodeType !== 1) continue;
        if (ch.localName === 'rPh') continue;
        if (ch.localName === 't') {
          parts.push(ch.textContent || '');
        } else {
          walk(ch);
        }
      }
    };
    walk(si);
    return parts.join('');
  });
}

function parseThemePalette(xmlText) {
  const doc = parseXml(xmlText);
  if (!doc) return null;
  const clrScheme = getElementsByLocalName(doc, 'clrScheme')[0];
  if (!clrScheme) return null;

  const palette = [];
  for (const slot of THEME_SLOTS) {
    const el = getFirstChildByLocalName(clrScheme, slot);
    if (!el) {
      palette.push(null);
      continue;
    }
    const srgb = getFirstChildByLocalName(el, 'srgbClr');
    const sys = getFirstChildByLocalName(el, 'sysClr');
    const hex = srgb?.getAttribute('val') || sys?.getAttribute('lastClr') || null;
    palette.push(hex ? '#' + hex.replace(/^#/, '').slice(-6).toUpperCase() : null);
  }
  return palette;
}

// ECMA-376 tint adjustment via RGB <-> HSL
function hexToRgb(hex) {
  const clean = hex.replace('#', '');
  const num = parseInt(clean, 16);
  return {
    r: (num >> 16) & 255,
    g: (num >> 8) & 255,
    b: num & 255
  };
}

function rgbToHex(r, g, b) {
  const clamp = (n) => Math.max(0, Math.min(255, Math.round(n)));
  return (
    '#' +
    clamp(r).toString(16).padStart(2, '0') +
    clamp(g).toString(16).padStart(2, '0') +
    clamp(b).toString(16).padStart(2, '0')
  ).toUpperCase();
}

function rgbToHsl(r, g, b) {
  r /= 255; g /= 255; b /= 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  const l = (max + min) / 2;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r: h = ((g - b) / d + (g < b ? 6 : 0)) / 6; break;
      case g: h = ((b - r) / d + 2) / 6; break;
      case b: h = ((r - g) / d + 4) / 6; break;
    }
  }
  return { h, s, l };
}

function hslToRgb(h, s, l) {
  if (s === 0) {
    const v = l * 255;
    return { r: v, g: v, b: v };
  }
  const hue2rgb = (p, q, t) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return {
    r: hue2rgb(p, q, h + 1 / 3) * 255,
    g: hue2rgb(p, q, h) * 255,
    b: hue2rgb(p, q, h - 1 / 3) * 255
  };
}

function applyTint(hex, tint) {
  if (!tint || Math.abs(tint) < 1e-6) return hex;
  const { r, g, b } = hexToRgb(hex);
  const hsl = rgbToHsl(r, g, b);
  if (tint > 0) {
    hsl.l = hsl.l * (1 - tint) + tint;
  } else {
    hsl.l = hsl.l * (1 + tint);
  }
  hsl.l = Math.max(0, Math.min(1, hsl.l));
  const out = hslToRgb(hsl.h, hsl.s, hsl.l);
  return rgbToHex(out.r, out.g, out.b);
}

function isNearWhite(hex) {
  if (!hex) return true;
  const { r, g, b } = hexToRgb(hex);
  const lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255;
  return lum > 0.96;
}

function resolveColorElement(colorEl, themePalette) {
  if (!colorEl) return null;
  let hex = null;

  const rgbAttr = colorEl.getAttribute('rgb');
  const themeAttr = colorEl.getAttribute('theme');
  const indexedAttr = colorEl.getAttribute('indexed');
  const tintAttr = colorEl.getAttribute('tint');

  if (rgbAttr) {
    const clean = rgbAttr.replace(/^#/, '').toUpperCase();
    if (clean.length === 8) {
      const alpha = parseInt(clean.slice(0, 2), 16);
      if (alpha === 0) return null;
      hex = '#' + clean.slice(2);
    } else if (clean.length === 6) {
      hex = '#' + clean;
    }
  } else if (themeAttr !== null && themePalette) {
    const idx = parseInt(themeAttr, 10);
    if (!Number.isNaN(idx) && themePalette[idx]) {
      hex = themePalette[idx];
    }
  } else if (indexedAttr !== null) {
    const idx = parseInt(indexedAttr, 10);
    if (INDEXED_COLORS[idx]) {
      hex = INDEXED_COLORS[idx];
    }
  }

  if (!hex) return null;
  if (tintAttr !== null) {
    const tint = parseFloat(tintAttr);
    if (!Number.isNaN(tint)) {
      hex = applyTint(hex, tint);
    }
  }

  // Filter out pure/near white fills (e.g., Google Sheets theme: 2 lt2 = #FFFFFF)
  if (isNearWhite(hex)) return null;
  return hex;
}

function parseStyles(stylesXml, themePalette) {
  const doc = parseXml(stylesXml);
  if (!doc) return { cellXfs: [] };

  const fillsNode = getElementsByLocalName(doc, 'fills')[0];
  const fillEls = getChildrenByLocalName(fillsNode, 'fill');
  const fills = fillEls.map((fillEl) => {
    const pf = getFirstChildByLocalName(fillEl, 'patternFill');
    if (!pf) return null;
    const pType = pf.getAttribute('patternType') || 'none';
    if (pType === 'none' || pType === 'gray125' || pType === 'gray0625') return null;
    const fg = getFirstChildByLocalName(pf, 'fgColor');
    const bg = getFirstChildByLocalName(pf, 'bgColor');
    return resolveColorElement(fg, themePalette) || resolveColorElement(bg, themePalette);
  });

  const cellXfsNode = getElementsByLocalName(doc, 'cellXfs')[0];
  const xfEls = getChildrenByLocalName(cellXfsNode, 'xf');
  const cellXfs = xfEls.map((xf) => {
    const fillId = parseInt(xf.getAttribute('fillId') || '0', 10);
    return !Number.isNaN(fillId) && fills[fillId] ? fills[fillId] : null;
  });

  return { cellXfs };
}

function normalizeZipPath(target) {
  let clean = target.replace(/^\/+/, '');
  if (!clean.startsWith('xl/')) {
    clean = 'xl/' + clean;
  }
  // Collapse any ../ segments
  const parts = clean.split('/');
  const out = [];
  for (const part of parts) {
    if (part === '..') out.pop();
    else if (part && part !== '.') out.push(part);
  }
  return out.join('/');
}

function extractColLetters(cellRef) {
  let col = '';
  for (let i = 0; i < cellRef.length; i++) {
    const code = cellRef.charCodeAt(i);
    if (code >= 65 && code <= 90) col += cellRef[i];
    else if (code >= 97 && code <= 122) col += cellRef[i].toUpperCase();
    else break;
  }
  return col;
}

function parseWorksheetRows(sheetXml, sharedStrings, cellXfs) {
  const doc = parseXml(sheetXml);
  if (!doc) return [];

  const rowEls = getElementsByLocalName(doc, 'row');
  const rows = [];

  for (const rowEl of rowEls) {
    const rowNumber = parseInt(rowEl.getAttribute('r') || '0', 10);
    const cellEls = getChildrenByLocalName(rowEl, 'c');
    const cells = {};
    let hasAnyValue = false;

    for (const c of cellEls) {
      const ref = c.getAttribute('r') || '';
      const col = extractColLetters(ref);
      if (!col) continue;

      const t = c.getAttribute('t') || '';
      const sAttr = c.getAttribute('s');
      const sIdx = sAttr !== null ? parseInt(sAttr, 10) : 0;
      const fillColor = !Number.isNaN(sIdx) && cellXfs[sIdx] ? cellXfs[sIdx] : null;

      let value = '';
      if (t === 's') {
        const vEl = getFirstChildByLocalName(c, 'v');
        if (vEl && vEl.textContent !== '') {
          const ssIdx = parseInt(vEl.textContent, 10);
          value = sharedStrings[ssIdx] ?? '';
        }
      } else if (t === 'inlineStr') {
        const isEl = getFirstChildByLocalName(c, 'is');
        if (isEl) {
          value = getElementsByLocalName(isEl, 't')
            .map((tEl) => tEl.textContent || '')
            .join('');
        }
      } else if (t === 'b') {
        const vEl = getFirstChildByLocalName(c, 'v');
        value = vEl?.textContent === '1' ? 'Да' : 'Нет';
      } else {
        const vEl = getFirstChildByLocalName(c, 'v');
        if (vEl && vEl.textContent !== null) {
          value = vEl.textContent;
        }
      }

      if (value !== '') hasAnyValue = true;
      cells[col] = { value: String(value), fillColor };
    }

    if (hasAnyValue) {
      rows.push({ rowNumber, cells });
    }
  }

  return rows;
}

async function parseXlsxBytes(bytes) {
  const entries = readZipDirectory(bytes);

  const [wbXml, relsXml, ssXml, themeXml, stylesXml] = await Promise.all([
    extractZipEntryText(bytes, entries, 'xl/workbook.xml'),
    extractZipEntryText(bytes, entries, 'xl/_rels/workbook.xml.rels'),
    extractZipEntryText(bytes, entries, 'xl/sharedStrings.xml'),
    extractZipEntryText(bytes, entries, 'xl/theme/theme1.xml'),
    extractZipEntryText(bytes, entries, 'xl/styles.xml')
  ]);

  if (!wbXml) {
    throw new Error('Файл не похож на корректный .xlsx (нет xl/workbook.xml).');
  }

  const sharedStrings = parseSharedStrings(ssXml);
  const themePalette = parseThemePalette(themeXml);
  const { cellXfs } = parseStyles(stylesXml, themePalette);

  const wbDoc = parseXml(wbXml);
  const relsDoc = parseXml(relsXml);

  const relMap = new Map();
  if (relsDoc) {
    for (const rel of getElementsByLocalName(relsDoc, 'Relationship')) {
      relMap.set(rel.getAttribute('Id'), rel.getAttribute('Target'));
    }
  }

  const sheetEls = getElementsByLocalName(wbDoc, 'sheet');
  const sheets = [];

  for (let i = 0; i < sheetEls.length; i++) {
    const sh = sheetEls[i];
    const state = sh.getAttribute('state') || 'visible';
    if (state === 'hidden' || state === 'veryHidden') continue;

    const name = sh.getAttribute('name') || `Лист ${i + 1}`;
    const rid =
      sh.getAttribute('r:id') ||
      sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const target = relMap.get(rid) || `worksheets/sheet${i + 1}.xml`;
    const zipPath = normalizeZipPath(target);

    const sheetXml = await extractZipEntryText(bytes, entries, zipPath);
    if (!sheetXml) continue;

    const rows = parseWorksheetRows(sheetXml, sharedStrings, cellXfs);
    sheets.push({ name, rows });
  }

  if (sheets.length === 0) {
    throw new Error('В файле .xlsx не найдено ни одного листа с данными.');
  }

  return sheets;
}

// ---------- CSV reader (UTF-8 with automatic Windows-1251 fallback) ----------

function colIndexToLetters(idx) {
  let s = '';
  let n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function parseCsvRows(text, delimiter) {
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = '';
    } else if (ch === '\r' && next === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i++;
    } else if (ch === '\n' || ch === '\r') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field !== '' || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  return rows;
}

function parseCsvBytes(bytes, fileName) {
  let text = new TextDecoder('utf-8').decode(bytes);
  if (text.includes('\uFFFD')) {
    try {
      text = new TextDecoder('windows-1251').decode(bytes);
    } catch {
      // Keep UTF-8 result if browser lacks windows-1251 decoder
    }
  }
  // Strip UTF-8 BOM
  if (text.charCodeAt(0) === 0xfeff) {
    text = text.slice(1);
  }

  const firstLine = text.split(/\r?\n/).find((l) => l.trim().length > 0) || '';
  const semiCount = (firstLine.match(/;/g) || []).length;
  const commaCount = (firstLine.match(/,/g) || []).length;
  const tabCount = (firstLine.match(/\t/g) || []).length;

  let delimiter = ';';
  if (tabCount > semiCount && tabCount > commaCount) delimiter = '\t';
  else if (commaCount > semiCount) delimiter = ',';

  const matrix = parseCsvRows(text, delimiter);
  const rows = [];

  for (let r = 0; r < matrix.length; r++) {
    const cells = {};
    let hasValue = false;
    for (let c = 0; c < matrix[r].length; c++) {
      const value = String(matrix[r][c] ?? '');
      if (value.trim() !== '') hasValue = true;
      cells[colIndexToLetters(c)] = { value, fillColor: null };
    }
    if (hasValue) {
      rows.push({ rowNumber: r + 1, cells });
    }
  }

  const sheetName = fileName.replace(/\.[^.]+$/, '') || 'CSV';
  return { name: sheetName, rows };
}
