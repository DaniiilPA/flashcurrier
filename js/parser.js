// Pure domain logic: whitespace/address sanitization, grouping, phone+name extraction, Excel parsing, merge

const REGION_MARKER_RE = /(?:москва|(?<![а-яё])мск(?![а-яё])|(?<![а-яё])мо(?![а-яё])|московск|самара|махачкала|санкт[-\s]?петербург|(?<![а-яё])спб(?![а-яё])|нижний\s+новгород|красногорск|сколково|новинки|заречье|область|(?<![а-яё])обл\.|(?<![а-яё])г\.\s*(?!москва))/iu;

const STREET_MARKER_RE = /(?:ул\.?|улица|пер\.?|переулок|наб\.?|набережная|ш\.?|шоссе|б-р|бульвар|проезд|тупик|площадь|аллея)/iu;

// Cut floor/entrance/office/apt/tower tail.
// Strip a preceding number ONLY when it is before этаж/эт. (e.g. "19 этаж")
// OR is an ordinal before подъезд (e.g. "4 й подьезд"), NEVER stripping a bare house number (e.g. "10 подьезд 3").
const TAIL_CUT_RE = /(?:,?\s*\d+\s*(?:-?\s*й\s+)?(?:этаж|эт\.?)|,?\s*\d+\s*-?\s*й\s+под[ъь]езд|(?:^|[\s,])(?:под[ъь]езд|этаж|эт\.?|кв\.?|квартира|офис|оф\.?|каб\.?|кабинет|пом\.?\s*\d[\w-]*|(?<![а-яё])блок(?![а-яё])|(?<![а-яё])секция(?![а-яё])|апарт\w*|оставить|(?<![а-яё])вход(?![а-яё])|тел\.?|пометкой|ресепшн|жилая\s+башня|терракотовая\s+башня|(?<![а-яё])башня(?![а-яё])|ред\s+тауэр)).*$/iu;

// Group 1: phone number only; Group 2: optional extension (never mixed into digits)
const PHONE_RE = /((?:\+7|(?<!\d)[78])(?:[\s\-().]*\d){10})(?:\s*(?:доб\.?|вн\.?)\s*(\d{1,6}))?/gi;

export function normalizeWhitespace(str) {
  return String(str ?? '')
    .replace(/\u00a0/g, ' ')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function normalizeFioKey(fio) {
  return normalizeWhitespace(fio)
    .toLowerCase()
    .replace(/ё/g, 'е')
    .replace(/[^а-яa-z0-9\s-]/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function cleanAddress(rawAddress) {
  let text = normalizeWhitespace(rawAddress);
  if (!text) return { cleanAddress: '', hasAddress: false };

  // Remove parenthetical remarks and unclosed trailing parenthesis notes
  text = text.replace(/\([^)]*\)/g, ' ');
  text = text.replace(/\([^)]*$/g, ' ');

  // Strip leading CDEK / pickup-point code prefix like "Пункт СДЭК SPB290"
  text = text.replace(/^пункт\s+сдэк\s+[a-z0-9-]+\s*/iu, '');

  // Fix common typos & formatting anomalies seen in real route sheets
  text = text
    .replace(/возвиженк/giu, 'Воздвиженк')
    .replace(/волоколамк/giu, 'Волоколамск')
    .replace(/булвар/giu, 'бульвар')
    .replace(/стоителей/giu, 'Строителей')
    .replace(/подьезд/giu, 'подъезд')
    .replace(/очтавить/giu, 'оставить')
    .replace(/к,\s*вход\s+через\s+корпус\s+([а-яa-z0-9]+)/giu, 'к $1')
    .replace(/(\b\d+)\.(\d+)\b/g, '$1 к$2')
    .replace(/(?<![а-яё])ул,/giu, 'ул.')
    .replace(/(?<![а-яё])корп,/giu, 'корп.')
    .replace(/(?<![а-яё])кор\.?(?![а-яё])/giu, 'корп.');

  // Cut floor/entrance/office/apartment/tower/instruction tail
  text = text.replace(TAIL_CUT_RE, '');

  // Normalize punctuation & whitespace
  text = text
    .replace(/\s+,/g, ',')
    .replace(/,\s*,+/g, ', ')
    .replace(/^[,;/\s-]+|[,;/\s-]+$/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  if (!text) return { cleanAddress: '', hasAddress: false };

  // Check if remaining string is actually navigable
  const hasDigit = /\d/.test(text);
  const isLandmark = /дом\s+правительства\s+мо/iu.test(text);
  const hasStreet = STREET_MARKER_RE.test(text) && text.split(/\s+/).length >= 2;

  if (!hasDigit && !isLandmark && !hasStreet) {
    return { cleanAddress: '', hasAddress: false };
  }

  // Prepend "Москва, " only when no explicit region/other city marker is found
  if (!REGION_MARKER_RE.test(text)) {
    text = `Москва, ${text}`;
  }

  return { cleanAddress: text, hasAddress: true };
}

export function buildAddressGroupKey(cleanAddr, itemId) {
  if (!cleanAddr) {
    return `single:${itemId}`;
  }

  let key = cleanAddr.toLowerCase().replace(/ё/g, 'е');

  // Remove leading BC name like "бц павлово, ..." or "бц централ сити тауэр, ..."
  key = key.replace(/(?<![а-яa-z])бц\s+[^,]+,\s*/g, '');
  // Remove trailing BC / org labels like "бц ртс", "вэб"
  key = key.replace(/[,\s]+(?<![а-яa-z])бц(?![а-яa-z]).*$/g, '');
  key = key.replace(/[,\s]+вэб(?![а-яa-z])/g, '');
  // Remove trailing building-name phrases if left over
  key = key.replace(/[,\s]+сколково$/g, '');

  // Standardize building structure markers (Cyrillic-safe boundaries)
  key = key
    .replace(/(?<![а-яa-z])строение(?![а-яa-z])/g, ' с ')
    .replace(/(?<![а-яa-z])стр\.?\s*/g, ' с')
    .replace(/(?<![а-яa-z])корпус(?![а-яa-z])/g, ' к ')
    .replace(/(?<![а-яa-z])корп\.?\s*/g, ' к')
    .replace(/(?<![а-яa-z])кор\.?\s*/g, ' к');

  // Collapse house + building/corpus tokens
  key = key
    .replace(/(\d[а-яa-z]?)\s*с\s*(\d+[а-яa-z]?)/g, '$1с$2')
    .replace(/(\d[а-яa-z]?)\s*к\s*([а-яa-z]?\d+[а-яa-z]?)/g, '$1к$2');

  // Remove street & locality type words so "ул. Воздвиженка, д.10" == "Возвиженка 10"
  const stopWords = [
    'улица', 'ул', 'переулок', 'пер', 'набережная', 'наб', 'шоссе', 'ш',
    'бульвар', 'б-р', 'бр', 'проезд', 'пр-д', 'пр', 'тупик', 'площадь', 'пл',
    'аллея', 'дом', 'д', 'город', 'г', 'деревня', 'дер', 'поселок', 'п'
  ];
  const stopRe = new RegExp(`(?:^|[^а-яa-z0-9])(?:${stopWords.join('|')})(?=$|[^а-яa-z0-9])`, 'g');
  key = key.replace(stopRe, ' ');

  // Keep only Cyrillic/Latin letters and digits
  key = key.replace(/[^а-яa-z0-9]/g, '');

  return key ? `addr:${key}` : `single:${itemId}`;
}

function normalizePhoneDigits(rawMatch) {
  const digits = rawMatch.replace(/\D/g, '');
  if (digits.length === 11 && (digits.startsWith('7') || digits.startsWith('8'))) {
    return '+7' + digits.slice(1);
  }
  return null;
}

export function formatPhoneDisplay(number, ext = '') {
  const m = /^\+7(\d{3})(\d{3})(\d{2})(\d{2})$/.exec(number);
  const base = m ? `+7 (${m[1]}) ${m[2]}-${m[3]}-${m[4]}` : number;
  return ext ? `${base} доб. ${ext}` : base;
}

function cleanLabelText(text) {
  return String(text || '')
    .replace(/\u00a0/g, ' ')
    .replace(/(?:^|\s)тел\.?:?(?=\s|$)/giu, ' ')
    .replace(/[()]/g, ' ')
    .replace(/^[\s,;/:\-–—]+|[\s,;/:\-–—]+$/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function extractPhonesFromSegment(segment, isFromAddress) {
  const results = [];
  PHONE_RE.lastIndex = 0;
  const matches = [];
  let match;
  while ((match = PHONE_RE.exec(segment)) !== null) {
    matches.push({
      raw: match[1],
      ext: match[2] || '',
      start: match.index,
      end: match.index + match[0].length
    });
  }
  if (matches.length === 0) return results;

  for (let i = 0; i < matches.length; i++) {
    const m = matches[i];
    const number = normalizePhoneDigits(m.raw);
    if (!number) continue;

    let label = '';
    if (isFromAddress) {
      // Only grab up to 2 short words immediately after the phone (e.g. "тел 89268450425 Наталья")
      const after = segment.slice(m.end).replace(/^[\s,;:.\-–—]+/, '');
      const nameMatch = after.match(/^([а-яёa-z]+(?:\s+[а-яёa-z]+)?)/iu);
      if (nameMatch) label = cleanLabelText(nameMatch[1]);
    } else if (matches.length === 1) {
      const before = segment.slice(0, m.start);
      const after = segment.slice(m.end);
      label = cleanLabelText(`${before} ${after}`);
    } else {
      const prevEnd = i === 0 ? 0 : matches[i - 1].end;
      const nextStart = i === matches.length - 1 ? segment.length : matches[i + 1].start;
      const localBefore = cleanLabelText(segment.slice(prevEnd, m.start));
      const localAfter = cleanLabelText(segment.slice(m.end, nextStart));
      label = cleanLabelText(`${localBefore} ${localAfter}`);
    }

    results.push({
      number,
      displayNumber: formatPhoneDisplay(number, m.ext),
      label,
      ext: m.ext,
      isMobile: /^\+79\d{9}$/.test(number)
    });
  }

  return results;
}

export function extractContacts(rawContact, rawAddress = '') {
  const contactText = String(rawContact ?? '').replace(/\u00a0/g, ' ').trim();
  const addressText = String(rawAddress ?? '').replace(/\u00a0/g, ' ').trim();

  const collected = [];

  if (contactText) {
    // Split on "/" or newline if segments contain separate phones (e.g. R23)
    const parts = contactText.split(/\s*[\/\n]\s*/).filter(Boolean);
    const partsWithPhones = parts.filter((p) => {
      PHONE_RE.lastIndex = 0;
      return PHONE_RE.test(p);
    });

    if (partsWithPhones.length >= 2) {
      for (const part of parts) {
        collected.push(...extractPhonesFromSegment(part, false));
      }
    } else {
      // Single phone with possible notes across "/" or "\n" (keep label readable, e.g. R52)
      collected.push(...extractPhonesFromSegment(normalizeWhitespace(contactText), false));
    }
  }

  if (addressText) {
    collected.push(...extractPhonesFromSegment(addressText, true));
  }

  // Deduplicate by number + ext, keeping the richer label
  const deduped = new Map();
  for (const ph of collected) {
    const key = `${ph.number}:${ph.ext}`;
    if (!deduped.has(key)) {
      deduped.set(key, ph);
    } else {
      const existing = deduped.get(key);
      if (!existing.label && ph.label) {
        existing.label = ph.label;
      }
    }
  }

  return Array.from(deduped.values());
}

function colLettersToIndex(col) {
  let idx = 0;
  for (let i = 0; i < col.length; i++) {
    idx = idx * 26 + (col.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function detectHeaderAndColumns(rows) {
  const scanLimit = Math.min(rows.length, 10);
  let headerRowIdx = -1;
  let bestScore = 0;
  let bestCols = null;

  for (let i = 0; i < scanLimit; i++) {
    const cells = rows[i].cells;
    const colMap = {};
    let score = 0;

    for (const [col, cell] of Object.entries(cells)) {
      const h = normalizeWhitespace(cell.value).toLowerCase();
      if (!h) continue;

      if (!colMap.fio && /(?:фио|имя|получатель|клиент)/.test(h)) {
        colMap.fio = col;
        score += 3;
      } else if (!colMap.address && /(?:адрес|куда|точка)/.test(h)) {
        colMap.address = col;
        score += 3;
      } else if (!colMap.contact && /(?:контакт|тел|телефон|номер|связь)/.test(h)) {
        colMap.contact = col;
        score += 3;
      } else if (!colMap.role && /(?:роль|должность|статус|категория|подарок)/.test(h)) {
        colMap.role = col;
        score += 1;
      } else if (!colMap.date && /(?:дата|день|срок)/.test(h)) {
        colMap.date = col;
        score += 2;
      } else if (!colMap.note && /(?:новый\s*год|коммент|примеч|заметк|пометк)/.test(h)) {
        colMap.note = col;
        score += 1;
      } else if (!/^(?:№|n|#|п\/п)$/i.test(h)) {
        if (!colMap.extra) colMap.extra = [];
        colMap.extra.push(col);
      }
    }

    if (score > bestScore && score >= 4) {
      bestScore = score;
      headerRowIdx = i;
      bestCols = colMap;
    }
  }

  // Fallback for headerless sheets matching standard A=№, B=ФИО, C=Роль, D=Адрес, E=Контакт, F=Новый год
  if (!bestCols) {
    return {
      headerRowIdx: -1,
      cols: { index: 'A', fio: 'B', role: 'C', address: 'D', contact: 'E', note: 'F', extra: [] }
    };
  }

  // Identify likely row-number column (first column left of fio)
  const fioIdx = bestCols.fio ? colLettersToIndex(bestCols.fio) : 1;
  for (const col of Object.keys(rows[headerRowIdx].cells)) {
    if (colLettersToIndex(col) < fioIdx && !Object.values(bestCols).includes(col)) {
      bestCols.index = col;
    }
  }
  if (!bestCols.index && fioIdx === 1) {
    bestCols.index = 'A';
  }

  return { headerRowIdx, cols: bestCols };
}

function getDominantRowColor(cells, preferredCols) {
  const counts = new Map();
  const colsToCheck = preferredCols.filter(Boolean);
  for (const col of colsToCheck) {
    const color = cells[col]?.fillColor;
    if (color) {
      counts.set(color, (counts.get(color) || 0) + 1);
    }
  }
  if (counts.size === 0) {
    for (const cell of Object.values(cells)) {
      if (cell.fillColor) {
        counts.set(cell.fillColor, (counts.get(cell.fillColor) || 0) + 1);
      }
    }
  }
  let bestColor = null;
  let bestCount = 0;
  for (const [color, count] of counts.entries()) {
    if (count > bestCount) {
      bestCount = count;
      bestColor = color;
    }
  }
  return bestColor;
}

function tryParseDateValue(raw) {
  const s = normalizeWhitespace(raw);
  if (!s) return null;

  // ISO YYYY-MM-DD
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;

  // DD.MM.YYYY or DD.MM
  m = s.match(/^(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?$/);
  if (m) {
    const dd = m[1].padStart(2, '0');
    const mm = m[2].padStart(2, '0');
    const yyyy = m[3]
      ? (m[3].length === 2 ? `20${m[3]}` : m[3])
      : String(new Date().getFullYear());
    return `${yyyy}-${mm}-${dd}`;
  }

  return null;
}

function generateId(seed) {
  return `rec_${seed}_${Math.random().toString(36).slice(2, 7)}`;
}

export function createRecipientItem(data, order = 0) {
  const id = data.id || generateId(Date.now());
  const item = {
    id,
    fio: normalizeWhitespace(data.fio),
    fioKey: '',
    role: normalizeWhitespace(data.role || ''),
    note: normalizeWhitespace(data.note || ''),
    section: normalizeWhitespace(data.section || ''),
    rawAddress: String(data.rawAddress ?? '').trim(),
    cleanAddress: '',
    addressGroupKey: '',
    rawContact: String(data.rawContact ?? '').trim(),
    phones: [],
    rowColor: data.rowColor || null,
    date: data.date || null,
    passStatus: data.passStatus || 'none',
    comment: data.comment || '',
    delivered: Boolean(data.delivered),
    deliveredAt: data.deliveredAt || null,
    manualEdits: {
      address: Boolean(data.manualEdits?.address),
      contact: Boolean(data.manualEdits?.contact),
      fio: Boolean(data.manualEdits?.fio)
    },
    sourceRow: data.sourceRow || null,
    order,
    updatedAt: Date.now()
  };
  return recomputeItem(item);
}

export function recomputeItem(item) {
  item.fio = normalizeWhitespace(item.fio);
  item.fioKey = normalizeFioKey(item.fio);
  const { cleanAddress: cleaned } = cleanAddress(item.rawAddress);
  item.cleanAddress = cleaned;
  item.addressGroupKey = buildAddressGroupKey(cleaned, item.id);
  item.phones = extractContacts(item.rawContact, item.rawAddress);
  item.updatedAt = Date.now();
  return item;
}

export function parseSheetsToItems(parsedFile) {
  const allItems = [];
  let globalOrder = 0;

  for (const sheet of parsedFile.sheets || []) {
    const rows = sheet.rows || [];
    if (rows.length === 0) continue;

    const { headerRowIdx, cols } = detectHeaderAndColumns(rows);
    const sheetDate = tryParseDateValue(sheet.name);
    let currentSection = '';

    for (let i = headerRowIdx + 1; i < rows.length; i++) {
      const { rowNumber, cells } = rows[i];

      const indexVal = cols.index ? normalizeWhitespace(cells[cols.index]?.value || '') : '';
      const fioVal = cols.fio ? normalizeWhitespace(cells[cols.fio]?.value || '') : '';
      const roleVal = cols.role ? normalizeWhitespace(cells[cols.role]?.value || '') : '';
      const addressVal = cols.address ? String(cells[cols.address]?.value ?? '').trim() : '';
      const contactVal = cols.contact ? String(cells[cols.contact]?.value ?? '').trim() : '';
      const dateVal = cols.date ? tryParseDateValue(cells[cols.date]?.value || '') : null;

      const noteParts = [];
      if (cols.note) {
        const nv = normalizeWhitespace(cells[cols.note]?.value || '');
        if (nv) noteParts.push(nv);
      }
      if (Array.isArray(cols.extra)) {
        for (const extraCol of cols.extra) {
          const ev = normalizeWhitespace(cells[extraCol]?.value || '');
          if (ev) noteParts.push(ev);
        }
      }

      // Skip completely empty rows
      if (!indexVal && !fioVal && !roleVal && !addressVal && !contactVal && noteParts.length === 0) {
        continue;
      }

      // Detect section header row (like A66: "Дополнительно" with no FIO/address/contact)
      if (indexVal && !fioVal && !addressVal && !contactVal && !roleVal) {
        currentSection = indexVal;
        continue;
      }

      // Skip rows that have no name at all unless they have an address or contact
      if (!fioVal && !addressVal && !contactVal) {
        continue;
      }

      const rowColor = getDominantRowColor(cells, [cols.fio, cols.role, cols.address, cols.contact, cols.note]);
      const id = `row_${rowNumber}_${globalOrder}`;

      const item = createRecipientItem(
        {
          id,
          fio: fioVal || indexVal || `Без имени #${rowNumber}`,
          role: roleVal,
          note: noteParts.join(' · '),
          section: currentSection,
          rawAddress: addressVal,
          rawContact: contactVal,
          rowColor,
          date: dateVal || sheetDate || null,
          sourceRow: rowNumber
        },
        globalOrder++
      );

      allItems.push(item);
    }
  }

  return allItems;
}

export function mergeItems(existingItems, incomingItems) {
  // Queue matching by fioKey so duplicate names stay paired deterministically
  const buckets = new Map();
  for (const existing of existingItems) {
    const key = existing.fioKey || normalizeFioKey(existing.fio);
    if (!buckets.has(key)) buckets.set(key, []);
    buckets.get(key).push(existing);
  }

  const usedIds = new Set();
  const merged = [];
  let updated = 0;
  let added = 0;

  for (let i = 0; i < incomingItems.length; i++) {
    const inc = incomingItems[i];
    const key = inc.fioKey || normalizeFioKey(inc.fio);
    const queue = buckets.get(key);
    const match = queue && queue.length > 0 ? queue.shift() : null;

    if (match) {
      usedIds.add(match.id);
      const next = {
        ...match,
        fio: match.manualEdits?.fio ? match.fio : inc.fio,
        role: inc.role,
        note: inc.note,
        section: inc.section,
        rowColor: inc.rowColor,
        rawAddress: match.manualEdits?.address ? match.rawAddress : inc.rawAddress,
        rawContact: match.manualEdits?.contact ? match.rawContact : inc.rawContact,
        // Preserve courier state
        date: match.date || inc.date || null,
        passStatus: match.passStatus || 'none',
        comment: match.comment || '',
        delivered: Boolean(match.delivered),
        deliveredAt: match.deliveredAt || null,
        manualEdits: { ...(match.manualEdits || { address: false, contact: false, fio: false }) },
        sourceRow: inc.sourceRow,
        order: i
      };
      merged.push(recomputeItem(next));
      updated++;
    } else {
      merged.push({ ...inc, order: i });
      added++;
    }
  }

  // Keep any manually added or no-longer-in-file records so user notes are never lost
  let preserved = 0;
  let tailOrder = merged.length;
  for (const existing of existingItems) {
    if (!usedIds.has(existing.id)) {
      merged.push({ ...existing, order: tailOrder++ });
      preserved++;
    }
  }

  return { merged, stats: { updated, added, preserved } };
}

export function buildNavUrl(cleanAddr, navMode = 'maps_search') {
  if (!cleanAddr) return '';
  const encoded = encodeURIComponent(cleanAddr);
  switch (navMode) {
    case 'maps_route':
      return `https://yandex.ru/maps/?rtext=~${encoded}&rtt=auto`;
    case 'navi':
      return `yandexnavi://map_search?text=${encoded}`;
    case 'maps_search':
    default:
      return `https://yandex.ru/maps/?text=${encoded}`;
  }
}

export function buildTelHref(phone) {
  if (!phone?.number) return '';
  const clean = phone.number.replace(/[^\d+]/g, '');
  return phone.ext ? `tel:${clean},${phone.ext}` : `tel:${clean}`;
}

export function buildWhatsAppUrl(phone) {
  if (!phone?.number || !phone.isMobile) return '';
  return `https://wa.me/${phone.number.replace(/^\+/, '')}`;
}

export function buildTelegramUrl(phone) {
  if (!phone?.number || !phone.isMobile) return '';
  return `https://t.me/${phone.number}`;
}
