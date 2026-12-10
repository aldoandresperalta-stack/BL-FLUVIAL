import type {
  BLInstructionData,
  ContainerItem,
  DocxTemplateContext,
} from '../types/bl';

export function createEmptyBLData(): BLInstructionData {
  return {
    shipper: '',
    booking_number: '',
    destino_final: '',
    descripcion_mercaderia: '',
    peso_bruto_total: '',
    peso_tara_total: '',
    peso_total: '',
    bl_maritimo_nr: '',
    buque_maritimo: '',
    incluir_cntr_resumen: true,
    cntr_resumen: '',
    contenedores: [],
  };
}

export function createContainerId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `cnt-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Regla de precinto único de línea:
 * Mantiene siempre un solo precinto por contenedor, priorizando
 * el precinto de la línea marítima que empieza con "EMC..." (ej. EMCA123456).
 */
export function extractSingleLineSeal(rawSeal: string | undefined | null): string {
  const value = (rawSeal ?? '').trim();
  if (!value) return '';

  const emcMatch = value.match(/\bEMC[A-Z0-9-]*\b/i);
  if (emcMatch) {
    return emcMatch[0].toUpperCase();
  }

  // Si no hay un código que empiece con EMC, conservar solo el primer token único
  const tokens = value
    .split(/[\s/,;|\n]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  return tokens[0] ?? '';
}

/**
 * Normaliza el tipo de contenedor para generar el resumen cantidad + tipo
 * en el formato operativo: 1X40’SH, 1x20 SD, 1x40RH, etc.
 */
export function normalizeCntrTypeLabel(tipo: string): string {
  const upper = (tipo || '').trim().toUpperCase().replace(/[’`]/g, "'");
  if (!upper) return '';

  if (upper.includes('40')) {
    if (upper.includes('RH') || upper.includes('RF') || upper.includes('REEF')) {
      return '40RH';
    }
    return '40’SH';
  }

  if (upper.includes('20')) {
    if (upper.includes('RH') || upper.includes('RF') || upper.includes('REEF')) {
      return '20RH';
    }
    return '20 SD';
  }

  return upper;
}

export function buildCntrSummaryFromContainers(
  contenedores: ContainerItem[]
): string {
  if (!contenedores.length) return '';

  const counts = new Map<string, number>();
  for (const c of contenedores) {
    const label = normalizeCntrTypeLabel(c.tipo);
    if (!label) continue;
    counts.set(label, (counts.get(label) ?? 0) + 1);
  }

  if (counts.size === 0) return '';

  const parts: string[] = [];
  for (const [label, qty] of counts.entries()) {
    if (label === '40’SH') {
      parts.push(`${qty}X40’SH`);
    } else if (label === '20 SD') {
      parts.push(`${qty}x20 SD`);
    } else if (label === '40RH') {
      parts.push(`${qty}x40RH`);
    } else {
      parts.push(`${qty}x${label}`);
    }
  }

  return parts.join(' / ');
}

function parseFlexibleNumber(
  raw: string | undefined | null,
  preferThreeDigitsAsDecimal = false
): number | null {
  const input = (raw ?? '').trim();
  if (!input) return null;

  const match = input.match(/-?\d+(?:[.,]\d+)*/);
  if (!match) return null;
  const cleaned = match[0];

  const hasDot = cleaned.includes('.');
  const hasComma = cleaned.includes(',');
  let normalized = cleaned;

  if (hasDot && hasComma) {
    const lastDot = cleaned.lastIndexOf('.');
    const lastComma = cleaned.lastIndexOf(',');
    if (lastComma > lastDot) {
      normalized = cleaned.replace(/\./g, '').replace(',', '.');
    } else {
      normalized = cleaned.replace(/,/g, '');
    }
  } else if (hasComma) {
    const parts = cleaned.split(',');
    if (parts.length === 2) {
      const decimals = parts[1];
      if (
        decimals.length === 3 &&
        !preferThreeDigitsAsDecimal &&
        /^\d{1,3}$/.test(parts[0].replace('-', ''))
      ) {
        normalized = cleaned.replace(/,/g, '');
      } else {
        normalized = cleaned.replace(',', '.');
      }
    } else {
      normalized = cleaned.replace(/,/g, '');
    }
  } else if (hasDot) {
    const parts = cleaned.split('.');
    if (parts.length === 2) {
      const decimals = parts[1];
      if (
        decimals.length === 3 &&
        !preferThreeDigitsAsDecimal &&
        /^\d{1,3}$/.test(parts[0].replace('-', ''))
      ) {
        normalized = cleaned.replace(/\./g, '');
      }
    } else {
      normalized = cleaned.replace(/\./g, '');
    }
  }

  const parsed = Number.parseFloat(normalized);
  return Number.isFinite(parsed) ? parsed : null;
}

function formatNumberAsWeightKgs(num: number): string {
  const rounded = Math.round(num * 100) / 100;
  const fixed = Math.abs(rounded).toFixed(2);
  const [intPart, decPart] = fixed.split('.');
  const withThousands = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  const sign = rounded < 0 ? '-' : '';
  return `${sign}${withThousands},${decPart} KGS`;
}

/**
 * Formatea pesos siempre como "0.000,00 KGS".
 */
export function formatWeightKgs(raw: string | undefined | null): string {
  const value = (raw ?? '').trim();
  if (!value) return '';

  const num = parseFlexibleNumber(value, false);
  if (num === null) return value;

  const isMetricTons =
    /\b(?:MT|TM|TN|TONS?|TONELADAS?)\b/i.test(value) &&
    !/\bKGS?\b/i.test(value);
  const kgs = isMetricTons ? num * 1000 : num;

  return formatNumberAsWeightKgs(kgs);
}

/**
 * Calcula PESO TOTAL automáticamente sumando PESO BRUTO TOTAL + PESO TARA TOTAL
 * cuando ambos campos tienen un valor numérico válido.
 */
export function computeTotalWeightKgs(
  pesoBrutoTotal: string | undefined | null,
  pesoTaraTotal: string | undefined | null
): string | null {
  const brutoNum = parseFlexibleNumber(pesoBrutoTotal, false);
  const taraNum = parseFlexibleNumber(pesoTaraTotal, false);
  if (brutoNum === null || taraNum === null) return null;
  return formatNumberAsWeightKgs(brutoNum + taraNum);
}

/**
 * Devuelve el metraje cúbico máximo permitido según el tamaño del contenedor:
 * 76.2 M3 para 40" y 33.1 M3 para 20".
 */
export function getMaxM3ForType(tipo: string | undefined | null): number | null {
  const normalized = (tipo ?? '').trim().toUpperCase();
  if (!normalized) return null;
  if (normalized.includes('40')) return 76.2;
  if (normalized.includes('20')) return 33.1;
  return null;
}

/**
 * Formatea M3 con tope máximo según tamaño (76.2 M3 para 40" y 33.1 M3 para 20").
 * Muestra hasta un decimal (ej. "76.2 M3", "33.1 M3"); si no tiene decimal queda entero (ej. "66 M3").
 */
export function formatM3Value(
  raw: string | undefined | null,
  tipo?: string | undefined | null
): string {
  const value = (raw ?? '').trim();
  if (!value) return '';

  const num = parseFlexibleNumber(value, true);
  if (num === null) return value;

  const maxM3 = getMaxM3ForType(tipo);
  const clamped = maxM3 !== null && num > maxM3 ? maxM3 : num;
  const rounded = Math.round(clamped * 10) / 10;
  const formattedNum = Number.isInteger(rounded)
    ? String(rounded)
    : rounded.toFixed(1);

  return `${formattedNum} M3`;
}

/**
 * Regla de M3:
 * Si el cliente NO envió el metraje cúbico (M3) de un contenedor,
 * asignar automáticamente el valor máximo: "76.2 M3" si es de 40" y "33.1 M3" si es de 20".
 */
export function inferM3FromType(tipo: string): string {
  const maxM3 = getMaxM3ForType(tipo);
  if (maxM3 === null) return '';
  const rounded = Math.round(maxM3 * 10) / 10;
  return `${Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(1)} M3`;
}

export function isM3Empty(m3: string | undefined | null): boolean {
  const value = (m3 ?? '').trim().toUpperCase();
  if (!value || value === '-' || value === 'N/A' || value === 'S/D') {
    return true;
  }
  const parsed = parseFlexibleNumber(value, true);
  return parsed !== null && parsed <= 0;
}

/**
 * Elimina ÚNICAMENTE cláusulas de flete (ej. "FREIGHT PREPAID", "FREIGHT COLLECT" y variantes)
 * y de días libres / detention / demurrage (ej. "14 DAYS FREE DETENTION / DEMURRAGE AT FINAL DESTINATION",
 * "FREE DAYS", "FREE TIME", "DÍAS LIBRES" y variantes).
 * Nunca elimina ni modifica ningún otro dato de la descripción de la mercadería.
 */
export function stripFreightAndFreeDays(text: string | undefined | null): string {
  const normalized = (text ?? '').replace(/\r\n/g, '\n');
  if (!normalized.trim()) return '';

  const phrasePatterns: RegExp[] = [
    // Variantes de "14 DAYS FREE DETENTION / DEMURRAGE AT FINAL DESTINATION"
    /\b\d+\s*(?:CALENDAR\s+|WORKING\s+)?DAYS?\s+FREE(?:\s+(?:OF\s+)?(?:TIME|DAYS|DETENTION|DEMURRAGE|COMBINED|STORAGE))?(?:\s*[\/&,-]\s*(?:FREE\s+)?(?:DETENTION|DEMURRAGE|TIME|STORAGE))*(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?(?:\s*[\/&-])?/gi,
    // Variantes de "FREE DAYS / FREE TIME / FREE DETENTION / FREE DEMURRAGE"
    /\bFREE\s+(?:DAYS?|TIME)(?:\s+(?:OF\s+)?(?:DETENTION|DEMURRAGE|COMBINED|STORAGE))?(?:\s*[\/&,-]\s*(?:DETENTION|DEMURRAGE|TIME|STORAGE))*(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?(?:\s*[\/&-])?/gi,
    /\bFREE\s+(?:DETENTION|DEMURRAGE)(?:\s*[\/&,-]\s*(?:DETENTION|DEMURRAGE))*(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?(?:\s*[\/&-])?/gi,
    // Continuación o frase explícita de DETENTION / DEMURRAGE en destino o combinada
    /\b(?:DETENTION|DEMURRAGE)\s*[\/&]\s*(?:DETENTION|DEMURRAGE)(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?/gi,
    /\b(?:DETENTION|DEMURRAGE)\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO)\b/gi,
    // Variantes en español ("14 DIAS LIBRES...", "DIAS LIBRES DE DEMORA Y ESTADIA...")
    /\b\d*\s*D[IÍ]AS?\s+LIBRES(?:\s+DE\s+(?:DEMORA|DETENCI[OÓ]N|ESTAD[IÍ]A|SOBREESTAD[IÍ]A|CONTENEDOR(?:ES)?)(?:\s*(?:\/|&|,|\bY\b)\s*(?:DEMORA|DETENCI[OÓ]N|ESTAD[IÍ]A|SOBREESTAD[IÍ]A|CONTENEDOR(?:ES)?))*)?(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|DESTINO(?:\s+FINAL)?|PUERTO))?(?:\s*[\/&-])?/gi,
    // Variantes de "FREIGHT PREPAID" / "FREIGHT COLLECT" / "FLETE PREPAID"
    /\b(?:OCEAN\s+|SEA\s+|MARITIME\s+|AIR\s+)?(?:FREIGHT|FLETE)(?:\s+TERMS?)?(?:\s*[:\-]\s*|\s+)(?:PREPAID|COLLECT|PAYABLE\s+(?:AT|IN)\s+(?:DESTINATION|ORIGIN|DESTINO|ORIGEN)|PAGADO(?:\s+EN\s+ORIGEN)?|A\s+COBRAR(?:\s+EN\s+DESTINO)?)\b\.?/gi,
  ];

  const lines = normalized.split('\n');
  const keptLines: string[] = [];
  let prevLineWasFreeDaysSlash = false;

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();

    if (!trimmed) {
      if (!prevLineWasFreeDaysSlash) {
        keptLines.push(rawLine);
      }
      prevLineWasFreeDaysSlash = false;
      continue;
    }

    // Si la línea anterior era una cláusula de free days/detention terminada en "/" o "&",
    // y esta línea solo continúa con "DEMURRAGE...", "DETENTION..." o "AT FINAL DESTINATION"
    if (
      prevLineWasFreeDaysSlash &&
      /^(?:(?:FREE\s+)?(?:DETENTION|DEMURRAGE)|(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))[\s./-]*$/i.test(
        trimmed
      )
    ) {
      prevLineWasFreeDaysSlash = /[\/,&-]$/.test(trimmed);
      continue;
    }

    let updated = rawLine;
    let hadMatch = false;

    for (const rx of phrasePatterns) {
      const next = updated.replace(rx, ' ');
      if (next !== updated) {
        updated = next;
        hadMatch = true;
      }
    }

    if (!hadMatch) {
      keptLines.push(rawLine);
      prevLineWasFreeDaysSlash = false;
      continue;
    }

    const endsWithFreeDaysConnector = /[\/,&-]\s*$/.test(trimmed);
    const cleaned = updated
      .replace(/["“”]\s*["“”]|['‘’]\s*['‘’]/g, ' ')
      .replace(/\s{2,}/g, ' ')
      .replace(/^[\s;|,/-]+|[\s;|,/-]+$/g, '')
      .trim();

    if (!cleaned || /^[\s"'“”‘’.;,|/-]+$/.test(cleaned)) {
      prevLineWasFreeDaysSlash = endsWithFreeDaysConnector;
      continue;
    }

    keptLines.push(cleaned);
    prevLineWasFreeDaysSlash = false;
  }

  return keptLines
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function applyContainerM3Rule(
  raw: Partial<ContainerItem>
): ContainerItem {
  const tipo = (raw.tipo ?? '').trim();
  const rawM3 = (raw.m3 ?? '').trim();
  const precinto = extractSingleLineSeal(raw.precinto);

  if (isM3Empty(rawM3)) {
    const autoM3 = inferM3FromType(tipo);
    return {
      id: raw.id || createContainerId(),
      numero: (raw.numero ?? '').trim(),
      tipo,
      precinto,
      bultos: (raw.bultos ?? '').trim(),
      peso_bruto: formatWeightKgs(raw.peso_bruto),
      m3: autoM3,
      m3Auto: Boolean(autoM3),
    };
  }

  return {
    id: raw.id || createContainerId(),
    numero: (raw.numero ?? '').trim(),
    tipo,
    precinto,
    bultos: (raw.bultos ?? '').trim(),
    peso_bruto: formatWeightKgs(raw.peso_bruto),
    m3: formatM3Value(rawM3, tipo),
    m3Auto: Boolean(raw.m3Auto),
  };
}

function singularizeBultoUnitWord(word: string): string {
  const map: Record<string, string> = {
    PACKAGES: 'PACKAGE',
    PKGS: 'PKG',
    BAGS: 'BAG',
    PALLETS: 'PALLET',
    CARTONS: 'CARTON',
    CTNS: 'CTN',
    BOXES: 'BOX',
    BULTOS: 'BULTO',
    CAJAS: 'CAJA',
    BOLSAS: 'BOLSA',
    PIEZAS: 'PIEZA',
    PIECES: 'PIECE',
    PCS: 'PC',
    DRUMS: 'DRUM',
    ROLLS: 'ROLL',
    CRATES: 'CRATE',
    BUNDLES: 'BUNDLE',
    SACKS: 'SACK',
    UNITS: 'UNIT',
    UNIDADES: 'UNIDAD',
  };
  return map[word] ?? word;
}

function normalizeBultosComparable(val: string): string {
  const cleaned = (val || '')
    .toUpperCase()
    .replace(
      /^(?:CANTIDAD(?:\s+Y\s+TIPO)?\s+DE\s+BULTOS?|BULTOS?|PACKAGES?|PKGS?|PIECES?|PCS)\s*[:\-]?\s*/i,
      ''
    )
    .replace(/[.,]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  const match = cleaned.match(/^(\d+)\s+(.+)$/);
  if (!match) return cleaned;
  const words = match[2].trim().split(' ');
  words[words.length - 1] = singularizeBultoUnitWord(words[words.length - 1]);
  return `${match[1]} ${words.join(' ')}`;
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Evita duplicar la cantidad/tipo de bultos dentro de la descripción de mercadería
 * cuando ya está cargada en la columna CANTIDAD Y TIPO DE BULTO POR CONTENEDOR.
 */
export function removeDuplicateBultosFromDescription(
  descripcion: string | undefined | null,
  contenedores: Array<{ bultos: string }>
): string {
  const text = (descripcion ?? '').replace(/\r\n/g, '\n').trim();
  if (!text || contenedores.length === 0) return text;

  const comparableTargets = new Set<string>();
  const prefixVariants: string[] = [];

  const unitTotals = new Map<string, number>();
  for (const c of contenedores) {
    const raw = (c.bultos || '').trim();
    if (!raw) continue;
    const comp = normalizeBultosComparable(raw);
    if (comp) {
      comparableTargets.add(comp);
      prefixVariants.push(comp);
    }
    const m = comp.match(/^(\d+)\s+(.+)$/);
    if (m) {
      const qty = Number.parseInt(m[1], 10);
      const unit = m[2].trim();
      unitTotals.set(unit, (unitTotals.get(unit) ?? 0) + qty);
    }
  }

  for (const [unit, totalQty] of unitTotals.entries()) {
    const summed = `${totalQty} ${unit}`;
    comparableTargets.add(summed);
    prefixVariants.push(summed);
  }

  if (comparableTargets.size === 0) return text;

  const keptLines: string[] = [];
  for (const line of text.split('\n')) {
    const trimmed = line.trim();
    if (!trimmed) {
      keptLines.push(line);
      continue;
    }

    const compLine = normalizeBultosComparable(trimmed);
    if (comparableTargets.has(compLine)) {
      continue;
    }

    let cleanedLine = line;
    for (const target of prefixVariants) {
      const m = target.match(/^(\d+)\s+(.+)$/);
      if (!m) continue;
      const numDigits = m[1];
      const unitPattern = escapeRegExp(m[2]).replace(/\s+/g, '\\s+');
      const numWithSep = numDigits.split('').join('[.,]?');
      const prefixRx = new RegExp(
        `^\\s*${numWithSep}\\s+${unitPattern}\\s+(?:OF|DE)\\s+`,
        'i'
      );
      if (prefixRx.test(cleanedLine)) {
        cleanedLine = cleanedLine.replace(prefixRx, '').trim();
        break;
      }
    }

    if (cleanedLine.trim()) {
      keptLines.push(cleanedLine);
    }
  }

  return keptLines
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function normalizeExtractedBLData(
  raw: Partial<BLInstructionData>
): BLInstructionData {
  const rawContainers = Array.isArray(raw.contenedores) ? raw.contenedores : [];
  const contenedores = rawContainers.map((c) => applyContainerM3Rule(c));
  const autoResumen = buildCntrSummaryFromContainers(contenedores);

  const pesoBrutoTotal = formatWeightKgs(raw.peso_bruto_total);
  const pesoTaraTotal = formatWeightKgs(raw.peso_tara_total);
  const computedTotal = computeTotalWeightKgs(pesoBrutoTotal, pesoTaraTotal);

  return {
    shipper: (raw.shipper ?? '').replace(/\r\n/g, '\n').trim(),
    booking_number: (raw.booking_number ?? '').trim(),
    destino_final: (raw.destino_final ?? '').trim(),
    descripcion_mercaderia: removeDuplicateBultosFromDescription(
      stripFreightAndFreeDays(raw.descripcion_mercaderia),
      contenedores
    ),
    peso_bruto_total: pesoBrutoTotal,
    peso_tara_total: pesoTaraTotal,
    peso_total: computedTotal ?? formatWeightKgs(raw.peso_total),
    bl_maritimo_nr: (raw.bl_maritimo_nr ?? '').trim(),
    buque_maritimo: (raw.buque_maritimo ?? '').trim(),
    incluir_cntr_resumen:
      typeof raw.incluir_cntr_resumen === 'boolean'
        ? raw.incluir_cntr_resumen
        : true,
    cntr_resumen: (raw.cntr_resumen ?? autoResumen).trim(),
    contenedores,
  };
}

/**
 * Construye el contexto exacto para rellenar la plantilla Word con docxtemplater.
 * Regla sin contenedor: si no hay contenedores, deja completamente en blanco
 * contenedor_tipo_precinto, cantidad_bultos y peso_y_m3.
 */
export function buildDocxTemplateContext(
  data: BLInstructionData
): DocxTemplateContext {
  const hasContainers = data.contenedores.length > 0;

  let contenedor_tipo_precinto = '';
  let cantidad_bultos = '';
  let peso_y_m3 = '';

  if (hasContainers) {
    const cntrResumen = data.incluir_cntr_resumen
      ? data.cntr_resumen.trim()
      : '';
    const leadingOffset = cntrResumen ? '\n' : '';

    const cntrLines = data.contenedores
      .map((c) => {
        const singleSeal = extractSingleLineSeal(c.precinto);
        const parts = [c.numero.trim(), singleSeal].filter(Boolean);
        return parts.join(' / ') || ' ';
      })
      .join('\n');
    contenedor_tipo_precinto = `${leadingOffset}${cntrLines}`;

    const hasAnyBultos = data.contenedores.some((c) => c.bultos.trim().length > 0);
    const bultosLines = hasAnyBultos
      ? data.contenedores.map((c) => c.bultos.trim() || ' ').join('\n')
      : '';

    cantidad_bultos = [cntrResumen, bultosLines].filter(Boolean).join('\n');

    const pesoM3Lines = data.contenedores
      .map((c) => {
        const effectiveM3 = isM3Empty(c.m3)
          ? inferM3FromType(c.tipo)
          : formatM3Value(c.m3, c.tipo);
        const parts = [formatWeightKgs(c.peso_bruto), effectiveM3].filter(
          Boolean
        );
        return parts.join(' / ') || ' ';
      })
      .join('\n');
    peso_y_m3 = `${leadingOffset}${pesoM3Lines}`;
  }

  const ctxBrutoTotal = formatWeightKgs(data.peso_bruto_total);
  const ctxTaraTotal = formatWeightKgs(data.peso_tara_total);
  const ctxComputedTotal = computeTotalWeightKgs(ctxBrutoTotal, ctxTaraTotal);

  return {
    shipper: data.shipper.trim(),
    booking_number: data.booking_number.trim(),
    destino_final: data.destino_final.trim(),
    contenedor_tipo_precinto,
    cantidad_bultos,
    descripcion_mercaderia: removeDuplicateBultosFromDescription(
      stripFreightAndFreeDays(data.descripcion_mercaderia),
      data.contenedores
    ),
    peso_y_m3,
    peso_bruto_total: ctxBrutoTotal,
    peso_tara_total: ctxTaraTotal,
    peso_total: ctxComputedTotal ?? formatWeightKgs(data.peso_total),
    bl_maritimo_nr: data.bl_maritimo_nr.trim(),
    buque_maritimo: data.buque_maritimo.trim(),
  };
}
