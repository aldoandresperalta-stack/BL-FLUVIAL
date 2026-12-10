import 'dotenv/config';
import express, { type NextFunction, type Request, type Response } from 'express';
import path from 'path';
import fs from 'fs';
import { createRequire } from 'node:module';
import mammoth from 'mammoth';
import WordExtractor from 'word-extractor';
import PizZip from 'pizzip';
import {
  GoogleGenAI,
  MediaResolution,
  ThinkingLevel,
  Type,
} from '@google/genai';
import { createServer as createViteServer } from 'vite';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx') as typeof import('xlsx');

const PORT = Number(process.env.PORT) || 3000;

const EXTRACTION_SYSTEM_INSTRUCTION = `Eres un especialista senior en documentación de comercio exterior, OCR de documentos navieros y logística marítima/fluvial (Hidrovía Paraguay-Paraná / Unimarine Paraguay S.A.).
Tu tarea es extraer con máxima precisión los datos de la instrucción de embarque marítima del cliente O de un Bill of Lading / Copy Non-Negotiable / Draft BL / Booking Confirmation / Packing List / planilla Excel / correo / imagen escaneada o captura de pantalla para generar la instrucción de BL Fluvial.

REGLAS DE OCR Y LECTURA VISUAL (MUY IMPORTANTE PARA PDFS ESCANEADOS E IMÁGENES):
- Leé TODAS las páginas del documento (incluyendo anexos o páginas siguientes con más contenedores o descripción).
- Ignorá marcas de agua diagonales o de fondo ("COPY", "NON-NEGOTIABLE", "DRAFT", "ORIGINAL", "SURRENDERED", sellos, códigos de barras o QR) leyendo con precisión el texto debajo de ellas.
- Verificá carácter por carácter en números críticos:
  * Números de contenedor (estándar ISO 6346: 4 letras mayúsculas + 7 dígitos, ej. EISU8572070, TGBU4007858). No confundas 0 con O, 1 con I/L, 5 con S, 8 con B, 6 con G.
  * Precintos (Seals), priorizando siempre el precinto de línea que empieza con "EMC" (ej. EMCSDQ6664, EMCA987654).
  * Pesos y volúmenes (ej. 25000.000 KGS, 50,000.000 KGS, 65.0000 CBM), manteniendo la alineación horizontal exacta de cada fila de la tabla de contenedores.
  * Razón social, direcciones, RUC/CUIT, teléfonos y correos sin corregir ni inventar caracteres.

REGLAS ESTRICTAS DE EXTRACCIÓN:
1. NO inventes, supongas ni completes datos que no aparezcan en el documento. Si un dato no figura, devuelve cadena vacía "".
2. shipper: Razón social y datos completos del Shipper/Exportador (en un Bill of Lading corresponde a la casilla "(2) Shipper / Exporter"). La PRIMERA línea DEBE ser únicamente el nombre/razón social del Shipper, y las líneas siguientes (separadas por salto de línea) deben incluir dirección, RUC/CUIT, teléfono o correo si están presentes.
3. booking_number: Número de Booking / BKG / Reserva si figura explícitamente (por ejemplo "Booking No." o en "(6) Export References" si indica booking). En un Bill of Lading de naviera (ej. Evergreen Line) donde no exista un campo separado de Booking, extrae el número de "(5) Document No." (ej. "370600008569") o la parte numérica del B/L sin el prefijo de la naviera.
4. destino_final: Destino final (Final Destination / "(17) Place of Delivery" / "(16) Port of Discharge" si no hay Place of Delivery). Si aparece en varias líneas (ej. ciudad y país), unilo limpiamente en una sola línea (ej. "PASIR GUDANG, MALAYSIA").
5. descripcion_mercaderia: Transcribí de forma LITERAL, COMPLETA y SIN BORRAR NI MODIFICAR ningún dato original de la mercadería (en un BL corresponde a "(18) Marks & Nos." cuando tenga marcas como "N/M" y "(20) Description of Goods": descripción de la mercadería, marcas, peso neto/bruto declarado dentro de la descripción, código HS / NCM, leyendas como SHIPPER'S LOAD & COUNT o SHIPPED ON BOARD).
   - NUNCA borres, acortes ni resumas nada de la descripción de la mercadería.
   - NO dupliques la cantidad ni el tipo de bultos (ej. "1,200 BAGS", "24 PALLETS", "800 CARTONS", "2 PACKAGES") dentro de descripcion_mercaderia cuando ya estén cargados en contenedores[].bultos: ese dato debe ir ÚNICAMENTE en contenedores[].bultos (campo "CANTIDAD Y TIPO DE BULTO POR CONTENEDOR").
   - En documentos tipo Bill of Lading / Copy Non-Negotiable, NO incluyas dentro de descripcion_mercaderia: las líneas de peso/CBM por contenedor ni el tipo de equipo (ej. "25000.000 KGS 65.0000 CBM (HI-CUBE)", "2 X 40H"), ni los totales de cabecera/pie del formulario del BL ("(22) TOTAL NUMBER OF CONTAINERS...", "TWO(2) CONTAINERS ONLY", "FCL/FCL O/O", "AS ARRANGED", fechas/firmas del pie).
   - MANTENÉ EXACTAMENTE EL MISMO ORDEN en que aparecen en el documento.
   - Conservá los saltos de línea (\n) entre cada ítem, párrafo o bloque de datos para que sea claro y fácil de leer.
   - NO reordenes las líneas, NO traduzcas, NO reformatees números ni inventes datos.
   - Lo ÚNICO que debés omitir de descripcion_mercaderia son cláusulas de flete (ej. "FREIGHT PREPAID", "FREIGHT COLLECT", "OCEAN FREIGHT PREPAID", '"OCEAN FREIGHT PREPAID"', "FLETE PREPAID" y variantes), cláusulas de días libres / estadía / demora (ej. "14 DAYS FREE DETENTION / DEMURRAGE AT FINAL DESTINATION", "FREE DAYS", "FREE TIME", "DÍAS LIBRES" y variantes) y la cantidad/tipo de bultos duplicada del campo contenedores[].bultos. Todo lo demás debe conservarse íntegro.
6. peso_bruto_total, peso_tara_total, peso_total:
   - peso_bruto_total: Extrae el Peso Bruto Total de la mercadería desde cualquier parte del documento: casilla "(21) Gross Weight (KGS)", "Total Gross Weight", "G.W.", "GW", "Peso Bruto Total", pie de tabla, o dentro de la descripción de mercadería (ej. "GROSS WEIGHT : 50.000 KG.", "PESO BRUTO: 24.500 KGS"). Si no existe un total escrito pero cada contenedor tiene peso_bruto, devolvé la suma total con unidad. Si solo hay 1 contenedor con peso_bruto, ese mismo valor es peso_bruto_total. Si la unidad (KGS, KG, MT, TN) figura solo en el encabezado de la columna, igualmente extraé el valor con su unidad (ej. "25000 KGS" o "25.4 MT").
   - peso_tara_total: Extrae si figura explícitamente ("Tare", "Tare Weight", "Tara", "Peso Tara"); si no figura, devuelve "".
   - peso_total: Extrae si figura explícitamente ("Total Weight", "VGM", "Verified Gross Mass", "Peso Total"); si no figura, devuelve "".
7. bl_maritimo_nr: Número de Master BL / Ocean BL / BL Marítimo si figura (en un BL corresponde a "(25) B/L NO." o "(5) Document No."; si el prefijo y el número están en líneas separadas como "EGLV" y "370600008569", unilos en una sola cadena sin salto de línea: "EGLV370600008569"). Si no figura, devuelve "".
8. buque_maritimo: Nombre del buque marítimo / Mother Vessel / Ocean Vessel / "(14) Ocean Vessel/Voy. No." si figura (si hay un campo "(12) Pre-carriage by" distinto de "(14) Ocean Vessel/Voy. No.", prioriza siempre el de "(14) Ocean Vessel/Voy. No."), o "".
9. contenedores: Lista de contenedores mencionados. Para cada uno extrae: numero, tipo (ej. 40'HC, 40H, 40'HS, 40'SH, 20'DV, 20'SD, 40'RH), precinto (Seal), bultos, peso_bruto y m3.
   - En documentos tipo Bill of Lading (como Evergreen Line), los contenedores suelen venir en formato con barras en la columna "(18)", por ejemplo "EISU8572070/40H/EMCSDQ6664/", donde el primer segmento es numero ("EISU8572070"), el segundo es tipo ("40H") y el tercero es precinto ("EMCSDQ6664"); asocia cada contenedor con su fila correspondiente de "(19) Quantity And Kind of Packages" (ej. "1 PACKAGE") y su peso bruto y CBM por contenedor en "(20)/(21)" (ej. "25000.000 KGS" y "65.0000 CBM").
   - IMPORTANTE sobre peso_bruto por contenedor: Buscalo en columnas o etiquetas como "Gross Weight", "G.W.", "GW", "Gr. Wt.", "Peso Bruto", "Bruto", "Cargo Weight", "Weight", "KGS", "KG", "MT", "TN", o junto a cada línea de contenedor. Si la unidad (KGS, KG, MT) está solo en el encabezado de la tabla, agregá la unidad al valor extraído (ej. "24500 KGS"). Si hay 1 solo contenedor y el peso bruto figura una sola vez en el documento, asignalo también a contenedores[0].peso_bruto.
   - IMPORTANTE sobre precinto: Extrae SIEMPRE UN SOLO precinto por contenedor, específicamente el precinto de la línea marítima / armador que empieza con "EMC" (ej. EMC123456, EMCA987654, EMCSDQ6664). Si el documento lista varios precintos (aduana, planta, etc.), devolvé ÚNICAMENTE el que empieza con EMC.
   - IMPORTANTE sobre m3: Buscá el volumen/metraje cúbico en columnas o etiquetas como "M3", "M³", "CBM", "CU.M", "Measurement", "Meas.", "Vol.", "Volume", "Volumen", "Cubicaje", "Metraje Cúbico". Si la unidad está solo en el encabezado de la columna, extraé igual el número (ej. "65 M3" o "65 CBM"). Si figura un CBM/M3 total para varios contenedores del mismo tamaño sin desglose por fila (ej. "130.0000 CBM" para 2 x 40H), dividilo equitativamente por contenedor ("65 CBM"). Solo si el documento NO indica ningún metraje cúbico/CBM/volumen, devolvé m3 como "".
   - IMPORTANTE si no hay contenedores: Si la instrucción no menciona ningún contenedor (carga suelta/LCL sin número de contenedor o sin detalle de contenedores), devuelve contenedores como un arreglo vacío [].`;

const EXTRACTION_RESPONSE_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    shipper: {
      type: Type.STRING,
      description:
        'Razón social en la primera línea seguida de los datos completos del Shipper en líneas siguientes.',
    },
    booking_number: {
      type: Type.STRING,
      description: 'Número de Booking / BKG.',
    },
    destino_final: {
      type: Type.STRING,
      description: 'Destino final de la mercadería.',
    },
    descripcion_mercaderia: {
      type: Type.STRING,
      description:
        'Transcripción literal de la descripción de la mercadería manteniendo el orden original y saltos de línea (\n), sin duplicar la cantidad/tipo de bultos ya extraída en contenedores[].bultos y sin cláusulas de flete ni días libres.',
    },
    peso_bruto_total: {
      type: Type.STRING,
      description:
        'Peso bruto total (Gross Weight / G.W. / Peso Bruto) con unidad si figura en el documento, encabezado o descripción; sino "".',
    },
    peso_tara_total: {
      type: Type.STRING,
      description: 'Peso tara total con unidad si figura, sino "".',
    },
    peso_total: {
      type: Type.STRING,
      description: 'Peso total / VGM con unidad si figura, sino "".',
    },
    bl_maritimo_nr: {
      type: Type.STRING,
      description: 'Número de BL Marítimo / Master BL si figura, sino "".',
    },
    buque_maritimo: {
      type: Type.STRING,
      description: 'Nombre del buque marítimo si figura, sino "".',
    },
    contenedores: {
      type: Type.ARRAY,
      description:
        'Lista de contenedores. Vacía [] si la instrucción no tiene contenedores.',
      items: {
        type: Type.OBJECT,
        properties: {
          numero: { type: Type.STRING },
          tipo: { type: Type.STRING },
          precinto: {
            type: Type.STRING,
            description:
              'Un solo precinto de la línea marítima (el que empieza con EMC, ej. EMC123456).',
          },
          bultos: { type: Type.STRING },
          peso_bruto: {
            type: Type.STRING,
            description:
              'Peso bruto del contenedor (Gross Weight / G.W. / Peso Bruto / KGS / MT) si figura en la fila o encabezado; sino "".',
          },
          m3: {
            type: Type.STRING,
            description:
              'Metraje cúbico (M3 / M³ / CBM / Meas. / Volumen) si aparece en el documento o encabezado; de lo contrario "".',
          },
        },
        required: ['numero', 'tipo', 'precinto', 'bultos', 'peso_bruto', 'm3'],
      },
    },
  },
  required: [
    'shipper',
    'booking_number',
    'destino_final',
    'descripcion_mercaderia',
    'peso_bruto_total',
    'peso_tara_total',
    'peso_total',
    'bl_maritimo_nr',
    'buque_maritimo',
    'contenedores',
  ],
};

function parseFlexibleNumber(
  raw: string,
  preferThreeDigitsAsDecimal = false
): number | null {
  const input = (raw || '').trim();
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
    normalized =
      lastComma > lastDot
        ? cleaned.replace(/\./g, '').replace(',', '.')
        : cleaned.replace(/,/g, '');
  } else if (hasComma) {
    const parts = cleaned.split(',');
    if (parts.length === 2) {
      if (
        parts[1].length === 3 &&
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
      if (
        parts[1].length === 3 &&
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

function formatWeightKgs(raw: string): string {
  const value = (raw || '').trim();
  if (!value) return '';
  const num = parseFlexibleNumber(value, false);
  if (num === null) return value;
  const isMetricTons =
    /\b(?:MT|TM|TN|TONS?|TONELADAS?)\b/i.test(value) &&
    !/\bKGS?\b/i.test(value);
  return formatNumberAsWeightKgs(isMetricTons ? num * 1000 : num);
}

function computeTotalWeightKgs(
  pesoBrutoTotal: string,
  pesoTaraTotal: string
): string | null {
  const brutoNum = parseFlexibleNumber(pesoBrutoTotal, false);
  const taraNum = parseFlexibleNumber(pesoTaraTotal, false);
  if (brutoNum === null || taraNum === null) return null;
  return formatNumberAsWeightKgs(brutoNum + taraNum);
}

function getMaxM3ForType(tipo: string): number | null {
  const normalized = (tipo || '').trim().toUpperCase();
  if (!normalized) return null;
  if (normalized.includes('40')) return 76.2;
  if (normalized.includes('20')) return 33.1;
  return null;
}

function formatM3Value(raw: string, tipo = ''): string {
  const value = (raw || '').trim();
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

function inferM3FromType(tipo: string): string {
  const maxM3 = getMaxM3ForType(tipo);
  if (maxM3 === null) return '';
  const rounded = Math.round(maxM3 * 10) / 10;
  return `${Number.isInteger(rounded) ? String(rounded) : rounded.toFixed(1)} M3`;
}

function stripFreightAndFreeDays(text: string): string {
  const normalized = (text || '').replace(/\r\n/g, '\n');
  if (!normalized.trim()) return '';

  const phrasePatterns: RegExp[] = [
    /\b\d+\s*(?:CALENDAR\s+|WORKING\s+)?DAYS?\s+FREE(?:\s+(?:OF\s+)?(?:TIME|DAYS|DETENTION|DEMURRAGE|COMBINED|STORAGE))?(?:\s*[\/&,-]\s*(?:FREE\s+)?(?:DETENTION|DEMURRAGE|TIME|STORAGE))*(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?(?:\s*[\/&-])?/gi,
    /\bFREE\s+(?:DAYS?|TIME)(?:\s+(?:OF\s+)?(?:DETENTION|DEMURRAGE|COMBINED|STORAGE))?(?:\s*[\/&,-]\s*(?:DETENTION|DEMURRAGE|TIME|STORAGE))*(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?(?:\s*[\/&-])?/gi,
    /\bFREE\s+(?:DETENTION|DEMURRAGE)(?:\s*[\/&,-]\s*(?:DETENTION|DEMURRAGE))*(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?(?:\s*[\/&-])?/gi,
    /\b(?:DETENTION|DEMURRAGE)\s*[\/&]\s*(?:DETENTION|DEMURRAGE)(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO))?/gi,
    /\b(?:DETENTION|DEMURRAGE)\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|POD|PORT|DESTINO)\b/gi,
    /\b\d*\s*D[IÍ]AS?\s+LIBRES(?:\s+DE\s+(?:DEMORA|DETENCI[OÓ]N|ESTAD[IÍ]A|SOBREESTAD[IÍ]A|CONTENEDOR(?:ES)?)(?:\s*(?:\/|&|,|\bY\b)\s*(?:DEMORA|DETENCI[OÓ]N|ESTAD[IÍ]A|SOBREESTAD[IÍ]A|CONTENEDOR(?:ES)?))*)?(?:\s+(?:AT|EN)\s+(?:FINAL\s+)?(?:DESTINATION|DESTINO(?:\s+FINAL)?|PUERTO))?(?:\s*[\/&-])?/gi,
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

function extractSingleLineSeal(rawSeal: string): string {
  const value = (rawSeal || '').trim();
  if (!value) return '';
  const emcMatch = value.match(/\bEMC[A-Z0-9-]*\b/i);
  if (emcMatch) return emcMatch[0].toUpperCase();
  const tokens = value
    .split(/[\s/,;|\n]+/)
    .map((t) => t.trim())
    .filter(Boolean);
  return tokens[0] ?? '';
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

function removeDuplicateBultosFromDescription(
  descripcion: string,
  contenedores: Array<{ bultos: string }>
): string {
  const text = (descripcion || '').replace(/\r\n/g, '\n').trim();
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
      // Solo quitar prefijo exacto "<num> <unidad> OF/DE " cuando está pegado al nombre de la mercadería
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

function extractWeightFromDescription(
  descripcion: string,
  pattern: RegExp
): string {
  const match = (descripcion || '').match(pattern);
  if (!match?.[1]) return '';
  return formatWeightKgs(match[1]);
}

function normalizePayload(raw: Record<string, unknown>) {
  const contenedoresRaw = Array.isArray(raw.contenedores)
    ? raw.contenedores
    : [];

  const contenedores = contenedoresRaw.map((item) => {
    const c = (item || {}) as Record<string, unknown>;
    const tipo = String(c.tipo ?? '').trim();
    const rawM3 = String(c.m3 ?? '').trim();
    const parsedM3 = parseFlexibleNumber(rawM3, true);
    const isMissingM3 =
      !rawM3 ||
      rawM3 === '-' ||
      rawM3.toUpperCase() === 'N/A' ||
      rawM3.toUpperCase() === 'S/D' ||
      (parsedM3 !== null && parsedM3 <= 0);
    const autoM3 = isMissingM3
      ? inferM3FromType(tipo)
      : formatM3Value(rawM3, tipo);

    return {
      numero: String(c.numero ?? '').trim(),
      tipo,
      precinto: extractSingleLineSeal(String(c.precinto ?? '')),
      bultos: String(c.bultos ?? '').trim(),
      peso_bruto: formatWeightKgs(String(c.peso_bruto ?? '')),
      m3: autoM3,
      m3Auto: Boolean(isMissingM3 && autoM3),
    };
  });

  const cleanedDescription = removeDuplicateBultosFromDescription(
    stripFreightAndFreeDays(String(raw.descripcion_mercaderia ?? '')),
    contenedores
  );

  let pesoBrutoTotal = formatWeightKgs(String(raw.peso_bruto_total ?? ''));
  if (!pesoBrutoTotal && contenedores.length > 0) {
    let sum = 0;
    let countWithWeight = 0;
    for (const c of contenedores) {
      const n = parseFlexibleNumber(c.peso_bruto, false);
      if (n !== null && n > 0) {
        sum += n;
        countWithWeight++;
      }
    }
    if (countWithWeight > 0) {
      pesoBrutoTotal = formatNumberAsWeightKgs(sum);
    }
  }
  if (!pesoBrutoTotal) {
    pesoBrutoTotal = extractWeightFromDescription(
      cleanedDescription,
      /(?:GROSS\s*(?:WEIGHT|WT\.?)|PESO\s+BRUTO|G\.?\s*W\.?)\s*[:\-]?\s*(\d[\d.,]*(?:\s*(?:KGS?|MT|TM|TN|TONS?))?)/i
    );
  }
  if (
    contenedores.length === 1 &&
    !contenedores[0].peso_bruto &&
    pesoBrutoTotal
  ) {
    contenedores[0].peso_bruto = pesoBrutoTotal;
  }

  let pesoTaraTotal = formatWeightKgs(String(raw.peso_tara_total ?? ''));
  if (!pesoTaraTotal) {
    pesoTaraTotal = extractWeightFromDescription(
      cleanedDescription,
      /(?:TARE\s*(?:WEIGHT|WT\.?)|PESO\s+TARA)\s*[:\-]?\s*(\d[\d.,]*(?:\s*(?:KGS?|MT|TM|TN|TONS?))?)/i
    );
  }

  const computedTotal = computeTotalWeightKgs(pesoBrutoTotal, pesoTaraTotal);

  return {
    shipper: String(raw.shipper ?? '').replace(/\r\n/g, '\n').trim(),
    booking_number: String(raw.booking_number ?? '').trim(),
    destino_final: String(raw.destino_final ?? '').trim(),
    descripcion_mercaderia: cleanedDescription,
    peso_bruto_total: pesoBrutoTotal,
    peso_tara_total: pesoTaraTotal,
    peso_total:
      computedTotal ?? formatWeightKgs(String(raw.peso_total ?? '')),
    bl_maritimo_nr: String(raw.bl_maritimo_nr ?? '').trim(),
    buque_maritimo: String(raw.buque_maritimo ?? '').trim(),
    contenedores,
  };
}

function isTransientGeminiError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const e = err as { status?: number; code?: number; message?: string };
  const status = e.status ?? e.code;
  if (
    status === 429 ||
    status === 500 ||
    status === 502 ||
    status === 503 ||
    status === 504
  ) {
    return true;
  }
  const msg = (e.message || '').toLowerCase();
  return (
    msg.includes('503') ||
    msg.includes('unavailable') ||
    msg.includes('high demand') ||
    msg.includes('overloaded') ||
    msg.includes('429') ||
    msg.includes('resource_exhausted') ||
    msg.includes('econnreset') ||
    msg.includes('etimedout')
  );
}

function isModelNotFoundError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const e = err as { status?: number; code?: number; message?: string };
  if (e.status === 404 || e.code === 404) return true;
  const msg = (e.message || '').toLowerCase();
  return msg.includes('not_found') || msg.includes('404');
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function isUnsupportedConfigError(err: unknown): boolean {
  const { status, message } = getGeminiErrorInfo(err);
  if (status !== 400) return false;
  const msg = message.toLowerCase();
  return (
    msg.includes('media_resolution') ||
    msg.includes('mediaresolution') ||
    msg.includes('thinking')
  );
}

function getGeminiErrorInfo(err: unknown): {
  status?: number;
  apiStatus: string;
  message: string;
} {
  if (!err || typeof err !== 'object') {
    return { apiStatus: '', message: String(err ?? '') };
  }
  const e = err as { status?: number; code?: number; message?: string };
  const rawMessage = e.message || '';
  let parsedCode = e.status ?? e.code;
  let apiStatus = '';
  let cleanMessage = rawMessage;

  const jsonStart = rawMessage.indexOf('{');
  if (jsonStart !== -1) {
    try {
      const parsed = JSON.parse(rawMessage.slice(jsonStart)) as {
        error?: { code?: number; message?: string; status?: string };
      };
      if (parsed.error) {
        parsedCode = parsedCode ?? parsed.error.code;
        apiStatus = parsed.error.status || '';
        cleanMessage = parsed.error.message || rawMessage;
      }
    } catch {
      // Ignorar si no es JSON válido
    }
  }

  return {
    status: parsedCode,
    apiStatus,
    message: cleanMessage,
  };
}

function formatGeminiExtractionError(err: unknown): {
  httpStatus: number;
  message: string;
} {
  const { status, apiStatus, message } = getGeminiErrorInfo(err);
  const lower = message.toLowerCase();

  if (
    status === 403 ||
    apiStatus === 'PERMISSION_DENIED' ||
    lower.includes('permission_denied')
  ) {
    if (
      lower.includes('free tier is not available') ||
      lower.includes('billing') ||
      lower.includes('paid tier')
    ) {
      return {
        httpStatus: 403,
        message:
          'El nivel gratuito de Gemini API no está disponible para este proyecto. Configurá una clave API con facturación habilitada en Settings > Secrets (o habilitá la facturación del proyecto en Google AI Studio).',
      };
    }
    return {
      httpStatus: 403,
      message:
        'Permiso denegado al consultar Gemini API. Verificá tu GEMINI_API_KEY en el panel Settings > Secrets.',
    };
  }

  if (
    status === 400 &&
    (lower.includes('api_key_invalid') ||
      lower.includes('api key not valid') ||
      lower.includes('invalid api key'))
  ) {
    return {
      httpStatus: 400,
      message:
        'La clave GEMINI_API_KEY no es válida. Verificala o seleccioná una nueva en el panel Settings > Secrets.',
    };
  }

  if (
    status === 429 ||
    apiStatus === 'RESOURCE_EXHAUSTED' ||
    lower.includes('resource_exhausted') ||
    lower.includes('quota')
  ) {
    return {
      httpStatus: 429,
      message:
        'Se alcanzó el límite temporal de solicitudes de Gemini API. Esperá unos 30 segundos y volvé a intentarlo, o configurá una clave con facturación habilitada en Settings > Secrets.',
    };
  }

  if (
    status === 503 ||
    apiStatus === 'UNAVAILABLE' ||
    lower.includes('503') ||
    lower.includes('unavailable') ||
    lower.includes('high demand') ||
    lower.includes('overloaded')
  ) {
    return {
      httpStatus: 503,
      message:
        'El servicio de IA está experimentando alta demanda en este momento. Volvé a intentarlo en unos segundos.',
    };
  }

  if (isTransientGeminiError(err)) {
    return {
      httpStatus: 503,
      message:
        'El servicio de IA tuvo una demora o interrupción temporal. Volvé a intentarlo en unos segundos.',
    };
  }

  return {
    httpStatus: status && status >= 400 && status < 600 ? status : 500,
    message: message || 'Error al procesar el documento.',
  };
}

function parseModelJsonResponse(rawText: string): Record<string, unknown> {
  const trimmed = rawText.trim();
  try {
    return JSON.parse(trimmed) as Record<string, unknown>;
  } catch {
    const withoutFences = trimmed
      .replace(/^```(?:json)?\s*/i, '')
      .replace(/\s*```$/i, '')
      .trim();
    try {
      return JSON.parse(withoutFences) as Record<string, unknown>;
    } catch {
      const firstBrace = withoutFences.indexOf('{');
      const lastBrace = withoutFences.lastIndexOf('}');
      if (firstBrace !== -1 && lastBrace > firstBrace) {
        return JSON.parse(
          withoutFences.slice(firstBrace, lastBrace + 1)
        ) as Record<string, unknown>;
      }
      throw new SyntaxError('La respuesta del modelo no contiene un JSON válido.');
    }
  }
}

function isRateLimitError(err: unknown): boolean {
  const { status, apiStatus, message } = getGeminiErrorInfo(err);
  const lower = message.toLowerCase();
  return (
    status === 429 ||
    apiStatus === 'RESOURCE_EXHAUSTED' ||
    lower.includes('resource_exhausted') ||
    lower.includes('429')
  );
}

interface AttemptErrorSummary {
  model: string;
  status?: number;
  apiStatus: string;
  message: string;
}

function withTimeout<T>(
  promise: Promise<T>,
  timeoutMs: number,
  label: string
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => {
      const err = new Error(`Tiempo de espera agotado (${label}).`) as Error & {
        status?: number;
      };
      err.status = 504;
      reject(err);
    }, timeoutMs);

    promise.then(
      (val) => {
        clearTimeout(timer);
        resolve(val);
      },
      (err) => {
        clearTimeout(timer);
        reject(err);
      }
    );
  });
}

async function generateExtractionWithFallback(
  ai: GoogleGenAI,
  contents: Parameters<typeof ai.models.generateContent>[0]['contents'],
  hasVisualMedia: boolean,
  isAborted?: () => boolean
) {
  const attemptsPlan: Array<{
    model: string;
    useAdvanced: boolean;
    delayAfterMs: number;
  }> = [
    { model: 'gemini-4-hydrogen', useAdvanced: true, delayAfterMs: 1200 },
    { model: 'gemini-3.5-flash-lite', useAdvanced: false, delayAfterMs: 1500 },
    { model: 'gemini-4-hydrogen', useAdvanced: false, delayAfterMs: 2000 },
    { model: 'gemini-3.5-flash-lite', useAdvanced: false, delayAfterMs: 3500 },
    { model: 'gemini-3.5-flash-lite', useAdvanced: false, delayAfterMs: 0 },
  ];

  let lastError: unknown;
  const rateLimitedModels = new Set<string>();
  const attemptSummaries: AttemptErrorSummary[] = [];

  for (let i = 0; i < attemptsPlan.length; i++) {
    const step = attemptsPlan[i];
    if (rateLimitedModels.has(step.model)) {
      continue;
    }
    if (isAborted?.()) {
      throw lastError ?? new Error('Solicitud cancelada por el cliente.');
    }

    try {
      const config: Record<string, unknown> = {
        systemInstruction: EXTRACTION_SYSTEM_INSTRUCTION,
        responseMimeType: 'application/json',
        responseSchema: EXTRACTION_RESPONSE_SCHEMA,
      };

      if (step.useAdvanced) {
        if (hasVisualMedia) {
          config.mediaResolution = MediaResolution.MEDIA_RESOLUTION_HIGH;
        }
        if (step.model === 'gemini-4-hydrogen') {
          config.thinkingConfig = {
            thinkingLevel: ThinkingLevel.LOW,
          };
        }
      }

      const tStart = Date.now();
      const result = await withTimeout(
        ai.models.generateContent({
          model: step.model,
          contents,
          config: config as Parameters<
            typeof ai.models.generateContent
          >[0]['config'],
        }),
        25000,
        step.model
      );
      console.log(
        `[extract] OK con ${step.model} (advanced=${step.useAdvanced}) en ${Date.now() - tStart}ms`
      );
      return result;
    } catch (err: unknown) {
      lastError = err;
      const info = getGeminiErrorInfo(err);
      attemptSummaries.push({
        model: step.model,
        status: info.status,
        apiStatus: info.apiStatus,
        message: info.message,
      });
      console.log(
        `[extract] fallo #${i + 1} ${step.model}(adv=${step.useAdvanced}): status=${info.status ?? 'none'} apiStatus=${info.apiStatus || 'none'}`
      );

      if (isRateLimitError(err)) {
        rateLimitedModels.add(step.model);
        continue;
      }

      if (isUnsupportedConfigError(err) || isModelNotFoundError(err)) {
        continue;
      }

      if (isTransientGeminiError(err)) {
        if (step.delayAfterMs > 0) {
          const jitter = Math.floor(Math.random() * 500);
          await sleep(step.delayAfterMs + jitter);
        }
        continue;
      }

      throw err;
    }
  }

  if (lastError && typeof lastError === 'object') {
    (lastError as { attemptSummaries?: AttemptErrorSummary[] }).attemptSummaries =
      attemptSummaries;
  }
  throw lastError;
}

function stripRtfToText(rtf: string): string {
  return rtf
    .replace(/\\par[d]?\b/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t')
    .replace(/\\'([0-9a-fA-F]{2})/g, (_m, hex) =>
      String.fromCharCode(Number.parseInt(hex, 16))
    )
    .replace(/\\u(-?\d+)\??/g, (_m, code) => {
      const n = Number.parseInt(code, 10);
      return String.fromCharCode(n < 0 ? n + 65536 : n);
    })
    .replace(/\{\\\*\\[^}]+\}/g, '')
    .replace(/\\[a-zA-Z]+-?\d*\s?/g, '')
    .replace(/[{}]/g, '')
    .replace(/\r\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function stripMarkupToText(markup: string): string {
  return markup
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<(?:br|\/p|\/div|\/tr|\/li|\/h[1-6]|w:p\b[^>]*)\s*\/?>/gi, '\n')
    .replace(/<\/t[dh]>/gi, '\t')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#(\d+);/g, (_m, n) => String.fromCharCode(Number(n)))
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

function convertHtmlWithTablesToText(html: string): string {
  const withTables = html.replace(/<table[\s\S]*?<\/table>/gi, (tableHtml) => {
    const rowMatches = tableHtml.match(/<tr\b[^>]*>[\s\S]*?<\/tr>/gi) || [];
    const tableLines: string[] = [];

    for (const rowHtml of rowMatches) {
      const cellMatches =
        rowHtml.match(/<(?:td|th)\b[^>]*>[\s\S]*?<\/(?:td|th)>/gi) || [];
      const cells = cellMatches.map((cellHtml) =>
        stripMarkupToText(cellHtml).replace(/\n+/g, '; ').trim()
      );
      while (cells.length > 0 && !cells[cells.length - 1]) {
        cells.pop();
      }
      if (cells.some(Boolean)) {
        tableLines.push(cells.join(' | '));
      }
    }

    return tableLines.length > 0 ? `\n${tableLines.join('\n')}\n` : '\n';
  });

  return stripMarkupToText(withTables);
}

async function extractStructuredTextFromDocxBuffer(
  buffer: Buffer
): Promise<string> {
  try {
    const htmlRes = await mammoth.convertToHtml({ buffer });
    const structured = convertHtmlWithTablesToText(htmlRes.value || '');
    if (structured) return structured;
  } catch {
    // Fallback a extractRawText si falla convertToHtml
  }
  const rawRes = await mammoth.extractRawText({ buffer });
  return (rawRes.value || '').trim();
}

async function extractTextFromDocBuffer(buffer: Buffer): Promise<string> {
  const head = buffer.toString('utf8', 0, Math.min(buffer.length, 512)).trimStart();

  if (head.startsWith('{\\rtf')) {
    return stripRtfToText(buffer.toString('latin1'));
  }

  // Archivo .docx renombrado a .doc (ZIP magic bytes PK\x03\x04)
  if (buffer.length >= 4 && buffer[0] === 0x50 && buffer[1] === 0x4b) {
    try {
      const docxText = await extractStructuredTextFromDocxBuffer(buffer);
      if (docxText) {
        return docxText;
      }
    } catch {
      // Continuar con word-extractor si falla mammoth
    }
  }

  // Documento binario Word 97-2003 (.doc OLE2) o Word (.docx)
  try {
    const extractor = new WordExtractor();
    const doc = await extractor.extract(buffer);
    const sections = [
      doc.getHeaders({ includeFooters: false }),
      doc.getBody(),
      doc.getTextboxes(),
      doc.getFooters(),
      doc.getFootnotes(),
      doc.getEndnotes(),
    ]
      .map((s) => (s || '').trim())
      .filter(Boolean);

    const uniqueSections: string[] = [];
    for (const sec of sections) {
      if (!uniqueSections.includes(sec)) {
        uniqueSections.push(sec);
      }
    }
    const combined = uniqueSections.join('\n\n').trim();
    if (combined) return combined;
  } catch {
    // Fallback por si el .doc es en realidad HTML / XML / WordML
  }

  if (/<html|<w:document|<\?xml/i.test(head)) {
    return stripMarkupToText(buffer.toString('utf8'));
  }

  return '';
}

function extractTextFromOdtBuffer(buffer: Buffer): string {
  try {
    const zip = new PizZip(buffer);
    const contentXml = zip.file('content.xml')?.asText() || '';
    const stylesXml = zip.file('styles.xml')?.asText() || '';
    const combined = [stylesXml, contentXml]
      .filter(Boolean)
      .map((xml) =>
        stripMarkupToText(
          xml
            .replace(/<\/text:p>/gi, '\n')
            .replace(/<\/text:h>/gi, '\n')
            .replace(/<\/table:table-row>/gi, '\n')
            .replace(/<\/table:table-cell>/gi, '\t')
            .replace(/<text:line-break\s*\/?>/gi, '\n')
            .replace(/<text:tab\s*\/?>/gi, '\t')
        )
      )
      .filter(Boolean)
      .join('\n\n')
      .trim();
    return combined;
  } catch {
    return '';
  }
}

function extractTextFromSpreadsheetBuffer(buffer: Buffer): string {
  const workbook = XLSX.read(buffer, { type: 'buffer', cellDates: true });
  const sheetTexts: string[] = [];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      raw: false,
      defval: '',
    });
    const lines = rows
      .map((row) => {
        const cells = row.map((cell) =>
          String(cell ?? '').replace(/\s+/g, ' ').trim()
        );
        while (cells.length > 0 && !cells[cells.length - 1]) {
          cells.pop();
        }
        return cells.some(Boolean) ? cells.join(' | ') : '';
      })
      .filter(Boolean);

    if (lines.length > 0) {
      sheetTexts.push(`[Hoja: ${sheetName}]\n${lines.join('\n')}`);
    }
  }

  return sheetTexts.join('\n\n').trim();
}

function decodeQuotedPrintable(input: string): string {
  const unfolded = input.replace(/=\r?\n/g, '');
  const bytes: number[] = [];
  for (let i = 0; i < unfolded.length; i++) {
    if (
      unfolded[i] === '=' &&
      i + 2 < unfolded.length &&
      /^[0-9a-fA-F]{2}$/.test(unfolded.slice(i + 1, i + 3))
    ) {
      bytes.push(Number.parseInt(unfolded.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      bytes.push(unfolded.charCodeAt(i));
    }
  }
  return Buffer.from(bytes).toString('utf8');
}

function decodeEmailBodyPart(rawBody: string, encoding: string): string {
  const enc = encoding.toLowerCase();
  if (enc.includes('base64')) {
    try {
      return Buffer.from(rawBody.replace(/\s+/g, ''), 'base64').toString('utf8');
    } catch {
      return rawBody;
    }
  }
  if (enc.includes('quoted-printable')) {
    return decodeQuotedPrintable(rawBody);
  }
  return rawBody;
}

interface EmlExtracted {
  text: string;
  attachments: Array<{ mimeType: string; data: string; fileName?: string }>;
}

function parseEmlBuffer(buffer: Buffer): EmlExtracted {
  const raw = buffer.toString('utf8');
  const splitIdx = raw.search(/\r?\n\r?\n/);
  const headerRaw = splitIdx >= 0 ? raw.slice(0, splitIdx) : '';
  const bodyRaw = splitIdx >= 0 ? raw.slice(splitIdx).replace(/^\r?\n\r?\n/, '') : raw;

  const subjectMatch = headerRaw.match(/^Subject:\s*(.+)$/im);
  const fromMatch = headerRaw.match(/^From:\s*(.+)$/im);
  const headerLines = [
    fromMatch ? `From: ${fromMatch[1].trim()}` : '',
    subjectMatch ? `Subject: ${subjectMatch[1].trim()}` : '',
  ].filter(Boolean);

  const plainParts: string[] = [];
  const htmlParts: string[] = [];
  const attachments: Array<{ mimeType: string; data: string; fileName?: string }> = [];

  const walkPart = (partHeaders: string, partBody: string) => {
    const unfoldedHeaders = partHeaders.replace(/\r?\n[ \t]+/g, ' ');
    const ctMatch = unfoldedHeaders.match(/Content-Type:\s*([^\r\n;]+)/i);
    const ct = (ctMatch?.[1] || 'text/plain').trim().toLowerCase();
    const boundaryMatch = unfoldedHeaders.match(/boundary=["']?([^"'\r\n;]+)["']?/i);

    if (ct.startsWith('multipart/') && boundaryMatch?.[1]) {
      const boundary = boundaryMatch[1];
      const sections = partBody.split(`--${boundary}`);
      for (const sec of sections) {
        const trimmed = sec.trim();
        if (!trimmed || trimmed === '--') continue;
        const idx = sec.search(/\r?\n\r?\n/);
        if (idx < 0) continue;
        const subH = sec.slice(0, idx);
        const subB = sec.slice(idx).replace(/^\r?\n\r?\n/, '').replace(/\r?\n--$/, '');
        walkPart(subH, subB);
      }
      return;
    }

    const cteMatch = unfoldedHeaders.match(/Content-Transfer-Encoding:\s*([^\r\n;]+)/i);
    const cte = (cteMatch?.[1] || '').trim().toLowerCase();

    if (
      ct === 'application/pdf' ||
      ct === 'image/png' ||
      ct === 'image/jpeg' ||
      ct === 'image/jpg' ||
      ct === 'image/webp' ||
      ct === 'image/gif'
    ) {
      if (cte.includes('base64')) {
        const cleanedB64 = partBody.replace(/\s+/g, '');
        if (cleanedB64) {
          attachments.push({
            mimeType: ct === 'image/jpg' ? 'image/jpeg' : ct,
            data: cleanedB64,
          });
        }
      }
      return;
    }

    if (ct === 'text/plain') {
      const decoded = decodeEmailBodyPart(partBody, cte).trim();
      if (decoded) plainParts.push(decoded);
    } else if (ct === 'text/html') {
      const decoded = stripMarkupToText(decodeEmailBodyPart(partBody, cte));
      if (decoded) htmlParts.push(decoded);
    }
  };

  walkPart(headerRaw, bodyRaw);

  const bodyText =
    plainParts.length > 0 ? plainParts.join('\n\n') : htmlParts.join('\n\n');
  const fullText = [...headerLines, bodyText].filter(Boolean).join('\n\n').trim();

  return { text: fullText, attachments };
}

const IMAGE_EXTENSIONS_MIME: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.webp': 'image/webp',
  '.gif': 'image/gif',
  '.heic': 'image/heic',
  '.heif': 'image/heif',
};

function resolveSupportedImageMime(
  lowerName: string,
  mimeType?: string
): string | null {
  for (const [ext, mime] of Object.entries(IMAGE_EXTENSIONS_MIME)) {
    if (lowerName.endsWith(ext)) return mime;
  }
  const normalizedMime = (mimeType || '').toLowerCase().trim();
  if (normalizedMime === 'image/jpg') return 'image/jpeg';
  if (Object.values(IMAGE_EXTENSIONS_MIME).includes(normalizedMime)) {
    return normalizedMime;
  }
  return null;
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '50mb' }));

  app.get('/api/health', (_req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    res.json({ ok: true });
  });

  app.post('/api/extract', async (req, res) => {
    let keepaliveTimer: ReturnType<typeof setInterval> | null = null;
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        res.status(500).json({
          error:
            'No se encontró GEMINI_API_KEY en el servidor. Configurala en Settings > Secrets.',
        });
        return;
      }

      const { fileName, mimeType, base64Data, extractedText } = req.body as {
        fileName?: string;
        mimeType?: string;
        base64Data?: string;
        extractedText?: string;
      };

      if (!fileName) {
        res.status(400).json({ error: 'Falta el nombre del archivo.' });
        return;
      }

      const lowerName = fileName.toLowerCase();
      const isPdf =
        lowerName.endsWith('.pdf') || mimeType === 'application/pdf';
      const imageMime = resolveSupportedImageMime(lowerName, mimeType);
      const isDocx =
        lowerName.endsWith('.docx') ||
        mimeType ===
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
      const isDoc =
        (lowerName.endsWith('.doc') && !isDocx) ||
        mimeType === 'application/msword';
      const isOdt =
        lowerName.endsWith('.odt') ||
        mimeType === 'application/vnd.oasis.opendocument.text';
      const isRtf =
        lowerName.endsWith('.rtf') ||
        mimeType === 'application/rtf' ||
        mimeType === 'text/rtf';
      const isSpreadsheet =
        lowerName.endsWith('.xlsx') ||
        lowerName.endsWith('.xls') ||
        lowerName.endsWith('.xlsm') ||
        lowerName.endsWith('.xlsb') ||
        lowerName.endsWith('.ods') ||
        lowerName.endsWith('.csv') ||
        mimeType ===
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
        mimeType === 'application/vnd.ms-excel' ||
        mimeType === 'text/csv';
      const isHtml =
        lowerName.endsWith('.html') ||
        lowerName.endsWith('.htm') ||
        mimeType === 'text/html';
      const isEml =
        lowerName.endsWith('.eml') || mimeType === 'message/rfc822';
      const isTxt =
        lowerName.endsWith('.txt') || mimeType === 'text/plain';

      if (
        !isPdf &&
        !imageMime &&
        !isDocx &&
        !isDoc &&
        !isOdt &&
        !isRtf &&
        !isSpreadsheet &&
        !isHtml &&
        !isEml &&
        !isTxt
      ) {
        res.status(400).json({
          error:
            'Formato no soportado. Subí un archivo PDF, Word (.doc/.docx/.odt/.rtf), Excel/CSV (.xlsx/.xls/.csv), correo (.eml), texto (.txt/.html) o imagen (.png/.jpg/.webp).',
        });
        return;
      }

      const ai = new GoogleGenAI({
        apiKey,
        httpOptions: {
          headers: {
            'User-Agent': 'aistudio-build',
          },
        },
      });

      let contents: unknown;
      let hasVisualMedia = false;

      if (isPdf || imageMime) {
        if (!base64Data) {
          res.status(400).json({
            error: 'No se recibieron los datos binarios del archivo.',
          });
          return;
        }
        hasVisualMedia = true;
        contents = {
          parts: [
            {
              inlineData: {
                mimeType: isPdf ? 'application/pdf' : (imageMime as string),
                data: base64Data,
              },
            },
            {
              text: `Analizá mediante OCR de alta precisión este documento marítimo (${fileName}) y devolvé únicamente el JSON estructurado según el esquema solicitado.`,
            },
          ],
        };
      } else if (isEml) {
        if (!base64Data && !extractedText) {
          res.status(400).json({
            error: 'No se recibieron datos del correo .eml.',
          });
          return;
        }
        const buffer = base64Data ? Buffer.from(base64Data, 'base64') : null;
        const eml = buffer
          ? parseEmlBuffer(buffer)
          : { text: (extractedText || '').trim(), attachments: [] };

        if (!eml.text && eml.attachments.length === 0) {
          res.status(400).json({
            error: 'El archivo .eml no contiene texto ni adjuntos legibles.',
          });
          return;
        }

        if (eml.attachments.length > 0) {
          hasVisualMedia = true;
          contents = {
            parts: [
              ...eml.attachments.slice(0, 3).map((att) => ({
                inlineData: {
                  mimeType: att.mimeType,
                  data: att.data,
                },
              })),
              {
                text: `Archivo de correo: ${fileName}\n\nCuerpo del correo:\n${eml.text || '(sin texto en el cuerpo)'}\n\nAnalizá el correo y sus adjuntos y devolvé únicamente el JSON estructurado según el esquema solicitado.`,
              },
            ],
          };
        } else {
          contents = `Archivo: ${fileName}\n\nContenido del correo marítimo:\n${eml.text}`;
        }
      } else {
        let docText = '';
        if (isDocx && base64Data) {
          const buffer = Buffer.from(base64Data, 'base64');
          try {
            docText = await extractStructuredTextFromDocxBuffer(buffer);
          } catch {
            docText = await extractTextFromDocBuffer(buffer);
          }
        }
        if (!docText) {
          docText = (extractedText || '').trim();
        }
        if (!docText && base64Data) {
          const buffer = Buffer.from(base64Data, 'base64');
          if (isDoc) {
            docText = await extractTextFromDocBuffer(buffer);
          } else if (isOdt) {
            docText = extractTextFromOdtBuffer(buffer);
          } else if (isRtf) {
            docText = stripRtfToText(buffer.toString('latin1'));
          } else if (isSpreadsheet) {
            docText = extractTextFromSpreadsheetBuffer(buffer);
          } else if (isHtml) {
            docText = convertHtmlWithTablesToText(buffer.toString('utf8'));
          } else if (isTxt) {
            docText = buffer.toString('utf8').trim();
          }
        }
        if (!docText) {
          res.status(400).json({
            error: `El archivo (${fileName}) no contiene texto legible para extraer los datos.`,
          });
          return;
        }
        contents = `Archivo: ${fileName}\n\nContenido extraído de la instrucción marítima:\n${docText}`;
      }

      let clientDisconnected = false;
      res.on('close', () => {
        if (!res.writableEnded) {
          clientDisconnected = true;
        }
      });

      // Envía encabezados JSON y espacios keepalive cada 5s para evitar 504 -> warmup.html del proxy
      res.status(200);
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.setHeader('Cache-Control', 'no-store');
      res.setHeader('X-Accel-Buffering', 'no');
      res.flushHeaders();
      res.write(' ');
      keepaliveTimer = setInterval(() => {
        if (!res.writableEnded && !res.destroyed) {
          res.write(' ');
        }
      }, 5000);

      const response = await generateExtractionWithFallback(
        ai,
        contents as Parameters<typeof ai.models.generateContent>[0]['contents'],
        hasVisualMedia,
        () => clientDisconnected || res.destroyed
      );

      clearInterval(keepaliveTimer);
      keepaliveTimer = null;

      if (clientDisconnected || res.destroyed) {
        return;
      }

      const rawText = (response.text ?? '').trim();
      if (!rawText) {
        res.end(
          JSON.stringify({
            error: 'Gemini no devolvió contenido JSON al analizar el archivo.',
            retryable: true,
            status: 503,
          })
        );
        return;
      }

      const parsed = parseModelJsonResponse(rawText);
      const normalized = normalizePayload(parsed);
      res.end(JSON.stringify(normalized));
    } catch (err: unknown) {
      if (keepaliveTimer) {
        clearInterval(keepaliveTimer);
        keepaliveTimer = null;
      }
      let { httpStatus, message: errorMessage } =
        formatGeminiExtractionError(err);
      const attemptSummaries =
        err && typeof err === 'object' && 'attemptSummaries' in err
          ? (err as { attemptSummaries?: AttemptErrorSummary[] }).attemptSummaries
          : undefined;
      const hadQuotaLimit = attemptSummaries?.some(
        (s) => s.status === 429 || s.apiStatus === 'RESOURCE_EXHAUSTED'
      );
      if (hadQuotaLimit && httpStatus === 503) {
        errorMessage =
          'El modelo principal alcanzó el límite de solicitudes del nivel gratuito y el modelo de respaldo está experimentando alta demanda en este momento. Esperá unos segundos y volvé a intentarlo, o seleccioná una clave API con facturación habilitada en Settings > Secrets.';
      }
      const retryable =
        httpStatus === 503 ||
        httpStatus === 502 ||
        httpStatus === 504 ||
        httpStatus === 429;
      console.log(`Error en /api/extract (HTTP ${httpStatus}):`, errorMessage);

      if (res.headersSent) {
        if (!res.writableEnded && !res.destroyed) {
          res.end(
            JSON.stringify({
              error: errorMessage,
              retryable,
              status: httpStatus,
            })
          );
        }
        return;
      }

      res.status(httpStatus).json({
        error: errorMessage,
        retryable,
        status: httpStatus,
      });
    }
  });

  // Garantiza que ninguna ruta /api/* devuelva HTML (<!doctype html>)
  app.use('/api', (_req, res) => {
    res.status(404).json({ error: 'Endpoint de API no encontrado.' });
  });

  // Middleware global de errores JSON para /api (evita HTML por PayloadTooLargeError / SyntaxError)
  app.use('/api', (err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    const e = err as { type?: string; status?: number; message?: string };
    if (e?.type === 'entity.too.large' || e?.status === 413) {
      res.status(413).json({
        error:
          'El archivo supera el tamaño máximo permitido (50 MB). Comprimí el PDF o subí una imagen más liviana.',
      });
      return;
    }
    if (err instanceof SyntaxError || e?.status === 400) {
      res.status(400).json({
        error: 'La solicitud enviada al servidor no es válida.',
      });
      return;
    }
    res.status(500).json({
      error: e?.message || 'Error interno al procesar la solicitud.',
    });
  });

  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      const indexFile = path.join(distDir, 'index.html');
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send('Build not found');
      }
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Servidor corriendo en http://0.0.0.0:${PORT}`);
  });
}

startServer();
