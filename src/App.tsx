import { useEffect, useRef, useState } from 'react';
import mammoth from 'mammoth';
import PizZip from 'pizzip';
import { TopBar } from './components/TopBar';
import { UploadAndTemplatePanel } from './components/UploadAndTemplatePanel';
import { BLEditorForm } from './components/BLEditorForm';
import { BLDocumentPreview } from './components/BLDocumentPreview';
import type { BLInstructionData } from './types/bl';
import {
  createEmptyBLData,
  normalizeExtractedBLData,
} from './utils/blRules';
import {
  createDocxtemplaterInstance,
  downloadUnimarineBaseTemplate,
  formatDocxtemplaterError,
  generateAndDownloadBLWord,
} from './utils/docxTemplate';

const CUSTOM_TEMPLATE_STORAGE_KEY = 'unimarine_custom_template_v1';

const KNOWN_CONTAINER_PREFIXES = new Set([
  'EMCU',
  'TEMU',
  'MSCU',
  'TCLU',
  'CMAU',
  'CGMU',
  'HLCU',
  'HLXU',
  'OOLU',
  'ONEU',
  'YMLU',
  'COSU',
  'CSQU',
  'TRLU',
  'TRHU',
  'CAIU',
  'SEGU',
  'FSCU',
  'BEAU',
  'GCXU',
  'GESU',
  'KKFU',
  'TLLU',
  'TCNU',
  'MAEU',
  'MRKU',
  'MSKU',
  'DRYU',
  'SZLU',
  'EGHU',
  'EITU',
  'BMOU',
  'CRSU',
  'FCIU',
  'GLDU',
  'MEDU',
  'NYKU',
  'PCIU',
  'SEKU',
  'TTNU',
  'UETU',
  'WFHU',
  'WHSU',
  'ZCSU',
]);

function normalizeAccents(str: string): string {
  return str.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
}

function isLikelyContainerCode(code: string, contextWindow: string): boolean {
  const upper = code.toUpperCase();
  if (/^DNIT/i.test(upper)) return false;
  if (KNOWN_CONTAINER_PREFIXES.has(upper.slice(0, 4))) return true;
  return /\b(?:20|40)['" ]?(?:FT|HC|HQ|SD|DV|DC|GP|RF|RH|OT|FR)\b/i.test(
    contextWindow
  );
}

function extractLineSeal(contextWindow: string): string {
  const emcMatch = contextWindow.match(/\b(EMC[A-Z0-9]{4,16})\b/i);
  if (emcMatch && emcMatch[1]) {
    return emcMatch[1].toUpperCase().trim();
  }
  const sealMatch = contextWindow.match(
    /(?:SEAL|PRECINTO(?:\s*ARMADOR)?)\s*[:#|\-/]?\s*([A-Z0-9]{5,20})/i
  );
  if (sealMatch && sealMatch[1] && !/^DNIT/i.test(sealMatch[1])) {
    return sealMatch[1].toUpperCase().trim();
  }
  return '';
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&nbsp;/g, ' ');
}

function htmlToLines(html: string): string[] {
  const withBreaks = html
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|tr|td|th|li|h[1-6]|table)>/gi, '\n');
  const plain = decodeXmlEntities(withBreaks.replace(/<[^>]+>/g, ' '));
  return plain
    .split('\n')
    .map((l) => l.replace(/[ \t]+/g, ' ').trim())
    .filter(Boolean);
}

function extractDocxTextAndTables(buffer: ArrayBuffer): string {
  const parts: string[] = [];
  try {
    const zip = new PizZip(buffer.slice(0));
    const docXml = zip.file('word/document.xml')?.asText() || '';
    if (docXml) {
      const textNodes = docXml.match(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g) || [];
      const paraMatches = docXml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) || [];
      for (const p of paraMatches) {
        const nodes = p.match(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g) || [];
        const line = nodes
          .map((t) =>
            decodeXmlEntities(
              t.replace(/<w:t\b[^>]*>/, '').replace(/<\/w:t>/, '')
            )
          )
          .join('')
          .replace(/\s+/g, ' ')
          .trim();
        if (line) parts.push(line);
      }
      if (parts.length === 0 && textNodes.length > 0) {
        parts.push(
          textNodes
            .map((t) =>
              decodeXmlEntities(
                t.replace(/<w:t\b[^>]*>/, '').replace(/<\/w:t>/, '')
              )
            )
            .join(' ')
        );
      }
    }
  } catch {
    // Ignorar si no es XML estándar
  }
  return parts.join('\n');
}

function extractOdtOrSpreadsheetXmlText(buffer: ArrayBuffer): string {
  try {
    const zip = new PizZip(buffer.slice(0));
    const fileNames = Object.keys(zip.files);
    const xmlTargets = fileNames.filter(
      (name) =>
        name === 'content.xml' ||
        name === 'xl/sharedStrings.xml' ||
        /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
    );
    const chunks: string[] = [];
    for (const target of xmlTargets) {
      const xml = zip.file(target)?.asText() || '';
      const texts =
        xml.match(
          /<(?:text:[a-z0-9-]+|t|v)\b[^>]*>([\s\S]*?)<\/(?:text:[a-z0-9-]+|t|v)>/gi
        ) || [];
      for (const node of texts) {
        const cleaned = decodeXmlEntities(node.replace(/<[^>]+>/g, ' ')).trim();
        if (cleaned && /[A-Za-z0-9]/.test(cleaned)) {
          chunks.push(cleaned);
        }
      }
    }
    return chunks.join('\n');
  } catch {
    return '';
  }
}

function cleanRtfOrHtmlText(raw: string): string {
  if (/^\s*\{\\rtf/i.test(raw)) {
    return raw
      .replace(/\\par[d]?/gi, '\n')
      .replace(/\\[a-z]+-?\d*\s?/gi, ' ')
      .replace(/[{}]/g, ' ')
      .replace(/[ \t]+/g, ' ')
      .replace(/\n{2,}/g, '\n')
      .trim();
  }
  return htmlToLines(raw).join('\n');
}

function extractReadableTextFromPdfBuffer(buffer: ArrayBuffer): string {
  try {
    const bytes = new Uint8Array(buffer);
    const latin = new TextDecoder('latin1').decode(bytes);
    const collected: string[] = [];

    const parenMatches = latin.match(/\(([^()\\]{2,240})\)/g) || [];
    for (const m of parenMatches) {
      const cleaned = m
        .slice(1, -1)
        .replace(/\\([nrtbf()\\])/g, (_, ch) => {
          if (ch === 'n') return '\n';
          if (ch === 'r') return '\r';
          if (ch === 't') return '\t';
          return ch;
        })
        .replace(/[^\x20-\x7EÁÉÍÓÚÑáéíóúñ.,:/\-() |]/g, ' ')
        .trim();
      if (cleaned.length >= 2 && /[A-Za-z0-9]/.test(cleaned)) {
        collected.push(cleaned);
      }
    }

    const btMatches = latin.match(/BT[\s\S]*?ET/g) || [];
    for (const block of btMatches) {
      const innerParens = block.match(/\(([^()]{1,160})\)/g) || [];
      if (innerParens.length > 0) {
        const line = innerParens
          .map((p) =>
            p.slice(1, -1).replace(/[^\x20-\x7EÁÉÍÓÚÑáéíóúñ.,:/\-() ]/g, '')
          )
          .join('')
          .trim();
        if (line.length >= 2 && /[A-Za-z0-9]/.test(line)) {
          collected.push(line);
        }
      }
    }

    return Array.from(new Set(collected)).join('\n');
  } catch {
    return '';
  }
}

function formatWeightToKgs(rawNum: string, unit?: string): string {
  const numStr = rawNum.trim();
  const u = (unit || '').toUpperCase();
  if (u.startsWith('MT') || u.startsWith('TON')) {
    const normalizedNum = Number(
      numStr.includes(',') && numStr.includes('.')
        ? numStr.replace(/\./g, '').replace(',', '.')
        : numStr.replace(',', '.')
    );
    if (!Number.isNaN(normalizedNum) && normalizedNum > 0) {
      const kgs = Math.round(normalizedNum * 1000);
      return `${kgs.toLocaleString('es-PY')},00 KGS`;
    }
  }
  if (!numStr) return '';
  return /KGS?$/i.test(numStr) ? numStr.toUpperCase() : `${numStr} KGS`;
}

function parseBLDataLocally(
  rawText: string,
  fileName = ''
): Partial<BLInstructionData> {
  const cleanedRaw = rawText
    .replace(/<td[^>]*\/?>/gi, '\n')
    .replace(/\r\n/g, '\n')
    .trim();

  const lines = cleanedRaw
    .split('\n')
    .map((l) => l.replace(/\s+/g, ' ').trim())
    .filter(Boolean);

  const text = lines.join('\n');
  const normText = normalizeAccents(text);
  const normLines = lines.map((l) => normalizeAccents(l));

  const findMatch = (patterns: RegExp[]): string => {
    for (const pattern of patterns) {
      const match = normText.match(pattern);
      if (match && match[1]) {
        return match[1].trim();
      }
    }
    return '';
  };

  const findNextLineValue = (labelRegex: RegExp): string => {
    const idx = normLines.findIndex((l) => labelRegex.test(l));
    if (idx === -1) return '';
    const sameLine = lines[idx]
      .replace(labelRegex, '')
      .replace(/^[:#|\-\s]+/, '')
      .trim();
    if (
      sameLine &&
      !/^(?:PUERTO|DESTINO|CARGADOR|CONSIGNATARIO|NOTIFICATARIO|CONDICION|FLETE|GASTOS|PESO|GROSS|TARE)\b/i.test(
        normalizeAccents(sameLine)
      )
    ) {
      return sameLine;
    }
    for (let i = idx + 1; i < Math.min(lines.length, idx + 5); i++) {
      const candidate = lines[i].trim();
      const normCandidate = normalizeAccents(candidate);
      if (
        candidate &&
        !/^(?:PUERTO|DESTINO|CARGADOR|CONSIGNATARIO|NOTIFICATARIO|CONDICION|FLETE|GASTOS|PESO|GROSS|TARE|MERCADERIA PELIGROSA|TIPO DE IMO|SHOWN CTN)\b/i.test(
          normCandidate
        )
      ) {
        return candidate;
      }
    }
    return '';
  };

  const filePrefixMatch = fileName.match(/^([A-Z0-9\-]{6,20})\b/i);
  const booking =
    findMatch([
      /(?:BOOKING(?:\s*NO\.?|\s*NR\.?|\s*NUMBER)?|BKG(?:\s*NO\.?)?|N[°º]?\s*BOOKING)\s*[:#|\-]?\s*([A-Z0-9\-]{5,25})/i,
      /\b([0-9]{8,16})\b/,
    ]) || (filePrefixMatch ? filePrefixMatch[1] : '');

  const blMaritimo =
    findMatch([
      /(?:MASTER\s*B\/?L|BL\s*MARITIMO(?:\s*NR\.?)?|MBL|BILL\s*OF\s*LADING(?:\s*NO\.?)?)\s*[:#|\-]?\s*([A-Z0-9\-]{6,25})/i,
    ]) || booking;

  const buque = findMatch([
    /(?:VESSEL|BUQUE(?:\s*MARITIMO)?|OCEAN\s*VESSEL|MOTHER\s*VESSEL)\s*[:#|\-]\s*([A-Z0-9 .\-]{3,40})/i,
  ]);

  let destino = findMatch([
    /DESTINO\s*FINAL\s*[:#|\-]?\s*([A-Z0-9 ,.\-]{2,40}?)(?=\s+(?:CONSIGNATARIO|CARGADOR|SHIPPER|CONDICION|FLETE)\b|$)/i,
    /(?:FINAL\s*DESTINATION|PORT\s*OF\s*DELIVERY|POD|DESTINATION)\s*[:#|\-]\s*([A-Z0-9 ,.\-]{2,40})/i,
  ]);
  if (!destino) {
    destino = findNextLineValue(/^DESTINO\s*FINAL\b/i);
  }

  let pesoBruto = '';
  const grossMtMatch = normText.match(
    /(?:TOTAL\s*GROSS\s*WEIGHT|GROSS\s*WEIGHT|PESO\s*BRUTO(?:\s*TOTAL)?)\s*[:#|\-]?\s*([0-9.,]+)\s*(MT|TONS?|KGS?|KG)?/i
  );
  if (grossMtMatch) {
    pesoBruto = formatWeightToKgs(grossMtMatch[1], grossMtMatch[2]);
  }
  if (!pesoBruto) {
    const nextGross = findNextLineValue(
      /^(?:TOTAL\s*GROSS\s*WEIGHT|GROSS\s*WEIGHT|PESO\s*BRUTO(?:\s*TOTAL)?)\b/i
    );
    const parsedNext = nextGross.match(/([0-9.,]+)\s*(MT|TONS?|KGS?|KG)?/i);
    if (parsedNext) {
      pesoBruto = formatWeightToKgs(parsedNext[1], parsedNext[2]);
    }
  }
  if (!pesoBruto) {
    const kgsDirect = normText.match(
      /\b([0-9]{1,3}(?:[.,][0-9]{3})*(?:[.,][0-9]{1,2})?)\s*KGS?\b/i
    );
    if (kgsDirect) {
      pesoBruto = `${kgsDirect[1]} KGS`;
    }
  }

  let pesoTara = '';
  const tareMatch = normText.match(
    /(?:TOTAL\s*TARE\s*WEIGHT|TARE\s*WEIGHT|PESO\s*TARA(?:\s*TOTAL)?|TARA)\s*[:#|\-]?\s*([0-9.,]+)\s*(MT|TONS?|KGS?|KG)?/i
  );
  if (tareMatch) {
    pesoTara = formatWeightToKgs(tareMatch[1], tareMatch[2]);
  }
  if (!pesoTara) {
    const nextTare = findNextLineValue(
      /^(?:TOTAL\s*TARE\s*WEIGHT|TARE\s*WEIGHT|PESO\s*TARA(?:\s*TOTAL)?|TARA)\b/i
    );
    const parsedTare = nextTare.match(/([0-9.,]+)\s*(MT|TONS?|KGS?|KG)?/i);
    if (parsedTare) {
      pesoTara = formatWeightToKgs(parsedTare[1], parsedTare[2]);
    }
  }

  let shipper = '';
  const shipperIdx = normLines.findIndex((l) =>
    /^(?:CARGADOR|SHIPPER|EXPORTADOR|EXPORTER)\b/i.test(l)
  );
  if (shipperIdx !== -1) {
    const firstLineRest = lines[shipperIdx]
      .replace(/^(?:CARGADOR|SHIPPER|EXPORTADOR|EXPORTER)\s*[:#|\-]?\s*/i, '')
      .trim();
    const collected = firstLineRest ? [firstLineRest] : [];
    for (let i = shipperIdx + 1; i < Math.min(lines.length, shipperIdx + 8); i++) {
      if (
        /^(?:CONSIGNATARIO|CONSIGNEE|NOTIFICATARIO|NOTIFY|CONDICION|FLETE|GASTOS|LUGAR\s*DE\s*EMISION|CONTENEDORES)\b/i.test(
          normLines[i]
        )
      ) {
        break;
      }
      collected.push(lines[i]);
    }
    shipper = collected.join('\n');
  }

  // Extraer descripción de la mercadería desde líneas descriptivas o de carga
  const descStartIdx = normLines.findIndex(
    (l) =>
      /\b\d+\s*BIG\s*BAGS?\b/i.test(l) ||
      /^(?:RECYCLING|COMMODITY|DESCRIPCION\s*DE\s*LA\s*MERCADERIA|NET\s*WEIGHT|GROSS\s*WEIGHT|HS\s*CODE)/i.test(
        l
      )
  );

  let descripcionMercaderia = '';
  if (descStartIdx !== -1) {
    const descSlice: string[] = [];
    for (let i = descStartIdx; i < Math.min(lines.length, descStartIdx + 18); i++) {
      const candidate = lines[i];
      const normCandidate = normalizeAccents(candidate);
      if (
        /^(?:MERCADERIA PELIGROSA|TIPO DE IMO|SHOWN CTN|DECLARO BAJO JURAMENTO|LUGAR DE RECEPCION|PUERTO DE CARGA)\b/i.test(
          normCandidate
        )
      ) {
        break;
      }
      if (/^[0-9.,]+\s*KGS?$/i.test(normCandidate)) {
        continue;
      }
      descSlice.push(candidate);
    }
    descripcionMercaderia = Array.from(new Set(descSlice)).join('\n');
  }

  if (!descripcionMercaderia) {
    const descLines = lines.filter((l, idx) => {
      const nl = normLines[idx];
      if (
        /^CONTENEDORES-PRECINTO|^CANTIDAD Y TIPO|^MARCA Y\/O DESCRIPCION|^PESO BRUTO POR CONTENEDOR|^MERCADERIA PELIGROSA|^TIPO DE IMO|^SHOWN CTN|^DECLARO BAJO JURAMENTO/i.test(
          nl
        )
      ) {
        return false;
      }
      return /(?:RECYCLING|MATERIAL|COPPER|ALLOY|GROSS\s*WEIGHT|NET\s*WEIGHT|HS\s*CODE|NCM|TOTAL\s*NUMBER|TOTAL\s*PACKAGES|TOTAL\s*GROSS|TOTAL\s*NET|FREIGHT|FREE\s*DETENTION|DEMURRAGE|BIG\s*BAGS|COMMODITY|MERCADERIA)/i.test(
        nl
      );
    });
    if (descLines.length > 0) {
      descripcionMercaderia = Array.from(new Set(descLines)).slice(0, 14).join('\n');
    }
  }

  const globalLineSeal = extractLineSeal(normText);

  const containerRegex = /\b([A-Z]{4}\d{7})\b/g;
  const seenContainers = new Set<string>();
  const contenedores: BLInstructionData['contenedores'] = [];
  let cMatch: RegExpExecArray | null;

  while ((cMatch = containerRegex.exec(normText)) !== null) {
    const code = cMatch[1].toUpperCase();
    if (seenContainers.has(code)) continue;

    const contextWindow = normText.slice(
      Math.max(0, cMatch.index - 20),
      Math.min(normText.length, cMatch.index + 240)
    );
    if (!isLikelyContainerCode(code, contextWindow)) {
      continue;
    }

    seenContainers.add(code);
    const is20 = /\b20['" ]?(?:FT|DV|DC|GP|SD|FR|OT|RF)?\b/i.test(contextWindow);
    const precinto = extractLineSeal(contextWindow) || globalLineSeal;
    const bultosMatch = contextWindow.match(
      /(\d+\s*(?:BIG\s*BAGS?|BAGS?|CAJAS?|BULTOS?|PACKAGES?|PKGS?))/i
    );

    contenedores.push({
      id: crypto.randomUUID(),
      numero: code,
      tipo: is20 ? "20' SD" : "40' HC",
      precinto,
      bultos: bultosMatch ? bultosMatch[1].toUpperCase().trim() : '',
      pesoBruto: pesoBruto,
      m3: is20 ? '33.1' : '76.2',
      m3Auto: true,
    });
  }

  return {
    shipper,
    booking,
    destinoFinal: destino,
    descripcionMercaderia,
    pesoBrutoTotal: pesoBruto,
    pesoTaraTotal: pesoTara,
    blMaritimo,
    buqueMaritimo: buque,
    contenedores,
  };
}

export default function App() {
  const [blData, setBlData] = useState<BLInstructionData>(createEmptyBLData);
  const [isExtracting, setIsExtracting] = useState(false);
  const [extractError, setExtractError] = useState<string | null>(null);
  const [uploadedFileName, setUploadedFileName] = useState<string | null>(null);
  const [extractedSummary, setExtractedSummary] = useState<string | null>(null);
  const lastFileRef = useRef<File | null>(null);
  const [hasRetryableFile, setHasRetryableFile] = useState(false);

  const [customTemplateBuffer, setCustomTemplateBuffer] =
    useState<ArrayBuffer | null>(null);
  const [customTemplateName, setCustomTemplateName] = useState<string | null>(
    null
  );
  const [templateError, setTemplateError] = useState<string | null>(null);
  const [wordError, setWordError] = useState<string | null>(null);
  const [isGeneratingWord, setIsGeneratingWord] = useState(false);
  const [fieldsUpdated, setFieldsUpdated] = useState(false);

  useEffect(() => {
    if (!fieldsUpdated) return;
    const timer = window.setTimeout(() => setFieldsUpdated(false), 2200);
    return () => window.clearTimeout(timer);
  }, [fieldsUpdated]);

  useEffect(() => {
    try {
      const saved = localStorage.getItem(CUSTOM_TEMPLATE_STORAGE_KEY);
      if (!saved) return;
      const parsed = JSON.parse(saved) as { name?: string; base64?: string };
      if (parsed.name && parsed.base64) {
        const buffer = base64ToArrayBuffer(parsed.base64);
        const zip = new PizZip(buffer.slice(0));
        createDocxtemplaterInstance(zip);
        setCustomTemplateBuffer(buffer);
        setCustomTemplateName(parsed.name);
      }
    } catch {
      localStorage.removeItem(CUSTOM_TEMPLATE_STORAGE_KEY);
    }
  }, []);

  const handleFileExtract = async (file: File) => {
    lastFileRef.current = file;
    setHasRetryableFile(true);
    setExtractError(null);
    setWordError(null);

    const lowerName = file.name.toLowerCase();
    const isPdf =
      lowerName.endsWith('.pdf') || file.type === 'application/pdf';
    const isDocx =
      lowerName.endsWith('.docx') ||
      file.type ===
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    const isDoc =
      (lowerName.endsWith('.doc') && !isDocx) ||
      file.type === 'application/msword';
    const isOfficeOrText =
      lowerName.endsWith('.odt') ||
      lowerName.endsWith('.rtf') ||
      lowerName.endsWith('.txt') ||
      lowerName.endsWith('.csv') ||
      lowerName.endsWith('.html') ||
      lowerName.endsWith('.htm') ||
      lowerName.endsWith('.eml') ||
      lowerName.endsWith('.xlsx') ||
      lowerName.endsWith('.xls') ||
      lowerName.endsWith('.xlsm') ||
      lowerName.endsWith('.xlsb') ||
      lowerName.endsWith('.ods') ||
      file.type === 'application/vnd.oasis.opendocument.text' ||
      file.type === 'application/rtf' ||
      file.type === 'text/rtf' ||
      file.type === 'text/plain' ||
      file.type === 'text/csv' ||
      file.type === 'text/html' ||
      file.type === 'message/rfc822' ||
      file.type ===
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
      file.type === 'application/vnd.ms-excel';
    const isNativeImage =
      /\.(png|jpe?g|webp|gif|heic|heif)$/i.test(lowerName) ||
      /^image\/(png|jpeg|jpg|webp|gif|heic|heif)$/i.test(file.type);
    const isConvertibleImage =
      /\.(bmp|tiff?)$/i.test(lowerName) ||
      /^image\/(bmp|tiff?)$/i.test(file.type);

    if (
      !isPdf &&
      !isDocx &&
      !isDoc &&
      !isOfficeOrText &&
      !isNativeImage &&
      !isConvertibleImage
    ) {
      setExtractError(
        'Formato no compatible. Subí un PDF, Word (.doc/.docx/.odt/.rtf), Excel/CSV (.xlsx/.xls/.csv), correo (.eml), texto (.txt/.html) o imagen (.png/.jpg/.webp/.bmp).'
      );
      return;
    }

    if (file.size > 35 * 1024 * 1024) {
      setExtractError(
        'El archivo supera los 35 MB. Comprimí el PDF o reducí el tamaño del archivo antes de subirlo.'
      );
      return;
    }

    setIsExtracting(true);
    try {
      const buffer = await file.arrayBuffer();
      let extractedText = '';

      if (isDocx) {
        let htmlLines: string[] = [];
        let rawText = '';
        try {
          const htmlRes = await mammoth.convertToHtml({ arrayBuffer: buffer });
          htmlLines = htmlToLines(htmlRes.value || '');
        } catch {
          // Continuar con extractRawText
        }
        try {
          const result = await mammoth.extractRawText({ arrayBuffer: buffer });
          rawText = (result.value || '').trim();
        } catch {
          // Continuar con lectura XML
        }
        const xmlText = extractDocxTextAndTables(buffer);
        extractedText = Array.from(
          new Set([...htmlLines, ...rawText.split('\n'), ...xmlText.split('\n')])
        )
          .map((l) => l.trim())
          .filter(Boolean)
          .join('\n');
      } else if (
        lowerName.endsWith('.odt') ||
        lowerName.endsWith('.xlsx') ||
        lowerName.endsWith('.xlsm')
      ) {
        extractedText = extractOdtOrSpreadsheetXmlText(buffer);
      } else if (
        lowerName.endsWith('.txt') ||
        lowerName.endsWith('.csv') ||
        lowerName.endsWith('.eml') ||
        lowerName.endsWith('.html') ||
        lowerName.endsWith('.htm') ||
        lowerName.endsWith('.rtf')
      ) {
        try {
          const raw = await file.text();
          extractedText = cleanRtfOrHtmlText(raw);
        } catch {
          // Ignorar
        }
      } else if (isPdf) {
        extractedText = extractReadableTextFromPdfBuffer(buffer);
      } else if (isDoc || lowerName.endsWith('.xls')) {
        const latin = new TextDecoder('latin1').decode(new Uint8Array(buffer));
        extractedText = latin
          .replace(/[^\x20-\x7EÁÉÍÓÚÑáéíóúñ.,:/\-() |]/g, ' ')
          .replace(/[ \t]{2,}/g, '\n')
          .trim();
      }

      const localParsed = parseBLDataLocally(extractedText || '', file.name);
      const normalized = normalizeExtractedBLData(localParsed);
      setBlData(normalized);
      setUploadedFileName(file.name);

      const count = normalized.contenedores.length;
      const autoCount = normalized.contenedores.filter((c) => c.m3Auto).length;
      if (!extractedText) {
        setExtractedSummary(
          'Archivo cargado · Completá o verificá los campos en el formulario'
        );
      } else if (count === 0) {
        setExtractedSummary(
          'Extracción local offline completada · Verificá los campos en el formulario'
        );
      } else if (autoCount > 0) {
        setExtractedSummary(
          `${count} ${count === 1 ? 'contenedor' : 'contenedores'} · M3 asignado automáticamente en ${autoCount}`
        );
      } else {
        setExtractedSummary(
          `${count} ${count === 1 ? 'contenedor' : 'contenedores'} detectados`
        );
      }
    } catch (err: unknown) {
      const message =
        err instanceof Error
          ? err.message
          : 'Error inesperado al procesar el archivo.';
      setExtractError(message);
    } finally {
      setIsExtracting(false);
    }
  };

  const handleUploadCustomTemplate = async (file: File) => {
    setTemplateError(null);
    setWordError(null);

    if (!file.name.toLowerCase().endsWith('.docx')) {
      setTemplateError('La plantilla debe ser un archivo Word (.docx).');
      return;
    }

    try {
      const buffer = await file.arrayBuffer();
      const zip = new PizZip(buffer.slice(0));
      createDocxtemplaterInstance(zip);
      setCustomTemplateBuffer(buffer);
      setCustomTemplateName(file.name);
      try {
        localStorage.setItem(
          CUSTOM_TEMPLATE_STORAGE_KEY,
          JSON.stringify({
            name: file.name,
            base64: arrayBufferToBase64(buffer),
          })
        );
      } catch {
        // Ignorar si supera la cuota de localStorage
      }
    } catch (err: unknown) {
      setTemplateError(
        `La plantilla .docx tiene un error de formato o etiquetas: ${formatDocxtemplaterError(err)}`
      );
    }
  };

  const handleRetryExtract = () => {
    if (lastFileRef.current && !isExtracting) {
      void handleFileExtract(lastFileRef.current);
    }
  };

  const handleResetTemplate = () => {
    setCustomTemplateBuffer(null);
    setCustomTemplateName(null);
    setTemplateError(null);
    localStorage.removeItem(CUSTOM_TEMPLATE_STORAGE_KEY);
  };

  const handleUpdateFields = () => {
    setWordError(null);
    setBlData((prev) => normalizeExtractedBLData(prev));
    setFieldsUpdated(true);
  };

  const handleDownloadWord = async () => {
    setWordError(null);
    setIsGeneratingWord(true);
    try {
      const normalized = normalizeExtractedBLData(blData);
      setBlData(normalized);
      await generateAndDownloadBLWord(normalized, customTemplateBuffer);
    } catch (err: unknown) {
      const message =
        err instanceof Error
          ? `No se pudo generar el documento Word: ${err.message}`
          : 'Error al generar el documento Word.';
      setWordError(message);
    } finally {
      setIsGeneratingWord(false);
    }
  };

  return (
    <div id="top" className="min-h-screen bg-slate-50 text-slate-900">
      <TopBar
        onUpdateFields={handleUpdateFields}
        fieldsUpdated={fieldsUpdated}
        onDownloadWord={handleDownloadWord}
        isGeneratingWord={isGeneratingWord}
      />

      <main className="mx-auto max-w-[1360px] px-6 py-8 space-y-8">
        <section className="flex flex-col lg:flex-row lg:items-end justify-between gap-4 border-b border-slate-200 pb-6">
          <div>
            <p className="text-xs font-semibold tracking-wide text-slate-500">
              UNIMARINE PARAGUAY S.A. · TERPORT / MONTECON
            </p>
            <h1 className="mt-1 font-display text-2xl sm:text-3xl font-bold tracking-tight text-slate-900 text-balance">
              Generador de Instrucciones de BL Fluvial
            </h1>
            <p className="mt-2 max-w-3xl text-sm leading-relaxed text-slate-600">
              Cargá la instrucción marítima del cliente en PDF o Word, verificá
              y completá los datos manuales o contenedores, y descargá la
              instrucción lista en formato Word para el agente fluvial.
            </p>
          </div>
          <div className="text-xs text-slate-500 shrink-0">
            Recepción: TERPORT · Carga: TERPORT · Descarga: MONTECON ·
            Consignatario: A LA ORDEN
          </div>
        </section>

        {wordError && (
          <div
            role="alert"
            className="rounded-lg border border-red-300 bg-red-50 px-4 py-3 text-sm text-red-800"
          >
            {wordError}
          </div>
        )}

        <UploadAndTemplatePanel
          onFileExtract={handleFileExtract}
          onRetryExtract={hasRetryableFile ? handleRetryExtract : undefined}
          isExtracting={isExtracting}
          extractError={extractError}
          uploadedFileName={uploadedFileName}
          extractedSummary={extractedSummary}
          customTemplateName={customTemplateName}
          onUploadCustomTemplate={handleUploadCustomTemplate}
          onResetTemplate={handleResetTemplate}
          onDownloadBaseTemplate={downloadUnimarineBaseTemplate}
          templateError={templateError}
        />

        <BLEditorForm data={blData} onChange={setBlData} />

        <BLDocumentPreview
          data={blData}
          customTemplateName={customTemplateName}
          onUpdateFields={handleUpdateFields}
          fieldsUpdated={fieldsUpdated}
          onDownloadWord={handleDownloadWord}
          isGeneratingWord={isGeneratingWord}
        />
      </main>
    </div>
  );
}
