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

function extractReadableTextFromPdfBuffer(buffer: ArrayBuffer): string {
  try {
    const bytes = new Uint8Array(buffer);
    const latin = new TextDecoder('latin1').decode(bytes);
    const matches = latin.match(/\(([^()\\]{2,200})\)/g) || [];
    const cleaned = matches
      .map((m) => m.slice(1, -1).replace(/[^\x20-\x7EÁÉÍÓÚÑáéíóúñ.,:/\-() ]/g, ' ').trim())
      .filter((s) => s.length >= 2 && /[A-Za-z0-9]/.test(s));
    return cleaned.join('\n');
  } catch {
    return '';
  }
}

function parseBLDataLocally(rawText: string): Partial<BLInstructionData> {
  const text = rawText.replace(/\r\n/g, '\n').trim();
  const lines = text
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  const findMatch = (patterns: RegExp[]): string => {
    for (const pattern of patterns) {
      const match = text.match(pattern);
      if (match && match[1]) {
        return match[1].trim();
      }
    }
    return '';
  };

  const booking = findMatch([
    /(?:BOOKING(?:\s*NO\.?|\s*NR\.?|\s*NUMBER)?|BKG(?:\s*NO\.?)?)\s*[:#\-]?\s*([A-Z0-9\-]{5,25})/i,
  ]);

  const blMaritimo = findMatch([
    /(?:MASTER\s*B\/?L|BL\s*MARITIMO|MBL|BILL\s*OF\s*LADING(?:\s*NO\.?)?)\s*[:#\-]?\s*([A-Z0-9\-]{6,25})/i,
  ]);

  const buque = findMatch([
    /(?:VESSEL|BUQUE(?:\s*MARITIMO)?|OCEAN\s*VESSEL|MOTHER\s*VESSEL)\s*[:\-]?\s*([A-Z0-9 .\-]{3,40})/i,
  ]);

  const destino = findMatch([
    /(?:FINAL\s*DESTINATION|DESTINO\s*FINAL|PORT\s*OF\s*DELIVERY|POD)\s*[:\-]?\s*([A-Z0-9 ,.\-]{3,50})/i,
  ]);

  const pesoBruto = findMatch([
    /(?:GROSS\s*WEIGHT|PESO\s*BRUTO(?:\s*TOTAL)?)\s*[:\-]?\s*([0-9.,]+\s*(?:KGS?|KG|MT|TONS?)?)/i,
  ]);

  const pesoTara = findMatch([
    /(?:TARE\s*WEIGHT|PESO\s*TARA(?:\s*TOTAL)?|TARA)\s*[:\-]?\s*([0-9.,]+\s*(?:KGS?|KG|MT|TONS?)?)/i,
  ]);

  // Extraer bloques de Shipper si existe encabezado
  let shipper = '';
  const shipperIdx = lines.findIndex((l) =>
    /^(?:SHIPPER|EXPORTADOR|EXPORTER)\b/i.test(l)
  );
  if (shipperIdx !== -1) {
    const firstLineRest = lines[shipperIdx]
      .replace(/^(?:SHIPPER|EXPORTADOR|EXPORTER)\s*[:\-]?\s*/i, '')
      .trim();
    const collected = firstLineRest ? [firstLineRest] : [];
    for (let i = shipperIdx + 1; i < Math.min(lines.length, shipperIdx + 6); i++) {
      if (
        /^(?:CONSIGNEE|CONSIGNATARIO|NOTIFY|NOTIFICATARIO|BOOKING|BKG|VESSEL|PORT|DESCRIP)/i.test(
          lines[i]
        )
      ) {
        break;
      }
      collected.push(lines[i]);
    }
    shipper = collected.join('\n');
  }

  // Detectar contenedores ISO (4 letras + 7 dígitos)
  const containerRegex = /\b([A-Z]{4}\d{7})\b/g;
  const seenContainers = new Set<string>();
  const contenedores: BLInstructionData['contenedores'] = [];
  let cMatch: RegExpExecArray | null;
  while ((cMatch = containerRegex.exec(text)) !== null) {
    const code = cMatch[1];
