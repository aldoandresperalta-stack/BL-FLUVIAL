import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeightRule,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
} from 'docx';
import { saveAs } from 'file-saver';
import type { BLInstructionData, DocxTemplateContext } from '../types/bl';
import { buildDocxTemplateContext } from './blRules';

const DOCX_MIME_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export function sanitizeXmlText(value: unknown): string {
  if (value === null || value === undefined) return '';
  return String(value)
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F\uFFFE\uFFFF]/g, '');
}

function sanitizeTemplateContext(
  ctx: DocxTemplateContext
): DocxTemplateContext {
  return {
    shipper: sanitizeXmlText(ctx.shipper),
    booking_number: sanitizeXmlText(ctx.booking_number),
    destino_final: sanitizeXmlText(ctx.destino_final),
    contenedor_tipo_precinto: sanitizeXmlText(ctx.contenedor_tipo_precinto),
    cantidad_bultos: sanitizeXmlText(ctx.cantidad_bultos),
    descripcion_mercaderia: sanitizeXmlText(ctx.descripcion_mercaderia),
    peso_y_m3: sanitizeXmlText(ctx.peso_y_m3),
    peso_bruto_total: sanitizeXmlText(ctx.peso_bruto_total),
    peso_tara_total: sanitizeXmlText(ctx.peso_tara_total),
    peso_total: sanitizeXmlText(ctx.peso_total),
    bl_maritimo_nr: sanitizeXmlText(ctx.bl_maritimo_nr),
    buque_maritimo: sanitizeXmlText(ctx.buque_maritimo),
  };
}

interface TextParagraphOptions {
  bold?: boolean;
  italics?: boolean;
  size?: number;
  color?: string;
  alignment?: (typeof AlignmentType)[keyof typeof AlignmentType];
  after?: number;
  before?: number;
}

function makeParagraph(
  text: unknown,
  opts: TextParagraphOptions = {}
): Paragraph {
  const {
    bold = false,
    italics = false,
    size = 16,
    color = '000000',
    alignment = AlignmentType.LEFT,
    after = 40,
    before = 0,
  } = opts;

  const cleanLine = sanitizeXmlText(text).replace(/\n/g, ' ');

  return new Paragraph({
    alignment,
    spacing: {
      before,
      after,
      line: 220,
    },
    children: [
      new TextRun({
        text: cleanLine,
        font: 'Arial',
        size,
        bold,
        italics,
        color,
      }),
    ],
  });
}

function makeMultilineParagraphs(
  text: unknown,
  opts: TextParagraphOptions = {}
): Paragraph[] {
  const clean = sanitizeXmlText(text);
  if (!clean) {
    return [makeParagraph('', opts)];
  }
  const lines = clean.split('\n');
  return lines.map((line, index) =>
    makeParagraph(line, {
      ...opts,
      after: index === lines.length - 1 ? (opts.after ?? 0) : 20,
    })
  );
}

function cellBorders(size = 6) {
  return {
    top: { style: BorderStyle.SINGLE, size, color: '000000' },
    bottom: { style: BorderStyle.SINGLE, size, color: '000000' },
    left: { style: BorderStyle.SINGLE, size, color: '000000' },
    right: { style: BorderStyle.SINGLE, size, color: '000000' },
  };
}

function cellMargins(top = 80, bottom = 80, left = 110, right = 110) {
  return { top, bottom, left, right };
}

function buildUnimarineDocument(rawCtx: DocxTemplateContext): Document {
  const ctx = sanitizeTemplateContext(rawCtx);
  // Page width A4 = 11906 dxa, margins 720 each side => content width = 10466 dxa
  // 6-column grid so every row split aligns cleanly:
  // g1=2600 (Col1), g2=1650 (Col2), g3=400, g4=583, g5=2883, g6=2350 (Col4) => Total 10466
  // 50/50 split = (g1+g2+g3+g4 = 5233) | (g5+g6 = 5233)
  // 4-col cargo = g1 (2600) | g2 (1650) | g3+g4+g5 (3866) | g6 (2350)
  // Footer split = g1+g2+g3 (4650) | g4+g5+g6 (5816)
  const W_FULL = 10466;
  const W_HALF = 5233;

  const table = new Table({
    width: { size: W_FULL, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    columnWidths: [2600, 1650, 400, 583, 2883, 2350],
    borders: {
      top: { style: BorderStyle.SINGLE, size: 10, color: '000000' },
      bottom: { style: BorderStyle.SINGLE, size: 10, color: '000000' },
      left: { style: BorderStyle.SINGLE, size: 10, color: '000000' },
      right: { style: BorderStyle.SINGLE, size: 10, color: '000000' },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 6, color: '000000' },
      insideVertical: { style: BorderStyle.SINGLE, size: 6, color: '000000' },
    },
    rows: [
      // FILA 1: ENCABEZADO
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 6,
            width: { size: W_FULL, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(160, 160, 140, 140),
            verticalAlign: VerticalAlign.CENTER,
            children: [
              makeParagraph('UNIMARINE PARAGUAY S.A.', {
                bold: true,
                italics: true,
                size: 32,
                alignment: AlignmentType.CENTER,
                after: 0,
              }),
            ],
          }),
        ],
      }),

      // FILA 2: RUTA / DESTINO FINAL  |  SHIPPER
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 4,
            width: { size: W_HALF, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(90, 90, 100, 100),
            children: [
              makeParagraph('LUGAR DE RECEPCION DE MERCADERIA: TERPORT', {
                size: 15,
                after: 140,
              }),
              makeParagraph('PUERTO DE CARGA: TERPORT', {
                size: 15,
                after: 140,
              }),
              makeParagraph('PUERTO DE DESCARGA: MONTECON', {
                size: 15,
                after: 140,
              }),
              makeParagraph('DESTINO FINAL:', {
                size: 15,
                after: 20,
              }),
            ],
          }),
          new TableCell({
            columnSpan: 2,
            width: { size: W_HALF, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(90, 90, 100, 100),
            children: [
              makeParagraph('SHIPPER:', { size: 15, after: 40 }),
              ...makeMultilineParagraphs(ctx.shipper, { size: 15, after: 0 }),
            ],
          }),
        ],
      }),

      // FILA 3: CONSIGNATARIO  |  NOTIFICATARIO
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 4,
            width: { size: W_HALF, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(90, 90, 100, 100),
            children: [
              makeParagraph('CONSIGNATARIO:', { size: 15, after: 20 }),
              makeParagraph('A LA ORDEN', { size: 15, after: 0 }),
            ],
          }),
          new TableCell({
            columnSpan: 2,
            width: { size: W_HALF, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(90, 90, 100, 100),
            children: [
              makeParagraph('NOTIFICATARIO:', { size: 15, after: 20 }),
              makeParagraph('EVERGREEN SHIPPING AGENCY (URUGUAY) S.A.', {
                size: 15,
                after: 20,
              }),
              makeParagraph('Rincon 500, Nivel 4 – CP 11000.', {
                size: 15,
                after: 20,
              }),
              makeParagraph('Tel: + 598 29171289', { size: 15, after: 20 }),
              makeParagraph('RUT: 219387890010', { size: 15, after: 20 }),
              makeParagraph('MONTEVIDEO – URUGUAY', { size: 15, after: 0 }),
            ],
          }),
        ],
      }),

      // FILA 4: CONDICION
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 6,
            width: { size: W_FULL, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 100, 100),
            children: [
              makeParagraph(
                'CONDICION:                    ☐  FCL / FCL            ☐  FCL / LCL            ☐  LCL / FCL            ☐  LCL / LCL',
                { size: 15, after: 0 }
              ),
            ],
          }),
        ],
      }),

      // FILA 5: FLETE Y GASTOS
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 6,
            width: { size: W_FULL, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 100, 100),
            children: [
              makeParagraph(
                'FLETE:         ☐  PREPAID        ☐  COLLECT        ☐  EN OTRO DESTINO (LUGAR DE PAGO)',
                { size: 15, after: 60 }
              ),
              makeParagraph(
                'GASTOS:      ☐  PREPAID        ☐  COLLECT        ☐  EN OTRO DESTINO (LUGAR DE PAGO)',
                { size: 15, after: 0 }
              ),
            ],
          }),
        ],
      }),

      // FILA 6: LUGAR DE EMISION DE LOS ORIGINALES
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 6,
            width: { size: W_FULL, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 100, 100),
            children: [
              makeParagraph(
                'LUGAR DE EMISION DE LOS ORIGINALES          ☐  ORIGEN          ☐  DESTINO',
                { size: 15, after: 0 }
              ),
            ],
          }),
        ],
      }),

      // FILA 7: CABECERA 4 COLUMNAS DE CARGA
      new TableRow({
        children: [
          new TableCell({
            width: { size: 2600, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 70, 70),
            verticalAlign: VerticalAlign.CENTER,
            children: [
              makeParagraph(
                'CONTENEDORES – TIPO DE CONTENEDOR – PRECINTO ARMADOR',
                { size: 14, alignment: AlignmentType.CENTER, after: 0 }
              ),
            ],
          }),
          new TableCell({
            width: { size: 1650, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 70, 70),
            verticalAlign: VerticalAlign.CENTER,
            children: [
              makeParagraph('CANTIDAD Y TIPO DE BULTO POR CONTENEDOR', {
                size: 14,
                alignment: AlignmentType.CENTER,
                after: 0,
              }),
            ],
          }),
          new TableCell({
            columnSpan: 3,
            width: { size: 3866, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 80, 80),
            verticalAlign: VerticalAlign.CENTER,
            children: [
              makeParagraph(
                'MARCA Y/O DESCRIPCION DE LA MERCADERIA (FAVOR INCLUIR CANTIDAD DE PIEZAS)',
                { size: 14, alignment: AlignmentType.CENTER, after: 0 }
              ),
            ],
          }),
          new TableCell({
            width: { size: 2350, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 70, 70),
            verticalAlign: VerticalAlign.CENTER,
            children: [
              makeParagraph('PESO BRUTO POR CONTENEDOR / METRAJE CUBICO', {
                size: 14,
                alignment: AlignmentType.CENTER,
                after: 0,
              }),
            ],
          }),
        ],
      }),

      // FILA 8: CUERPO DE CARGA (CON TOTALES Y BUQUE DENTRO DE DESCRIPCION)
      new TableRow({
        height: { value: 4300, rule: HeightRule.ATLEAST },
        children: [
          new TableCell({
            width: { size: 2600, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(100, 100, 80, 80),
            children: makeMultilineParagraphs(ctx.contenedor_tipo_precinto, {
              size: 15,
              after: 0,
            }),
          }),
          new TableCell({
            width: { size: 1650, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(100, 100, 80, 80),
            children: makeMultilineParagraphs(ctx.cantidad_bultos, {
              size: 15,
              after: 0,
            }),
          }),
          new TableCell({
            columnSpan: 3,
            width: { size: 3866, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(100, 100, 90, 90),
            children: [
              ...makeMultilineParagraphs(ctx.descripcion_mercaderia, {
                size: 15,
                after: 220,
              }),
              makeParagraph(`PESO BRUTO TOTAL: ${ctx.peso_bruto_total}`, {
                size: 15,
                after: 20,
              }),
              makeParagraph(`PESO TARA TOTAL: ${ctx.peso_tara_total}`, {
                size: 15,
                after: 20,
              }),
              makeParagraph(`PESO TOTAL: ${ctx.peso_total}`, {
                size: 15,
                after: 200,
              }),
              makeParagraph('CARGA PARAGUAYA EN TRANSITO AL EXTERIOR', {
                size: 15,
                after: 20,
              }),
              makeParagraph(`BL MARITIMO NR. ${ctx.bl_maritimo_nr}`, {
                size: 15,
                after: 20,
              }),
              makeParagraph('A TRASBORDAR EN BUQUE MARITIMO', {
                size: 15,
                after: 20,
              }),
              makeParagraph(`“${ctx.buque_maritimo}” O SUSTITUTO.`, {
                size: 15,
                after: 0,
              }),
            ],
          }),
          new TableCell({
            width: { size: 2350, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(100, 100, 80, 80),
            children: makeMultilineParagraphs(ctx.peso_y_m3, {
              size: 15,
              after: 0,
            }),
          }),
        ],
      }),

      // FILA 9: PIE DE PAGINA (MERCADERIA PELIGROSA  |  DECLARACION JURADA)
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 3,
            width: { size: 4650, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 90, 90),
            children: [
              makeParagraph(
                '                                                      SI         NO',
                { size: 14, after: 10 }
              ),
              makeParagraph('MERCADERIA PELIGROSA:         ☐          X', {
                size: 14,
                after: 20,
              }),
              makeParagraph('TIPO DE IMO:', { size: 14, after: 20 }),
              makeParagraph('SHOWN CTN:', { size: 14, after: 0 }),
            ],
          }),
          new TableCell({
            columnSpan: 3,
            width: { size: 5816, type: WidthType.DXA },
            borders: cellBorders(6),
            margins: cellMargins(70, 70, 90, 90),
            verticalAlign: VerticalAlign.CENTER,
            children: [
              makeParagraph(
                'DECLARO BAJO JURAMENTO QUE LOS DATOS CONSIGNADOS PRECEDENTES SON CIERTOS, LIBRANDO DE TODA RESPONSABILIDAD A LA AGENCIA MARITIMA UNIMARINE PARAGUAY S.A. POR LA NO COINCIDENCIA DE LO EMBARCADO CON ESTA DECLARACION',
                { size: 12, after: 0 }
              ),
            ],
          }),
        ],
      }),
    ],
  });

  return new Document({
    styles: {
      default: {
        document: {
          run: {
            font: 'Arial',
            size: 16,
            color: '000000',
          },
          paragraph: {
            spacing: {
              after: 40,
              line: 220,
            },
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: 11906,
              height: 16838,
            },
            margin: {
              top: 720,
              right: 720,
              bottom: 720,
              left: 720,
              header: 400,
              footer: 400,
              gutter: 0,
            },
          },
        },
        children: [table],
      },
    ],
  });
}

export async function downloadUnimarineBaseTemplate(): Promise<void> {
  const doc = buildUnimarineDocument({
    shipper: '{{shipper}}',
    booking_number: '{{booking_number}}',
    destino_final: '{{destino_final}}',
    contenedor_tipo_precinto: '{{contenedor_tipo_precinto}}',
    cantidad_bultos: '{{cantidad_bultos}}',
    descripcion_mercaderia: '{{descripcion_mercaderia}}',
    peso_y_m3: '{{peso_y_m3}}',
    peso_bruto_total: '{{peso_bruto_total}}',
    peso_tara_total: '{{peso_tara_total}}',
    peso_total: '{{peso_total}}',
    bl_maritimo_nr: '{{bl_maritimo_nr}}',
    buque_maritimo: '{{buque_maritimo}}',
  });
  const blob = await Packer.toBlob(doc);
  saveAs(blob, 'Plantilla_BL_Fluvial_Unimarine.docx');
}

export function formatDocxtemplaterError(err: unknown): string {
  if (err && typeof err === 'object') {
    const e = err as {
      message?: string;
      properties?: {
        explanation?: string;
        errors?: Array<{
          message?: string;
          properties?: { explanation?: string; xtag?: string; id?: string };
        }>;
      };
    };

    if (Array.isArray(e.properties?.errors) && e.properties.errors.length > 0) {
      const details = e.properties.errors
        .map((sub) => {
          const explanation = sub.properties?.explanation || sub.message || '';
          const tag = sub.properties?.xtag ? ` (${sub.properties.xtag})` : '';
          return `${explanation}${tag}`.trim();
        })
        .filter(Boolean);
      if (details.length > 0) {
        return details.join(' | ');
      }
    }

    if (e.properties?.explanation) {
      return e.properties.explanation;
    }

    if (e.message) {
      return e.message;
    }
  }
  return 'Error al procesar la plantilla Word.';
}

export const DOCXTEMPLATER_OPTIONS = {
  paragraphLoop: true,
  linebreaks: true,
  delimiters: {
    start: '{{',
    end: '}}',
  },
  nullGetter: () => '',
};

export function detectTemplateDelimiters(zip: PizZip): {
  start: string;
  end: string;
} {
  const docFile = zip.file('word/document.xml');
  if (!docFile) return { start: '{{', end: '}}' };
  const plainText = docFile.asText().replace(/<[^>]+>/g, '');
  if (plainText.includes('{{') && plainText.includes('}}')) {
    return { start: '{{', end: '}}' };
  }
  if (
    /\{(shipper|destino_final|contenedor_tipo_precinto|cantidad_bultos|descripcion_mercaderia|peso_y_m3|peso_bruto_total|peso_tara_total|peso_total|bl_maritimo_nr|buque_maritimo|booking_number)\}/.test(
      plainText
    )
  ) {
    return { start: '{', end: '}' };
  }
  return { start: '{{', end: '}}' };
}

export function createDocxtemplaterInstance(zip: PizZip): Docxtemplater {
  const delimiters = detectTemplateDelimiters(zip);
  return new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters,
    nullGetter: () => '',
  });
}

function sanitizeFilenamePart(value: string, fallback: string): string {
  const cleaned = sanitizeXmlText(value)
    .replace(/[<>:"/\\|?*]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  return cleaned || fallback;
}

export function getShortShipperName(shipper: string): string {
  const firstLine =
    sanitizeXmlText(shipper)
      .split('\n')
      .map((line) => line.trim())
      .find(Boolean) || '';
  if (!firstLine) return 'SHIPPER';

  const withoutLegalSuffix = firstLine
    .replace(
      /[,\s]+(S\.A\.C\.I\.|S\.A\.E\.C\.A\.|S\.A\.E\.|S\.A\.I\.C\.|S\.R\.L\.|S\.C\.A\.|S\.A\.|S\.L\.|LTDA\.?|INC\.?|CORP\.?|LLC|GMBH|S\.A|SRL|SAC|SAS)\.?$/i,
      ''
    )
    .trim();

  const words = (withoutLegalSuffix || firstLine)
    .replace(/[<>:"/\\|?*]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .split(' ')
    .filter(Boolean);

  return words.slice(0, 3).join(' ') || 'SHIPPER';
}

export function buildOutputDocxFilename(data: BLInstructionData): string {
  const rawBkg = sanitizeXmlText(data.booking_number)
    .trim()
    .replace(/^BKG\s*[:#-]?\s*/i, '');
  const bkgPart = sanitizeFilenamePart(rawBkg, 'SIN_BKG');
  const shortShipper = sanitizeFilenamePart(
    getShortShipperName(data.shipper),
    'SHIPPER'
  );
  return `${shortShipper} - ${bkgPart}.docx`;
}

export async function generateAndDownloadBLWord(
  data: BLInstructionData,
  customTemplateBuffer?: ArrayBuffer | null
): Promise<void> {
  const rawContext = buildDocxTemplateContext(data);
  const context = sanitizeTemplateContext(rawContext);
  const filename = buildOutputDocxFilename(data);

  if (customTemplateBuffer) {
    try {
      const zip = new PizZip(customTemplateBuffer.slice(0));
      const doc = createDocxtemplaterInstance(zip);
      doc.render(context);

      const outputBlob = doc.getZip().generate({
        type: 'blob',
        mimeType: DOCX_MIME_TYPE,
      });

      saveAs(outputBlob, filename);
      return;
    } catch (err: unknown) {
      throw new Error(formatDocxtemplaterError(err));
    }
  }

  const doc = buildUnimarineDocument(context);
  const outputBlob = await Packer.toBlob(doc);
  saveAs(outputBlob, filename);
}
