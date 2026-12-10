import { Check, Download, RefreshCw } from 'lucide-react';
import type { BLInstructionData } from '../types/bl';
import { buildDocxTemplateContext } from '../utils/blRules';
import { buildOutputDocxFilename } from '../utils/docxTemplate';

interface BLDocumentPreviewProps {
  data: BLInstructionData;
  customTemplateName?: string | null;
  onUpdateFields: () => void;
  fieldsUpdated: boolean;
  onDownloadWord: () => void;
  isGeneratingWord: boolean;
}

function renderAlignedLines(text: string) {
  if (!text) return null;
  return text.split('\n').map((line, idx) => (
    <div key={idx} className="min-h-[20px] leading-[20px] whitespace-nowrap">
      {line.trim() ? line : '\u00A0'}
    </div>
  ));
}

export function BLDocumentPreview({
  data,
  customTemplateName,
  onUpdateFields,
  fieldsUpdated,
  onDownloadWord,
  isGeneratingWord,
}: BLDocumentPreviewProps) {
  const ctx = buildDocxTemplateContext(data);
  const outputFilename = buildOutputDocxFilename(data);

  return (
    <section
      id="preview"
      className="rounded-xl border border-slate-200 bg-white p-6"
    >
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4 mb-6">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900">
            05. Vista Previa — Formato UNIMARINE PARAGUAY S.A.
          </h2>
          <p className="mt-1 text-sm text-slate-600">
            Archivo de salida:{' '}
            <span className="font-mono text-xs text-slate-800">
              {outputFilename}
            </span>{' '}
            · Plantilla:{' '}
            <span className="font-medium text-slate-800">
              {customTemplateName || 'Base UNIMARINE PARAGUAY S.A.'}
            </span>
            {fieldsUpdated && (
              <span className="ml-2 font-medium text-emerald-700">
                · Campos y documento actualizados
              </span>
            )}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-3 shrink-0">
          <button
            type="button"
            onClick={onUpdateFields}
            className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2.5 text-sm font-semibold text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
          >
            {fieldsUpdated ? (
              <Check className="h-4 w-4 text-emerald-700" aria-hidden="true" />
            ) : (
              <RefreshCw className="h-4 w-4" aria-hidden="true" />
            )}
            <span>Actualizar campos</span>
          </button>

          <button
            type="button"
            onClick={onDownloadWord}
            disabled={isGeneratingWord}
            className="inline-flex items-center gap-2 rounded-lg bg-[#0F2942] px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-[#173B5E] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#0F2942] disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-4 w-4" aria-hidden="true" />
            <span>{isGeneratingWord ? 'Generando...' : 'Descargar Word'}</span>
          </button>
        </div>
      </div>

      {/* Réplica visual exacta de la planilla Word UNIMARINE PARAGUAY S.A. */}
      <div className="overflow-x-auto bg-slate-100 p-4 sm:p-6 rounded-lg border border-slate-200">
        <div className="mx-auto min-w-[860px] max-w-[940px] bg-white p-6 sm:p-8 shadow-sm border border-slate-300 text-black font-sans">
          <div className="border-2 border-black text-[11px] leading-snug">
            {/* Fila 1: Título */}
            <div className="border-b border-black py-4 px-4 text-center">
              <p className="text-xl sm:text-2xl font-bold italic tracking-wide text-black">
                UNIMARINE PARAGUAY S.A.
              </p>
            </div>

            {/* Fila 2: Ruta / Destino Final | Shipper */}
            <div className="grid grid-cols-2 border-b border-black">
              <div className="border-r border-black p-2.5 space-y-3.5">
                <p>LUGAR DE RECEPCION DE MERCADERIA: TERPORT</p>
                <p>PUERTO DE CARGA: TERPORT</p>
                <p>PUERTO DE DESCARGA: MONTECON</p>
                <p>DESTINO FINAL:</p>
              </div>
              <div className="p-2.5">
                <p className="mb-1">SHIPPER:</p>
                <p className="whitespace-pre-wrap leading-normal">
                  {ctx.shipper}
                </p>
              </div>
            </div>

            {/* Fila 3: Consignatario | Notificatario */}
            <div className="grid grid-cols-2 border-b border-black">
              <div className="border-r border-black p-2.5">
                <p>CONSIGNATARIO:</p>
                <p>A LA ORDEN</p>
              </div>
              <div className="p-2.5 leading-snug">
                <p>NOTIFICATARIO:</p>
                <p>EVERGREEN SHIPPING AGENCY (URUGUAY) S.A.</p>
                <p>Rincon 500, Nivel 4 – CP 11000.</p>
                <p>Tel: + 598 29171289</p>
                <p>RUT: 219387890010</p>
                <p>MONTEVIDEO – URUGUAY</p>
              </div>
            </div>

            {/* Fila 4: Condición */}
            <div className="border-b border-black px-2.5 py-1.5 flex flex-wrap items-center gap-x-10 gap-y-1">
              <span>CONDICION:</span>
              <span>☐ FCL / FCL</span>
              <span>☐ FCL / LCL</span>
              <span>☐ LCL / FCL</span>
              <span>☐ LCL / LCL</span>
            </div>

            {/* Fila 5: Flete y Gastos */}
            <div className="border-b border-black px-2.5 py-1.5 space-y-1.5">
              <div className="flex flex-wrap items-center gap-x-8 gap-y-1">
                <span className="w-16">FLETE:</span>
                <span>☐ PREPAID</span>
                <span>☐ COLLECT</span>
                <span>☐ EN OTRO DESTINO (LUGAR DE PAGO)</span>
              </div>
              <div className="flex flex-wrap items-center gap-x-8 gap-y-1">
                <span className="w-16">GASTOS:</span>
                <span>☐ PREPAID</span>
                <span>☐ COLLECT</span>
                <span>☐ EN OTRO DESTINO (LUGAR DE PAGO)</span>
              </div>
            </div>

            {/* Fila 6: Lugar de emisión de originales */}
            <div className="border-b border-black px-2.5 py-1.5 flex flex-wrap items-center gap-x-10 gap-y-1">
              <span>LUGAR DE EMISION DE LOS ORIGINALES</span>
              <span>☐ ORIGEN</span>
              <span>☐ DESTINO</span>
            </div>

            {/* Fila 7: Cabecera 4 columnas */}
            <div className="grid grid-cols-12 border-b border-black text-center text-[10px]">
              <div className="col-span-3 border-r border-black px-2 py-2 flex items-center justify-center">
                CONTENEDORES – TIPO DE CONTENEDOR – PRECINTO ARMADOR
              </div>
              <div className="col-span-2 border-r border-black px-2 py-2 flex items-center justify-center">
                CANTIDAD Y TIPO DE BULTO POR CONTENEDOR
              </div>
              <div className="col-span-4 border-r border-black px-2 py-2 flex items-center justify-center">
                MARCA Y/O DESCRIPCION DE LA MERCADERIA (FAVOR INCLUIR CANTIDAD
                DE PIEZAS)
              </div>
              <div className="col-span-3 px-2 py-2 flex items-center justify-center">
                PESO BRUTO POR CONTENEDOR / METRAJE CUBICO
              </div>
            </div>

            {/* Fila 8: Cuerpo 4 columnas (totales y buque dentro de descripción) */}
            <div className="grid grid-cols-12 border-b border-black min-h-[260px]">
              <div className="col-span-3 border-r border-black p-2.5 font-mono text-[11px] tabular-nums">
                {renderAlignedLines(ctx.contenedor_tipo_precinto)}
              </div>
              <div className="col-span-2 border-r border-black p-2.5 font-mono text-[11px] tabular-nums">
                {renderAlignedLines(ctx.cantidad_bultos)}
              </div>
              <div className="col-span-4 border-r border-black p-2.5 flex flex-col justify-between gap-6">
                <div className="whitespace-pre-wrap leading-normal">
                  {ctx.descripcion_mercaderia}
                </div>
                <div className="space-y-4">
                  <div className="space-y-0.5 tabular-nums">
                    <p>PESO BRUTO TOTAL: {ctx.peso_bruto_total}</p>
                    <p>PESO TARA TOTAL: {ctx.peso_tara_total}</p>
                    <p>PESO TOTAL: {ctx.peso_total}</p>
                  </div>
                  <div className="space-y-0.5">
                    <p>CARGA PARAGUAYA EN TRANSITO AL EXTERIOR</p>
                    <p>BL MARITIMO NR. {ctx.bl_maritimo_nr}</p>
                    <p>A TRASBORDAR EN BUQUE MARITIMO</p>
                    <p>“{ctx.buque_maritimo}” O SUSTITUTO.</p>
                  </div>
                </div>
              </div>
              <div className="col-span-3 p-2.5 font-mono text-[11px] tabular-nums">
                {renderAlignedLines(ctx.peso_y_m3)}
              </div>
            </div>

            {/* Fila 9: Mercadería peligrosa | Declaración jurada */}
            <div className="grid grid-cols-12 text-[10px]">
              <div className="col-span-5 border-r border-black p-2 space-y-0.5">
                <div className="grid grid-cols-12">
                  <span className="col-span-7" />
                  <span className="col-span-2 text-center">SI</span>
                  <span className="col-span-3 text-center">NO</span>
                </div>
                <div className="grid grid-cols-12 items-center">
                  <span className="col-span-7">MERCADERIA PELIGROSA:</span>
                  <span className="col-span-2 text-center">☐</span>
                  <span className="col-span-3 text-center font-semibold">X</span>
                </div>
                <p>TIPO DE IMO:</p>
                <p>SHOWN CTN:</p>
              </div>
              <div className="col-span-7 p-2.5 flex items-center text-[9px] leading-snug">
                <p>
                  DECLARO BAJO JURAMENTO QUE LOS DATOS CONSIGNADOS PRECEDENTES
                  SON CIERTOS, LIBRANDO DE TODA RESPONSABILIDAD A LA AGENCIA
                  MARITIMA UNIMARINE PARAGUAY S.A. POR LA NO COINCIDENCIA DE LO
                  EMBARCADO CON ESTA DECLARACION
                </p>
              </div>
            </div>
          </div>
        </div>
      </div>
    </section>
  );
}
