import { useRef, useState } from 'react';
import {
  FileUp,
  FileText,
  Download,
  Upload,
  RotateCcw,
  Loader2,
  AlertCircle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
} from 'lucide-react';

interface UploadAndTemplatePanelProps {
  onFileExtract: (file: File) => Promise<void>;
  onRetryExtract?: () => void;
  isExtracting: boolean;
  extractError: string | null;
  uploadedFileName: string | null;
  extractedSummary: string | null;
  customTemplateName: string | null;
  onUploadCustomTemplate: (file: File) => Promise<void>;
  onResetTemplate: () => void;
  onDownloadBaseTemplate: () => void;
  templateError: string | null;
}

const TEMPLATE_TAGS = [
  '{{shipper}}',
  '{{destino_final}}',
  '{{contenedor_tipo_precinto}}',
  '{{cantidad_bultos}}',
  '{{descripcion_mercaderia}}',
  '{{peso_y_m3}}',
  '{{peso_bruto_total}}',
  '{{peso_tara_total}}',
  '{{peso_total}}',
  '{{bl_maritimo_nr}}',
  '{{buque_maritimo}}',
];

export function UploadAndTemplatePanel({
  onFileExtract,
  onRetryExtract,
  isExtracting,
  extractError,
  uploadedFileName,
  extractedSummary,
  customTemplateName,
  onUploadCustomTemplate,
  onResetTemplate,
  onDownloadBaseTemplate,
  templateError,
}: UploadAndTemplatePanelProps) {
  const instructionInputRef = useRef<HTMLInputElement>(null);
  const templateInputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [showTags, setShowTags] = useState(false);

  const handleInstructionDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void onFileExtract(file);
    }
  };

  const handleInstructionSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void onFileExtract(file);
      e.target.value = '';
    }
  };

  const handleTemplateSelect = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void onUploadCustomTemplate(file);
      e.target.value = '';
    }
  };

  return (
    <section
      id="cargar"
      aria-label="Carga de instrucción marítima y plantilla Word"
      className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch"
    >
      {/* Panel 1: Subida y extracción IA */}
      <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-6">
        <div>
          <div className="flex items-start justify-between gap-4 mb-4">
            <div>
              <h2 className="font-display text-lg font-semibold text-slate-900">
                01. Instrucción Marítima del Cliente
              </h2>
              <p className="mt-1 text-sm text-slate-600">
                Subí la instrucción marítima o copia de BL (PDF, Word, Excel,
                correo .eml, texto o imagen/captura) con OCR de alta precisión.
              </p>
            </div>
          </div>

          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={handleInstructionDrop}
            onClick={() => !isExtracting && instructionInputRef.current?.click()}
            role="button"
            tabIndex={0}
            onKeyDown={(e) => {
              if ((e.key === 'Enter' || e.key === ' ') && !isExtracting) {
                e.preventDefault();
                instructionInputRef.current?.click();
              }
            }}
            className={`group flex flex-col items-center justify-center rounded-lg border border-dashed px-6 py-7 text-center transition-colors cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#0F2942] ${
              isDragging
                ? 'border-[#0F2942] bg-slate-100/80'
                : 'border-slate-300 bg-slate-50/70 hover:border-slate-400 hover:bg-slate-50'
            }`}
          >
            <input
              ref={instructionInputRef}
              type="file"
              accept=".pdf,.doc,.docx,.odt,.rtf,.txt,.csv,.html,.htm,.eml,.xlsx,.xls,.xlsm,.xlsb,.ods,.png,.jpg,.jpeg,.webp,.gif,.bmp,.tif,.tiff,.heic,.heif,application/pdf,application/msword,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,image/*,text/plain,text/csv,text/html,message/rfc822"
              onChange={handleInstructionSelect}
              className="hidden"
            />

            {isExtracting ? (
              <div className="flex flex-col items-center gap-2">
                <Loader2
                  className="h-7 w-7 animate-spin text-[#0F2942]"
                  aria-hidden="true"
                />
                <p className="text-sm font-semibold text-slate-900">
                  Analizando documento con OCR...
                </p>
                <p className="text-xs text-slate-500">
                  Extrayendo Shipper, Booking, contenedores y mercadería sin
                  inventar datos
                </p>
              </div>
            ) : (
              <div className="flex flex-col items-center gap-2">
                <div className="flex h-10 w-10 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-700 group-hover:text-[#0F2942]">
                  <FileUp className="h-5 w-5" aria-hidden="true" />
                </div>
                <p className="text-sm font-semibold text-slate-900">
                  Arrastrá aquí o hacé clic para subir el archivo
                </p>
                <p className="text-xs text-slate-500">
                  PDF, Word (.doc/.docx/.odt/.rtf), Excel/CSV (.xlsx/.xls/.csv),
                  .eml, .txt o imagen (.png/.jpg/.webp)
                </p>
              </div>
            )}
          </div>
        </div>

        <div className="mt-4 pt-3 border-t border-slate-100">
          {extractError ? (
            <div
              role="alert"
              className="flex flex-wrap items-start justify-between gap-3 text-sm text-red-700"
            >
              <div className="flex items-start gap-2.5 min-w-0 flex-1">
                <AlertCircle
                  className="h-4 w-4 mt-0.5 shrink-0"
                  aria-hidden="true"
                />
                <span>{extractError}</span>
              </div>
              {onRetryExtract && !isExtracting && (
                <button
                  type="button"
                  onClick={onRetryExtract}
                  className="inline-flex items-center gap-1.5 rounded-md border border-red-300 bg-white px-2.5 py-1 text-xs font-semibold text-red-800 hover:bg-red-50 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Reintentar</span>
                </button>
              )}
            </div>
          ) : uploadedFileName ? (
            <div className="flex items-start gap-2.5 text-sm text-slate-700">
              <CheckCircle2
                className="h-4 w-4 mt-0.5 shrink-0 text-emerald-700"
                aria-hidden="true"
              />
              <div className="min-w-0">
                <span className="font-medium text-slate-900">
                  {uploadedFileName}
                </span>
                {extractedSummary && (
                  <span className="text-slate-500"> · {extractedSummary}</span>
                )}
              </div>
            </div>
          ) : (
            <p className="text-xs text-slate-500">
              También podés completar o corregir todos los campos manualmente en
              el formulario inferior.
            </p>
          )}
        </div>
      </div>

      {/* Panel 2: Plantilla Word (.docx) */}
      <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-6">
        <div>
          <h2 className="font-display text-lg font-semibold text-slate-900">
            02. Plantilla Word (Unimarine Paraguay S.A.)
          </h2>
          <p className="mt-1 text-sm text-slate-600">
            Descargá la plantilla base oficial o subí tu propio archivo .docx
            con las etiquetas compatibles.
          </p>

          <div className="mt-4 rounded-lg border border-slate-200 bg-slate-50/70 p-4">
            <div className="flex items-center justify-between gap-3">
              <div className="flex items-center gap-2.5 min-w-0">
                <FileText
                  className="h-4 w-4 text-slate-600 shrink-0"
                  aria-hidden="true"
                />
                <div className="min-w-0">
                  <p className="text-xs text-slate-500">Plantilla activa</p>
                  <p className="truncate text-sm font-semibold text-slate-900">
                    {customTemplateName ||
                      'Plantilla Base UNIMARINE PARAGUAY S.A.'}
                  </p>
                </div>
              </div>
              {customTemplateName && (
                <button
                  type="button"
                  onClick={onResetTemplate}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Usar base</span>
                </button>
              )}
            </div>

            <div className="mt-2.5 text-xs text-slate-600">
              TERPORT · MONTECON · Consignatario: A LA ORDEN · Notificatario:
              EVERGREEN SHIPPING AGENCY (URUGUAY) S.A.
            </div>
          </div>

          <div className="mt-4 flex flex-wrap items-center gap-3">
            <button
              type="button"
              onClick={onDownloadBaseTemplate}
              className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Download className="h-4 w-4" aria-hidden="true" />
              <span>Descargar plantilla Unimarine (.docx)</span>
            </button>

            <button
              type="button"
              onClick={() => templateInputRef.current?.click()}
              className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-800 transition-colors hover:bg-slate-50 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Upload className="h-4 w-4" aria-hidden="true" />
              <span>Subir plantilla (.docx)</span>
            </button>

            <input
              ref={templateInputRef}
              type="file"
              accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              onChange={handleTemplateSelect}
              className="hidden"
            />
          </div>

          {templateError && (
            <div
              role="alert"
              className="mt-3 flex items-start gap-2 text-sm text-red-700"
            >
              <AlertCircle
                className="h-4 w-4 mt-0.5 shrink-0"
                aria-hidden="true"
              />
              <span>{templateError}</span>
            </div>
          )}
        </div>

        <div className="mt-4 pt-3 border-t border-slate-100">
          <button
            type="button"
            onClick={() => setShowTags((prev) => !prev)}
            className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 cursor-pointer"
          >
            <span>Ver etiquetas disponibles para plantillas propias</span>
            {showTags ? (
              <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
            ) : (
              <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
            )}
          </button>

          {showTags && (
            <p className="mt-2 font-mono text-xs leading-relaxed text-slate-600 break-words">
              {TEMPLATE_TAGS.join(' · ')}
            </p>
          )}
        </div>
      </div>
    </section>
  );
}
