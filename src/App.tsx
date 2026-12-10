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
      let uploadFileName = file.name;
      let uploadMimeType = file.type;
      let base64Data = '';
      let extractedText = '';

      if (isConvertibleImage || (isNativeImage && file.size > 6 * 1024 * 1024)) {
        try {
          const bitmap = await createImageBitmap(file);
          const maxDim = 3200;
          const scale = Math.min(
            1,
            maxDim / Math.max(bitmap.width, bitmap.height)
          );
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.round(bitmap.width * scale));
          canvas.height = Math.max(1, Math.round(bitmap.height * scale));
          const ctx = canvas.getContext('2d');
          if (ctx) {
            ctx.fillStyle = '#FFFFFF';
            ctx.fillRect(0, 0, canvas.width, canvas.height);
            ctx.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
            const dataUrl = canvas.toDataURL('image/jpeg', 0.92);
            base64Data = dataUrl.split(',')[1] || '';
            uploadMimeType = 'image/jpeg';
            uploadFileName = file.name.replace(/\.[^.]+$/, '') + '.jpg';
          }
          bitmap.close();
        } catch {
          if (isConvertibleImage) {
            throw new Error(
              'Este formato de imagen (.tif/.bmp) no pudo decodificarse en el navegador. Convertilo a PNG, JPG o PDF.'
            );
          }
        }
      }

      if (!base64Data) {
        const buffer = await file.arrayBuffer();
        base64Data = arrayBufferToBase64(buffer);

        if (isDocx) {
          try {
            const result = await mammoth.extractRawText({ arrayBuffer: buffer });
            extractedText = (result.value || '').trim();
          } catch {
            // El servidor aplicará fallback si es un .doc renombrado a .docx
          }
        }
      }

      const requestBody = JSON.stringify({
        fileName: uploadFileName,
        mimeType: uploadMimeType,
        base64Data,
        extractedText,
      });

      const waitForBackendHealth = async (): Promise<{
        ready: boolean;
        lastHtml?: string;
        redirected?: boolean;
      }> => {
        const delays = [1500, 2000, 2500, 3000, 3500];
        let lastHtml = '';
        let redirected = false;
        for (const delay of delays) {
          await new Promise((resolve) => window.setTimeout(resolve, delay));
          try {
            const healthRes = await fetch('/api/health', {
              method: 'GET',
              credentials: 'same-origin',
              headers: { Accept: 'application/json' },
              cache: 'no-store',
            });
            if (healthRes.redirected) redirected = true;
            const healthText = await healthRes.text();
            if (!/^\s*</.test(healthText)) {
              const parsedHealth = JSON.parse(healthText) as { ok?: boolean };
              if (healthRes.ok && parsedHealth.ok) {
                return { ready: true };
              }
            } else {
              lastHtml = healthText;
            }
          } catch {
            // Seguir esperando mientras el servidor termina de iniciar
          }
        }
        return { ready: false, lastHtml, redirected };
      };

      let response: Response | null = null;
      let rawResponseText = '';
      let lastHealthCheck: {
        ready: boolean;
        lastHtml?: string;
        redirected?: boolean;
      } | null = null;

      let payload: Partial<BLInstructionData> & {
        error?: string;
        retryable?: boolean;
        status?: number;
      } = {};

      for (let attempt = 1; attempt <= 2; attempt++) {
        response = await fetch('/api/extract', {
          method: 'POST',
          credentials: 'same-origin',
          headers: {
            'Content-Type': 'application/json',
            Accept: 'application/json',
          },
          body: requestBody,
        });

        rawResponseText = await response.text();
        const looksLikeHtml = /^\s*</.test(rawResponseText);

        if (
          attempt === 1 &&
          (looksLikeHtml ||
            response.status === 502 ||
            response.status === 503 ||
            response.status === 504)
        ) {
          lastHealthCheck = await waitForBackendHealth();
          if (lastHealthCheck.ready) {
            continue;
          }
        }

        if (!looksLikeHtml) {
          try {
            payload = JSON.parse(rawResponseText) as Partial<BLInstructionData> & {
              error?: string;
              retryable?: boolean;
              status?: number;
            };
          } catch {
            payload = {};
          }
        }
        break;
      }

      if (!response) {
        throw new Error('No se recibió respuesta del servidor.');
      }

      if (/^\s*</.test(rawResponseText)) {
        if (response.status === 413) {
          throw new Error(
            'El archivo es demasiado pesado para el servidor. Reducí el peso del PDF o subí una imagen más liviana.'
          );
        }
        const htmlSample = (lastHealthCheck?.lastHtml || rawResponseText).toLowerCase();
        if (response.redirected || lastHealthCheck?.redirected || htmlSample.includes('accounts.google.com')) {
          throw new Error(
            'La sesión de acceso expiró. Recargá la página (F5) y volvé a subir el archivo.'
          );
        }
        if (htmlSample.includes('id="root"') || htmlSample.includes('unimarine bl fluvial')) {
          throw new Error(
            'El backend de análisis (/api/extract) no está activo en esta URL. Abrí la aplicación desde la URL de desarrollo o redesplegala como app full-stack.'
          );
        }
        throw new Error(
          `El servidor todavía está iniciando o devolvió HTML inesperado (HTTP ${response.status}). Esperá unos segundos y volvé a intentarlo.`
        );
      }

      if (Object.keys(payload).length === 0) {
        throw new Error(
          `La respuesta del servidor no tuvo un formato JSON válido (HTTP ${response.status}).`
        );
      }

      if (!response.ok || payload.error) {
        throw new Error(
          payload.error || 'No se pudo procesar la instrucción marítima.'
        );
      }

      const normalized = normalizeExtractedBLData(payload);
      setBlData(normalized);
      setUploadedFileName(file.name);

      const count = normalized.contenedores.length;
      const autoCount = normalized.contenedores.filter((c) => c.m3Auto).length;
      if (count === 0) {
        setExtractedSummary(
          'Sin contenedores (campos de carga quedarán en blanco)'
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
          : 'Error inesperado al analizar el archivo.';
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
      // Validar que docxtemplater pueda abrir y compilar las etiquetas ({{...}} o {...})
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
