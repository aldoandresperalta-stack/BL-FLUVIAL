import { Plus, Trash2, AlertTriangle, Quote } from 'lucide-react';
import type { BLInstructionData, ContainerItem } from '../types/bl';
import {
  buildCntrSummaryFromContainers,
  computeTotalWeightKgs,
  createContainerId,
  extractSingleLineSeal,
  formatM3Value,
  formatWeightKgs,
  inferM3FromType,
  isM3Empty,
  stripFreightAndFreeDays,
} from '../utils/blRules';

interface BLEditorFormProps {
  data: BLInstructionData;
  onChange: (next: BLInstructionData) => void;
}

export function BLEditorForm({ data, onChange }: BLEditorFormProps) {
  const updateField = <K extends keyof BLInstructionData>(
    key: K,
    value: BLInstructionData[K]
  ) => {
    const next: BLInstructionData = { ...data, [key]: value };
    if (key === 'peso_bruto_total' || key === 'peso_tara_total') {
      const autoTotal = computeTotalWeightKgs(
        next.peso_bruto_total,
        next.peso_tara_total
      );
      if (autoTotal !== null) {
        next.peso_total = autoTotal;
      } else {
        const prevAutoTotal = computeTotalWeightKgs(
          data.peso_bruto_total,
          data.peso_tara_total
        );
        if (prevAutoTotal !== null && data.peso_total === prevAutoTotal) {
          next.peso_total = '';
        }
      }
    }
    onChange(next);
  };

  const syncContainersAndSummary = (nextContainers: ContainerItem[]) => {
    const prevAuto = buildCntrSummaryFromContainers(data.contenedores);
    const nextAuto = buildCntrSummaryFromContainers(nextContainers);
    const shouldSyncSummary =
      !data.cntr_resumen.trim() || data.cntr_resumen.trim() === prevAuto;

    onChange({
      ...data,
      contenedores: nextContainers,
      cntr_resumen: shouldSyncSummary ? nextAuto : data.cntr_resumen,
    });
  };

  const handleContainerChange = (
    id: string,
    field: keyof ContainerItem,
    value: string
  ) => {
    const nextContainers = data.contenedores.map((item) => {
      if (item.id !== id) return item;

      if (field === 'tipo') {
        const inferred = inferM3FromType(value);
        const shouldAutoUpdateM3 = isM3Empty(item.m3) || item.m3Auto;
        return {
          ...item,
          tipo: value,
          m3: shouldAutoUpdateM3
            ? inferred
            : formatM3Value(item.m3, value),
          m3Auto: shouldAutoUpdateM3 && Boolean(inferred),
        };
      }

      if (field === 'm3') {
        const trimmed = value.trim();
        if (!trimmed) {
          return {
            ...item,
            m3: '',
            m3Auto: false,
          };
        }
        return {
          ...item,
          m3: value,
          m3Auto: false,
        };
      }

      return {
        ...item,
        [field]: value,
      };
    });

    if (field === 'tipo') {
      syncContainersAndSummary(nextContainers);
    } else {
      updateField('contenedores', nextContainers);
    }
  };

  const handleSealBlur = (id: string, rawSeal: string) => {
    const cleaned = extractSingleLineSeal(rawSeal);
    if (cleaned === rawSeal) return;
    const nextContainers = data.contenedores.map((item) =>
      item.id === id ? { ...item, precinto: cleaned } : item
    );
    updateField('contenedores', nextContainers);
  };

  const handleM3Blur = (id: string, rawM3: string) => {
    const trimmed = rawM3.trim();
    if (!trimmed) return;
    const nextContainers = data.contenedores.map((item) => {
      if (item.id !== id) return item;
      const formatted = formatM3Value(trimmed, item.tipo);
      return formatted === rawM3 ? item : { ...item, m3: formatted };
    });
    updateField('contenedores', nextContainers);
  };

  const handleContainerPesoBlur = (id: string, rawPeso: string) => {
    const trimmed = rawPeso.trim();
    const formatted = trimmed ? formatWeightKgs(trimmed) : '';
    const nextContainers = data.contenedores.map((item) =>
      item.id === id && item.peso_bruto !== formatted
        ? { ...item, peso_bruto: formatted }
        : item
    );
    updateField('contenedores', nextContainers);
  };

  const handleManualFieldBlur = (
    key: 'peso_bruto_total' | 'peso_tara_total' | 'peso_total',
    rawValue: string
  ) => {
    const trimmed = rawValue.trim();
    const formatted = trimmed ? formatWeightKgs(trimmed) : '';
    const next: BLInstructionData = { ...data, [key]: formatted };

    if (key === 'peso_bruto_total' || key === 'peso_tara_total') {
      const autoTotal = computeTotalWeightKgs(
        next.peso_bruto_total,
        next.peso_tara_total
      );
      if (autoTotal !== null) {
        next.peso_total = autoTotal;
      }
    } else if (key === 'peso_total') {
      const autoTotal = computeTotalWeightKgs(
        next.peso_bruto_total,
        next.peso_tara_total
      );
      if (!trimmed && autoTotal !== null) {
        next.peso_total = autoTotal;
      }
    }

    onChange(next);
  };

  const handleAddContainer = () => {
    const newContainer: ContainerItem = {
      id: createContainerId(),
      numero: '',
      tipo: '40’SH',
      precinto: '',
      bultos: '',
      peso_bruto: '',
      m3: '76.2 M3',
      m3Auto: true,
    };
    syncContainersAndSummary([...data.contenedores, newContainer]);
  };

  const handleRemoveContainer = (id: string) => {
    syncContainersAndSummary(data.contenedores.filter((c) => c.id !== id));
  };

  const handleClearContainers = () => {
    syncContainersAndSummary([]);
  };

  const handleApplyM3RuleAll = () => {
    const updated = data.contenedores.map((c) => {
      if (isM3Empty(c.m3)) {
        const inferred = inferM3FromType(c.tipo);
        return {
          ...c,
          m3: inferred,
          m3Auto: Boolean(inferred),
        };
      }
      return {
        ...c,
        m3: formatM3Value(c.m3, c.tipo),
      };
    });
    updateField('contenedores', updated);
  };

  const handleWrapVesselQuotes = () => {
    const trimmed = data.buque_maritimo.trim();
    if (!trimmed) return;
    const stripped = trimmed.replace(/^[“""']+|[”""']+$/g, '').trim();
    updateField('buque_maritimo', `“${stripped}”`);
  };

  const manualFields: Array<{
    key: keyof Pick<
      BLInstructionData,
      | 'peso_bruto_total'
      | 'peso_tara_total'
      | 'peso_total'
      | 'bl_maritimo_nr'
      | 'buque_maritimo'
    >;
    label: string;
    placeholder: string;
    hint?: string;
    mono?: boolean;
  }> = [
    {
      key: 'peso_bruto_total',
      label: 'PESO BRUTO TOTAL',
      placeholder: 'Ej. 24.500,00 KGS',
      mono: true,
    },
    {
      key: 'peso_tara_total',
      label: 'PESO TARA TOTAL',
      placeholder: 'Ej. 3.850,00 KGS',
      mono: true,
    },
    {
      key: 'peso_total',
      label: 'PESO TOTAL',
      placeholder: 'Ej. 28.350,00 KGS',
      hint: 'Se suma automáticamente (PESO BRUTO TOTAL + PESO TARA TOTAL).',
      mono: true,
    },
    {
      key: 'bl_maritimo_nr',
      label: 'BL MARITIMO NR.',
      placeholder: 'Ej. MSCUAB987654',
      mono: true,
    },
    {
      key: 'buque_maritimo',
      label: 'BUQUE MARITIMO',
      placeholder: 'Ej. MSC LORENA',
      hint: 'En la plantilla Unimarine se inserta como: A TRASBORDAR EN BUQUE MARITIMO “{{buque_maritimo}}” O SUSTITUTO.',
    },
  ];

  const missingManualCount = manualFields.filter(
    (f) => !data[f.key].trim()
  ).length;

  return (
    <div className="space-y-8">
      {/* Datos principales */}
      <section
        id="datos"
        className="rounded-xl border border-slate-200 bg-white p-6"
      >
        <div className="border-b border-slate-100 pb-4 mb-6">
          <h2 className="font-display text-lg font-semibold text-slate-900">
            03. Datos Generales del BL Fluvial
          </h2>
          <p className="mt-1 text-sm text-slate-600">
            Revisá o editá los campos extraídos antes de generar el documento
            Word.
          </p>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
          <div className="space-y-5">
            <div>
              <div className="flex items-baseline justify-between gap-2 mb-1.5">
                <label
                  htmlFor="field-shipper"
                  className="block text-sm font-semibold text-slate-800"
                >
                  Shipper / Exportador
                </label>
                <span className="text-xs text-slate-500">
                  1.ª línea = Razón social
                </span>
              </div>
              <textarea
                id="field-shipper"
                rows={4}
                value={data.shipper}
                onChange={(e) => updateField('shipper', e.target.value)}
                placeholder={'RAZÓN SOCIAL S.A.\nDirección completa\nRUC / Teléfono / Email'}
                className="w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#0F2942] focus:outline-none focus:ring-2 focus:ring-[#0F2942]/15"
              />
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div>
                <label
                  htmlFor="field-booking"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  N° Booking (BKG)
                </label>
                <input
                  id="field-booking"
                  type="text"
                  value={data.booking_number}
                  onChange={(e) =>
                    updateField('booking_number', e.target.value)
                  }
                  placeholder="Ej. BKG-2026-00412"
                  className="w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 font-mono text-sm tabular-nums text-slate-900 placeholder:text-slate-400 focus:border-[#0F2942] focus:outline-none focus:ring-2 focus:ring-[#0F2942]/15"
                />
              </div>

              <div>
                <label
                  htmlFor="field-destino"
                  className="block text-sm font-semibold text-slate-800 mb-1.5"
                >
                  Destino Final
                </label>
                <input
                  id="field-destino"
                  type="text"
                  value={data.destino_final}
                  onChange={(e) => updateField('destino_final', e.target.value)}
                  placeholder="Ej. HAMBURG, GERMANY"
                  className="w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#0F2942] focus:outline-none focus:ring-2 focus:ring-[#0F2942]/15"
                />
              </div>
            </div>
          </div>

          <div className="flex flex-col">
            <div className="flex items-baseline justify-between gap-2 mb-1.5">
              <label
                htmlFor="field-descripcion"
                className="block text-sm font-semibold text-slate-800"
              >
                Descripción de la Mercadería
              </label>
              <span className="text-xs text-slate-500">
                Orden original y saltos de línea conservados
              </span>
            </div>
            <textarea
              id="field-descripcion"
              rows={9}
              value={data.descripcion_mercaderia}
              onChange={(e) =>
                updateField('descripcion_mercaderia', e.target.value)
              }
              onBlur={(e) => {
                const cleaned = stripFreightAndFreeDays(e.target.value);
                if (cleaned !== e.target.value) {
                  updateField('descripcion_mercaderia', cleaned);
                }
              }}
              placeholder={
                'Ej. 1,200 BAGS OF SOYBEAN MEAL\nNET WEIGHT: 24,000.00 KGS\nGROSS WEIGHT: 24,240.00 KGS\nHS CODE / NCM: 2304.00.10'
              }
              className="flex-1 w-full rounded-lg border border-slate-300 bg-white px-3.5 py-2.5 text-sm leading-relaxed whitespace-pre-wrap text-slate-900 placeholder:text-slate-400 focus:border-[#0F2942] focus:outline-none focus:ring-2 focus:ring-[#0F2942]/15"
            />
          </div>
        </div>
      </section>

      {/* Sección destacada: Datos manuales / faltantes */}
      <section
        aria-label="Totales y datos marítimos para completar"
        className="rounded-xl border border-amber-300/90 bg-amber-50/45 p-6"
      >
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-amber-200/80 pb-4 mb-5">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900">
              Totales y Datos Marítimos (Completar o verificar a mano)
            </h2>
            <p className="mt-1 text-sm text-slate-700">
              Estos campos suelen requerir confirmación manual antes de emitir la
              instrucción fluvial a Unimarine.
            </p>
          </div>
          {missingManualCount > 0 && (
            <div className="inline-flex items-center gap-1.5 text-sm font-semibold text-amber-800">
              <AlertTriangle className="h-4 w-4 shrink-0" aria-hidden="true" />
              <span className="tabular-nums">
                {missingManualCount}{' '}
                {missingManualCount === 1
                  ? 'campo pendiente'
                  : 'campos pendientes'}
              </span>
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-5">
          {manualFields.map((field) => {
            const value = data[field.key];
            const isMissing = !value.trim();
            const isVessel = field.key === 'buque_maritimo';

            return (
              <div
                key={field.key}
                className={isVessel ? 'md:col-span-2 lg:col-span-2' : ''}
              >
                <div className="flex items-center justify-between gap-2 mb-1.5">
                  <label
                    htmlFor={`manual-${field.key}`}
                    className="block text-xs font-bold tracking-wide text-slate-800"
                  >
                    {field.label}
                  </label>
                  {isMissing && (
                    <span className="text-xs font-medium text-amber-800">
                      Falta completar
                    </span>
                  )}
                </div>

                <div className="flex items-center gap-2">
                  <input
                    id={`manual-${field.key}`}
                    type="text"
                    value={value}
                    onChange={(e) => updateField(field.key, e.target.value)}
                    onBlur={(e) => {
                      if (
                        field.key === 'peso_bruto_total' ||
                        field.key === 'peso_tara_total' ||
                        field.key === 'peso_total'
                      ) {
                        handleManualFieldBlur(field.key, e.target.value);
                      }
                    }}
                    placeholder={field.placeholder}
                    className={`w-full rounded-lg border bg-white px-3.5 py-2.5 text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#0F2942] focus:outline-none focus:ring-2 focus:ring-[#0F2942]/15 ${
                      field.mono ? 'font-mono tabular-nums' : ''
                    } ${
                      isMissing ? 'border-amber-400' : 'border-slate-300'
                    }`}
                  />

                  {isVessel && (
                    <button
                      type="button"
                      onClick={handleWrapVesselQuotes}
                      disabled={!value.trim()}
                      title="Envolver nombre del buque entre comillas “...”"
                      className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-2.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-45 whitespace-nowrap shrink-0 cursor-pointer"
                    >
                      <Quote className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>“...”</span>
                    </button>
                  )}
                </div>

                {field.hint && (
                  <p className="mt-1.5 text-xs text-slate-600">{field.hint}</p>
                )}
              </div>
            );
          })}
        </div>
      </section>

      {/* Tabla editable de contenedores */}
      <section
        id="contenedores"
        className="rounded-xl border border-slate-200 bg-white p-6"
      >
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-100 pb-4 mb-5">
          <div>
            <h2 className="font-display text-lg font-semibold text-slate-900">
              04. Tabla Editable de Contenedores
            </h2>
            <p className="mt-1 text-sm text-slate-600">
              Regla automática: tope máximo de 76.2 M3 para 40&quot; y 33.1 M3
              para 20&quot; (si falta el M3 se asigna el máximo; sin decimal
              queda entero, ej. 66 M3).
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            {data.contenedores.some((c) => isM3Empty(c.m3)) && (
              <button
                type="button"
                onClick={handleApplyM3RuleAll}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
              >
                Completar M3 faltantes
              </button>
            )}

            {data.contenedores.length > 0 && (
              <button
                type="button"
                onClick={handleClearContainers}
                className="inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
              >
                Vaciar lista
              </button>
            )}

            <button
              type="button"
              onClick={handleAddContainer}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#0F2942] px-4 py-2 text-sm font-semibold text-white transition-colors hover:bg-[#173B5E] whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Plus className="h-4 w-4" aria-hidden="true" />
              <span>Agregar Contenedor</span>
            </button>
          </div>
        </div>

        <datalist id="container-type-suggestions">
          <option value="40’SH" />
          <option value="20 SD" />
          <option value="40RH" />
          <option value="40'HC" />
          <option value="40'HS" />
          <option value="20'DV" />
        </datalist>

        {/* Opción para agregar tipo de CNTR y cantidad (1X40’SH, 1x20 SD, 1x40RH) */}
        <div className="mb-5 rounded-lg border border-slate-200 bg-slate-50/70 p-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <label className="inline-flex items-center gap-2.5 text-sm font-semibold text-slate-800 cursor-pointer">
              <input
                type="checkbox"
                checked={data.incluir_cntr_resumen}
                onChange={(e) =>
                  updateField('incluir_cntr_resumen', e.target.checked)
                }
                className="h-4 w-4 rounded border-slate-300 text-[#0F2942] focus:ring-[#0F2942]"
              />
              <span>
                Agregar cantidad y tipo de CNTR en columna de bultos
              </span>
            </label>

            <div className="flex flex-wrap items-center gap-2">
              {['1X40’SH', '1x20 SD', '1x40RH'].map((preset) => (
                <button
                  key={preset}
                  type="button"
                  onClick={() =>
                    onChange({
                      ...data,
                      incluir_cntr_resumen: true,
                      cntr_resumen: preset,
                    })
                  }
                  className={`rounded-md border px-2.5 py-1 font-mono text-xs font-medium transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                    data.cntr_resumen === preset && data.incluir_cntr_resumen
                      ? 'border-[#0F2942] bg-[#0F2942] text-white'
                      : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  {preset}
                </button>
              ))}
              {data.contenedores.length > 0 && (
                <button
                  type="button"
                  onClick={() =>
                    onChange({
                      ...data,
                      incluir_cntr_resumen: true,
                      cntr_resumen: buildCntrSummaryFromContainers(
                        data.contenedores
                      ),
                    })
                  }
                  className="rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  Calcular según tabla
                </button>
              )}
            </div>
          </div>

          {data.incluir_cntr_resumen && (
            <div className="mt-3 flex flex-col sm:flex-row sm:items-center gap-2.5">
              <input
                type="text"
                aria-label="Cantidad y tipo de CNTR"
                value={data.cntr_resumen}
                onChange={(e) => updateField('cntr_resumen', e.target.value)}
                placeholder="Ej. 1X40’SH, 1x20 SD, 1x40RH"
                className="w-full sm:max-w-xs rounded-md border border-slate-300 bg-white px-3 py-1.5 font-mono text-sm text-slate-900 placeholder:text-slate-400 focus:border-[#0F2942] focus:outline-none"
              />
              <span className="text-xs text-slate-500">
                Se muestra en la columna CANTIDAD Y TIPO DE BULTO POR CONTENEDOR
                cuando hay contenedores cargados.
              </span>
            </div>
          )}
        </div>

        {data.contenedores.length === 0 ? (
          <div className="rounded-lg border border-dashed border-slate-300 bg-slate-50/70 px-6 py-8 text-center">
            <p className="text-sm font-semibold text-slate-800">
              Sin contenedores asignados
            </p>
            <p className="mt-1 max-w-xl mx-auto text-sm text-slate-600">
              De acuerdo a la regla operativa, si la instrucción no tiene
              contenedores, los campos de contenedor, precinto, bultos y peso/M3
              se dejarán completamente en blanco en el documento Word final.
            </p>
            <button
              type="button"
              onClick={handleAddContainer}
              className="mt-4 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-800 hover:bg-slate-50 cursor-pointer"
            >
              <Plus className="h-4 w-4" aria-hidden="true" />
              <span>Agregar primer contenedor</span>
            </button>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full min-w-[820px] border-collapse text-left">
              <thead>
                <tr className="border-b border-slate-200 text-xs font-semibold text-slate-600">
                  <th className="py-2.5 pr-3">N° Contenedor</th>
                  <th className="py-2.5 px-2 w-28">Tipo</th>
                  <th className="py-2.5 px-2">Precinto (Línea EMC)</th>
                  <th className="py-2.5 px-2">Bultos</th>
                  <th className="py-2.5 px-2">Peso Bruto</th>
                  <th className="py-2.5 px-2 w-40">M3 (Volumen)</th>
                  <th className="py-2.5 pl-2 w-12 text-right">Quitar</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {data.contenedores.map((c) => (
                  <tr key={c.id} className="hover:bg-slate-50/60">
                    <td className="py-2.5 pr-3">
                      <input
                        type="text"
                        aria-label="Número de contenedor"
                        value={c.numero}
                        onChange={(e) =>
                          handleContainerChange(c.id, 'numero', e.target.value)
                        }
                        placeholder="EGHU9123456"
                        className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-sm tabular-nums text-slate-900 focus:border-[#0F2942] focus:outline-none"
                      />
                    </td>
                    <td className="py-2.5 px-2">
                      <input
                        type="text"
                        list="container-type-suggestions"
                        aria-label="Tipo de contenedor"
                        value={c.tipo}
                        onChange={(e) =>
                          handleContainerChange(c.id, 'tipo', e.target.value)
                        }
                        placeholder="40’SH"
                        className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-sm tabular-nums text-slate-900 focus:border-[#0F2942] focus:outline-none"
                      />
                    </td>
                    <td className="py-2.5 px-2">
                      <input
                        type="text"
                        aria-label="Precinto de línea EMC"
                        value={c.precinto}
                        onChange={(e) =>
                          handleContainerChange(
                            c.id,
                            'precinto',
                            e.target.value
                          )
                        }
                        onBlur={(e) => handleSealBlur(c.id, e.target.value)}
                        placeholder="EMC123456"
                        className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-sm tabular-nums text-slate-900 focus:border-[#0F2942] focus:outline-none"
                      />
                    </td>
                    <td className="py-2.5 px-2">
                      <input
                        type="text"
                        aria-label="Bultos"
                        value={c.bultos}
                        onChange={(e) =>
                          handleContainerChange(c.id, 'bultos', e.target.value)
                        }
                        placeholder="1,200 BAGS"
                        className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-sm text-slate-900 focus:border-[#0F2942] focus:outline-none"
                      />
                    </td>
                    <td className="py-2.5 px-2">
                      <input
                        type="text"
                        aria-label="Peso bruto del contenedor"
                        value={c.peso_bruto}
                        onChange={(e) =>
                          handleContainerChange(
                            c.id,
                            'peso_bruto',
                            e.target.value
                          )
                        }
                        onBlur={(e) =>
                          handleContainerPesoBlur(c.id, e.target.value)
                        }
                        placeholder="24.500,00 KGS"
                        className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-sm tabular-nums text-slate-900 focus:border-[#0F2942] focus:outline-none"
                      />
                    </td>
                    <td className="py-2.5 px-2">
                      <div>
                        <input
                          type="text"
                          aria-label="Volumen M3"
                          value={c.m3}
                          onChange={(e) =>
                            handleContainerChange(c.id, 'm3', e.target.value)
                          }
                          onBlur={(e) => handleM3Blur(c.id, e.target.value)}
                          placeholder="76.2 M3"
                          className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 font-mono text-sm tabular-nums text-slate-900 focus:border-[#0F2942] focus:outline-none"
                        />
                        {c.m3Auto && (
                          <span className="mt-0.5 block text-[11px] font-medium text-slate-500">
                            Asignado por tamaño
                          </span>
                        )}
                      </div>
                    </td>
                    <td className="py-2.5 pl-2 text-right">
                      <button
                        type="button"
                        onClick={() => handleRemoveContainer(c.id)}
                        aria-label={`Quitar contenedor ${c.numero || ''}`}
                        className="inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-500 hover:bg-red-50 hover:text-red-700 cursor-pointer"
                      >
                        <Trash2 className="h-4 w-4" aria-hidden="true" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
