export interface ContainerItem {
  id: string;
  numero: string;
  tipo: string;
  precinto: string;
  bultos: string;
  peso_bruto: string;
  m3: string;
  m3Auto?: boolean;
}

export interface BLInstructionData {
  shipper: string;
  booking_number: string;
  destino_final: string;
  descripcion_mercaderia: string;
  peso_bruto_total: string;
  peso_tara_total: string;
  peso_total: string;
  bl_maritimo_nr: string;
  buque_maritimo: string;
  incluir_cntr_resumen: boolean;
  cntr_resumen: string;
  contenedores: ContainerItem[];
}

export interface DocxTemplateContext {
  shipper: string;
  booking_number: string;
  destino_final: string;
  contenedor_tipo_precinto: string;
  cantidad_bultos: string;
  descripcion_mercaderia: string;
  peso_y_m3: string;
  peso_bruto_total: string;
  peso_tara_total: string;
  peso_total: string;
  bl_maritimo_nr: string;
  buque_maritimo: string;
}
