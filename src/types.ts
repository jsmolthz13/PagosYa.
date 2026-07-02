export interface SignosVitales {
  pa: string;
  pulso: number | null;
  temp: number | null;
  saturacion: number | null;
  peso: number | null;
  talla: number | null;
}

export interface Atencion {
  id?: string;
  numAtencion: string;
  fecha: string;
  hora: string;
  cedula: string;
  nombre: string;
  apellido: string;
  nuevo: 'Sí' | 'No';
  edad: number | null;
  sexo: 'M' | 'F' | '';
  telefono: string;
  ubicacion: string;
  residencia: string;
  tipoProfesional: string;
  nombreProfesional: string;
  especialidad: string;
  tipoConsulta: string;
  categoriaAtencion: string;
  motivo: string;
  tipoEvento: string;
  detalleEvento: string;
  signosVitales: SignosVitales;
  hallazgos: string;
  diagnostico: string;
  tratamiento: string;
  examenes: string;
  reposo: 'Sí' | 'No';
  diasReposo: number | null;
  proxControl: string;
  observaciones: string;
  adjuntos: string[]; // Array of base64 strings
}
