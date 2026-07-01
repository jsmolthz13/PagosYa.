export interface UserProfile {
  id: string;
  full_name: string | null;
  rol: 'admin' | 'comerciante' | string;
  activo: boolean;
  banco: string | null;
  telefono: string | null;
  cedula: string | null;
  email?: string;
  created_at?: string;
}

export interface Pago {
  id?: string | number;
  pago_id: string | null;
  user_id: string;
  nombre: string;
  concepto: string;
  monto: number;
  referencia: string;
  url_imagen: string | null;
  fecha_registro: string;
  profiles?: {
    full_name: string | null;
  };
}

export interface SystemLog {
  id: string;
  text: string;
  timestamp: string;
  type: 'info' | 'success' | 'error' | 'warning';
}
