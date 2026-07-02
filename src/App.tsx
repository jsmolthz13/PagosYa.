import React, { useState, useEffect, useRef } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import {
  Stethoscope,
  Clock,
  TrendingUp,
  User,
  Activity,
  Plus,
  Trash2,
  Edit,
  Printer,
  Copy,
  Check,
  Share2,
  Search,
  Calendar,
  AlertTriangle,
  Upload,
  X,
  Database,
  Cloud,
  CloudOff,
  ChevronRight,
  ChevronDown,
  Info,
  CheckCircle,
  FileSpreadsheet,
  FileText,
  UserCheck,
  Heart,
  Thermometer,
  Droplet,
  Users,
  Briefcase,
  Award,
  Percent,
  UserPlus,
  ExternalLink
} from 'lucide-react';
import { Atencion, SignosVitales } from './types';
import { initializeApp, getApps, getApp } from 'firebase/app';
import { getAuth, signInAnonymously, onAuthStateChanged } from 'firebase/auth';
import { getFirestore, collection, doc, setDoc, onSnapshot, addDoc, updateDoc, deleteDoc } from 'firebase/firestore';

// Animation variants for beautiful staggered entry and modern micro-interactions
const containerVariants = {
  hidden: { opacity: 0 },
  visible: {
    opacity: 1,
    transition: {
      staggerChildren: 0.04,
      delayChildren: 0.05
    }
  }
};

const cardVariants = {
  hidden: { opacity: 0, y: 15, scale: 0.98 },
  visible: { 
    opacity: 1, 
    y: 0, 
    scale: 1,
    transition: { type: "spring", stiffness: 280, damping: 24 }
  }
};

const statCardVariants = {
  hidden: { opacity: 0, scale: 0.93, y: 12 },
  visible: { 
    opacity: 1, 
    scale: 1, 
    y: 0,
    transition: { type: "spring", stiffness: 320, damping: 22 } 
  }
};

enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

function handleFirestoreError(error: unknown, operationType: OperationType, path: string | null) {
  let currentUser: any = null;
  try {
    if (getApps().length > 0) {
      const auth = getAuth(getApp());
      currentUser = auth.currentUser;
    }
  } catch (e) {
    // ignore
  }

  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: currentUser?.uid,
      email: currentUser?.email,
      emailVerified: currentUser?.emailVerified,
      isAnonymous: currentUser?.isAnonymous,
      tenantId: currentUser?.tenantId,
      providerInfo: currentUser?.providerData?.map((provider: any) => ({
        providerId: provider.providerId,
        email: provider.email,
      })) || []
    },
    operationType,
    path
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

export default function App() {
  const [firebaseInited, setFirebaseInited] = useState(false);
  const [firebaseConfig, setFirebaseConfig] = useState<any>(null);
  const [dbStatus, setDbStatus] = useState<{ status: 'connecting' | 'connected' | 'error'; text: string }>({
    status: 'connecting',
    text: 'Conectando...'
  });

  const [atenciones, setAtenciones] = useState<Atencion[]>([]);
  const [localAtenciones, setLocalAtenciones] = useState<Atencion[]>([]);
  const [imagenesTemp, setImagenesTemp] = useState<{ previewURL: string; base64: string }[]>([]);
  const [editandoId, setEditandoId] = useState<string | null>(null);
  const [idAEliminar, setIdAEliminar] = useState<string | null>(null);
  const [currentTab, setCurrentTab] = useState<'registro' | 'historial' | 'estadisticas'>('registro');
  const [copiedStates, setCopiedStates] = useState<{ [key: string]: boolean }>({});
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'error' | 'info' | 'warning' } | null>(null);

  // Logo selection base64 state (locally saved)
  const [logoBase64, setLogoBase64] = useState<string>('');

  // Merge online and offline atenciones, sorted chronologically (newest first)
  const todasAtenciones = React.useMemo(() => {
    const merged = [...localAtenciones];
    atenciones.forEach(onlineAt => {
      if (!merged.some(localAt => localAt.id === onlineAt.id)) {
        merged.push(onlineAt);
      }
    });
    return merged.sort((a, b) => {
      const dateTimeA = new Date(`${a.fecha}T${a.hora}`).getTime();
      const dateTimeB = new Date(`${b.fecha}T${b.hora}`).getTime();
      return dateTimeB - dateTimeA;
    });
  }, [atenciones, localAtenciones]);

  // Form States
  const [fecha, setFecha] = useState('');
  const [hora, setHora] = useState('');
  const [cedula, setCedula] = useState('');
  const [nombre, setNombre] = useState('');
  const [apellido, setApellido] = useState('');
  const [nuevo, setNuevo] = useState<'Sí' | 'No'>('No');
  const [edad, setEdad] = useState<string>('');
  const [sexo, setSexo] = useState<'M' | 'F' | ''>('');
  const [telefono, setTelefono] = useState('');
  const [ubicacion, setUbicacion] = useState('');
  const [residencia, setResidencia] = useState('');
  const [tipoProfesional, setTipoProfesional] = useState('Médico Ocupacional');
  const [nombreProfesional, setNombreProfesional] = useState('');
  const [especialidad, setEspecialidad] = useState('');
  const [tipoConsulta, setTipoConsulta] = useState('Primera vez');
  const [categoriaAtencion, setCategoriaAtencion] = useState('');
  const [motivo, setMotivo] = useState('');
  const [tipoEvento, setTipoEvento] = useState('Enfermedad Común');
  const [detalleEvento, setDetalleEvento] = useState('');

  // Signos Vitales Form States
  const [pa, setPa] = useState('');
  const [pulso, setPulso] = useState('');
  const [temp, setTemp] = useState('');
  const [saturacion, setSaturacion] = useState('');
  const [peso, setPeso] = useState('');
  const [talla, setTalla] = useState('');

  // Diagnóstico y Plan Form States
  const [hallazgos, setHallazgos] = useState('');
  const [diagnostico, setDiagnostico] = useState('');
  const [tratamiento, setTratamiento] = useState('');
  const [examenes, setExamenes] = useState('');
  const [reposo, setReposo] = useState<'Sí' | 'No'>('No');
  const [diasReposo, setDiasReposo] = useState<string>('');
  const [proxControl, setProxControl] = useState('');
  const [observaciones, setObservaciones] = useState('');

  // Search & Filter States (Historial)
  const [filtroTexto, setFiltroTexto] = useState('');
  const [filtroCategoria, setFiltroCategoria] = useState('');
  const [filtroDesde, setFiltroDesde] = useState('');
  const [filtroHasta, setFiltroHasta] = useState('');
  const [selectedAtencionId, setSelectedAtencionId] = useState<string | null>(null);

  // Statistics State
  const [mesSelector, setMesSelector] = useState('');
  const [selectedCategory, setSelectedCategory] = useState<string | null>(null);

  // Sequential ID input ref
  const [numAtencion, setNumAtencion] = useState('LR-2026-0001');

  // Direct active printable report
  const [atencionActualParaImprimir, setAtencionActualParaImprimir] = useState<Atencion | null>(null);
  const [vistaPreviaAtencion, setVistaPreviaAtencion] = useState<Atencion | null>(null);
  const [printBlobUrl, setPrintBlobUrl] = useState<string | null>(null);

  useEffect(() => {
    if (vistaPreviaAtencion) {
      const html = `
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>Ficha_Medica_${vistaPreviaAtencion.numAtencion}</title>
  <style>
    @page {
      size: letter;
      margin: 8mm 10mm 8mm 10mm;
    }
    @media print {
      body {
        margin: 0;
        padding: 0;
        background: #ffffff;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
      .no-print {
        display: none !important;
      }
    }
    body {
      font-family: 'Georgia', 'Times New Roman', serif;
      color: #0f172a;
      background-color: #ffffff;
      margin: 0;
      padding: 10px;
    }
    * {
      box-sizing: border-box;
    }
  </style>
  <script>
    window.onload = function() {
      setTimeout(function() {
        window.focus();
        window.print();
      }, 300);
    };
  </script>
</head>
<body>
  ${generarFichaImpresionHTML(vistaPreviaAtencion)}
</body>
</html>
      `;
      const blob = new Blob([html], { type: 'text/html' });
      const url = URL.createObjectURL(blob);
      setPrintBlobUrl(url);
      return () => {
        URL.revokeObjectURL(url);
        setPrintBlobUrl(null);
      };
    }
  }, [vistaPreviaAtencion, logoBase64]);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const logoInputRef = useRef<HTMLInputElement | null>(null);

  const triggerToast = (message: string, type: 'success' | 'error' | 'info' = 'success') => {
    setToast({ message, type });
  };

  useEffect(() => {
    if (toast) {
      const timer = setTimeout(() => setToast(null), 4000);
      return () => clearTimeout(timer);
    }
  }, [toast]);

  // Load configuration and init Firebase
  useEffect(() => {
    let unsubAtenciones: (() => void) | null = null;
    let unsubLogo: (() => void) | null = null;

    const fetchConfigAndInit = async () => {
      try {
        const res = await fetch('/api/firebase-config');
        if (!res.ok) {
          throw new Error('Config route not found or failed');
        }
        const config = await res.json();
        setFirebaseConfig(config);

        // Initialize Firebase
        const app = getApps().length === 0 ? initializeApp(config) : getApp();
        const auth = getAuth(app);
        const db = config.firestoreDatabaseId ? getFirestore(app, config.firestoreDatabaseId) : getFirestore(app);

        // Try to sign in anonymously (gracefully ignore restricted auth config since DB rules allow unauthenticated access)
        try {
          await signInAnonymously(auth);
        } catch (authErr: any) {
          console.warn("Firebase Auth sign-in failed (proceeding unauthenticated):", authErr);
        }

        setDbStatus({ status: 'connected', text: 'Conectado' });
        setFirebaseInited(true);

        // Sync Atenciones
        const appId = '6253a467-9881-4b3a-b5de-cce086aa1f45';
        const colRef = collection(db, 'artifacts', appId, 'public', 'data', 'atenciones');
        
        unsubAtenciones = onSnapshot(colRef, (querySnapshot) => {
          const list: Atencion[] = [];
          querySnapshot.forEach((doc) => {
            list.push({ id: doc.id, ...doc.data() } as Atencion);
          });

          // Sort chronologically in memory (newest first)
          list.sort((a, b) => {
            const dateTimeA = new Date(`${a.fecha}T${a.hora}`).getTime();
            const dateTimeB = new Date(`${b.fecha}T${b.hora}`).getTime();
            return dateTimeB - dateTimeA;
          });

          setAtenciones(list);
        }, (err) => {
          console.error("Firestore snapshot sync error:", err);
          triggerToast("Error al sincronizar datos con la nube", "error");
          try {
            handleFirestoreError(err, OperationType.GET, `artifacts/6253a467-9881-4b3a-b5de-cce086aa1f45/public/data/atenciones`);
          } catch (e) {
            // Error logged as compliant JSON
          }
        });

        // Sync Logo Customization
        const logoDocRef = doc(db, 'artifacts', appId, 'public', 'data', 'config', 'logo');
        unsubLogo = onSnapshot(logoDocRef, (docSnap) => {
          if (docSnap.exists() && docSnap.data().base64) {
            const b64 = docSnap.data().base64;
            localStorage.setItem('rosaliera_logo_base64', b64);
            setLogoBase64(b64);
          }
        }, (err) => {
          console.warn("Logo sync warning:", err);
          try {
            handleFirestoreError(err, OperationType.GET, `artifacts/6253a467-9881-4b3a-b5de-cce086aa1f45/public/data/config/logo`);
          } catch (e) {
            // Error logged as compliant JSON
          }
        });

      } catch (err: any) {
        console.error("Firebase startup error:", err);
        setDbStatus({ status: 'error', text: 'Sin conexión a la nube' });
        triggerToast("Iniciado en modo sin conexión (datos guardados localmente)", "info");
        setFirebaseInited(true);
      }
    };

    fetchConfigAndInit();

    // Set Default DateTime
    const hoy = new Date();
    setFecha(hoy.toISOString().split('T')[0]);
    setHora(hoy.toTimeString().substring(0, 5));
    setMesSelector(hoy.toISOString().substring(0, 7));

    // Load logo fallback local
    const savedLocalLogo = localStorage.getItem('rosaliera_logo_base64');
    if (savedLocalLogo) {
      setLogoBase64(savedLocalLogo);
    }

    // Load local atenciones from local storage
    const savedLocals = localStorage.getItem('rosaliera_local_atenciones');
    if (savedLocals) {
      try {
        setLocalAtenciones(JSON.parse(savedLocals));
      } catch (e) {
        console.error("Error parsing local atenciones:", e);
      }
    }

    return () => {
      if (unsubAtenciones) unsubAtenciones();
      if (unsubLogo) unsubLogo();
    };
  }, []);

  // Set Next Sequence ID automatically
  useEffect(() => {
    if (editandoId) return;
    const total = todasAtenciones.length;
    const nuevoCorrelativo = String(total + 1).padStart(4, '0');
    const año = new Date().getFullYear();
    setNumAtencion(`LR-${año}-${nuevoCorrelativo}`);
  }, [todasAtenciones, editandoId]);

  // Auto-sync local records to Firebase once connected
  useEffect(() => {
    if (dbStatus.status === 'connected' && localAtenciones.length > 0 && firebaseInited && firebaseConfig) {
      const syncLocalAtenciones = async () => {
        try {
          const app = getApps().length === 0 ? initializeApp(firebaseConfig) : getApp();
          const db = firebaseConfig?.firestoreDatabaseId ? getFirestore(app, firebaseConfig.firestoreDatabaseId) : getFirestore(app);
          const appId = '6253a467-9881-4b3a-b5de-cce086aa1f45';
          const colRef = collection(db, 'artifacts', appId, 'public', 'data', 'atenciones');

          triggerToast(`Sincronizando ${localAtenciones.length} registros locales con la nube...`, "info");

          for (const localAt of localAtenciones) {
            const { id, ...cleanData } = localAt;
            try {
              await addDoc(colRef, cleanData);
            } catch (err) {
              handleFirestoreError(err, OperationType.CREATE, `artifacts/6253a467-9881-4b3a-b5de-cce086aa1f45/public/data/atenciones`);
            }
          }

          setLocalAtenciones([]);
          localStorage.removeItem('rosaliera_local_atenciones');
          triggerToast("¡Registros locales sincronizados con éxito en la nube!", "success");
        } catch (err) {
          console.error("Auto-sync error:", err);
        }
      };

      // Small delay of 3 seconds to ensure connection is fully established and stable
      const timer = setTimeout(() => {
        syncLocalAtenciones();
      }, 3000);
      return () => clearTimeout(timer);
    }
  }, [dbStatus.status, localAtenciones, firebaseInited, firebaseConfig]);

  // Upload Logo
  const handleLogoFileSelect = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (e) => {
      const base64Data = e.target?.result as string;
      localStorage.setItem('rosaliera_logo_base64', base64Data);
      setLogoBase64(base64Data);

      // Sychronize online
      try {
        const app = getApps().length === 0 ? initializeApp(firebaseConfig) : getApp();
        const db = firebaseConfig?.firestoreDatabaseId ? getFirestore(app, firebaseConfig.firestoreDatabaseId) : getFirestore(app);
        const appId = '6253a467-9881-4b3a-b5de-cce086aa1f45';
        await setDoc(doc(db, 'artifacts', appId, 'public', 'data', 'config', 'logo'), { base64: base64Data });
        triggerToast("Logo de empresa actualizado en la nube", "success");
      } catch (err) {
        console.warn("Logo failed to save online:", err);
        triggerToast("Logo guardado localmente", "info");
        try {
          handleFirestoreError(err, OperationType.WRITE, `artifacts/6253a467-9881-4b3a-b5de-cce086aa1f45/public/data/config/logo`);
        } catch (e) {
          // Error logged as compliant JSON
        }
      }
    };
    reader.readAsDataURL(file);
  };

  // Image compressor down below 120KB for document embedding
  const compressImage = (file: File): Promise<string> => {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.readAsDataURL(file);
      reader.onload = (event) => {
        const img = new Image();
        img.src = event.target?.result as string;
        img.onload = () => {
          const canvas = document.createElement('canvas');
          const MAX_WIDTH = 500;
          const MAX_HEIGHT = 500;
          let width = img.width;
          let height = img.height;

          if (width > height) {
            if (width > MAX_WIDTH) {
              height *= MAX_WIDTH / width;
              width = MAX_WIDTH;
            }
          } else {
            if (height > MAX_HEIGHT) {
              width *= MAX_HEIGHT / height;
              height = MAX_HEIGHT;
            }
          }

          canvas.width = width;
          canvas.height = height;
          const ctx = canvas.getContext('2d');
          ctx?.drawImage(img, 0, 0, width, height);
          resolve(canvas.toDataURL('image/jpeg', 0.7));
        };
      };
    });
  };

  // Select images
  const handleImagenesSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []) as File[];
    if (imagenesTemp.length + files.length > 5) {
      triggerToast("Solo se permiten hasta 5 imágenes adjuntas", "error");
      return;
    }
    for (const file of files) {
      if (!file.type.match('image/jpeg') && !file.type.match('image/png')) {
        triggerToast(`Formato no compatible: ${file.name}`, "error");
        continue;
      }
      const base64Str = await compressImage(file);
      const previewURL = URL.createObjectURL(file);
      setImagenesTemp(prev => [...prev, { previewURL, base64: base64Str }]);
    }
  };

  const removeImagenTemp = (idx: number) => {
    URL.revokeObjectURL(imagenesTemp[idx].previewURL);
    setImagenesTemp(prev => prev.filter((_, i) => i !== idx));
  };

  // Reset Form Fields Helper
  const resetForm = () => {
    setCedula('');
    setNombre('');
    setApellido('');
    setNuevo('No');
    setEdad('');
    setSexo('');
    setTelefono('');
    setUbicacion('');
    setResidencia('');
    setMotivo('');
    setTipoEvento('Enfermedad Común');
    setDetalleEvento('');
    setPa('');
    setPulso('');
    setTemp('');
    setSaturacion('');
    setPeso('');
    setTalla('');
    setHallazgos('');
    setDiagnostico('');
    setTratamiento('');
    setExamenes('');
    setReposo('No');
    setDiasReposo('');
    setProxControl('');
    setObservaciones('');
    setImagenesTemp([]);

    const hoy = new Date();
    setFecha(hoy.toISOString().split('T')[0]);
    setHora(hoy.toTimeString().substring(0, 5));
  };

  // Submit / Save form
  const handleFormSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!diagnostico) {
      triggerToast("El diagnóstico médico es un campo requerido", "error");
      return;
    }
    if (!categoriaAtencion) {
      triggerToast("Debe clasificar la patología/atención", "error");
      return;
    }

    const signs: SignosVitales = {
      pa: pa.trim(),
      pulso: pulso ? parseInt(pulso) : null,
      temp: temp ? parseFloat(temp) : null,
      saturacion: saturacion ? parseInt(saturacion) : null,
      peso: peso ? parseFloat(peso) : null,
      talla: talla ? parseFloat(talla) : null
    };

    const data: Atencion = {
      numAtencion,
      fecha,
      hora,
      cedula: cedula.trim(),
      nombre: nombre.trim(),
      apellido: apellido.trim(),
      nuevo,
      edad: edad ? parseInt(edad) : null,
      sexo,
      telefono: telefono.trim(),
      ubicacion: ubicacion.trim(),
      residencia: residencia.trim(),
      tipoProfesional,
      nombreProfesional: nombreProfesional.trim(),
      especialidad: especialidad.trim(),
      tipoConsulta,
      categoriaAtencion,
      motivo: motivo.trim(),
      tipoEvento,
      detalleEvento: tipoEvento !== 'Enfermedad Común' ? detalleEvento.trim() : '',
      signosVitales: signs,
      hallazgos: hallazgos.trim(),
      diagnostico: diagnostico.trim(),
      tratamiento: tratamiento.trim(),
      examenes: examenes.trim(),
      reposo,
      diasReposo: reposo === 'Sí' && diasReposo ? parseInt(diasReposo) : null,
      proxControl,
      observaciones: observaciones.trim(),
      adjuntos: imagenesTemp.map(img => img.base64)
    };

    const saveLocally = () => {
      const localId = `local_${Date.now()}`;
      const newLocalAtencion = { id: localId, ...data };
      const updatedLocals = [newLocalAtencion, ...localAtenciones];
      setLocalAtenciones(updatedLocals);
      localStorage.setItem('rosaliera_local_atenciones', JSON.stringify(updatedLocals));
      triggerToast("Guardado de forma local (sin conexión a la nube)", "info");
      setAtencionActualParaImprimir(newLocalAtencion);
      resetForm();
    };

    try {
      if (editandoId) {
        if (editandoId.startsWith('local_')) {
          // Update locally
          const updatedLocals = localAtenciones.map(at => 
            at.id === editandoId ? { ...at, ...data } : at
          );
          setLocalAtenciones(updatedLocals);
          localStorage.setItem('rosaliera_local_atenciones', JSON.stringify(updatedLocals));
          triggerToast("Registro local actualizado con éxito", "success");
          cancelarEdicion();
          return;
        }

        // Online Update
        const app = getApps().length === 0 ? initializeApp(firebaseConfig) : getApp();
        const db = firebaseConfig?.firestoreDatabaseId ? getFirestore(app, firebaseConfig.firestoreDatabaseId) : getFirestore(app);
        const appId = '6253a467-9881-4b3a-b5de-cce086aa1f45';
        const docRef = doc(db, 'artifacts', appId, 'public', 'data', 'atenciones', editandoId);
        await updateDoc(docRef, data as any);
        triggerToast("Atención médica actualizada de forma segura", "success");
        cancelarEdicion();
      } else {
        // Create Record
        if (dbStatus.status === 'connected' && firebaseConfig) {
          const app = getApps().length === 0 ? initializeApp(firebaseConfig) : getApp();
          const db = firebaseConfig?.firestoreDatabaseId ? getFirestore(app, firebaseConfig.firestoreDatabaseId) : getFirestore(app);
          const appId = '6253a467-9881-4b3a-b5de-cce086aa1f45';
          const colRef = collection(db, 'artifacts', appId, 'public', 'data', 'atenciones');
          await addDoc(colRef, data);
          triggerToast("Atención registrada con éxito en la nube", "success");
          setAtencionActualParaImprimir(data);
          resetForm();
        } else {
          saveLocally();
        }
      }
    } catch (err) {
      console.error("Firestore write failure:", err);
      try {
        handleFirestoreError(
          err,
          editandoId ? OperationType.UPDATE : OperationType.CREATE,
          editandoId 
            ? `artifacts/6253a467-9881-4b3a-b5de-cce086aa1f45/public/data/atenciones/${editandoId}` 
            : `artifacts/6253a467-9881-4b3a-b5de-cce086aa1f45/public/data/atenciones`
        );
      } catch (wrappedErr) {
        if (!editandoId) {
          triggerToast("Error de conexión. Se guardará localmente.", "info");
          saveLocally();
        } else {
          triggerToast("No se pudo actualizar la información en la nube", "error");
        }
      }
    }
  };

  // Populate form for editing
  const cargarParaEdicion = (at: Atencion) => {
    setEditandoId(at.id || null);
    setCurrentTab('registro');

    setNumAtencion(at.numAtencion);
    setFecha(at.fecha);
    setHora(at.hora);
    setCedula(at.cedula);
    setNombre(at.nombre);
    setApellido(at.apellido);
    setNuevo(at.nuevo);
    setEdad(at.edad ? at.edad.toString() : '');
    setSexo(at.sexo);
    setTelefono(at.telefono);
    setUbicacion(at.ubicacion);
    setResidencia(at.residencia);
    setTipoProfesional(at.tipoProfesional || 'Médico Ocupacional');
    setNombreProfesional(at.nombreProfesional);
    setEspecialidad(at.especialidad);
    setTipoConsulta(at.tipoConsulta || 'Primera vez');
    setCategoriaAtencion(at.categoriaAtencion);
    setMotivo(at.motivo);
    setTipoEvento(at.tipoEvento || 'Enfermedad Común');
    setDetalleEvento(at.detalleEvento || '');

    // Signos Vitales
    setPa(at.signosVitales?.pa || '');
    setPulso(at.signosVitales?.pulso ? at.signosVitales.pulso.toString() : '');
    setTemp(at.signosVitales?.temp ? at.signosVitales.temp.toString() : '');
    setSaturacion(at.signosVitales?.saturacion ? at.signosVitales.saturacion.toString() : '');
    setPeso(at.signosVitales?.peso ? at.signosVitales.peso.toString() : '');
    setTalla(at.signosVitales?.talla ? at.signosVitales.talla.toString() : '');

    // Diagnósticos
    setHallazgos(at.hallazgos || '');
    setDiagnostico(at.diagnostico);
    setTratamiento(at.tratamiento || '');
    setExamenes(at.examenes || '');
    setReposo(at.reposo || 'No');
    setDiasReposo(at.diasReposo ? at.diasReposo.toString() : '');
    setProxControl(at.proxControl || '');
    setObservaciones(at.observaciones || '');

    // Adjuntos
    setImagenesTemp(
      (at.adjuntos || []).map(b64 => ({ previewURL: b64, base64: b64 }))
    );

    triggerToast("Campos cargados para edición", "info");
  };

  const cancelarEdicion = () => {
    setEditandoId(null);
    resetForm();
  };

  // Safe Deletion Handler
  const abrirConfirmarEliminar = (id: string) => {
    setIdAEliminar(id);
  };

  const ejecutarEliminacion = async () => {
    if (!idAEliminar) return;
    try {
      if (idAEliminar.startsWith('local_')) {
        // Delete locally
        const updatedLocals = localAtenciones.filter(at => at.id !== idAEliminar);
        setLocalAtenciones(updatedLocals);
        localStorage.setItem('rosaliera_local_atenciones', JSON.stringify(updatedLocals));
        triggerToast("Registro local eliminado", "success");
        setIdAEliminar(null);
        if (selectedAtencionId === idAEliminar) {
          setSelectedAtencionId(null);
        }
        return;
      }

      // Online Delete
      const app = getApps().length === 0 ? initializeApp(firebaseConfig) : getApp();
      const db = firebaseConfig?.firestoreDatabaseId ? getFirestore(app, firebaseConfig.firestoreDatabaseId) : getFirestore(app);
      const appId = '6253a467-9881-4b3a-b5de-cce086aa1f45';
      const docRef = doc(db, 'artifacts', appId, 'public', 'data', 'atenciones', idAEliminar);
      
      await deleteDoc(docRef);
      triggerToast("Registro eliminado con éxito", "success");
      setIdAEliminar(null);
      if (selectedAtencionId === idAEliminar) {
        setSelectedAtencionId(null);
      }
    } catch (err) {
      console.error("Firestore deletion error:", err);
      triggerToast("No se pudo eliminar el registro", "error");
      try {
        handleFirestoreError(err, OperationType.DELETE, `artifacts/6253a467-9881-4b3a-b5de-cce086aa1f45/public/data/atenciones/${idAEliminar}`);
      } catch (e) {
        // Error logged as compliant JSON
      }
    }
  };

  // Formatting plain-text medical sheet
  const generarResumenTexto = (d: Atencion) => {
    return `=============================================
ATENCIÓN MÉDICA: ${d.numAtencion}
=============================================
Fecha: ${d.fecha}   Hora: ${d.hora}
Paciente: ${d.apellido}, ${d.nombre} (CI: ${d.cedula})
Edad: ${d.edad || 'N/R'} años   Sexo: ${d.sexo || 'N/R'}   Tel: ${d.telefono || 'N/R'}
Área/Cargo: ${d.ubicacion || 'N/R'}
Ubicación/Dirección: ${d.residencia || 'N/R'}
---------------------------------------------
Signos Vitales:
P.A: ${d.signosVitales?.pa || 'N/R'}  Pulso: ${d.signosVitales?.pulso || 'N/R'} lpm  Temp: ${d.signosVitales?.temp || 'N/R'} °C
SatO2: ${d.signosVitales?.saturacion || 'N/R'} %  Peso: ${d.signosVitales?.peso || 'N/R'} kg  Talla: ${d.signosVitales?.talla || 'N/R'} m
---------------------------------------------
Evaluado por: ${d.nombreProfesional} (${d.tipoProfesional} - ${d.especialidad || 'Gral'})
Categoría: ${d.categoriaAtencion}
Motivo: ${d.motivo || 'N/R'}
Clasificación de Evento: ${d.tipoEvento}
${d.detalleEvento ? `Detalles del Evento: ${d.detalleEvento}\n` : ''}---------------------------------------------
Hallazgos Físicos: ${d.hallazgos || 'N/R'}
Diagnóstico: ${d.diagnostico}
Tratamiento Indicado: ${d.tratamiento || 'N/R'}
Exámenes Pendientes: ${d.examenes || 'N/R'}
Reposo Médico: ${d.reposo === 'Sí' ? `SÍ, por ${d.diasReposo} días` : 'NO'}
Próximo Control: ${d.proxControl || 'No planificado'}
Observaciones: ${d.observaciones || 'Sin observaciones'}
=============================================`;
  };

  const copiarAlPortapapeles = (text: string, idKey: string) => {
    navigator.clipboard.writeText(text);
    setCopiedStates(prev => ({ ...prev, [idKey]: true }));
    triggerToast("Copiado al portapapeles", "success");
    setTimeout(() => {
      setCopiedStates(prev => ({ ...prev, [idKey]: false }));
    }, 3000);
  };

  const compartirResumen = (at: Atencion) => {
    const text = generarResumenTexto(at);
    if (navigator.share) {
      navigator.share({
        title: `Atención Agropecuaria La Rosaliera - ${at.numAtencion}`,
        text
      }).catch(() => {});
    } else {
      copiarAlPortapapeles(text, at.numAtencion);
    }
  };

  // Print-Only layout generator and visual output
  const generarFichaImpresionHTML = (d: Atencion) => {
    const logoElement = logoBase64 
      ? `<img src="${logoBase64}" style="max-height: 52px; max-width: 120px; object-fit: contain;">`
      : `<div style="display: flex; align-items: center; gap: 6px; border: 1.5px solid #064e3b; padding: 4px 8px; border-radius: 6px; background: #f0fdf4;">
          <span style="font-size: 16px;">🍃</span>
          <div style="text-align: left;">
            <div style="font-family: 'Georgia', serif; font-weight: 900; color: #064e3b; font-size: 11px; letter-spacing: -0.3px; line-height: 1;">LA ROSALIERA</div>
            <div style="font-size: 6.5px; font-weight: bold; color: #047857; letter-spacing: 0.8px; text-transform: uppercase; margin-top: 1px; line-height: 1;">AGROPECUARIA</div>
          </div>
        </div>`;

    return `
      <div style="font-family: 'Georgia', 'Times New Roman', serif; color: #0f172a; line-height: 1.35; max-width: 100%; margin: 0 auto; box-sizing: border-box; background: #ffffff; font-size: 11px;">
        
        <!-- ENCABEZADO CON LOGO Y TÍTULOS -->
        <table style="width: 100%; border-bottom: 2px solid #064e3b; padding-bottom: 8px; margin-bottom: 12px; border-collapse: collapse;">
          <tr>
            <td style="width: 75%; text-align: left; vertical-align: middle;">
              <h1 style="font-family: 'Georgia', serif; font-size: 18px; margin: 0 0 2px 0; color: #064e3b; font-weight: 900; letter-spacing: -0.5px; line-height: 1.1;">AGROPECUARIA LA ROSALIERA, C.A.</h1>
              <p style="font-size: 9.5px; margin: 0; color: #047857; font-weight: bold; text-transform: uppercase; letter-spacing: 0.5px; line-height: 1.1;">Servicio de Salud Ocupacional y Preventiva</p>
              <p style="font-size: 8px; margin: 2px 0 0 0; color: #64748b; font-style: italic; line-height: 1.1;">Salud laboral y medicina preventiva en el agro venezolano</p>
            </td>
            <td style="width: 25%; text-align: right; vertical-align: middle;">
              ${logoElement}
            </td>
          </tr>
        </table>

        <!-- DATOS DEL REGISTRO -->
        <table style="width: 100%; border-collapse: collapse; margin-bottom: 10px;">
          <tr>
            <td style="font-size: 11px; font-weight: bold; color: #0f172a;">
              N° REGISTRO: <span style="font-family: monospace; color: #047857; font-size: 11.5px; font-weight: bold;">${d.numAtencion}</span>
            </td>
            <td style="text-align: right; font-size: 10.5px; color: #475569;">
              <strong>Fecha:</strong> ${d.fecha} &nbsp;&nbsp;|&nbsp;&nbsp; <strong>Hora:</strong> ${d.hora}
            </td>
          </tr>
        </table>

        <!-- SECCIÓN 1: TRABAJADOR -->
        <h3 style="font-size: 10px; background: #f8fafc; border-bottom: 1.5px solid #047857; color: #0f172a; text-transform: uppercase; font-weight: bold; padding: 2px 0; margin-top: 10px; margin-bottom: 5px; letter-spacing: 0.5px;">1. Identificación del Trabajador / Paciente</h3>
        <table style="width: 100%; font-size: 10.5px; margin-bottom: 10px; border-collapse: collapse; border: 1px solid #94a3b8;">
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; width: 22%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Nombres y Apellidos:</td>
            <td style="padding: 5px 8px; width: 43%; font-weight: bold; color: #0f172a; text-transform: uppercase; border-right: 1px solid #94a3b8;">${d.apellido}, ${d.nombre}</td>
            <td style="padding: 5px 8px; width: 15%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Cédula:</td>
            <td style="padding: 5px 8px; width: 20%; font-weight: bold; color: #0f172a; font-family: monospace;">${d.cedula}</td>
          </tr>
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Edad:</td>
            <td style="padding: 5px 8px; color: #0f172a; border-right: 1px solid #94a3b8;">${d.edad ? d.edad + ' años' : 'No registrado'}</td>
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Sexo:</td>
            <td style="padding: 5px 8px; color: #0f172a;">${d.sexo === 'M' ? 'Masculino' : d.sexo === 'F' ? 'Femenino' : d.sexo || 'No registrado'}</td>
          </tr>
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Teléfono:</td>
            <td style="padding: 5px 8px; color: #0f172a; border-right: 1px solid #94a3b8;">${d.telefono || 'No registrado'}</td>
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Área / Puesto:</td>
            <td style="padding: 5px 8px; color: #0f172a;">${d.ubicacion || 'No registrado'}</td>
          </tr>
          <tr>
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Ubicación / Sede:</td>
            <td colspan="3" style="padding: 5px 8px; color: #0f172a;">${d.residencia || 'No registrado'}</td>
          </tr>
        </table>

        <!-- SECCIÓN 2: SIGNOS VITALES -->
        <h3 style="font-size: 10px; background: #f8fafc; border-bottom: 1.5px solid #047857; color: #0f172a; text-transform: uppercase; font-weight: bold; padding: 2px 0; margin-top: 10px; margin-bottom: 5px; letter-spacing: 0.5px;">2. Evaluación de Signos Vitales (Triaje)</h3>
        <table style="width: 100%; font-size: 10.5px; margin-bottom: 10px; text-align: center; border: 1px solid #94a3b8; border-collapse: collapse;">
          <tr style="background: #f8fafc; border-bottom: 1px solid #94a3b8; font-size: 9.5px; color: #475569; font-weight: bold; text-transform: uppercase;">
            <th style="border-right: 1px solid #94a3b8; padding: 4px; width: 16.6%;">P.A. (mmHg)</th>
            <th style="border-right: 1px solid #94a3b8; padding: 4px; width: 16.6%;">Pulso (lpm)</th>
            <th style="border-right: 1px solid #94a3b8; padding: 4px; width: 16.6%;">Temp (°C)</th>
            <th style="border-right: 1px solid #94a3b8; padding: 4px; width: 16.6%;">Sat. O2 (%)</th>
            <th style="border-right: 1px solid #94a3b8; padding: 4px; width: 16.6%;">Peso (kg)</th>
            <th style="padding: 4px; width: 16.6%;">Talla (m)</th>
          </tr>
          <tr style="color: #0f172a; font-weight: bold;">
            <td style="border-right: 1px solid #94a3b8; padding: 6px; color: #065f46; font-family: monospace; font-size: 11.5px;">${d.signosVitales?.pa || 'N/R'}</td>
            <td style="border-right: 1px solid #94a3b8; padding: 6px;">${d.signosVitales?.pulso ? d.signosVitales.pulso + ' lpm' : 'N/R'}</td>
            <td style="border-right: 1px solid #94a3b8; padding: 6px;">${d.signosVitales?.temp ? d.signosVitales.temp + ' °C' : 'N/R'}</td>
            <td style="border-right: 1px solid #94a3b8; padding: 6px;">${d.signosVitales?.saturacion ? d.signosVitales.saturacion + ' %' : 'N/R'}</td>
            <td style="border-right: 1px solid #94a3b8; padding: 6px;">${d.signosVitales?.peso ? d.signosVitales.peso + ' kg' : 'N/R'}</td>
            <td style="padding: 6px;">${d.signosVitales?.talla ? d.signosVitales.talla + ' m' : 'N/R'}</td>
          </tr>
        </table>

        <!-- SECCIÓN 3: DATOS DE LA CONSULTA -->
        <h3 style="font-size: 10px; background: #f8fafc; border-bottom: 1.5px solid #047857; color: #0f172a; text-transform: uppercase; font-weight: bold; padding: 2px 0; margin-top: 10px; margin-bottom: 5px; letter-spacing: 0.5px;">3. Datos de la Consulta Médica</h3>
        <table style="width: 100%; font-size: 10.5px; margin-bottom: 10px; border-collapse: collapse; border: 1px solid #94a3b8;">
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; width: 22%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Clasificación:</td>
            <td style="padding: 5px 8px; width: 28%; font-weight: bold; color: #0f172a; border-right: 1px solid #94a3b8;">${d.categoriaAtencion}</td>
            <td style="padding: 5px 8px; width: 20%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Tipo Consulta:</td>
            <td style="padding: 5px 8px; width: 30%; color: #0f172a;">${d.tipoConsulta || 'Primera vez'}</td>
          </tr>
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Relación Laboral:</td>
            <td style="padding: 5px 8px; color: #0f172a; border-right: 1px solid #94a3b8;">${d.tipoEvento}</td>
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Admisión:</td>
            <td style="padding: 5px 8px; color: #0f172a;">${d.nuevo === 'Sí' ? 'Ingreso / Nuevo' : 'Control / Subsecuente'}</td>
          </tr>
          ${d.tipoEvento !== 'Enfermedad Común' && d.detalleEvento ? `
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8; vertical-align: top;">Detalles Evento:</td>
            <td colspan="3" style="padding: 5px 8px; color: #1e293b; text-align: justify; text-justify: inter-word; word-break: break-word;">${d.detalleEvento}</td>
          </tr>
          ` : ''}
          <tr>
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8; vertical-align: top;">Motivo Consulta:</td>
            <td colspan="3" style="padding: 5px 8px; color: #1e293b; text-align: justify; text-justify: inter-word; word-break: break-word; font-style: italic;">${d.motivo || 'No registrado'}</td>
          </tr>
        </table>

        <!-- SECCIÓN 4: HALLAZGOS Y DIAGNÓSTICO -->
        <h3 style="font-size: 10px; background: #f8fafc; border-bottom: 1.5px solid #047857; color: #0f172a; text-transform: uppercase; font-weight: bold; padding: 2px 0; margin-top: 10px; margin-bottom: 5px; letter-spacing: 0.5px;">4. Hallazgos Clínicos y Diagnóstico Médico</h3>
        <table style="width: 100%; font-size: 10.5px; margin-bottom: 10px; border-collapse: collapse; border: 1px solid #94a3b8;">
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; width: 22%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8; vertical-align: top;">Hallazgos Físicos:</td>
            <td style="padding: 5px 8px; color: #1e293b; text-align: justify; text-justify: inter-word; word-break: break-word;">${d.hallazgos || 'Sin hallazgos patológicos de relevancia descritos.'}</td>
          </tr>
          <tr style="background: #f0fdf4;">
            <td style="padding: 6px 8px; font-weight: bold; color: #064e3b; background: #d1fae5; border-right: 1px solid #94a3b8; vertical-align: top;">Diagnóstico:</td>
            <td style="padding: 6px 8px; color: #064e3b; font-weight: bold; text-align: justify; text-justify: inter-word; word-break: break-word; font-size: 11px;">${d.diagnostico}</td>
          </tr>
        </table>

        <!-- SECCIÓN 5: PLAN TERAPÉUTICO -->
        <h3 style="font-size: 10px; background: #f8fafc; border-bottom: 1.5px solid #047857; color: #0f172a; text-transform: uppercase; font-weight: bold; padding: 2px 0; margin-top: 10px; margin-bottom: 5px; letter-spacing: 0.5px;">5. Plan Terapéutico e Indicaciones</h3>
        <table style="width: 100%; font-size: 10.5px; margin-bottom: 20px; border-collapse: collapse; border: 1px solid #94a3b8;">
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; width: 22%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8; vertical-align: top;">Tratamiento:</td>
            <td colspan="3" style="padding: 5px 8px; color: #1e293b; text-align: justify; text-justify: inter-word; word-break: break-word;">${d.tratamiento || 'Ninguno prescrito en esta consulta.'}</td>
          </tr>
          <tr style="border-bottom: 1px solid #94a3b8;">
            <td style="padding: 5px 8px; width: 22%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Exámenes Ocup.:</td>
            <td style="padding: 5px 8px; width: 28%; color: #0f172a; border-right: 1px solid #94a3b8;">${d.examenes || 'No requeridos'}</td>
            <td style="padding: 5px 8px; width: 20%; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Próximo Control:</td>
            <td style="padding: 5px 8px; width: 30%; color: #0f172a;">${d.proxControl || 'No planificado'}</td>
          </tr>
          <tr>
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Reposo Médico:</td>
            <td style="padding: 5px 8px; color: #0f172a; border-right: 1px solid #94a3b8; font-weight: bold;">
              ${d.reposo === 'Sí' ? `<span style="color: #b91c1c;">SÍ (${d.diasReposo} días)</span>` : 'NO'}
            </td>
            <td style="padding: 5px 8px; font-weight: bold; color: #475569; background: #f8fafc; border-right: 1px solid #94a3b8;">Observaciones:</td>
            <td style="padding: 5px 8px; color: #475569; text-align: justify; text-justify: inter-word;">${d.observaciones || 'Sin observaciones adicionales.'}</td>
          </tr>
        </table>

        <!-- SECCIÓN 6: FIRMAS DE VALIDACIÓN -->
        <table style="width: 100%; margin-top: 35px; text-align: center; font-size: 10px; color: #475569; border-collapse: collapse;">
          <tr>
            <td style="width: 50%; padding: 0 15px; vertical-align: bottom;">
              <div style="border-top: 1.5px solid #94a3b8; width: 180px; margin: 0 auto; padding-top: 4px;">
                <strong style="color: #0f172a; text-transform: uppercase; font-size: 9.5px;">Firma del Trabajador</strong><br>
                <span style="color: #94a3b8; font-size: 8px;">Huella dactilar</span>
              </div>
            </td>
            <td style="width: 50%; padding: 0 15px; vertical-align: bottom;">
              <div style="border-top: 1.5px solid #94a3b8; width: 200px; margin: 0 auto; padding-top: 4px;">
                <strong style="color: #0f172a; text-transform: uppercase; font-size: 9.5px;">${d.nombreProfesional}</strong><br>
                <span style="font-size: 8.5px;">${d.tipoProfesional} ${d.especialidad ? '- ' + d.especialidad : ''}</span><br>
                <span style="color: #94a3b8; font-size: 8px;">Evaluador Autorizado</span>
              </div>
            </td>
          </tr>
        </table>
      </div>`;
  };

  const ejecutarImpresion = (at: Atencion) => {
    // Generate the blob URL on the fly, and open in a new window/tab
    const html = `
<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>Ficha_Medica_${at.numAtencion}</title>
  <style>
    @page {
      size: letter;
      margin: 8mm 10mm 8mm 10mm;
    }
    @media print {
      body {
        margin: 0;
        padding: 0;
        background: #ffffff;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
      .no-print {
        display: none !important;
      }
    }
    body {
      font-family: 'Georgia', 'Times New Roman', serif;
      color: #0f172a;
      background-color: #ffffff;
      margin: 0;
      padding: 10px;
    }
    * {
      box-sizing: border-box;
    }
  </style>
  <script>
    window.onload = function() {
      setTimeout(function() {
        window.focus();
        window.print();
      }, 300);
    };
  </script>
</head>
<body>
  ${generarFichaImpresionHTML(at)}
</body>
</html>
    `;
    const blob = new Blob([html], { type: 'text/html' });
    const url = URL.createObjectURL(blob);
    
    const win = window.open(url, '_blank');
    if (!win) {
      // Fallback if popup blocker active: trigger virtual link click
      const a = document.createElement('a');
      a.href = url;
      a.target = '_blank';
      a.rel = 'noopener noreferrer';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => a.remove(), 100);
    }
  };

  // Filter Atenciones for Historial View
  const atencionesFiltradas = todasAtenciones.filter(at => {
    const texto = filtroTexto.toLowerCase();
    const coincideTexto = !texto ||
      at.nombre.toLowerCase().includes(texto) ||
      at.apellido.toLowerCase().includes(texto) ||
      at.cedula.toLowerCase().includes(texto) ||
      at.numAtencion.toLowerCase().includes(texto) ||
      at.diagnostico.toLowerCase().includes(texto);

    const coincideCategoria = !filtroCategoria || at.categoriaAtencion === filtroCategoria;

    let coincideFecha = true;
    if (filtroDesde) {
      coincideFecha = coincideFecha && at.fecha >= filtroDesde;
    }
    if (filtroHasta) {
      coincideFecha = coincideFecha && at.fecha <= filtroHasta;
    }

    return coincideTexto && coincideCategoria && coincideFecha;
  });

  const limpiarFiltros = () => {
    setFiltroTexto('');
    setFiltroCategoria('');
    setFiltroDesde('');
    setFiltroHasta('');
  };

  // Export spreadsheet function using exceljs
  const handleExportExcel = async () => {
    if (atencionesFiltradas.length === 0) {
      triggerToast("No hay registros filtrados para exportar", "error");
      return;
    }

    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Historial de Atenciones');

      worksheet.columns = [
        { header: 'N° Atención', key: 'numAtencion', width: 15 },
        { header: 'Fecha', key: 'fecha', width: 12 },
        { header: 'Hora', key: 'hora', width: 10 },
        { header: 'Cédula', key: 'cedula', width: 14 },
        { header: 'Nombres', key: 'nombre', width: 20 },
        { header: 'Apellidos', key: 'apellido', width: 20 },
        { header: 'Nuevo', key: 'nuevo', width: 8 },
        { header: 'Edad', key: 'edad', width: 8 },
        { header: 'Sexo', key: 'sexo', width: 10 },
        { header: 'Teléfono', key: 'telefono', width: 15 },
        { header: 'Área/Cargo', key: 'ubicacion', width: 22 },
        { header: 'Dirección/Residencia', key: 'residencia', width: 25 },
        { header: 'Tipo Profesional', key: 'tipoProfesional', width: 18 },
        { header: 'Profesional', key: 'nombreProfesional', width: 22 },
        { header: 'Especialidad', key: 'especialidad', width: 18 },
        { header: 'Tipo Consulta', key: 'tipoConsulta', width: 15 },
        { header: 'Categoría de Morbilidad', key: 'categoriaAtencion', width: 25 },
        { header: 'Motivo', key: 'motivo', width: 30 },
        { header: 'Evento Relacionado Trabajo', key: 'tipoEvento', width: 24 },
        { header: 'Descripción del Evento', key: 'detalleEvento', width: 30 },
        { header: 'P.A. (mmHg)', key: 'pa', width: 12 },
        { header: 'Pulso (lpm)', key: 'pulso', width: 12 },
        { header: 'Temp (°C)', key: 'temp', width: 12 },
        { header: 'SatO2 (%)', key: 'saturacion', width: 12 },
        { header: 'Peso (kg)', key: 'peso', width: 12 },
        { header: 'Talla (m)', key: 'talla', width: 12 },
        { header: 'Hallazgos Clínicos', key: 'hallazgos', width: 30 },
        { header: 'Diagnóstico', key: 'diagnostico', width: 35 },
        { header: 'Tratamiento', key: 'tratamiento', width: 35 },
        { header: 'Exámenes', key: 'examenes', width: 25 },
        { header: 'Reposo', key: 'reposo', width: 8 },
        { header: 'Días de Reposo', key: 'diasReposo', width: 14 },
        { header: 'Próximo Control', key: 'proxControl', width: 15 },
        { header: 'Observaciones', key: 'observaciones', width: 30 }
      ];

      atencionesFiltradas.forEach(at => {
        worksheet.addRow({
          numAtencion: at.numAtencion,
          fecha: at.fecha,
          hora: at.hora,
          cedula: at.cedula,
          nombre: at.nombre,
          apellido: at.apellido,
          nuevo: at.nuevo || 'No',
          edad: at.edad || '',
          sexo: at.sexo || '',
          telefono: at.telefono || '',
          ubicacion: at.ubicacion || '',
          residencia: at.residencia || '',
          tipoProfesional: at.tipoProfesional || '',
          nombreProfesional: at.nombreProfesional || '',
          especialidad: at.especialidad || '',
          tipoConsulta: at.tipoConsulta || '',
          categoriaAtencion: at.categoriaAtencion || '',
          motivo: at.motivo || '',
          tipoEvento: at.tipoEvento || 'Enfermedad Común',
          detalleEvento: at.detalleEvento || '',
          pa: at.signosVitales?.pa || '',
          pulso: at.signosVitales?.pulso || '',
          temp: at.signosVitales?.temp || '',
          saturacion: at.signosVitales?.saturacion || '',
          peso: at.signosVitales?.peso || '',
          talla: at.signosVitales?.talla || '',
          hallazgos: at.hallazgos || '',
          diagnostico: at.diagnostico || '',
          tratamiento: at.tratamiento || '',
          examenes: at.examenes || '',
          reposo: at.reposo || 'No',
          diasReposo: at.diasReposo || '',
          proxControl: at.proxControl || '',
          observaciones: at.observaciones || ''
        });
      });

      const totalRowsCount = worksheet.rowCount;

      // Shift rows down to add Header Titles
      worksheet.insertRow(1, []);
      worksheet.insertRow(1, []);
      worksheet.insertRow(1, []);
      worksheet.insertRow(1, []);

      // Design corporate header
      worksheet.mergeCells('A1:AH2');
      const titleCell = worksheet.getCell('A1');
      titleCell.value = 'REPORTE CONSOLIDADO DE ATENCIONES MÉDICAS';
      titleCell.font = { name: 'Segoe UI', size: 16, bold: true, color: { argb: '1B4332' } };
      titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
      titleCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'D8F3DC' }
      };

      // Design subtitle
      worksheet.mergeCells('A3:AH3');
      const subtitleCell = worksheet.getCell('A3');
      subtitleCell.value = `AGROPECUARIA LA ROSALIERA • SERVICIO DE SALUD OCUPACIONAL | Reporte Generado: ${new Date().toLocaleDateString('es-ES')} | Total Registros: ${atencionesFiltradas.length}`;
      subtitleCell.font = { name: 'Segoe UI', size: 10, italic: true, bold: true, color: { argb: '2D6A4F' } };
      subtitleCell.alignment = { vertical: 'middle', horizontal: 'center' };
      subtitleCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'F4FBF7' }
      };

      worksheet.getRow(1).height = 20;
      worksheet.getRow(2).height = 20;
      worksheet.getRow(3).height = 24;
      worksheet.getRow(4).height = 12;

      // Style table headers (Row 5)
      const headerRow = worksheet.getRow(5);
      headerRow.height = 30;
      headerRow.eachCell((cell) => {
        cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'FFFFFF' } };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: '1B4332' }
        };
        cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        cell.border = {
          top: { style: 'medium', color: { argb: '0D1F15' } },
          bottom: { style: 'medium', color: { argb: '0D1F15' } },
          left: { style: 'thin', color: { argb: '52B788' } },
          right: { style: 'thin', color: { argb: '52B788' } }
        };
      });

      // Style data cells
      const finalRowCount = worksheet.rowCount;
      for (let r = 6; r <= finalRowCount; r++) {
        const row = worksheet.getRow(r);
        row.height = 22;
        const isEven = r % 2 === 0;
        const rowBgColor = isEven ? 'F4FBF7' : 'FFFFFF';

        row.eachCell((cell, colNumber) => {
          cell.font = { name: 'Segoe UI', size: 10, color: { argb: '1E293B' } };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: rowBgColor }
          };
          cell.border = {
            top: { style: 'thin', color: { argb: 'E2E8F0' } },
            bottom: { style: 'thin', color: { argb: 'E2E8F0' } },
            left: { style: 'thin', color: { argb: 'E2E8F0' } },
            right: { style: 'thin', color: { argb: 'E2E8F0' } }
          };

          const centeredCols = [1, 2, 3, 4, 7, 8, 9, 10, 21, 22, 23, 24, 25, 26, 31, 32, 33];
          if (centeredCols.includes(colNumber)) {
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
          } else {
            cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
          }

          if (colNumber === 31) {
            const val = String(cell.value || '').trim();
            if (val === 'Sí') {
              cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FEF3C7' }
              };
              cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'D97706' } };
            }
          }

          if (colNumber === 19) {
            const val = String(cell.value || '').trim();
            if (val === 'Accidente Laboral' || val === 'Incidente Laboral') {
              cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FEE2E2' }
              };
              cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: 'DC2626' } };
            }
          }
        });
      }

      // Add summary calculations row at bottom
      worksheet.addRow([]);
      worksheet.addRow([]);

      const summaryStartRow = worksheet.rowCount + 1;
      worksheet.mergeCells(`B${summaryStartRow}:F${summaryStartRow}`);
      const summaryTitleCell = worksheet.getCell(`B${summaryStartRow}`);
      summaryTitleCell.value = 'MÉTRICAS CLAVE DEL REPORTE (FÓRMULAS DINÁMICAS)';
      summaryTitleCell.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFF' } };
      summaryTitleCell.alignment = { vertical: 'middle', horizontal: 'center' };
      summaryTitleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '1B4332' } };

      const metrics = [
        { label: 'Total de Atenciones', formula: `=COUNTA(A6:A${finalRowCount})`, desc: 'Cantidad de consultas o evaluaciones ocupacionales registradas en el periodo.' },
        { label: 'Casos con Reposo Autorizado', formula: `=COUNTIF(AE6:AE${finalRowCount}, "Sí")`, desc: 'Total de empleados a quienes se prescribió reposo médico.' },
        { label: 'Días Acumulados de Reposo', formula: `=SUM(AF6:AF${finalRowCount})`, desc: 'Suma de días totales de reposo autorizados por los profesionales.' },
        { label: 'Accidentes / Incidentes de Trabajo', formula: `=COUNTIF(S6:S${finalRowCount}, "*Accidente*") + COUNTIF(S6:S${finalRowCount}, "*Incidente*")`, desc: 'Eventos ocupacionales de seguridad reportados.' }
      ];

      metrics.forEach((m, idx) => {
        const rowIdx = summaryStartRow + 1 + idx;
        worksheet.getCell(`B${rowIdx}`).value = m.label;
        worksheet.getCell(`B${rowIdx}`).font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: '1B4332' } };
        worksheet.getCell(`B${rowIdx}`).alignment = { vertical: 'middle', horizontal: 'left' };
        worksheet.getCell(`B${rowIdx}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'F1F5F9' } };
        worksheet.getCell(`B${rowIdx}`).border = {
          top: { style: 'thin', color: { argb: 'CBD5E1' } },
          bottom: { style: 'thin', color: { argb: 'CBD5E1' } },
          left: { style: 'thin', color: { argb: 'CBD5E1' } },
          right: { style: 'thin', color: { argb: 'CBD5E1' } }
        };

        worksheet.getCell(`C${rowIdx}`).value = { formula: m.formula } as any;
        worksheet.getCell(`C${rowIdx}`).font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: '1B4332' } };
        worksheet.getCell(`C${rowIdx}`).alignment = { vertical: 'middle', horizontal: 'center' };
        worksheet.getCell(`C${rowIdx}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'E8F5E9' } };
        worksheet.getCell(`C${rowIdx}`).border = {
          top: { style: 'thin', color: { argb: 'CBD5E1' } },
          bottom: { style: 'thin', color: { argb: 'CBD5E1' } },
          left: { style: 'thin', color: { argb: 'CBD5E1' } },
          right: { style: 'thin', color: { argb: 'CBD5E1' } }
        };

        worksheet.mergeCells(`D${rowIdx}:F${rowIdx}`);
        const descCell = worksheet.getCell(`D${rowIdx}`);
        descCell.value = m.desc;
        descCell.font = { name: 'Segoe UI', size: 9, italic: true, color: { argb: '64748B' } };
        descCell.alignment = { vertical: 'middle', horizontal: 'left' };
        descCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'F8FAFC' } };
        descCell.border = {
          top: { style: 'thin', color: { argb: 'CBD5E1' } },
          bottom: { style: 'thin', color: { argb: 'CBD5E1' } },
          left: { style: 'thin', color: { argb: 'CBD5E1' } },
          right: { style: 'thin', color: { argb: 'CBD5E1' } }
        };
        worksheet.getRow(rowIdx).height = 20;
      });

      for (let col = 2; col <= 6; col++) {
        const cell = worksheet.getCell(summaryStartRow, col);
        cell.border = {
          top: { style: 'medium', color: { argb: '1B4332' } },
          bottom: { style: 'medium', color: { argb: '1B4332' } },
          left: { style: 'thin', color: { argb: '1B4332' } },
          right: { style: 'thin', color: { argb: '1B4332' } }
        };
      }
      worksheet.getRow(summaryStartRow).height = 24;

      const buffer = await workbook.xlsx.writeBuffer();
      saveAs(new Blob([buffer]), `Reporte_Salud_Ocupacional_La_Rosaliera_${new Date().toISOString().split('T')[0]}.xlsx`);
      triggerToast("Reporte Excel generado con éxito", "success");
    } catch (err) {
      console.error("Excel generation error:", err);
      triggerToast("Error al exportar archivo Excel", "error");
    }
  };

  // Calculate Statistics dynamically
  const atencionesDelMes = todasAtenciones.filter(at => {
    return at.fecha.substring(0, 7) === mesSelector;
  });

  const totalConsultas = atencionesDelMes.length;
  let totalAccidentes = 0;
  let totalDiasReposo = 0;
  let countMasculino = 0;
  let countFemenino = 0;
  let countNuevos = 0;
  let countControles = 0;

  // Age accumulators
  let sumEdad = 0;
  let countWithEdad = 0;

  // Vitals accumulators
  let sumTemp = 0;
  let countTemp = 0;
  let sumSaturacion = 0;
  let countSaturacion = 0;
  let sumPulso = 0;
  let countPulso = 0;
  let sumSys = 0;
  let sumDia = 0;
  let countPA = 0;

  const categorizacionMapa: { [key: string]: number } = {};
  const diagnosticosMapa: { [key: string]: number } = {};
  const areasMapa: { [key: string]: number } = {};

  atencionesDelMes.forEach(at => {
    if (at.tipoEvento === 'Accidente Laboral' || at.tipoEvento === 'Incidente Laboral') {
      totalAccidentes++;
    }
    if (at.reposo === 'Sí' && at.diasReposo) {
      totalDiasReposo += at.diasReposo;
    }
    const cat = at.categoriaAtencion || 'Otro';
    categorizacionMapa[cat] = (categorizacionMapa[cat] || 0) + 1;

    if (at.sexo === 'Masculino') countMasculino++;
    else if (at.sexo === 'Femenino') countFemenino++;

    if (at.nuevo === 'Sí') countNuevos++;
    else countControles++;

    const edadNum = Number(at.edad);
    if (!isNaN(edadNum) && edadNum > 0) {
      sumEdad += edadNum;
      countWithEdad++;
    }

    const tempVal = parseFloat(at.signosVitales?.temp || '');
    if (!isNaN(tempVal) && tempVal > 0) {
      sumTemp += tempVal;
      countTemp++;
    }
    const satVal = parseFloat(at.signosVitales?.saturacion || '');
    if (!isNaN(satVal) && satVal > 0) {
      sumSaturacion += satVal;
      countSaturacion++;
    }
    const pulsoVal = parseFloat(at.signosVitales?.pulso || '');
    if (!isNaN(pulsoVal) && pulsoVal > 0) {
      sumPulso += pulsoVal;
      countPulso++;
    }
    const paVal = at.signosVitales?.pa || '';
    const paMatch = paVal.match(/(\d+)\s*[\/\-]\s*(\d+)/);
    if (paMatch) {
      sumSys += parseInt(paMatch[1]);
      sumDia += parseInt(paMatch[2]);
      countPA++;
    }

    const diag = (at.diagnostico || '').trim();
    if (diag) {
      const norm = diag.toLowerCase();
      diagnosticosMapa[norm] = (diagnosticosMapa[norm] || 0) + 1;
    }

    const area = (at.ubicacion || 'No especificada').trim();
    areasMapa[area] = (areasMapa[area] || 0) + 1;
  });

  const categoriasOrdenadas = Object.entries(categorizacionMapa).sort((a, b) => b[1] - a[1]);
  const edadPromedio = countWithEdad > 0 ? Math.round(sumEdad / countWithEdad) : 0;
  const promedioTemp = countTemp > 0 ? (sumTemp / countTemp).toFixed(1) : '0';
  const promedioSaturacion = countSaturacion > 0 ? Math.round(sumSaturacion / countSaturacion) : 0;
  const promedioPulso = countPulso > 0 ? Math.round(sumPulso / countPulso) : 0;
  const promedioPA = countPA > 0 ? `${Math.round(sumSys / countPA)}/${Math.round(sumDia / countPA)}` : '';

  const diagsOrdenadosRaw = Object.entries(diagnosticosMapa).sort((a, b) => b[1] - a[1]).slice(0, 5);
  const topDiagnosticos = diagsOrdenadosRaw.map(([norm, cant]) => {
    const original = atencionesDelMes.find(at => (at.diagnostico || '').trim().toLowerCase() === norm)?.diagnostico || norm;
    return { name: original, count: cant };
  });

  const areasOrdenadas = Object.entries(areasMapa).sort((a, b) => b[1] - a[1]).slice(0, 5);

  const CHART_COLORS = [
    '#10b981', '#3b82f6', '#f59e0b', '#ef4444', 
    '#8b5cf6', '#ec4899', '#06b6d4', '#f97316', 
    '#14532d', '#64748b'
  ];

  // Selected Active Atencion detailed preview
  const selectedAtencion = todasAtenciones.find(at => at.id === selectedAtencionId);

  return (
    <div className="bg-slate-50/50 min-h-screen text-slate-800 antialiased font-sans pb-16">
      {/* Toast Notification */}
      <AnimatePresence>
        {toast && (
          <motion.div
            initial={{ opacity: 0, y: -20 }}
            animate={{ opacity: 1, y: 0 }}
            exit={{ opacity: 0, y: -20 }}
            className={`fixed top-5 right-5 z-50 p-4 rounded-2xl shadow-xl border text-sm font-semibold flex items-center justify-between gap-3 max-w-sm w-full ${
              toast.type === 'success' 
                ? 'bg-emerald-50 border-emerald-300 text-emerald-900' 
                : toast.type === 'error' 
                  ? 'bg-red-50 border-red-300 text-red-950' 
                  : 'bg-sky-50 border-sky-300 text-sky-900'
            }`}
          >
            <div className="flex items-center gap-2">
              {toast.type === 'success' && <CheckCircle className="w-5 h-5 text-emerald-600" />}
              {toast.type === 'error' && <AlertTriangle className="w-5 h-5 text-red-600" />}
              {toast.type === 'info' && <Info className="w-5 h-5 text-sky-600" />}
              <span>{toast.message}</span>
            </div>
            <button className="text-slate-400 hover:text-slate-600" onClick={() => setToast(null)}>
              <X className="w-4 h-4" />
            </button>
          </motion.div>
        )}
      </AnimatePresence>

      <div className="max-w-6xl mx-auto px-4 py-6 md:py-10">
        {/* CABECERA */}
        <header className="bg-white rounded-3xl shadow-sm p-6 mb-8 border border-green-100 flex flex-col md:flex-row justify-between items-center gap-6">
          <div 
            className="flex items-center gap-4 cursor-pointer group" 
            onClick={() => logoInputRef.current?.click()}
            title="Haga clic para cambiar el logotipo"
          >
            <input 
              type="file" 
              ref={logoInputRef} 
              accept="image/*" 
              className="hidden" 
              onChange={handleLogoFileSelect} 
            />
            <div className="w-16 h-16 rounded-2xl overflow-hidden shadow-sm border border-slate-100 flex-shrink-0 bg-white flex items-center justify-center relative">
              {logoBase64 ? (
                <img src={logoBase64} className="w-full h-full object-contain" alt="Logo" />
              ) : (
                <div className="w-full h-full flex items-center justify-center bg-green-50 text-green-600">
                  <Stethoscope className="w-8 h-8" />
                </div>
              )}
              <div className="absolute inset-0 bg-black/40 opacity-0 group-hover:opacity-100 flex items-center justify-center transition text-white text-[10px] font-bold">
                Cambiar
              </div>
            </div>
            <div>
              <h1 className="text-xl md:text-2xl font-black text-green-900 tracking-tight leading-tight">Agropecuaria La Rosaliera</h1>
              <p className="text-sm font-semibold text-green-600 flex items-center gap-1.5">
                <Activity className="w-4 h-4" />
                Servicio de Salud Ocupacional
              </p>
            </div>
          </div>
          <div className="flex items-center gap-3">
            <span 
              className={`text-xs font-bold px-3 py-1.5 rounded-full flex items-center gap-1.5 transition ${
                dbStatus.status === 'connected' 
                  ? 'bg-green-50 text-green-700 border border-green-200' 
                  : dbStatus.status === 'connecting'
                    ? 'bg-amber-50 text-amber-700 border border-amber-200'
                    : 'bg-red-50 text-red-600 border border-red-200'
              }`}
            >
              <Cloud className="w-3.5 h-3.5 animate-pulse" />
              {dbStatus.text}
            </span>
          </div>
        </header>

        {/* PESTAÑAS */}
        <nav className="flex gap-2 mb-6 bg-white p-2 rounded-2xl shadow-sm border border-slate-100 overflow-x-auto relative">
          <button 
            id="tab-registro"
            onClick={() => setCurrentTab('registro')} 
            className={`relative flex-1 py-3 px-4 text-center rounded-xl text-sm font-bold flex items-center justify-center gap-2 whitespace-nowrap transition-colors duration-200 cursor-pointer z-10 ${
              currentTab === 'registro' 
                ? 'text-white' 
                : 'text-slate-600 hover:text-green-700 hover:bg-green-50/50'
            }`}
          >
            {currentTab === 'registro' && (
              <motion.span
                layoutId="activeTab"
                className="absolute inset-0 bg-green-600 rounded-xl shadow-md -z-10"
                transition={{ type: "spring", stiffness: 320, damping: 25 }}
              />
            )}
            <Stethoscope className="w-4 h-4" />
            Nueva Atención
          </button>
          <button 
            id="tab-historial"
            onClick={() => setCurrentTab('historial')} 
            className={`relative flex-1 py-3 px-4 text-center rounded-xl text-sm font-bold flex items-center justify-center gap-2 whitespace-nowrap transition-colors duration-200 cursor-pointer z-10 ${
              currentTab === 'historial' 
                ? 'text-white' 
                : 'text-slate-600 hover:text-green-700 hover:bg-green-50/50'
            }`}
          >
            {currentTab === 'historial' && (
              <motion.span
                layoutId="activeTab"
                className="absolute inset-0 bg-green-600 rounded-xl shadow-md -z-10"
                transition={{ type: "spring", stiffness: 320, damping: 25 }}
              />
            )}
            <Clock className="w-4 h-4" />
            Historial ({todasAtenciones.length})
          </button>
          <button 
            id="tab-estadisticas"
            onClick={() => setCurrentTab('estadisticas')} 
            className={`relative flex-1 py-3 px-4 text-center rounded-xl text-sm font-bold flex items-center justify-center gap-2 whitespace-nowrap transition-colors duration-200 cursor-pointer z-10 ${
              currentTab === 'estadisticas' 
                ? 'text-white' 
                : 'text-slate-600 hover:text-green-700 hover:bg-green-50/50'
            }`}
          >
            {currentTab === 'estadisticas' && (
              <motion.span
                layoutId="activeTab"
                className="absolute inset-0 bg-green-600 rounded-xl shadow-md -z-10"
                transition={{ type: "spring", stiffness: 320, damping: 25 }}
              />
            )}
            <TrendingUp className="w-4 h-4" />
            Estadísticas
          </button>
        </nav>

        {/* CONTENIDOS */}
        <div className="space-y-6">
          {/* TAB 1: REGISTRO */}
          {currentTab === 'registro' && (
            <motion.div 
              variants={containerVariants}
              initial="hidden"
              animate="visible"
              className="space-y-6"
            >
              <form onSubmit={handleFormSubmit} className="space-y-6">
                {/* Datos del Registro */}
                <motion.div variants={cardVariants} className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
                  <div className="flex items-center justify-between border-b pb-4 mb-4">
                    <h2 className="text-lg font-bold text-slate-800 flex items-center gap-2">
                      <Calendar className="w-5 h-5 text-green-600" />
                      Datos del Registro
                    </h2>
                    {editandoId && (
                      <span className="text-xs bg-amber-100 text-amber-800 px-3 py-1 rounded-full font-bold uppercase tracking-wider flex items-center gap-1">
                        <Edit className="w-3.5 h-3.5" />
                        Modo Edición
                      </span>
                    )}
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">N° Atención</label>
                      <input 
                        type="text" 
                        value={numAtencion}
                        onChange={(e) => setNumAtencion(e.target.value)}
                        className="w-full bg-slate-50 border border-slate-200 rounded-xl px-4 py-2 font-mono font-bold text-slate-700 focus:outline-none" 
                        placeholder="Correlativo"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Fecha</label>
                      <input 
                        type="date" 
                        required 
                        value={fecha}
                        onChange={(e) => setFecha(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 focus:outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Hora</label>
                      <input 
                        type="time" 
                        required 
                        value={hora}
                        onChange={(e) => setHora(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 focus:outline-none" 
                      />
                    </div>
                  </div>
                </motion.div>

                {/* Identificación del Trabajador */}
                <motion.div variants={cardVariants} className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
                  <h2 className="text-lg font-bold text-slate-800 border-b pb-4 mb-4 flex items-center gap-2">
                    <User className="w-5 h-5 text-green-600" />
                    Identificación del Trabajador
                  </h2>
                  <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Cédula</label>
                      <input 
                        type="text" 
                        placeholder="Ej. 12345678" 
                        required 
                        value={cedula}
                        onChange={(e) => setCedula(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Nombres</label>
                      <input 
                        type="text" 
                        required 
                        value={nombre}
                        onChange={(e) => setNombre(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Apellidos</label>
                      <input 
                        type="text" 
                        required 
                        value={apellido}
                        onChange={(e) => setApellido(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Paciente Nuevo</label>
                      <select 
                        value={nuevo}
                        onChange={(e) => setNuevo(e.target.value as 'Sí' | 'No')}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 bg-white"
                      >
                        <option value="Sí">Sí, primera vez</option>
                        <option value="No">No, recurrente</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Edad</label>
                      <input 
                        type="number" 
                        value={edad}
                        onChange={(e) => setEdad(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Sexo</label>
                      <select 
                        value={sexo}
                        onChange={(e) => setSexo(e.target.value as 'M' | 'F' | '')}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 bg-white"
                      >
                        <option value="">Seleccione</option>
                        <option value="M">Masculino</option>
                        <option value="F">Femenino</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Teléfono</label>
                      <input 
                        type="tel" 
                        value={telefono}
                        onChange={(e) => setTelefono(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Área / Cargo</label>
                      <input 
                        type="text" 
                        placeholder="Ej. Operaciones / Vaquero" 
                        value={ubicacion}
                        onChange={(e) => setUbicacion(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div className="md:col-span-4">
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Dirección / Residencia</label>
                      <input 
                        type="text" 
                        placeholder="Lugar de procedencia" 
                        value={residencia}
                        onChange={(e) => setResidencia(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                  </div>
                </motion.div>

                {/* Motivo y Profesional */}
                <motion.div variants={cardVariants} className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
                  <h2 className="text-lg font-bold text-slate-800 border-b pb-4 mb-4 flex items-center gap-2">
                    <UserCheck className="w-5 h-5 text-green-600" />
                    Motivo y Profesional
                  </h2>
                  <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-4">
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Profesional</label>
                      <select 
                        value={tipoProfesional}
                        onChange={(e) => setTipoProfesional(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 bg-white"
                      >
                        <option value="Médico Ocupacional">Médico Ocupacional</option>
                        <option value="Enfermero(a)">Enfermero(a)</option>
                        <option value="Paramédico">Paramédico</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Nombre del Profesional</label>
                      <input 
                        type="text" 
                        required 
                        value={nombreProfesional}
                        onChange={(e) => setNombreProfesional(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Especialidad</label>
                      <input 
                        type="text" 
                        placeholder="Ej. Medicina General / Ocupacional" 
                        value={especialidad}
                        onChange={(e) => setEspecialidad(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Tipo Consulta</label>
                      <select 
                        value={tipoConsulta}
                        onChange={(e) => setTipoConsulta(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 bg-white"
                      >
                        <option value="Primera vez">Primera vez</option>
                        <option value="Control">Control</option>
                        <option value="Emergencia">Emergencia</option>
                      </select>
                    </div>
                    <div className="md:col-span-2">
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1 text-red-600">Clasificación / Patología *</label>
                      <select 
                        required 
                        value={categoriaAtencion}
                        onChange={(e) => setCategoriaAtencion(e.target.value)}
                        className="w-full border-2 border-green-200 rounded-xl px-4 py-2 bg-green-50/50 font-bold text-green-900 focus:outline-none focus:ring-2 focus:ring-green-500"
                      >
                        <option value="">-- Seleccione --</option>
                        <option value="Síndrome Viral">Síndrome Viral</option>
                        <option value="Control de Presión Arterial">Control de Presión Arterial</option>
                        <option value="Heridas y Traumas Laborales">Heridas y Traumas Laborales</option>
                        <option value="Consulta General">Consulta General</option>
                        <option value="Sintomático Respiratorio">Sintomático Respiratorio</option>
                        <option value="Patología Digestiva">Patología Digestiva</option>
                        <option value="Osteomuscular">Osteomuscular</option>
                        <option value="Pre Vacacional">Pre Vacacional</option>
                        <option value="Post Vacacional">Post Vacacional</option>
                        <option value="Pre Empleo">Pre Empleo</option>
                        <option value="Otro">Otro</option>
                      </select>
                    </div>
                  </div>
                  <div className="mb-4">
                    <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Motivo / Síntomas</label>
                    <textarea 
                      rows={2} 
                      value={motivo}
                      onChange={(e) => setMotivo(e.target.value)}
                      className="w-full border border-slate-300 rounded-xl px-4 py-2 resize-none focus:ring-2 focus:ring-green-500 outline-none" 
                    />
                  </div>
                  <div className="bg-amber-50 rounded-2xl p-4 border border-amber-200">
                    <label className="block text-xs font-bold text-amber-800 uppercase mb-2">¿Evento relacionado al trabajo?</label>
                    <select 
                      value={tipoEvento}
                      onChange={(e) => setTipoEvento(e.target.value)}
                      className="w-full border border-amber-300 rounded-xl px-4 py-2 bg-white"
                    >
                      <option value="Enfermedad Común">No, enfermedad común</option>
                      <option value="Accidente Laboral">Sí, Accidente Laboral</option>
                      <option value="Incidente Laboral">Sí, Incidente Laboral</option>
                      <option value="Enfermedad Ocupacional">Sí, Enfermedad Ocupacional</option>
                    </select>
                    {tipoEvento !== 'Enfermedad Común' && (
                      <motion.div 
                        initial={{ opacity: 0, height: 0 }}
                        animate={{ opacity: 1, height: 'auto' }}
                        className="mt-3"
                      >
                        <label className="block text-xs font-bold text-amber-800 uppercase mb-1">Describa el evento</label>
                        <textarea 
                          rows={2} 
                          required
                          value={detalleEvento}
                          onChange={(e) => setDetalleEvento(e.target.value)}
                          className="w-full border border-amber-300 rounded-xl px-4 py-2 resize-none focus:ring-2 focus:ring-amber-500 outline-none" 
                        />
                      </motion.div>
                    )}
                  </div>
                </motion.div>

                {/* Signos Vitales */}
                <motion.div variants={cardVariants} className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
                  <h2 className="text-lg font-bold text-slate-800 border-b pb-4 mb-4 flex items-center gap-2">
                    <Activity className="w-5 h-5 text-green-600" />
                    Signos Vitales
                  </h2>
                  <div className="grid grid-cols-2 md:grid-cols-6 gap-4">
                    <div>
                      <label className="block text-[10px] font-bold text-slate-500 uppercase mb-1">P.A. (mmHg)</label>
                      <input 
                        type="text" 
                        placeholder="120/80" 
                        value={pa}
                        onChange={(e) => setPa(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-500 uppercase mb-1">Pulso (lpm)</label>
                      <input 
                        type="number" 
                        placeholder="72" 
                        value={pulso}
                        onChange={(e) => setPulso(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-500 uppercase mb-1">Temp (°C)</label>
                      <input 
                        type="number" 
                        step="0.1" 
                        placeholder="36.5" 
                        value={temp}
                        onChange={(e) => setTemp(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-500 uppercase mb-1">Sat O2 (%)</label>
                      <input 
                        type="number" 
                        placeholder="98" 
                        value={saturacion}
                        onChange={(e) => setSaturacion(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-500 uppercase mb-1">Peso (kg)</label>
                      <input 
                        type="number" 
                        step="0.1" 
                        placeholder="70" 
                        value={peso}
                        onChange={(e) => setPeso(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-[10px] font-bold text-slate-500 uppercase mb-1">Talla (m)</label>
                      <input 
                        type="number" 
                        step="0.01" 
                        placeholder="1.75" 
                        value={talla}
                        onChange={(e) => setTalla(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-3 py-2 text-sm focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                  </div>
                </motion.div>

                {/* Diagnóstico y Plan */}
                <motion.div variants={cardVariants} className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
                  <h2 className="text-lg font-bold text-slate-800 border-b pb-4 mb-4 flex items-center gap-2">
                    <FileText className="w-5 h-5 text-green-600" />
                    Diagnóstico y Plan
                  </h2>
                  <div className="space-y-4">
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Hallazgos Examen Físico</label>
                      <textarea 
                        rows={2} 
                        value={hallazgos}
                        onChange={(e) => setHallazgos(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 resize-none focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1 text-red-600">Diagnóstico Médico *</label>
                      <textarea 
                        required 
                        rows={2} 
                        value={diagnostico}
                        onChange={(e) => setDiagnostico(e.target.value)}
                        className="w-full border-2 border-slate-300 rounded-xl px-4 py-2 resize-none font-medium focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Tratamiento e Indicaciones</label>
                      <textarea 
                        rows={2} 
                        value={tratamiento}
                        onChange={(e) => setTratamiento(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 resize-none focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Exámenes Solicitados</label>
                      <input 
                        type="text" 
                        placeholder="Ej. Perfil 20, Rx de Tórax" 
                        value={examenes}
                        onChange={(e) => setExamenes(e.target.value)}
                        className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                      />
                    </div>
                  </div>
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mt-6">
                    <div className="p-4 bg-slate-50 rounded-2xl border border-slate-200">
                      <label className="block text-xs font-bold text-slate-700 uppercase mb-2">¿Reposo Médico?</label>
                      <div className="flex gap-6 mb-2">
                        <label className="flex items-center gap-2 font-semibold text-slate-700 cursor-pointer">
                          <input 
                            type="radio" 
                            name="reposo" 
                            value="No" 
                            checked={reposo === 'No'} 
                            onChange={() => setReposo('No')} 
                            className="accent-green-600" 
                          /> 
                          No
                        </label>
                        <label className="flex items-center gap-2 font-semibold text-slate-700 cursor-pointer">
                          <input 
                            type="radio" 
                            name="reposo" 
                            value="Sí" 
                            checked={reposo === 'Sí'} 
                            onChange={() => setReposo('Sí')} 
                            className="accent-green-600" 
                          /> 
                          Sí
                        </label>
                      </div>
                      {reposo === 'Sí' && (
                        <motion.div
                          initial={{ opacity: 0, scale: 0.95 }}
                          animate={{ opacity: 1, scale: 1 }}
                        >
                          <input 
                            type="number" 
                            placeholder="N° de Días de reposo" 
                            required
                            value={diasReposo}
                            onChange={(e) => setDiasReposo(e.target.value)}
                            className="w-full mt-3 border rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 bg-white outline-none" 
                          />
                        </motion.div>
                      )}
                    </div>
                    <div className="p-4 bg-slate-50 rounded-2xl border border-slate-200">
                      <label className="block text-xs font-bold text-slate-700 uppercase mb-2">Próximo Control</label>
                      <input 
                        type="date" 
                        value={proxControl}
                        onChange={(e) => setProxControl(e.target.value)}
                        className="w-full border rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 bg-white outline-none" 
                      />
                    </div>
                  </div>
                  <div className="mt-4">
                    <label className="block text-xs font-bold text-slate-500 uppercase mb-1">Observaciones Generales</label>
                    <input 
                      type="text" 
                      value={observaciones}
                      onChange={(e) => setObservaciones(e.target.value)}
                      className="w-full border border-slate-300 rounded-xl px-4 py-2 focus:ring-2 focus:ring-green-500 outline-none" 
                    />
                  </div>
                </motion.div>

                {/* Adjuntos */}
                <motion.div variants={cardVariants} className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
                  <h2 className="text-lg font-bold text-slate-800 border-b pb-4 mb-4 flex items-center gap-2">
                    <Upload className="w-5 h-5 text-green-600" />
                    Adjuntos Clínicos
                  </h2>
                  <div className="flex flex-col sm:flex-row items-start sm:items-center gap-4">
                    <label className="cursor-pointer bg-slate-100 hover:bg-slate-200 text-slate-600 font-bold py-2.5 px-4 rounded-xl text-sm transition flex items-center gap-2">
                      <Plus className="w-4 h-4 text-green-600" />
                      Subir Imágenes (Max 5)
                      <input 
                        type="file" 
                        ref={fileInputRef}
                        accept="image/jpeg, image/png" 
                        multiple 
                        className="hidden" 
                        onChange={handleImagenesSelect} 
                      />
                    </label>
                    <div className="flex gap-2 overflow-x-auto w-full py-1">
                      {imagenesTemp.map((item, idx) => (
                        <div key={idx} className="relative w-16 h-16 rounded-xl overflow-hidden border shadow-sm flex-shrink-0">
                          <img src={item.previewURL} className="w-full h-full object-cover" alt="Preview" />
                          <button 
                            type="button" 
                            onClick={() => removeImagenTemp(idx)}
                            className="absolute top-1 right-1 bg-red-600/95 hover:bg-red-700 text-white rounded-full w-5 h-5 flex items-center justify-center text-xs transition"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      ))}
                    </div>
                  </div>
                </motion.div>

                {/* Botones Guardado */}
                <div className="flex gap-4 sticky bottom-4 z-10 bg-white/95 backdrop-blur-md p-4 rounded-2xl shadow-xl border border-slate-200">
                  <button 
                    type="submit" 
                    className="flex-1 bg-green-600 hover:bg-green-700 text-white font-bold py-3.5 rounded-xl shadow-md hover:shadow-lg transition flex items-center justify-center gap-2 cursor-pointer"
                  >
                    <Database className="w-4 h-4" />
                    {editandoId ? 'Actualizar Registro' : 'Guardar Registro'}
                  </button>
                  {editandoId && (
                    <button 
                      type="button" 
                      onClick={cancelarEdicion} 
                      className="bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold py-3.5 px-6 rounded-xl transition cursor-pointer"
                    >
                      Cancelar Edición
                    </button>
                  )}
                </div>
              </form>

              {/* Resultado Panel */}
              {atencionActualParaImprimir && (
                <motion.div 
                  initial={{ opacity: 0, scale: 0.98 }}
                  animate={{ opacity: 1, scale: 1 }}
                  className="mt-8 bg-gradient-to-br from-green-50 to-emerald-50 rounded-3xl p-6 border border-green-200 shadow-sm relative overflow-hidden"
                >
                  <h3 className="text-xl font-bold text-green-900 mb-2 flex items-center gap-2">
                    <CheckCircle className="w-6 h-6 text-emerald-600" />
                    Registro Guardado Correctamente
                  </h3>
                  <div className="bg-white/80 backdrop-blur rounded-2xl p-4 shadow-inner mb-4">
                    <pre className="text-xs font-mono whitespace-pre-wrap text-slate-700 leading-relaxed">
                      {generarResumenTexto(atencionActualParaImprimir)}
                    </pre>
                  </div>
                  <div className="flex flex-wrap gap-2">
                    <button 
                      onClick={() => copiarAlPortapapeles(generarResumenTexto(atencionActualParaImprimir), atencionActualParaImprimir.numAtencion)} 
                      className="bg-white hover:bg-slate-50 border px-4 py-2 rounded-xl text-sm font-bold text-slate-700 transition flex items-center gap-1.5 cursor-pointer"
                    >
                      {copiedStates[atencionActualParaImprimir.numAtencion] ? <Check className="w-4 h-4 text-green-600" /> : <Copy className="w-4 h-4" />}
                      {copiedStates[atencionActualParaImprimir.numAtencion] ? 'Copiado!' : 'Copiar Detalle'}
                    </button>
                    <button 
                      onClick={() => compartirResumen(atencionActualParaImprimir)} 
                      className="bg-white hover:bg-slate-50 border px-4 py-2 rounded-xl text-sm font-bold text-slate-700 transition flex items-center gap-1.5 cursor-pointer"
                    >
                      <Share2 className="w-4 h-4" />
                      Compartir
                    </button>
                    <button 
                      onClick={() => setVistaPreviaAtencion(atencionActualParaImprimir)} 
                      className="bg-green-600 hover:bg-green-700 text-white px-5 py-2 rounded-xl text-sm font-bold transition shadow-sm flex items-center gap-1.5 cursor-pointer"
                    >
                      <Printer className="w-4 h-4" />
                      Imprimir Ficha
                    </button>
                  </div>
                </motion.div>
              )}
            </motion.div>
          )}

          {/* TAB 2: HISTORIAL */}
          {currentTab === 'historial' && (
            <motion.div 
              variants={containerVariants}
              initial="hidden"
              animate="visible"
              className="space-y-6"
            >
              <motion.div variants={cardVariants} className="bg-white p-5 rounded-3xl shadow-sm border border-slate-100">
                <div className="grid grid-cols-1 md:grid-cols-4 gap-3">
                  <div className="relative">
                    <input 
                      type="text" 
                      placeholder="Buscar por Nombre, Cédula..." 
                      value={filtroTexto}
                      onChange={(e) => setFiltroTexto(e.target.value)}
                      className="w-full border rounded-xl pl-9 pr-4 py-2 text-sm focus:ring-2 focus:ring-green-500 outline-none" 
                    />
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-3" />
                  </div>
                  <select 
                    value={filtroCategoria}
                    onChange={(e) => setFiltroCategoria(e.target.value)}
                    className="border rounded-xl px-4 py-2 text-sm bg-white"
                  >
                    <option value="">Todas las Patologías</option>
                    <option value="Síndrome Viral">Síndrome Viral</option>
                    <option value="Control de Presión Arterial">Control de Presión Arterial</option>
                    <option value="Heridas y Traumas Laborales">Heridas y Traumas Laborales</option>
                    <option value="Consulta General">Consulta General</option>
                    <option value="Sintomático Respiratorio">Sintomático Respiratorio</option>
                    <option value="Patología Digestiva">Patología Digestiva</option>
                    <option value="Osteomuscular">Osteomuscular</option>
                    <option value="Pre Vacacional">Pre Vacacional</option>
                    <option value="Post Vacacional">Post Vacacional</option>
                    <option value="Pre Empleo">Pre Empleo</option>
                    <option value="Otro">Otro</option>
                  </select>
                  <div className="flex gap-2">
                    <input 
                      type="date" 
                      value={filtroDesde}
                      onChange={(e) => setFiltroDesde(e.target.value)}
                      className="w-full border rounded-xl px-2 py-2 text-xs focus:ring-2 focus:ring-green-500 outline-none" 
                    />
                    <input 
                      type="date" 
                      value={filtroHasta}
                      onChange={(e) => setFiltroHasta(e.target.value)}
                      className="w-full border rounded-xl px-2 py-2 text-xs focus:ring-2 focus:ring-green-500 outline-none" 
                    />
                  </div>
                  <div className="flex gap-2">
                    <button 
                      onClick={limpiarFiltros} 
                      className="flex-1 bg-slate-100 hover:bg-slate-200 rounded-xl text-sm font-bold text-slate-700 transition cursor-pointer"
                    >
                      Limpiar
                    </button>
                    <button 
                      onClick={handleExportExcel} 
                      className="flex-1 bg-green-100 hover:bg-green-200 text-green-800 rounded-xl text-sm font-bold transition flex items-center justify-center gap-2 cursor-pointer"
                    >
                      <FileSpreadsheet className="w-4 h-4" />
                      Excel
                    </button>
                  </div>
                </div>
              </motion.div>

              <div className="flex justify-between items-center px-2">
                <span className="text-sm font-bold text-slate-600">
                  Atenciones Registradas: {atencionesFiltradas.length}
                </span>
              </div>

              <motion.div variants={containerVariants} className="space-y-3">
                {atencionesFiltradas.length === 0 ? (
                  <motion.div variants={cardVariants} className="text-center py-12 bg-white rounded-3xl border border-dashed border-slate-200">
                    <Search className="w-10 h-10 text-slate-300 mx-auto mb-3" />
                    <p className="text-sm text-slate-500 font-semibold">No se encontraron atenciones con los criterios aplicados.</p>
                  </motion.div>
                ) : (
                  atencionesFiltradas.map((at) => {
                    const reposoBadge = at.reposo === 'Sí' && (
                      <span className="bg-amber-100 text-amber-800 text-[10px] font-extrabold px-2.5 py-0.5 rounded-full flex items-center gap-1">
                        <Activity className="w-3 h-3" />
                        REPOSO: {at.diasReposo} DÍAS
                      </span>
                    );
                    const accidenteBadge = at.tipoEvento && at.tipoEvento !== 'Enfermedad Común' && (
                      <span className="bg-red-100 text-red-800 text-[10px] font-extrabold px-2.5 py-0.5 rounded-full flex items-center gap-1">
                        <AlertTriangle className="w-3 h-3" />
                        {at.tipoEvento.toUpperCase()}
                      </span>
                    );
                    const localBadge = at.id?.startsWith('local_') && (
                      <span className="bg-sky-100 text-sky-800 border border-sky-200 text-[10px] font-extrabold px-2.5 py-0.5 rounded-full flex items-center gap-1">
                        <CloudOff className="w-3 h-3" />
                        LOCAL (OFFLINE)
                      </span>
                    );

                    return (
                      <motion.div 
                        variants={cardVariants}
                        layout
                        key={at.id}
                        className="bg-white hover:bg-slate-50/50 border border-slate-100 rounded-2xl p-5 shadow-sm transition duration-150 flex flex-col md:flex-row justify-between gap-4"
                      >
                        <div className="flex-1">
                          <div className="flex items-center gap-2 flex-wrap mb-2">
                            <span className="text-xs font-mono font-bold text-slate-500 bg-slate-100 px-2 py-0.5 rounded">
                              {at.numAtencion}
                            </span>
                            <span className="text-xs font-bold text-green-700 bg-green-50 px-2.5 py-0.5 rounded-full">
                              {at.categoriaAtencion}
                            </span>
                            {reposoBadge}
                            {accidenteBadge}
                            {localBadge}
                          </div>
                          <h4 className="text-base font-bold text-slate-800 leading-tight">
                            {at.apellido}, {at.nombre} <span className="text-sm font-normal text-slate-500">(C.I. {at.cedula})</span>
                          </h4>
                          <p className="text-xs font-semibold text-slate-500 mt-1 flex items-center gap-3">
                            <span className="flex items-center gap-1">
                              <Stethoscope className="w-3.5 h-3.5 text-green-600" />
                              {at.nombreProfesional}
                            </span>
                            <span className="flex items-center gap-1">
                              <Calendar className="w-3.5 h-3.5 text-slate-400" />
                              {at.fecha} ({at.hora})
                            </span>
                          </p>
                          <p className="text-xs text-slate-600 mt-2 bg-slate-50 p-2.5 rounded-xl border border-slate-100 font-medium line-clamp-2">
                            <strong>Diag:</strong> {at.diagnostico}
                          </p>
                        </div>
                        <div className="flex items-center gap-1.5 self-end md:self-center">
                          <button 
                            onClick={() => setSelectedAtencionId(at.id || null)} 
                            className="bg-slate-100 hover:bg-slate-200 text-slate-700 px-3 py-2 rounded-xl text-xs font-bold transition flex items-center gap-1 cursor-pointer"
                          >
                            <FileText className="w-3.5 h-3.5" />
                            Ver Ficha
                          </button>
                          <button 
                            onClick={() => cargarParaEdicion(at)} 
                            className="bg-emerald-50 hover:bg-emerald-100 text-emerald-800 px-3 py-2 rounded-xl text-xs font-bold transition flex items-center gap-1 cursor-pointer"
                          >
                            <Edit className="w-3.5 h-3.5" />
                            Editar
                          </button>
                          <button 
                            onClick={() => abrirConfirmarEliminar(at.id || '')} 
                            className="bg-red-50 hover:bg-red-100 text-red-600 px-3 py-2 rounded-xl text-xs font-bold transition flex items-center cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </div>
                      </motion.div>
                    );
                  })
                )}
              </motion.div>

              {/* Detalle Historial Panel */}
              <AnimatePresence>
                {selectedAtencion && (
                  <motion.div 
                    initial={{ opacity: 0, height: 0 }}
                    animate={{ opacity: 1, height: 'auto' }}
                    exit={{ opacity: 0, height: 0 }}
                    className="mt-6 bg-slate-100/70 rounded-3xl p-6 border border-slate-200"
                  >
                    <div className="flex justify-between items-center mb-4 border-b pb-3">
                      <h3 className="font-bold text-slate-800 flex items-center gap-2">
                        <FileText className="w-5 h-5 text-green-600" />
                        Ficha Detallada de Atención
                      </h3>
                      <button 
                        onClick={() => setSelectedAtencionId(null)} 
                        className="text-slate-400 hover:text-red-500 transition cursor-pointer"
                      >
                        <X className="w-5 h-5" />
                      </button>
                    </div>
                    <pre className="bg-white border border-slate-200 rounded-2xl p-4 text-xs font-mono whitespace-pre-wrap mb-4 text-slate-700 leading-relaxed shadow-inner">
                      {generarResumenTexto(selectedAtencion)}
                    </pre>

                    {/* Adjuntos en el historial */}
                    {selectedAtencion.adjuntos && selectedAtencion.adjuntos.length > 0 && (
                      <div className="mb-4">
                        <h4 className="text-xs font-bold text-slate-500 uppercase mb-2">Documentos Adjuntos</h4>
                        <div className="flex flex-wrap gap-3">
                          {selectedAtencion.adjuntos.map((imgBase64, index) => (
                            <img 
                              key={index}
                              src={imgBase64} 
                              className="w-24 h-24 object-cover rounded-xl border shadow-sm cursor-pointer hover:scale-105 transition" 
                              onClick={() => {
                                const win = window.open();
                                win?.document.write(`<img src="${imgBase64}" style="max-width:100%; max-height:100vh; display:block; margin:auto;" />`);
                              }}
                            />
                          ))}
                        </div>
                      </div>
                    )}

                    <div className="flex gap-2">
                      <button 
                        onClick={() => copiarAlPortapapeles(generarResumenTexto(selectedAtencion), selectedAtencion.numAtencion)} 
                        className="bg-white hover:bg-slate-50 border px-4 py-2 rounded-xl text-sm font-bold text-slate-700 transition flex items-center gap-1.5 cursor-pointer"
                      >
                        {copiedStates[selectedAtencion.numAtencion] ? <Check className="w-4 h-4 text-green-600" /> : <Copy className="w-4 h-4" />}
                        {copiedStates[selectedAtencion.numAtencion] ? 'Copiado' : 'Copiar Resumen'}
                      </button>
                      <button 
                        onClick={() => setVistaPreviaAtencion(selectedAtencion)} 
                        className="bg-slate-800 hover:bg-slate-900 text-white px-5 py-2 rounded-xl text-sm font-bold transition shadow-sm flex items-center gap-1.5 cursor-pointer"
                      >
                        <Printer className="w-4 h-4" />
                        Imprimir
                      </button>
                    </div>
                  </motion.div>
                )}
              </AnimatePresence>
            </motion.div>
          )}

          {/* TAB 3: ESTADÍSTICAS */}
          {currentTab === 'estadisticas' && (
            <motion.div 
              variants={containerVariants}
              initial="hidden"
              animate="visible"
              className="space-y-6"
            >
              <motion.div variants={cardVariants} className="bg-white p-6 rounded-3xl shadow-sm border border-slate-100">
                <div className="flex flex-col md:flex-row justify-between items-center mb-6 gap-4 border-b pb-4">
                  <div>
                    <h2 className="text-xl font-bold flex items-center gap-2 text-slate-800">
                      <TrendingUp className="w-5 h-5 text-green-600 animate-pulse" />
                      Métricas Mensuales de Morbilidad y Salud Ocupacional
                    </h2>
                    <p className="text-xs text-slate-400 mt-1">Monitoreo dinámico del estado epidemiológico y laboral de Agropecuaria La Rosaliera</p>
                  </div>
                  <input 
                    type="month" 
                    value={mesSelector}
                    onChange={(e) => setMesSelector(e.target.value)}
                    className="border-2 border-green-200 rounded-xl px-4 py-2 font-bold bg-green-50/50 focus:outline-none focus:ring-2 focus:ring-green-500 text-green-900 shadow-xs cursor-pointer" 
                  />
                </div>

                <div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-8">
                  {/* Total Consultas Card */}
                  <motion.div 
                    variants={statCardVariants} 
                    className="bg-emerald-50/40 border border-emerald-100 p-5 rounded-2xl flex justify-between items-center shadow-xs cursor-default hover:bg-emerald-50/80 transition"
                  >
                    <div>
                      <p className="text-emerald-600 font-bold text-xs uppercase tracking-wider">Consultas Totales</p>
                      <h4 className="text-3xl font-black text-emerald-900 mt-1">{totalConsultas}</h4>
                      <p className="text-[10px] text-emerald-700/70 font-semibold mt-1">
                        {countNuevos} Nuevos • {countControles} Control
                      </p>
                    </div>
                    <div className="w-12 h-12 bg-emerald-100 rounded-2xl flex items-center justify-center text-emerald-600 shadow-xs">
                      <Stethoscope className="w-6 h-6" />
                    </div>
                  </motion.div>

                  {/* Siniestralidad Laboral Card */}
                  <motion.div 
                    variants={statCardVariants} 
                    className="bg-red-50/40 border border-red-100 p-5 rounded-2xl flex justify-between items-center shadow-xs cursor-default hover:bg-red-50/80 transition"
                  >
                    <div>
                      <p className="text-red-600 font-bold text-xs uppercase tracking-wider">Siniestralidad Laboral</p>
                      <h4 className="text-3xl font-black text-red-900 mt-1">{totalAccidentes}</h4>
                      <p className="text-[10px] text-red-700/70 font-semibold mt-1">
                        {totalConsultas > 0 ? ((totalAccidentes / totalConsultas) * 100).toFixed(1) : '0'}% de consultas totales
                      </p>
                    </div>
                    <div className="w-12 h-12 bg-red-100 rounded-2xl flex items-center justify-center text-red-600 shadow-xs animate-bounce-slow">
                      <AlertTriangle className="w-6 h-6" />
                    </div>
                  </motion.div>

                  {/* Reposos Médicos Card */}
                  <motion.div 
                    variants={statCardVariants} 
                    className="bg-amber-50/40 border border-amber-100 p-5 rounded-2xl flex justify-between items-center shadow-xs cursor-default hover:bg-amber-50/80 transition"
                  >
                    <div>
                      <p className="text-amber-600 font-bold text-xs uppercase tracking-wider">Días de Reposo</p>
                      <h4 className="text-3xl font-black text-amber-900 mt-1">{totalDiasReposo}</h4>
                      <p className="text-[10px] text-amber-700/70 font-semibold mt-1">Con indicación de descanso</p>
                    </div>
                    <div className="w-12 h-12 bg-amber-100 rounded-2xl flex items-center justify-center text-amber-600 shadow-xs">
                      <Activity className="w-6 h-6" />
                    </div>
                  </motion.div>

                  {/* Edad Promedio Card */}
                  <motion.div 
                    variants={statCardVariants} 
                    className="bg-indigo-50/40 border border-indigo-100 p-5 rounded-2xl flex justify-between items-center shadow-xs cursor-default hover:bg-indigo-50/80 transition"
                  >
                    <div>
                      <p className="text-indigo-600 font-bold text-xs uppercase tracking-wider">Edad Promedio</p>
                      <h4 className="text-3xl font-black text-indigo-900 mt-1">{edadPromedio > 0 ? `${edadPromedio} años` : 'N/D'}</h4>
                      <p className="text-[10px] text-indigo-700/70 font-semibold mt-1">
                        M: {countMasculino} • F: {countFemenino}
                      </p>
                    </div>
                    <div className="w-12 h-12 bg-indigo-100 rounded-2xl flex items-center justify-center text-indigo-600 shadow-xs">
                      <Users className="w-6 h-6" />
                    </div>
                  </motion.div>
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                  {/* Categorization Table */}
                  <div className="lg:col-span-8 border rounded-3xl overflow-hidden bg-white shadow-xs border-slate-200/60">
                    <div className="bg-slate-50 border-b p-4 flex justify-between items-center">
                      <h3 className="font-bold text-slate-700 text-sm flex items-center gap-2">
                        <FileSpreadsheet className="w-4 h-4 text-green-600" />
                        Distribución por Categorías de Morbilidad
                      </h3>
                      <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider">Pasa el cursor para ver desglose</span>
                    </div>
                    <table className="w-full text-left text-sm border-collapse">
                      <thead className="bg-slate-50/50 text-[11px] font-bold uppercase text-slate-400 border-b">
                        <tr>
                          <th className="p-4">Categoría de Atención</th>
                          <th className="p-4 text-center">Casos Registrados</th>
                          <th className="p-4 text-right">Proporción Porcentual</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-slate-700">
                        {categoriasOrdenadas.length === 0 ? (
                          <tr>
                            <td colSpan={3} className="p-8 text-center text-slate-400 font-semibold">
                              No hay atenciones registradas en el mes seleccionado.
                            </td>
                          </tr>
                        ) : (
                          categoriasOrdenadas.map(([catName, cant], i) => {
                            const porc = totalConsultas > 0 ? ((cant / totalConsultas) * 100).toFixed(1) : '0';
                            const isSelected = selectedCategory === catName;
                            return (
                              <tr 
                                key={i} 
                                className={`transition-all duration-200 border-l-4 ${
                                  isSelected 
                                    ? 'bg-green-50/70 border-green-600 font-semibold text-green-950 shadow-xs' 
                                    : 'hover:bg-slate-50/60 border-transparent'
                                }`}
                                onMouseEnter={() => setSelectedCategory(catName)}
                                onMouseLeave={() => setSelectedCategory(null)}
                              >
                                <td className="p-4 flex items-center gap-3">
                                  <span 
                                    className="w-3.5 h-3.5 rounded-full flex-shrink-0 border shadow-xs" 
                                    style={{ backgroundColor: CHART_COLORS[i % CHART_COLORS.length] }} 
                                  />
                                  <span>{catName}</span>
                                </td>
                                <td className="p-4 text-center font-bold text-slate-800">{cant}</td>
                                <td className="p-4 text-right font-black text-green-700">{porc}%</td>
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  </div>

                  {/* Beautiful Custom SVG Doughnut Chart with Hover Indicator */}
                  <div className="lg:col-span-4 bg-slate-50 rounded-3xl p-6 border border-slate-200/60 flex flex-col justify-between min-h-[420px] relative overflow-hidden shadow-inner">
                    <div>
                      <h4 className="text-xs font-bold text-slate-500 mb-1 text-center uppercase tracking-wider flex items-center justify-center gap-1.5">
                        <Activity className="w-4 h-4 text-green-600 animate-pulse" />
                        Distribución Visual
                      </h4>
                      <p className="text-[10px] text-slate-400 text-center">Interacción dinámica en tiempo real</p>
                    </div>

                    <div className="w-full flex-1 flex items-center justify-center min-h-[250px] relative">
                      {totalConsultas === 0 ? (
                        <div className="text-center text-slate-400 font-semibold py-8">
                          No hay casos registrados en este mes.
                        </div>
                      ) : (
                        <div className="relative w-56 h-56 flex items-center justify-center">
                          {/* Inner content overlay */}
                          <div className="absolute inset-0 flex flex-col items-center justify-center text-center p-6 z-10 pointer-events-none">
                            {(() => {
                              if (selectedCategory) {
                                const matched = categoriasOrdenadas.find(([name]) => name === selectedCategory);
                                const cant = matched ? matched[1] : 0;
                                const porc = totalConsultas > 0 ? ((cant / totalConsultas) * 100).toFixed(1) : '0';
                                return (
                                  <motion.div 
                                    initial={{ opacity: 0, scale: 0.95 }}
                                    animate={{ opacity: 1, scale: 1 }}
                                    className="max-w-[150px] flex flex-col items-center justify-center"
                                  >
                                    <p className="text-[9px] font-bold text-slate-400 uppercase tracking-wider truncate max-w-[130px]" title={selectedCategory}>
                                      {selectedCategory}
                                    </p>
                                    <p className="text-3xl font-black text-slate-800 mt-1">{cant}</p>
                                    <span className="inline-block bg-green-100 text-green-800 text-[9px] px-2.5 py-0.5 rounded-full font-bold mt-1 shadow-xs">
                                      {porc}% del total
                                    </span>
                                  </motion.div>
                                );
                              } else {
                                return (
                                  <motion.div 
                                    initial={{ opacity: 0 }}
                                    animate={{ opacity: 1 }}
                                    className="flex flex-col items-center justify-center"
                                  >
                                    <p className="text-[9px] font-bold text-slate-400 uppercase tracking-wider">
                                      Total Atendidos
                                    </p>
                                    <p className="text-4xl font-black text-green-950 mt-1">{totalConsultas}</p>
                                    <p className="text-[9px] text-slate-400 mt-1 font-semibold">Pasa el cursor</p>
                                  </motion.div>
                                );
                              }
                            })()}
                          </div>

                          <svg className="w-56 h-56 transform -rotate-90 relative z-0">
                            {/* Inner Circle Track */}
                            <circle
                              cx="112"
                              cy="112"
                              r="60"
                              fill="transparent"
                              stroke="#f1f5f9"
                              strokeWidth="12"
                            />
                            {(() => {
                              let cumulativePercent = 0;
                              const r = 60;
                              const c = 2 * Math.PI * r;
                              return categoriasOrdenadas.map(([catName, cant], idx) => {
                                const percent = cant / totalConsultas;
                                const strokeDashArray = `${percent * c} ${c}`;
                                const strokeDashOffset = `${-cumulativePercent * c}`;
                                cumulativePercent += percent;

                                const isSelected = selectedCategory === catName;
                                return (
                                  <circle
                                    key={idx}
                                    cx="112"
                                    cy="112"
                                    r="60"
                                    fill="transparent"
                                    stroke={CHART_COLORS[idx % CHART_COLORS.length]}
                                    strokeWidth={isSelected ? "18" : "12"}
                                    strokeDasharray={strokeDashArray}
                                    strokeDashoffset={strokeDashOffset}
                                    className="transition-all duration-300 cursor-pointer hover:stroke-[18px]"
                                    onMouseEnter={() => setSelectedCategory(catName)}
                                    onMouseLeave={() => setSelectedCategory(null)}
                                  />
                                );
                              });
                            })()}
                          </svg>
                        </div>
                      )}
                    </div>
                    <p className="text-[11px] text-slate-400 mt-2 text-center font-bold uppercase tracking-wider">
                      La Rosaliera • {mesSelector}
                    </p>
                  </div>
                </div>

                {/* ADVANCED PROFILE AND MEDICAL INSIGHTS SECTION */}
                {totalConsultas > 0 && (
                  <motion.div 
                    variants={containerVariants}
                    initial="hidden"
                    animate="visible"
                    className="grid grid-cols-1 md:grid-cols-3 gap-6 mt-8 pt-8 border-t border-slate-100"
                  >
                    {/* Demographics Profile Panel */}
                    <motion.div variants={cardVariants} className="bg-slate-50/40 p-5 rounded-3xl border border-slate-200/50 flex flex-col justify-between">
                      <div>
                        <h3 className="font-bold text-slate-700 text-xs uppercase tracking-wider mb-4 flex items-center gap-1.5">
                          <Users className="w-4 h-4 text-blue-500" />
                          Perfil Demográfico y Tipo Paciente
                        </h3>
                        
                        {/* Gender Split */}
                        <div className="space-y-3 mb-6">
                          <div className="flex justify-between text-xs font-semibold text-slate-500">
                            <span>Distribución por Sexo</span>
                            <span>M: {countMasculino} • F: {countFemenino}</span>
                          </div>
                          <div className="h-3.5 w-full bg-pink-100/50 rounded-full overflow-hidden flex shadow-xs border">
                            <div 
                              className="h-full bg-blue-500 transition-all duration-500" 
                              style={{ width: `${totalConsultas > 0 ? (countMasculino / totalConsultas) * 100 : 0}%` }}
                              title={`Masculino: ${countMasculino}`}
                            />
                            <div 
                              className="h-full bg-pink-400 transition-all duration-500" 
                              style={{ width: `${totalConsultas > 0 ? (countFemenino / totalConsultas) * 100 : 0}%` }}
                              title={`Femenino: ${countFemenino}`}
                            />
                          </div>
                        </div>

                        {/* Consultation frequency split */}
                        <div className="space-y-3">
                          <div className="flex justify-between text-xs font-semibold text-slate-500">
                            <span>Frecuencia de Admisión</span>
                            <span>{countNuevos} Nuevos • {countControles} Control</span>
                          </div>
                          <div className="h-3.5 w-full bg-emerald-100/50 rounded-full overflow-hidden flex shadow-xs border">
                            <div 
                              className="h-full bg-emerald-500 transition-all duration-500" 
                              style={{ width: `${totalConsultas > 0 ? (countNuevos / totalConsultas) * 100 : 0}%` }}
                              title={`Primera vez: ${countNuevos}`}
                            />
                            <div 
                              className="h-full bg-emerald-300 transition-all duration-500" 
                              style={{ width: `${totalConsultas > 0 ? (countControles / totalConsultas) * 100 : 0}%` }}
                              title={`Controles: ${countControles}`}
                            />
                          </div>
                        </div>
                      </div>

                      <div className="mt-6 pt-4 border-t border-slate-200/50 flex justify-between items-center text-xs text-slate-500">
                        <span>Edad Promedio Registrada</span>
                        <span className="font-bold text-slate-800 bg-slate-200/60 px-2.5 py-0.5 rounded-lg shadow-xs">{edadPromedio} años</span>
                      </div>
                    </motion.div>

                    {/* Vitals averages panel */}
                    <motion.div variants={cardVariants} className="bg-slate-50/40 p-5 rounded-3xl border border-slate-200/50 flex flex-col justify-between">
                      <div>
                        <h3 className="font-bold text-slate-700 text-xs uppercase tracking-wider mb-4 flex items-center gap-1.5">
                          <Heart className="w-4 h-4 text-red-500 animate-pulse" />
                          Monitoreo de Signos Vitales (Promedios)
                        </h3>

                        <div className="grid grid-cols-2 gap-3">
                          <div className="bg-white p-3 rounded-2xl border border-slate-200/40 flex items-center gap-2.5 shadow-xs">
                            <div className="w-8 h-8 bg-red-50 rounded-full flex items-center justify-center text-red-500 flex-shrink-0">
                              <Heart className="w-4 h-4" />
                            </div>
                            <div className="min-w-0">
                              <p className="text-[9px] font-bold text-slate-400 uppercase tracking-wider">Frec. Cardíaca</p>
                              <p className="text-xs font-black text-slate-800 mt-0.5 truncate">{promedioPulso > 0 ? `${promedioPulso} lpm` : 'N/D'}</p>
                            </div>
                          </div>

                          <div className="bg-white p-3 rounded-2xl border border-slate-200/40 flex items-center gap-2.5 shadow-xs">
                            <div className="w-8 h-8 bg-amber-50 rounded-full flex items-center justify-center text-amber-500 flex-shrink-0">
                              <Thermometer className="w-4 h-4" />
                            </div>
                            <div className="min-w-0">
                              <p className="text-[9px] font-bold text-slate-400 uppercase tracking-wider">Temperatura</p>
                              <p className="text-xs font-black text-slate-800 mt-0.5 truncate">{promedioTemp !== '0' ? `${promedioTemp} °C` : 'N/D'}</p>
                            </div>
                          </div>

                          <div className="bg-white p-3 rounded-2xl border border-slate-200/40 flex items-center gap-2.5 shadow-xs">
                            <div className="w-8 h-8 bg-blue-50 rounded-full flex items-center justify-center text-blue-500 flex-shrink-0">
                              <Droplet className="w-4 h-4" />
                            </div>
                            <div className="min-w-0">
                              <p className="text-[9px] font-bold text-slate-400 uppercase tracking-wider">Saturación O₂</p>
                              <p className="text-xs font-black text-slate-800 mt-0.5 truncate">{promedioSaturacion > 0 ? `${promedioSaturacion}%` : 'N/D'}</p>
                            </div>
                          </div>

                          <div className="bg-white p-3 rounded-2xl border border-slate-200/40 flex items-center gap-2.5 shadow-xs">
                            <div className="w-8 h-8 bg-purple-50 rounded-full flex items-center justify-center text-purple-500 flex-shrink-0">
                              <Activity className="w-4 h-4" />
                            </div>
                            <div className="min-w-0">
                              <p className="text-[9px] font-bold text-slate-400 uppercase tracking-wider">P. Arterial</p>
                              <p className="text-xs font-black text-slate-800 mt-0.5 truncate">{promedioPA || 'N/D'}</p>
                            </div>
                          </div>
                        </div>
                      </div>

                      <div className="mt-4 text-[10px] text-slate-400 text-center italic">
                        Valores calculados de signos vitales tomados en triaje.
                      </div>
                    </motion.div>

                    {/* Top Diagnoses & Areas */}
                    <motion.div variants={cardVariants} className="bg-slate-50/40 p-5 rounded-3xl border border-slate-200/50 flex flex-col justify-between">
                      <div>
                        <h3 className="font-bold text-slate-700 text-xs uppercase tracking-wider mb-4 flex items-center gap-1.5">
                          <Award className="w-4 h-4 text-amber-500" />
                          Rankings Clínicos y Laborales
                        </h3>

                        {/* Top Diagnoses */}
                        <div className="mb-4">
                          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-2">Diagnósticos Recurrentes</p>
                          <div className="space-y-1.5">
                            {topDiagnosticos.length === 0 ? (
                              <p className="text-xs text-slate-400 italic">No hay diagnósticos especificados</p>
                            ) : (
                              topDiagnosticos.slice(0, 3).map((diag, i) => {
                                const rankColors = ['bg-red-500', 'bg-orange-400', 'bg-yellow-400'];
                                return (
                                  <div key={i} className="flex items-center justify-between text-xs">
                                    <div className="flex items-center gap-1.5 min-w-0">
                                      <span className={`w-4 h-4 rounded-full flex items-center justify-center text-[9px] font-bold text-white flex-shrink-0 ${rankColors[i]}`}>
                                        {i + 1}
                                      </span>
                                      <span className="text-slate-700 font-semibold truncate" title={diag.name}>
                                        {diag.name}
                                      </span>
                                    </div>
                                    <span className="font-bold text-slate-900 bg-slate-100 px-1.5 py-0.5 rounded-sm flex-shrink-0">
                                      {diag.count}
                                    </span>
                                  </div>
                                );
                              })
                            )}
                          </div>
                        </div>

                        {/* Top Areas */}
                        <div>
                          <p className="text-[10px] font-bold text-slate-400 uppercase tracking-wider mb-2">Áreas de Mayor Demanda</p>
                          <div className="space-y-1.5">
                            {areasOrdenadas.length === 0 ? (
                              <p className="text-xs text-slate-400 italic">No hay áreas especificadas</p>
                            ) : (
                              areasOrdenadas.slice(0, 3).map(([area, cant], i) => {
                                const areaColors = ['bg-blue-500', 'bg-teal-500', 'bg-indigo-500'];
                                return (
                                  <div key={i} className="flex items-center justify-between text-xs">
                                    <div className="flex items-center gap-1.5 min-w-0">
                                      <span className={`w-1.5 h-1.5 rounded-full flex-shrink-0 ${areaColors[i]}`} />
                                      <span className="text-slate-700 font-semibold truncate" title={area}>
                                        {area}
                                      </span>
                                    </div>
                                    <span className="font-bold text-slate-900 bg-slate-100 px-1.5 py-0.5 rounded-sm flex-shrink-0">
                                      {cant}
                                    </span>
                                  </div>
                                );
                              })
                            )}
                          </div>
                        </div>
                      </div>
                    </motion.div>
                  </motion.div>
                )}
              </motion.div>
            </motion.div>
          )}
        </div>

        {/* PIE DE PÁGINA DISCRETO */}
        <footer className="mt-12 border-t border-slate-200 pt-6 text-center text-[11px] text-slate-400 tracking-wider">
          <p>&copy; 2026 Agropecuaria La Rosaliera &bull; Servicio de Salud Ocupacional &bull; Diseñado por <span className="font-bold hover:text-green-600 transition cursor-default">JJ Designs</span></p>
        </footer>
      </div>

      {/* Print area */}
      <div id="printArea" className="hidden"></div>

      {/* Safe Modal Eliminar */}
      <AnimatePresence>
        {idAEliminar && (
          <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-50 flex items-center justify-center p-4">
            <motion.div 
              initial={{ scale: 0.95, opacity: 0 }}
              animate={{ scale: 1, opacity: 1 }}
              exit={{ scale: 0.95, opacity: 0 }}
              className="bg-white rounded-3xl p-6 max-w-sm w-full shadow-2xl border border-slate-100"
            >
              <div className="w-16 h-16 bg-red-100 text-red-600 rounded-full flex items-center justify-center text-3xl mx-auto mb-4">
                <Trash2 className="w-8 h-8" />
              </div>
              <h3 className="text-xl font-bold text-center mb-2 text-slate-800">¿Eliminar Registro?</h3>
              <p className="text-sm text-center text-slate-500 mb-6">Esta acción es permanente e irreversible en la base de datos de la nube.</p>
              <div className="flex gap-3">
                <button 
                  onClick={() => setIdAEliminar(null)} 
                  className="flex-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl py-3 font-bold transition cursor-pointer"
                >
                  Cancelar
                </button>
                <button 
                  onClick={ejecutarEliminacion} 
                  className="flex-1 bg-red-600 hover:bg-red-700 text-white rounded-xl py-3 font-bold transition cursor-pointer"
                >
                  Eliminar
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      {/* Vista Previa de Impresión Profesional */}
      <AnimatePresence>
        {vistaPreviaAtencion && (
          <div className="fixed inset-0 bg-slate-950/70 backdrop-blur-md z-50 flex items-center justify-center p-4 overflow-y-auto">
            <motion.div 
              initial={{ scale: 0.95, opacity: 0, y: 15 }}
              animate={{ scale: 1, opacity: 1, y: 0 }}
              exit={{ scale: 0.95, opacity: 0, y: 15 }}
              className="bg-white rounded-3xl max-w-4xl w-full shadow-2xl border border-slate-200/50 my-8 overflow-hidden flex flex-col max-h-[90vh]"
            >
              {/* Encabezado del Modal */}
              <div className="bg-slate-900 px-6 py-4 flex items-center justify-between text-white flex-shrink-0">
                <div className="flex items-center gap-2.5">
                  <Printer className="w-5 h-5 text-emerald-400" />
                  <div>
                    <h3 className="font-bold text-base leading-none">Previsualización del Documento de Impresión</h3>
                    <p className="text-[10px] text-slate-400 mt-1 uppercase tracking-wider font-semibold">Empresa Agropecuaria La Rosaliera &bull; Ficha Médica</p>
                  </div>
                </div>
                <button 
                  onClick={() => setVistaPreviaAtencion(null)}
                  className="text-slate-400 hover:text-white bg-slate-800/80 hover:bg-slate-800 p-2 rounded-xl transition cursor-pointer"
                  title="Cerrar Previsualización"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>

              {/* Botones de Control Superiores */}
              <div className="bg-slate-50 border-b border-slate-200/60 px-6 py-3 flex flex-wrap gap-2 items-center justify-between flex-shrink-0">
                <span className="text-xs font-bold text-slate-500">
                  Formato de Impresión Ocupacional Oficial
                </span>
                <div className="flex gap-2">
                  <button 
                    onClick={() => {
                      copiarAlPortapapeles(generarResumenTexto(vistaPreviaAtencion), vistaPreviaAtencion.numAtencion);
                    }}
                    className="bg-white hover:bg-slate-100 border border-slate-300 text-slate-700 font-bold py-1.5 px-3.5 rounded-xl text-xs transition flex items-center gap-1.5 cursor-pointer shadow-xs"
                  >
                    {copiedStates[vistaPreviaAtencion.numAtencion] ? <Check className="w-3.5 h-3.5 text-green-600" /> : <Copy className="w-3.5 h-3.5" />}
                    {copiedStates[vistaPreviaAtencion.numAtencion] ? '¡Copiado!' : 'Copiar Resumen'}
                  </button>
                  <a 
                    href={printBlobUrl || '#'}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="bg-green-600 hover:bg-green-700 text-white font-bold py-1.5 px-4 rounded-xl text-xs transition flex items-center gap-1.5 cursor-pointer shadow-md shadow-green-600/10 decoration-none no-underline"
                  >
                    <Printer className="w-3.5 h-3.5" />
                    Enviar a Imprimir / Guardar PDF
                  </a>
                </div>
              </div>

              {/* Contenedor del documento (Scrollable) */}
              <div className="p-6 md:p-8 overflow-y-auto bg-slate-100/50 flex-1 flex justify-center">
                <div 
                  className="bg-white shadow-lg border border-slate-200/80 p-6 md:p-10 rounded-xl w-full max-w-[800px] text-left"
                  style={{ minHeight: '842px' }}
                  dangerouslySetInnerHTML={{ __html: generarFichaImpresionHTML(vistaPreviaAtencion) }}
                />
              </div>

              {/* Pie del modal */}
              <div className="bg-slate-50 border-t border-slate-200/80 px-6 py-3 flex justify-end gap-3 flex-shrink-0">
                <button 
                  onClick={() => setVistaPreviaAtencion(null)}
                  className="bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold py-2 px-5 rounded-xl text-xs transition cursor-pointer"
                >
                  Cerrar Vista Previa
                </button>
                <a 
                  href={printBlobUrl || '#'}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="bg-green-600 hover:bg-green-700 text-white font-bold py-2 px-6 rounded-xl text-xs transition flex items-center gap-1.5 cursor-pointer shadow-md shadow-green-600/10 decoration-none no-underline"
                >
                  <Printer className="w-4 h-4" />
                  Imprimir Documento
                </a>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}
