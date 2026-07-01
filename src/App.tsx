import React, { useState, useEffect, useRef } from 'react';
import { createClient } from '@supabase/supabase-js';
import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import {
  CreditCard,
  CheckCircle2,
  AlertTriangle,
  Copy,
  Check,
  LogOut,
  Upload,
  Trash2,
  Search,
  User,
  Shield,
  Loader2,
  Calendar,
  DollarSign,
  Smartphone,
  BookOpen,
  Download,
  X,
  FileSpreadsheet,
  Activity,
  Plus,
  RefreshCw,
  ExternalLink,
  QrCode,
  Calculator,
  Percent,
  Coins,
  Camera
} from 'lucide-react';
import { UserProfile, Pago, SystemLog } from './types';
import { PagoYaLogo } from './components/PagoYaLogo';
import jsQR from 'jsqr';
import { parsePagoMovilQr, generatePagoMovilQrString } from './utils/qrParser';

// Supabase Configuration
const supabaseUrl = 'https://rmmyvqzrfbgnmjvyitso.supabase.co';
const supabaseAnonKey = 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InJtbXl2cXpyZmJnbm1qdnlpdHNvIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODI3MjAwMTAsImV4cCI6MjA5ODI5NjAxMH0.iw-iL0JP3pmJEW9f790ozyykjJyVwNCudNuqbf7kSeo';

// Create Supabase client
const supabase = createClient(supabaseUrl, supabaseAnonKey, {
  auth: {
    autoRefreshToken: true,
    persistSession: true,
    detectSessionInUrl: true
  }
});

export default function App() {
  // Navigation & Screen Control
  const [currentView, setCurrentView] = useState<'deudor' | 'auth' | 'dashboard'>('auth');
  const [dbStatus, setDbStatus] = useState<{ status: 'connecting' | 'connected' | 'error'; text: string }>({
    status: 'connecting',
    text: 'Conectando...'
  });

  // Query Parameters
  const [merchantUserId, setMerchantUserId] = useState<string | null>(null);
  const [pagoIdFromUrl, setPagoIdFromUrl] = useState<string | null>(null);

  // Merchant Information (for deudor view)
  const [merchantProfile, setMerchantProfile] = useState<UserProfile | null>(null);
  const [isLinkUsed, setIsLinkUsed] = useState(false);

  // Authentication state
  const [isRegisterMode, setIsRegisterMode] = useState(false);
  const [authEmail, setAuthEmail] = useState('');
  const [authPassword, setAuthPassword] = useState('');
  const [authName, setAuthName] = useState('');
  const [authLoading, setAuthLoading] = useState(false);

  // Active Merchant Session
  const [sessionUser, setSessionUser] = useState<any>(null);
  const [userProfile, setUserProfile] = useState<UserProfile | null>(null);
  const [dashboardTab, setDashboardTab] = useState<'cobros' | 'perfil' | 'admin'>('cobros');

  // Copy success indicator states
  const [copiedStates, setCopiedStates] = useState<{ [key: string]: boolean }>({});

  // Client (Deudor) Form Data
  const [clientName, setClientName] = useState('');
  const [clientConcept, setClientConcept] = useState('');
  const [clientMonto, setClientMonto] = useState('');
  const [clientReferencia, setClientReferencia] = useState('');
  const [clientFile, setClientFile] = useState<File | null>(null);
  const [clientPreviewUrl, setClientPreviewUrl] = useState<string | null>(null);
  const [isSubmittingPago, setIsSubmittingPago] = useState(false);

  // Toast Notification
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'error' | 'warning' | 'info' } | null>(null);

  // Modals
  const [showConfirmModal, setShowConfirmModal] = useState(false);
  const [confirmPagoData, setConfirmPagoData] = useState<any>(null);
  const [showDetailModal, setShowDetailModal] = useState(false);
  const [selectedPagoDetail, setSelectedPagoDetail] = useState<any>(null);
  const [isDeletingPago, setIsDeletingPago] = useState(false);
  const [showDeleteConfirm, setShowDeleteConfirm] = useState(false);

  // Dashboard Data caches
  const [pagosList, setPagosList] = useState<Pago[]>([]);
  const [isPagosLoading, setIsPagosLoading] = useState(false);
  const [shareLinkInput, setShareLinkInput] = useState('');

  // Admin section states
  const [adminStats, setAdminStats] = useState({ totalComercios: 0, totalPagos: 0, pagosHoy: 0 });
  const [adminComercios, setAdminComercios] = useState<UserProfile[]>([]);
  const [adminLogs, setAdminLogs] = useState<SystemLog[]>([]);
  const [isAdminLoading, setIsAdminLoading] = useState(false);
  const [showActivateMerchantForm, setShowActivateMerchantForm] = useState(false);
  const [merchantIdToActivate, setMerchantIdToActivate] = useState('');

  // Profile configuration form (merchant view)
  const [perfName, setPerfName] = useState('');
  const [perfBanco, setPerfBanco] = useState('');
  const [perfTelefono, setPerfTelefono] = useState('');
  const [perfCedula, setPerfCedula] = useState('');
  const [isSavingProfile, setIsSavingProfile] = useState(false);

  // File Upload drag/drop state
  const [dragActive, setDragActive] = useState(false);

  // New features: QR Code and Calculator states
  const [showQrModal, setShowQrModal] = useState(false);
  const [qrCodeData, setQrCodeData] = useState('');
  const [showConverter, setShowConverter] = useState(false);
  const [converterTab, setConverterTab] = useState<'usd' | 'calc'>('usd');
  const [convUsd, setConvUsd] = useState('');
  const [convRate, setConvRate] = useState('40.00'); // Default rate for USD to Bs
  const [calcDisplay, setCalcDisplay] = useState('');
  const [bcvRates, setBcvRates] = useState<{ usd: number; eur: number; updatedAt: string } | null>(null);

  // QR Importer/Scanner states and refs
  const [showQrImporter, setShowQrImporter] = useState(false);
  const [qrScanError, setQrScanError] = useState('');
  const [showCameraScannerModal, setShowCameraScannerModal] = useState(false);
  const [isCameraLoading, setIsCameraLoading] = useState(false);

  const videoRef = useRef<HTMLVideoElement | null>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const scanIntervalRef = useRef<any>(null);

  // Toast helper
  const triggerToast = (message: string, type: 'success' | 'error' | 'warning' | 'info' = 'info') => {
    setToast({ message, type });
  };

  // Close toast automatically
  useEffect(() => {
    if (toast) {
      const timer = setTimeout(() => {
        setToast(null);
      }, 4000);
      return () => clearTimeout(timer);
    }
  }, [toast]);

  // Fetch real-time BCV exchange rates on load and periodically
  useEffect(() => {
    const fetchRates = async () => {
      try {
        const res = await fetch('/api/bcv-rates');
        if (res.ok) {
          const data = await res.json();
          setBcvRates(data);
          if (data && data.usd) {
            setConvRate(data.usd.toString());
          }
        }
      } catch (err) {
        console.error("Error fetching BCV rates:", err);
      }
    };
    fetchRates();
    const interval = setInterval(fetchRates, 5 * 60 * 1000); // 5 minutes
    return () => clearInterval(interval);
  }, []);

  // Initial connection & route check
  useEffect(() => {
    const handleInit = async () => {
      try {
        setDbStatus({ status: 'connected', text: '✅ Conectado' });
        
        // Parse Query parameters
        const urlParams = new URLSearchParams(window.location.search);
        const merchant = urlParams.get('merchant');
        const pago_id = urlParams.get('pago_id');

        // Extract merchant details from URL parameters as fallback (bypasses RLS)
        const urlName = urlParams.get('name');
        const urlBanco = urlParams.get('banco');
        const urlTelefono = urlParams.get('telefono');
        const urlCedula = urlParams.get('cedula');

        if (merchant) {
          setMerchantUserId(merchant);
          setCurrentView('deudor');

          if (urlName || urlBanco || urlTelefono || urlCedula) {
            setMerchantProfile({
              id: merchant,
              full_name: urlName || 'Comercio Registrado',
              banco: urlBanco || '',
              telefono: urlTelefono || '',
              cedula: urlCedula || '',
              rol: 'comerciante',
              activo: true,
              created_at: ''
            });
          }

          if (pago_id) {
            setPagoIdFromUrl(pago_id);
            checkIfLinkUsed(pago_id);
          }
          fetchMerchantDetails(merchant);
        } else {
          checkActiveSession();
        }
      } catch (e) {
        console.error("Supabase connect failed:", e);
        setDbStatus({ status: 'error', text: '❌ Error de conexión' });
        triggerToast("Error de conexión al servidor", "error");
      }
    };

    handleInit();

    // Setup network status listeners
    const goOnline = () => {
      setDbStatus({ status: 'connected', text: '📶 Conectado' });
      triggerToast("Conexión de red restablecida", "success");
    };
    const goOffline = () => {
      setDbStatus({ status: 'error', text: '⚠️ Sin conexión' });
      triggerToast("Se perdió la conexión a internet", "error");
    };

    window.addEventListener('online', goOnline);
    window.addEventListener('offline', goOffline);

    return () => {
      window.removeEventListener('online', goOnline);
      window.removeEventListener('offline', goOffline);
    };
  }, []);

  // Check link uniqueness
  const checkIfLinkUsed = async (pagoId: string) => {
    try {
      const { data, error } = await supabase
        .from('pagos')
        .select('id')
        .eq('pago_id', pagoId)
        .maybeSingle();

      if (data) {
        setIsLinkUsed(true);
        triggerToast("Este enlace de cobro ya fue utilizado", "warning");
      }
    } catch (e) {
      console.log("Check link status error:", e);
    }
  };

  // Get merchant profile for client view
  const fetchMerchantDetails = async (uid: string) => {
    try {
      const { data, error } = await supabase
        .from('profiles')
        .select('*')
        .eq('id', uid)
        .maybeSingle();

      if (error || !data) {
        console.log("Merchant profile not found or read-restricted via RLS. Falling back to URL parameters.");
        return;
      }
      setMerchantProfile(data);
    } catch (err) {
      console.error("Error loading merchant details from DB:", err);
    }
  };

  // Check logged in user
  const checkActiveSession = async () => {
    try {
      const { data: { session } } = await supabase.auth.getSession();
      if (session && session.user) {
        setSessionUser(session.user);
        await loadUserProfile(session.user);
        setCurrentView('dashboard');
      } else {
        setCurrentView('auth');
      }
    } catch (e) {
      setCurrentView('auth');
    }
  };

  // Get profile data & role
  const loadUserProfile = async (user: any) => {
    try {
      const { data, error } = await supabase
        .from('profiles')
        .select('*')
        .eq('id', user.id)
        .maybeSingle();

      if (data) {
        setUserProfile(data);
        setPerfName(data.full_name || '');
        setPerfBanco(data.banco || '');
        setPerfTelefono(data.telefono || '');
        setPerfCedula(data.cedula || '');

        // Generate sharing link
        const currentCleanUrl = window.location.href.split('?')[0];
        const randomPagoId = crypto.randomUUID ? crypto.randomUUID() : Date.now().toString();
        const params = new URLSearchParams({
          merchant: user.id,
          pago_id: randomPagoId,
          name: data.full_name || '',
          banco: data.banco || '',
          telefono: data.telefono || '',
          cedula: data.cedula || ''
        });
        setShareLinkInput(`${currentCleanUrl}?${params.toString()}`);

        // Load payments feed
        fetchMerchantPayments(user.id);
      }
    } catch (e) {
      console.error("Error reading profile:", e);
    }
  };

  // Fetch payments for current merchant
  const fetchMerchantPayments = async (uid: string) => {
    setIsPagosLoading(true);
    try {
      const { data, error } = await supabase
        .from('pagos')
        .select('*')
        .eq('user_id', uid)
        .order('fecha_registro', { ascending: false });

      if (error) throw error;
      setPagosList(data || []);
    } catch (e: any) {
      console.error("Error retrieving payments:", e);
      triggerToast("Error al cargar el historial de pagos", "error");
    } finally {
      setIsPagosLoading(false);
    }
  };

  // Copy utility
  const copyToClipboard = (text: string, key: string) => {
    navigator.clipboard.writeText(text).then(() => {
      setCopiedStates(prev => ({ ...prev, [key]: true }));
      triggerToast("✅ Copiado exitosamente", "success");
      setTimeout(() => {
        setCopiedStates(prev => ({ ...prev, [key]: false }));
      }, 2000);
    }).catch(() => {
      triggerToast("⚠️ No se pudo copiar automáticamente", "warning");
    });
  };

  // Calculator engine helper
  const handleCalcBtn = (value: string) => {
    if (value === 'C') {
      setCalcDisplay('');
    } else if (value === 'back') {
      setCalcDisplay(prev => prev.slice(0, -1));
    } else if (value === '=') {
      try {
        const sanitized = calcDisplay.replace(/[^0-9+\-*/.]/g, '');
        if (!sanitized) return;
        // eslint-disable-next-line no-eval
        const result = eval(sanitized);
        if (result !== undefined && !isNaN(result)) {
          setCalcDisplay(Number(result.toFixed(2)).toString());
        }
      } catch (err) {
        setCalcDisplay('Error');
      }
    } else {
      if (calcDisplay === 'Error') {
        setCalcDisplay(value);
      } else {
        setCalcDisplay(prev => prev + value);
      }
    }
  };

  // Helper to apply conversions directly to the active amount field
  const applyConvertedAmount = (amount: string) => {
    if (!amount || isNaN(parseFloat(amount))) {
      triggerToast("⚠️ Ingresa un monto numérico válido", "warning");
      return;
    }
    setClientMonto(parseFloat(amount).toFixed(2));
    triggerToast(`💰 Monto de ${parseFloat(amount).toFixed(2)} Bs aplicado correctamente`, "success");
    setShowConverter(false);
  };

  // Auth Submit Action
  const handleAuthSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!authEmail.trim() || !authPassword.trim()) {
      triggerToast("⚠️ Completa todos los campos del formulario", "warning");
      return;
    }
    if (isRegisterMode && !authName.trim()) {
      triggerToast("⚠️ Ingresa el nombre de tu empresa", "warning");
      return;
    }

    setAuthLoading(true);
    try {
      if (isRegisterMode) {
        const { data, error } = await supabase.auth.signUp({
          email: authEmail,
          password: authPassword,
          options: {
            data: { full_name: authName }
          }
        });

        if (error) throw error;
        if (data && data.user) {
          // Upsert profile
          await supabase.from('profiles').upsert({
            id: data.user.id,
            full_name: authName,
            rol: 'comerciante',
            activo: true,
            created_at: new Date().toISOString()
          });

          triggerToast("✅ ¡Registro exitoso! Por favor inicia sesión", "success");
          setIsRegisterMode(false);
          setAuthPassword('');
        }
      } else {
        const { data, error } = await supabase.auth.signInWithPassword({
          email: authEmail,
          password: authPassword
        });

        if (error) throw error;
        if (data && data.user) {
          setSessionUser(data.user);
          await loadUserProfile(data.user);
          setCurrentView('dashboard');
          triggerToast(`✅ Sesión iniciada correctamente`, "success");
        }
      }
    } catch (err: any) {
      let msg = err.message || "Error de autenticación";
      if (msg.includes('email not confirmed')) {
        msg = "📧 Revisa tu correo para confirmar tu cuenta.";
      } else if (msg.includes('Invalid login credentials')) {
        msg = "🔐 Credenciales inválidas. Verifica tu correo y contraseña.";
      } else if (msg.includes('User already registered')) {
        msg = "👤 Este correo ya se encuentra registrado.";
      }
      triggerToast("❌ " + msg, "error");
    } finally {
      setAuthLoading(false);
    }
  };

  // Logout
  const handleLogout = async () => {
    await supabase.auth.signOut();
    setSessionUser(null);
    setUserProfile(null);
    setAuthPassword('');
    setCurrentView('auth');
    triggerToast("👋 Sesión cerrada correctamente", "info");
  };

  // Generate new dynamic single use link
  const handleRegenerateLink = () => {
    if (!sessionUser) return;
    const currentCleanUrl = window.location.href.split('?')[0];
    const randomPagoId = crypto.randomUUID ? crypto.randomUUID() : Date.now().toString() + Math.random().toString(36).substring(2, 7);
    const params = new URLSearchParams({
      merchant: sessionUser.id,
      pago_id: randomPagoId,
      name: userProfile?.full_name || perfName || '',
      banco: userProfile?.banco || perfBanco || '',
      telefono: userProfile?.telefono || perfTelefono || '',
      cedula: userProfile?.cedula || perfCedula || ''
    });
    setShareLinkInput(`${currentCleanUrl}?${params.toString()}`);
    triggerToast("🔄 Nuevo enlace de cobro de un solo uso generado", "success");
  };

  // --- QR CODE SCAN & UPLOAD HELPERS FOR PROFILE SETUP ---

  // Stop camera streaming and clean up
  const stopCameraScanning = () => {
    if (scanIntervalRef.current) {
      clearInterval(scanIntervalRef.current);
      scanIntervalRef.current = null;
    }
    if (streamRef.current) {
      streamRef.current.getTracks().forEach(track => track.stop());
      streamRef.current = null;
    }
    setShowCameraScannerModal(false);
    setIsCameraLoading(false);
  };

  // Process decoded QR text
  const processDecodedQrText = (text: string): boolean => {
    const parsed = parsePagoMovilQr(text);
    if (parsed) {
      if (parsed.banco) setPerfBanco(parsed.banco);
      if (parsed.telefono) setPerfTelefono(parsed.telefono);
      if (parsed.cedula) setPerfCedula(parsed.cedula);
      
      triggerToast("🎯 ¡Pago Móvil importado con éxito! Banco, teléfono y cédula completados.", "success");
      setQrScanError('');
      return true;
    }
    return false;
  };

  // Handle uploaded QR image file
  const handleQrFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setQrScanError('');
    const reader = new FileReader();
    reader.onload = (event) => {
      const img = new Image();
      img.onload = () => {
        const canvas = document.createElement('canvas');
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          setQrScanError('No se pudo inicializar el motor de renderizado de imagen.');
          return;
        }

        canvas.width = img.width;
        canvas.height = img.height;
        ctx.drawImage(img, 0, 0, img.width, img.height);
        
        try {
          const imageData = ctx.getImageData(0, 0, img.width, img.height);
          const code = jsQR(imageData.data, imageData.width, imageData.height);
          
          if (code && code.data) {
            console.log("Decoded QR data:", code.data);
            const success = processDecodedQrText(code.data);
            if (!success) {
              setQrScanError('El código QR no parece contener un formato de Pago Móvil válido o reconocible.');
              triggerToast("⚠️ Formato de Pago Móvil no reconocido en el QR", "warning");
            }
          } else {
            setQrScanError('No se pudo encontrar un código QR en la imagen. Intenta con otra foto más clara.');
            triggerToast("⚠️ No se detectó ningún código QR en la imagen", "warning");
          }
        } catch (error) {
          console.error("Error decoding image:", error);
          setQrScanError('Error procesando la imagen. Asegúrate de subir un archivo de imagen válido.');
        }
      };
      img.src = event.target?.result as string;
    };
    reader.readAsDataURL(file);
    // Reset file input
    e.target.value = '';
  };

  // Start live camera QR scanning
  const startCameraScanning = async () => {
    setQrScanError('');
    setIsCameraLoading(true);
    setShowCameraScannerModal(true);

    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: 'environment' }
      });
      
      streamRef.current = stream;
      setIsCameraLoading(false);

      // We need to wait a tiny bit for the modal and video element to render
      setTimeout(() => {
        const video = videoRef.current;
        if (!video) {
          stopCameraScanning();
          setQrScanError('Error al iniciar el componente de video de la cámara.');
          return;
        }

        video.srcObject = stream;
        video.setAttribute('playsinline', 'true'); // Required for iOS
        video.play();

        // Start scanning interval
        const canvas = document.createElement('canvas');
        const ctx = canvas.getContext('2d');

        scanIntervalRef.current = setInterval(() => {
          if (!video || video.paused || video.ended) return;
          if (!ctx) return;

          // Check if video is ready
          if (video.videoWidth > 0 && video.videoHeight > 0) {
            canvas.width = video.videoWidth;
            canvas.height = video.videoHeight;
            ctx.drawImage(video, 0, 0, video.videoWidth, video.videoHeight);
            
            try {
              const imageData = ctx.getImageData(0, 0, video.videoWidth, video.videoHeight);
              const code = jsQR(imageData.data, imageData.width, imageData.height);
              
              if (code && code.data) {
                console.log("Live QR Code Scanned:", code.data);
                const success = processDecodedQrText(code.data);
                if (success) {
                  stopCameraScanning();
                }
              }
            } catch (err) {
              // Ignore canvas extraction errors during transient states
            }
          }
        }, 300); // Scan every 300ms
      }, 500);

    } catch (err: any) {
      console.error("Error accessing camera:", err);
      setIsCameraLoading(false);
      setShowCameraScannerModal(false);
      
      let errorMsg = 'No se pudo acceder a la cámara. ';
      if (err.name === 'NotAllowedError' || err.name === 'PermissionDeniedError') {
        errorMsg += 'Por favor otorga permisos de cámara a la aplicación.';
      } else {
        errorMsg += 'Verifica que tu dispositivo tenga cámara y no esté en uso por otra app.';
      }
      setQrScanError(errorMsg);
      triggerToast(`⚠️ ${errorMsg}`, "error");
    }
  };

  // Clean up streams on unmount
  useEffect(() => {
    return () => {
      if (scanIntervalRef.current) clearInterval(scanIntervalRef.current);
      if (streamRef.current) {
        streamRef.current.getTracks().forEach(track => track.stop());
      }
    };
  }, []);

  // Save Merchant Profile
  const handleSaveProfile = async () => {
    if (!sessionUser) return;
    if (!perfName.trim()) {
      triggerToast("⚠️ El nombre o empresa es obligatorio", "warning");
      return;
    }

    setIsSavingProfile(true);
    try {
      const { error } = await supabase.from('profiles').upsert({
        id: sessionUser.id,
        full_name: perfName.trim(),
        banco: perfBanco.trim() || null,
        telefono: perfTelefono.trim() || null,
        cedula: perfCedula.trim() || null
      });

      if (error) throw error;
      triggerToast("✅ Datos de Pago Móvil actualizados correctamente", "success");
      await loadUserProfile(sessionUser);
      setDashboardTab('cobros');
    } catch (e: any) {
      triggerToast("❌ Error al guardar perfil: " + e.message, "error");
    } finally {
      setIsSavingProfile(false);
    }
  };

  // Handle image drag/drop and selection
  const handleDrag = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") {
      setDragActive(true);
    } else if (e.type === "dragleave") {
      setDragActive(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      processFile(e.dataTransfer.files[0]);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      processFile(e.target.files[0]);
    }
  };

  const processFile = (file: File) => {
    if (!file.type.startsWith('image/')) {
      triggerToast("⚠️ El archivo debe ser una imagen válida", "warning");
      return;
    }
    if (file.size > 5 * 1024 * 1024) {
      triggerToast("⚠️ La imagen excede el límite de 5MB", "warning");
      return;
    }
    setClientFile(file);
    const reader = new FileReader();
    reader.onload = (event) => {
      setClientPreviewUrl(event.target?.result as string);
    };
    reader.readAsDataURL(file);
  };

  const removeSelectedFile = () => {
    setClientFile(null);
    setClientPreviewUrl(null);
  };

  // Submit payment from client
  const handleClientSubmitPago = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isLinkUsed) {
      triggerToast("🔒 Este link de cobro ya fue procesado", "warning");
      return;
    }
    if (!clientName.trim() || !clientConcept.trim() || !clientMonto.trim() || !clientReferencia.trim()) {
      triggerToast("⚠️ Completa todos los campos obligatorios", "warning");
      return;
    }
    if (parseFloat(clientMonto) <= 0 || isNaN(parseFloat(clientMonto))) {
      triggerToast("⚠️ Ingresa un monto de pago válido", "warning");
      return;
    }
    if (clientReferencia.length < 4) {
      triggerToast("⚠️ Introduce los últimos dígitos válidos de referencia", "warning");
      return;
    }
    if (!clientFile) {
      triggerToast("📸 Por favor adjunta el capture o comprobante de pago", "warning");
      return;
    }

    setIsSubmittingPago(true);
    try {
      let uploadedImageUrl = '';
      const fileExt = clientFile.name.split('.').pop();
      const uniqueFileName = `${Date.now()}_${Math.random().toString(36).substring(2, 11)}.${fileExt}`;
      const filePath = `captures/${uniqueFileName}`;

      const { error: uploadError } = await supabase.storage
        .from('captures')
        .upload(filePath, clientFile);

      if (!uploadError) {
        const { data: { publicUrl } } = supabase.storage
          .from('captures')
          .getPublicUrl(filePath);
        uploadedImageUrl = publicUrl;
      } else {
        console.warn("Storage upload failed, attempting DB submission without secure storage proxy:", uploadError);
      }

      const { error: insertError } = await supabase.from('pagos').insert([{
        user_id: merchantUserId,
        nombre: clientName.trim(),
        concepto: clientConcept.trim(),
        monto: parseFloat(clientMonto),
        referencia: clientReferencia.trim(),
        url_imagen: uploadedImageUrl || null,
        fecha_registro: new Date().toISOString(),
        pago_id: pagoIdFromUrl || null
      }]);

      if (insertError) throw insertError;

      setIsLinkUsed(true);
      const transactionData = {
        nombre: clientName.trim(),
        concepto: clientConcept.trim(),
        monto: clientMonto,
        referencia: clientReferencia.trim(),
        url_imagen: uploadedImageUrl
      };

      setConfirmPagoData(transactionData);
      setShowConfirmModal(true);

      // Reset form fields
      setClientName('');
      setClientConcept('');
      setClientMonto('');
      setClientReferencia('');
      removeSelectedFile();
      triggerToast("✅ Pago notificado exitosamente al comercio", "success");

    } catch (err: any) {
      console.error("Submission failed:", err);
      triggerToast("❌ Error al procesar pago: " + (err.message || "Inténtalo de nuevo"), "error");
    } finally {
      setIsSubmittingPago(false);
    }
  };

  // Download printable txt receipt from modal
  const handleDownloadTxtReceipt = (data: any) => {
    if (!data) return;
    const dateStr = new Date().toLocaleString('es-VE');
    const border = "═".repeat(42);
    const content = `
╔${border}╗
║                                          ║
║               COMPROBANTE                ║
║                 DE PAGO                  ║
║                                          ║
╠${border}╣
║                                          ║
║  Cliente:    ${data.nombre.padEnd(28)}║
║  Concepto:   ${data.concepto.padEnd(28)}║
║  Monto:      ${(data.monto + " Bs").padEnd(28)}║
║  Referencia: ${data.referencia.padEnd(28)}║
║  Fecha:      ${dateStr.padEnd(28)}║
║                                          ║
║  Estado:     ✅ PAGO REGISTRADO          ║
║                                          ║
╚${border}╝
Asistente PagoYa | Notificaciones Rápidas
`;
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    saveAs(blob, `Comprobante_Pago_${data.referencia || Date.now()}.txt`);
    triggerToast("📥 Comprobante descargado", "success");
  };

  // Export merchant payments to stylized Excel
  const handleExportMerchantExcel = async () => {
    if (pagosList.length === 0) {
      triggerToast("⚠️ No hay transacciones registradas para exportar", "warning");
      return;
    }

    triggerToast("⏳ Generando reporte de Excel...", "info");

    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Mis Cobros', { views: [{ showGridLines: true }] });

      // Title block
      worksheet.mergeCells('A1:F1');
      worksheet.mergeCells('A2:F2');
      worksheet.mergeCells('A3:F3');

      const titleCell = worksheet.getCell('A1');
      titleCell.value = 'PAGOYA - CONTROL DE PAGO MÓVIL';
      titleCell.font = { name: 'Segoe UI', size: 16, bold: true, color: { argb: '114E5B' } };
      titleCell.alignment = { vertical: 'middle', horizontal: 'left' };

      const subtitleCell = worksheet.getCell('A2');
      subtitleCell.value = 'Reporte Detallado de Cobros Recibidos';
      subtitleCell.font = { name: 'Segoe UI', size: 11, italic: true, color: { argb: '64748B' } };
      subtitleCell.alignment = { vertical: 'middle', horizontal: 'left' };

      const metaCell = worksheet.getCell('A3');
      const merchantName = userProfile?.full_name || 'Comercio';
      const telefono = userProfile?.telefono || 'N/A';
      metaCell.value = `Comercio: ${merchantName} (${telefono}) | Generado: ${new Date().toLocaleString('es-VE')} | Total: ${pagosList.length} registros`;
      metaCell.font = { name: 'Segoe UI', size: 9, color: { argb: '475569' } };
      metaCell.alignment = { vertical: 'middle', horizontal: 'left' };

      // Empty spacer row 4
      worksheet.addRow([]);

      // Headers row 5
      const headerRowIndex = 5;
      const headers = ['Fecha y Hora', 'Cliente / Pagador', 'Concepto del Pago', 'Monto', 'Referencia', 'ID de Cobro'];
      
      const headerRow = worksheet.getRow(headerRowIndex);
      headerRow.height = 28;

      headers.forEach((h, i) => {
        const cell = headerRow.getCell(i + 1);
        cell.value = h;
        cell.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '1B8296' } }; // PagoYa brand teal color
        cell.alignment = { vertical: 'middle', horizontal: i === 3 ? 'right' : 'center' };
        cell.border = {
          top: { style: 'medium', color: { argb: '0F4551' } },
          bottom: { style: 'medium', color: { argb: '0F4551' } },
          left: { style: 'thin', color: { argb: '0F4551' } },
          right: { style: 'thin', color: { argb: '0F4551' } }
        };
      });

      // Populate data rows starting from row 6
      pagosList.forEach((pago, idx) => {
        const row = worksheet.addRow([
          pago.fecha_registro ? new Date(pago.fecha_registro).toLocaleString('es-VE') : 'Reciente',
          pago.nombre || 'Anónimo',
          pago.concepto || 'Sin concepto',
          parseFloat(pago.monto.toString()) || 0,
          pago.referencia || '0000',
          pago.pago_id || 'N/A'
        ]);

        const rIndex = headerRowIndex + 1 + idx;
        const currentRow = worksheet.getRow(rIndex);
        currentRow.height = 22;

        const isOdd = idx % 2 === 1;
        const rowBgColor = isOdd ? 'F8FAFC' : 'FFFFFF'; // Slate-50 for zebra stripes, white for even rows

        for (let colIdx = 1; colIdx <= 6; colIdx++) {
          const cell = currentRow.getCell(colIdx);
          
          // Background fill (zebra striping)
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBgColor } };
          
          // Fonts
          if (colIdx === 4) {
            // Highlight the amount column to make it easily recognizable
            cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: '0F5B66' } };
          } else {
            cell.font = { name: 'Segoe UI', size: 10, color: { argb: '334155' } };
          }

          // Alignment
          if (colIdx === 4) {
            cell.alignment = { vertical: 'middle', horizontal: 'right' };
          } else if (colIdx === 1 || colIdx === 5 || colIdx === 6) {
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
          } else {
            cell.alignment = { vertical: 'middle', horizontal: 'left' };
          }

          // Borders
          cell.border = {
            top: { style: 'thin', color: { argb: 'E2E8F0' } },
            bottom: { style: 'thin', color: { argb: 'E2E8F0' } },
            left: { style: 'thin', color: { argb: 'E2E8F0' } },
            right: { style: 'thin', color: { argb: 'E2E8F0' } }
          };
        }

        // Apply formatting
        currentRow.getCell(4).numFmt = '#,##0.00 "Bs"';
        currentRow.getCell(5).numFmt = '@';
        currentRow.getCell(6).numFmt = '@';
      });

      // Auto-fit Column Widths (ignoring title row merges so column calculation is clean)
      const baseWidths = [22, 28, 38, 18, 16, 22]; // Default safe widths
      for (let colIdx = 1; colIdx <= 6; colIdx++) {
        const col = worksheet.getColumn(colIdx);
        let maxValLen = baseWidths[colIdx - 1];
        
        // Calculate length based on data rows (row 5 onwards)
        for (let rowIdx = 5; rowIdx <= headerRowIndex + pagosList.length; rowIdx++) {
          const cellVal = worksheet.getRow(rowIdx).getCell(colIdx).value;
          if (cellVal) {
            const formattedVal = cellVal.toString();
            if (formattedVal.length > maxValLen) {
              maxValLen = formattedVal.length;
            }
          }
        }
        col.width = Math.min(maxValLen + 4, 50); // limit to max width of 50 for safety
      }

      const buffer = await workbook.xlsx.writeBuffer();
      const dateString = new Date().toISOString().slice(0, 10);
      saveAs(new Blob([buffer]), `PagoYa_MisCobros_${dateString}.xlsx`);
      triggerToast("✅ Reporte Excel descargado con éxito", "success");
    } catch (e) {
      console.error("Excel generation error:", e);
      triggerToast("❌ No se pudo exportar el archivo", "error");
    }
  };

  // Open detailed payment modal
  const handleOpenPagoDetail = (pago: Pago) => {
    setSelectedPagoDetail(pago);
    setShowDeleteConfirm(false);
    setShowDetailModal(true);
  };

  // Delete payment record
  const handleDeletePago = async (pago: Pago) => {
    setIsDeletingPago(true);
    try {
      const { error } = await supabase
        .from('pagos')
        .delete()
        .eq('id', pago.id);

      if (error) throw error;

      triggerToast("✅ Registro de pago eliminado correctamente", "success");
      
      // Close modal
      setShowDetailModal(false);
      setSelectedPagoDetail(null);
      setShowDeleteConfirm(false);

      // Refresh data lists
      if (sessionUser) {
        await fetchMerchantPayments(sessionUser.id);
      }
      if (userProfile?.rol === 'admin') {
        await handleLoadAdminPanel();
      }
    } catch (err: any) {
      triggerToast("❌ Error al eliminar pago: " + err.message, "error");
    } finally {
      setIsDeletingPago(false);
    }
  };

  // Load Admin stats and entities
  const handleLoadAdminPanel = async () => {
    setIsAdminLoading(true);
    try {
      // 1. Total merchants count
      const { count: totalComercios } = await supabase
        .from('profiles')
        .select('*', { count: 'exact', head: true })
        .eq('rol', 'comerciante');

      // 2. Total payments
      const { count: totalPagos } = await supabase
        .from('pagos')
        .select('*', { count: 'exact', head: true });

      // 3. Payments registered today
      const startOfToday = new Date();
      startOfToday.setHours(0, 0, 0, 0);
      const { count: pagosHoy } = await supabase
        .from('pagos')
        .select('*', { count: 'exact', head: true })
        .gte('fecha_registro', startOfToday.toISOString());

      setAdminStats({
        totalComercios: totalComercios || 0,
        totalPagos: totalPagos || 0,
        pagosHoy: pagosHoy || 0
      });

      // 4. Merchants list
      const { data: merchants, error } = await supabase
        .from('profiles')
        .select('*')
        .eq('rol', 'comerciante')
        .order('created_at', { ascending: false });

      if (error) throw error;
      setAdminComercios(merchants || []);

      // Mock Logs
      setAdminLogs([
        { id: '1', text: '✅ Base de datos conectada correctamente.', timestamp: new Date().toLocaleTimeString(), type: 'success' },
        { id: '2', text: `📊 ${totalComercios || 0} comercios activos encontrados.`, timestamp: new Date().toLocaleTimeString(), type: 'info' },
        { id: '3', text: `💸 Historial con ${totalPagos || 0} transacciones cargadas.`, timestamp: new Date().toLocaleTimeString(), type: 'info' },
        { id: '4', text: `⚡ Enlaces dinámicos listos para transacciones.`, timestamp: new Date().toLocaleTimeString(), type: 'info' }
      ]);

    } catch (e: any) {
      console.error("Admin portal load error:", e);
      triggerToast("Error al cargar panel de administración", "error");
    } finally {
      setIsAdminLoading(false);
    }
  };

  // Toggle activation of merchant
  const handleToggleMerchantActive = async (mid: string, currentActive: boolean, forceStatus?: boolean) => {
    const targetActive = forceStatus !== undefined ? forceStatus : !currentActive;
    try {
      if (!mid || mid.trim().length < 5) {
        triggerToast("⚠️ Por favor ingresa un ID de comercio válido.", "warning");
        return;
      }

      // 1. Verify if the merchant profile actually exists in the database
      const { data: profile, error: selectError } = await supabase
        .from('profiles')
        .select('id, full_name, activo')
        .eq('id', mid.trim())
        .maybeSingle();

      if (selectError) throw selectError;

      if (!profile) {
        triggerToast(`❌ Error: El comercio con ID "${mid}" no existe en el sistema.`, "error");
        return;
      }

      // 2. Perform the update
      const { data, error } = await supabase
        .from('profiles')
        .update({ activo: targetActive })
        .eq('id', mid.trim())
        .select();

      if (error) throw error;

      // 3. Double-check if the change was applied (since RLS can silently ignore updates)
      if (!data || data.length === 0) {
        // Perform a verification read to see if it actually updated
        const { data: verifyProfile } = await supabase
          .from('profiles')
          .select('activo')
          .eq('id', mid.trim())
          .maybeSingle();

        if (verifyProfile && verifyProfile.activo !== targetActive) {
          triggerToast("⚠️ Error de Permisos (RLS): Supabase bloqueó la modificación. Configura tus políticas de seguridad RLS en Supabase.", "error");
          return;
        }
      }

      triggerToast(`Comercio "${profile.full_name || 'Sin Nombre'}" ${targetActive ? 'activado' : 'desactivado'} con éxito`, "success");
      handleLoadAdminPanel();
    } catch (e: any) {
      triggerToast("Error: " + e.message, "error");
    }
  };

  // Export full database payments (Admin only)
  const handleAdminExportAllExcel = async () => {
    triggerToast("⏳ Extrayendo base de datos completa...", "info");
    try {
      // 1. Fetch all profiles to map merchant names
      const { data: profilesList, error: profilesError } = await supabase
        .from('profiles')
        .select('id, full_name');
      
      if (profilesError) throw profilesError;

      const profilesMap = new Map<string, string>();
      if (profilesList) {
        profilesList.forEach(p => {
          profilesMap.set(p.id, p.full_name || 'Desconocido');
        });
      }

      // 2. Fetch all payments
      const { data, error } = await supabase
        .from('pagos')
        .select('*')
        .order('fecha_registro', { ascending: false });

      if (error) throw error;
      if (!data || data.length === 0) {
        triggerToast("⚠️ No hay transacciones totales en el sistema", "warning");
        return;
      }

      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('Reporte Global', { views: [{ showGridLines: true }] });

      // Title block
      worksheet.mergeCells('A1:G1');
      worksheet.mergeCells('A2:G2');
      worksheet.mergeCells('A3:G3');

      const titleCell = worksheet.getCell('A1');
      titleCell.value = 'PAGOYA - REPORTES DE ADMINISTRACIÓN GLOBAL';
      titleCell.font = { name: 'Segoe UI', size: 16, bold: true, color: { argb: '1E3A8A' } }; // Dark blue for Admin
      titleCell.alignment = { vertical: 'middle', horizontal: 'left' };

      const subtitleCell = worksheet.getCell('A2');
      subtitleCell.value = 'Consolidado General de Todos los Comercios y Transacciones Afiliados';
      subtitleCell.font = { name: 'Segoe UI', size: 11, italic: true, color: { argb: '64748B' } };
      subtitleCell.alignment = { vertical: 'middle', horizontal: 'left' };

      const metaCell = worksheet.getCell('A3');
      metaCell.value = `Emitido: ${new Date().toLocaleString('es-VE')} | Rol: Administrador Sistema | Total Transacciones: ${data.length} cobros`;
      metaCell.font = { name: 'Segoe UI', size: 9, color: { argb: '475569' } };
      metaCell.alignment = { vertical: 'middle', horizontal: 'left' };

      // Empty spacer row 4
      worksheet.addRow([]);

      // Headers row 5
      const headerRowIndex = 5;
      const headers = ['Fecha y Hora', 'Comercio Beneficiario', 'Cliente / Pagador', 'Concepto del Pago', 'Monto', 'Referencia', 'Pago UUID'];
      
      const headerRow = worksheet.getRow(headerRowIndex);
      headerRow.height = 28;

      headers.forEach((h, i) => {
        const cell = headerRow.getCell(i + 1);
        cell.value = h;
        cell.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '3B82F6' } }; // Royal Blue for Admin
        cell.alignment = { vertical: 'middle', horizontal: i === 4 ? 'right' : 'center' };
        cell.border = {
          top: { style: 'medium', color: { argb: '1E3A8A' } },
          bottom: { style: 'medium', color: { argb: '1E3A8A' } },
          left: { style: 'thin', color: { argb: '1E3A8A' } },
          right: { style: 'thin', color: { argb: '1E3A8A' } }
        };
      });

      // Populate data rows starting from row 6
      data.forEach((pago: any, idx: number) => {
        // Get merchant name from our local pre-fetched map of profiles
        const merchantName = profilesMap.get(pago.user_id) || 'Desconocido';

        const row = worksheet.addRow([
          pago.fecha_registro ? new Date(pago.fecha_registro).toLocaleString('es-VE') : 'Reciente',
          merchantName,
          pago.nombre || 'Anónimo',
          pago.concepto || 'Sin concepto',
          parseFloat(pago.monto.toString()) || 0,
          pago.referencia || '0000',
          pago.pago_id || 'N/A'
        ]);

        const rIndex = headerRowIndex + 1 + idx;
        const currentRow = worksheet.getRow(rIndex);
        currentRow.height = 22;

        const isOdd = idx % 2 === 1;
        const rowBgColor = isOdd ? 'F8FAFC' : 'FFFFFF'; // Slate-50 for zebra stripes, white for even rows

        for (let colIdx = 1; colIdx <= 7; colIdx++) {
          const cell = currentRow.getCell(colIdx);
          
          // Background fill (zebra striping)
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBgColor } };
          
          // Fonts
          if (colIdx === 5) {
            // Highlight the amount column to make it easily recognizable
            cell.font = { name: 'Segoe UI', size: 10, bold: true, color: { argb: '1E3A8A' } };
          } else {
            cell.font = { name: 'Segoe UI', size: 10, color: { argb: '334155' } };
          }

          // Alignment
          if (colIdx === 5) {
            cell.alignment = { vertical: 'middle', horizontal: 'right' };
          } else if (colIdx === 1 || colIdx === 6 || colIdx === 7) {
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
          } else {
            cell.alignment = { vertical: 'middle', horizontal: 'left' };
          }

          // Borders
          cell.border = {
            top: { style: 'thin', color: { argb: 'E2E8F0' } },
            bottom: { style: 'thin', color: { argb: 'E2E8F0' } },
            left: { style: 'thin', color: { argb: 'E2E8F0' } },
            right: { style: 'thin', color: { argb: 'E2E8F0' } }
          };
        }

        // Apply formatting
        currentRow.getCell(5).numFmt = '#,##0.00 "Bs"';
        currentRow.getCell(6).numFmt = '@';
        currentRow.getCell(7).numFmt = '@';
      });

      // Auto-fit Column Widths (ignoring title row merges so column calculation is clean)
      const baseWidths = [22, 25, 25, 35, 16, 16, 22]; // Default safe widths
      for (let colIdx = 1; colIdx <= 7; colIdx++) {
        const col = worksheet.getColumn(colIdx);
        let maxValLen = baseWidths[colIdx - 1];
        
        // Calculate length based on data rows (row 5 onwards)
        for (let rowIdx = 5; rowIdx <= headerRowIndex + data.length; rowIdx++) {
          const cellVal = worksheet.getRow(rowIdx).getCell(colIdx).value;
          if (cellVal) {
            const formattedVal = cellVal.toString();
            if (formattedVal.length > maxValLen) {
              maxValLen = formattedVal.length;
            }
          }
        }
        col.width = Math.min(maxValLen + 4, 50); // limit to max width of 50 for safety
      }

      const buffer = await workbook.xlsx.writeBuffer();
      const dateString = new Date().toISOString().slice(0, 10);
      const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      saveAs(new Blob([buffer], { type: mimeType }), `PagoYa_Reporte_Global_Admin_${dateString}.xlsx`);
      triggerToast("✅ Reporte global de administrador descargado", "success");
    } catch (e: any) {
      triggerToast("❌ Error al exportar base global: " + e.message, "error");
    }
  };

  // Generate Admin text report
  const handleAdminGenerateTxtReport = async () => {
    try {
      // 1. Fetch all profiles to map merchant names
      const { data: profilesList, error: profilesError } = await supabase
        .from('profiles')
        .select('id, full_name');
      
      if (profilesError) throw profilesError;

      const profilesMap = new Map<string, string>();
      if (profilesList) {
        profilesList.forEach(p => {
          profilesMap.set(p.id, p.full_name || 'Desconocido');
        });
      }

      // 2. Fetch the payments
      const { data, error } = await supabase
        .from('pagos')
        .select('*')
        .order('fecha_registro', { ascending: false })
        .limit(100);

      if (error) throw error;
      if (!data) return;

      let fileContent = `📊 REPORTE DE PAGOS GLOBAL - PAGOYA\n${'='.repeat(60)}\nFecha: ${new Date().toLocaleString()}\nRegistros: ${data.length}\n${'-'.repeat(60)}\n\n`;
      data.forEach((p: any, i: number) => {
        const merchantName = profilesMap.get(p.user_id) || 'Desconocido';
        fileContent += `#${i+1} | Comercio: ${merchantName} | Cliente: ${p.nombre} | ${p.monto} Bs\n`;
        fileContent += `   📌 Ref: ${p.referencia} | Concepto: ${p.concepto}\n   📅 Fecha: ${new Date(p.fecha_registro).toLocaleString()}\n${'-'.repeat(50)}\n`;
      });

      const blob = new Blob([fileContent], { type: 'text/plain;charset=utf-8' });
      saveAs(blob, `Reporte_Global_PagoYa_${Date.now()}.txt`);
      triggerToast("✅ Reporte consolidado descargado", "success");
    } catch (e: any) {
      triggerToast("❌ Error al generar reporte: " + e.message, "error");
    }
  };

  // Trigger admin reload on tab change
  useEffect(() => {
    if (dashboardTab === 'admin' && userProfile?.rol === 'admin') {
      handleLoadAdminPanel();
    }
  }, [dashboardTab]);

  return (
    <div className="bg-slate-50 min-h-screen text-slate-800 font-sans pb-12 antialiased">
      {/* Toast Notification */}
      {toast && (
        <div className="fixed bottom-6 left-1/2 -translate-x-1/2 z-50 animate-fade-in flex items-center gap-2 px-5 py-3.5 rounded-2xl shadow-xl font-bold text-sm bg-slate-900 text-white max-w-[90%] md:max-w-md border border-slate-800">
          <div className="shrink-0">
            {toast.type === 'success' && <CheckCircle2 className="w-4 h-4 text-emerald-400" />}
            {toast.type === 'error' && <AlertTriangle className="w-4 h-4 text-rose-400" />}
            {toast.type === 'warning' && <AlertTriangle className="w-4 h-4 text-amber-400" />}
            {toast.type === 'info' && <Activity className="w-4 h-4 text-indigo-400" />}
          </div>
          <span className="leading-snug">{toast.message}</span>
        </div>
      )}

      {/* Navigation Header */}
      <nav className="sticky top-0 z-40 bg-white/95 backdrop-blur-md border-b border-slate-100 px-6 py-4 flex justify-between items-center shadow-sm">
        <div className="flex items-center gap-2.5 select-none">
          <PagoYaLogo size="sm" withText={true} textColor="text-slate-900" />
          {userProfile && (
            <span className={`text-[9px] font-black uppercase px-2.5 py-0.5 rounded-full border tracking-wide select-none ${
              userProfile.rol === 'admin' ? 'bg-amber-50 text-amber-700 border-amber-200' : 'bg-emerald-50 text-emerald-700 border-emerald-200'
            }`}>
              {userProfile.rol}
            </span>
          )}
        </div>

        <div className="flex items-center gap-2 flex-wrap justify-end">
          {/* Real-time BCV Exchange Rates */}
          {bcvRates && (
            <div className="flex items-center gap-1.5 bg-slate-50 border border-slate-200/80 rounded-full px-3 py-1.5 text-[10px] font-extrabold text-slate-700 font-mono shadow-xs select-none">
              <span className="text-[8px] font-sans font-black text-slate-450 uppercase tracking-wider mr-0.5">BCV</span>
              <span className="text-emerald-600 font-sans font-black">$</span>
              <span>{bcvRates.usd.toFixed(2)}</span>
              <span className="text-slate-300 mx-0.5 font-sans font-normal">|</span>
              <span className="text-blue-600 font-sans font-black">€</span>
              <span>{bcvRates.eur.toFixed(2)}</span>
            </div>
          )}

          {/* Database Status */}
          <div className={`flex items-center gap-1.5 px-3.5 py-1.5 rounded-full border text-xs font-bold transition-all duration-300 ${
            dbStatus.status === 'connected' ? 'bg-emerald-50 text-emerald-700 border-emerald-200' :
            dbStatus.status === 'error' ? 'bg-rose-50 text-rose-700 border-rose-200' : 'bg-amber-50 text-amber-700 border-amber-200'
          }`}>
            <span className={`w-2 h-2 rounded-full ${
              dbStatus.status === 'connected' ? 'bg-emerald-500 animate-pulse' :
              dbStatus.status === 'error' ? 'bg-rose-500' : 'bg-amber-500 animate-ping'
            }`} />
            <span>{dbStatus.text}</span>
          </div>
        </div>
      </nav>

      {/* Main Content Area */}
      <main className="max-w-lg mx-auto p-4 md:p-6 mt-4 space-y-6">

        {/* ==========================================
             VIEW: CLIENT / DEUDOR
             ========================================== */}
        {currentView === 'deudor' && (
          <div className="space-y-6 animate-fade-in-up">
            {/* Merchant Details Box */}
            <div className="bg-white rounded-3xl p-6 border border-slate-100 shadow-xl shadow-slate-100/50">
              <div className="flex items-center gap-2 mb-4.5 border-b border-slate-100 pb-3">
                <PagoYaLogo size="sm" />
                <h2 className="text-xs font-black text-slate-400 uppercase tracking-widest">Datos para Pago Móvil</h2>
              </div>

              {merchantProfile ? (
                <div className="space-y-3">
                  {/* Business Name */}
                  <div className="p-3.5 bg-slate-50 rounded-2xl border border-slate-100 flex justify-between items-center">
                    <div>
                      <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Beneficiario</p>
                      <p className="font-extrabold text-slate-800 text-sm">{merchantProfile.full_name || 'Comercio Registrado'}</p>
                    </div>
                  </div>

                  {/* Banco */}
                  <div className="p-3.5 bg-slate-50 rounded-2xl border border-slate-100 flex justify-between items-center">
                    <div>
                      <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Banco Destino</p>
                      <p className="font-extrabold text-slate-800 text-sm">{merchantProfile.banco || 'No indicado'}</p>
                    </div>
                    {merchantProfile.banco && (
                      <button
                        type="button"
                        onClick={() => copyToClipboard(merchantProfile.banco || '', 'banco')}
                        className="text-emerald-600 font-black text-xs bg-emerald-50 px-4 py-2 rounded-xl hover:bg-emerald-100 transition"
                      >
                        {copiedStates['banco'] ? 'Copiado!' : 'Copiar'}
                      </button>
                    )}
                  </div>

                  {/* Teléfono */}
                  <div className="p-3.5 bg-slate-50 rounded-2xl border border-slate-100 flex justify-between items-center">
                    <div>
                      <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Número de Teléfono</p>
                      <p className="font-extrabold text-slate-800 text-sm">{merchantProfile.telefono || 'No indicado'}</p>
                    </div>
                    {merchantProfile.telefono && (
                      <button
                        type="button"
                        onClick={() => copyToClipboard(merchantProfile.telefono || '', 'telefono')}
                        className="text-emerald-600 font-black text-xs bg-emerald-50 px-4 py-2 rounded-xl hover:bg-emerald-100 transition"
                      >
                        {copiedStates['telefono'] ? 'Copiado!' : 'Copiar'}
                      </button>
                    )}
                  </div>

                  {/* Cedula */}
                  <div className="p-3.5 bg-slate-50 rounded-2xl border border-slate-100 flex justify-between items-center">
                    <div>
                      <p className="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Cédula o RIF</p>
                      <p className="font-extrabold text-slate-800 text-sm">{merchantProfile.cedula || 'No indicado'}</p>
                    </div>
                    {merchantProfile.cedula && (
                      <button
                        type="button"
                        onClick={() => copyToClipboard(merchantProfile.cedula || '', 'cedula')}
                        className="text-emerald-600 font-black text-xs bg-emerald-50 px-4 py-2 rounded-xl hover:bg-emerald-100 transition"
                      >
                        {copiedStates['cedula'] ? 'Copiado!' : 'Copiar'}
                      </button>
                    )}
                  </div>

                  {/* QR Code trigger button for deudor */}
                  {merchantProfile.telefono && merchantProfile.banco && (
                    <button
                      type="button"
                      onClick={() => setShowQrModal(true)}
                      className="w-full mt-2 bg-slate-950 text-white font-extrabold text-xs py-3.5 rounded-2xl shadow hover:bg-slate-800 active:scale-98 transition flex items-center justify-center gap-2"
                    >
                      <QrCode className="w-4 h-4 text-emerald-400 animate-pulse" />
                      <span>Mostrar Código QR para Escanear</span>
                    </button>
                  )}
                </div>
              ) : (
                <div className="py-6 flex flex-col items-center justify-center text-slate-400 gap-2">
                  <Loader2 className="w-6 h-6 animate-spin text-emerald-500" />
                  <p className="text-xs font-bold text-slate-400">Consultando datos del comercio...</p>
                </div>
              )}
            </div>

            {/* Link Used Warning Block */}
            {isLinkUsed && (
              <div className="bg-amber-50 border border-amber-200 rounded-3xl p-6 text-center shadow-md animate-pulse">
                <div className="w-12 h-12 bg-amber-100 text-amber-600 rounded-full flex items-center justify-center mx-auto mb-3">
                  <AlertTriangle className="w-6 h-6" />
                </div>
                <h3 className="font-black text-amber-800 text-sm">Este enlace de cobro ya fue procesado</h3>
                <p className="text-xs text-amber-600 mt-1 leading-relaxed">
                  El pago ya fue reportado y verificado en nuestro sistema. Para realizar otra transacción, por favor solicita un nuevo link al comercio.
                </p>
              </div>
            )}

            {/* Client Payment Form */}
            {!isLinkUsed && (
              <div className="bg-white rounded-3xl p-6 border border-slate-100 shadow-xl shadow-slate-100/50">
                <div className="flex items-center gap-2.5 mb-5 border-b border-slate-100 pb-3">
                  <BookOpen className="w-5 h-5 text-emerald-500" />
                  <h2 className="text-xs font-black text-slate-400 uppercase tracking-widest">Detalles de tu Pago</h2>
                </div>

                <form onSubmit={handleClientSubmitPago} className="space-y-4">
                  {/* Nombre */}
                  <div>
                    <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Tu Nombre Completo</label>
                    <input
                      type="text"
                      required
                      value={clientName}
                      onChange={(e) => setClientName(e.target.value)}
                      placeholder="Ej. Juan Pérez"
                      className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                    />
                  </div>

                  {/* Concepto */}
                  <div>
                    <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Concepto del Pago</label>
                    <input
                      type="text"
                      required
                      value={clientConcept}
                      onChange={(e) => setClientConcept(e.target.value)}
                      placeholder="Ej. Compra de mercadería #401"
                      className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                    />
                  </div>

                  <div className="grid grid-cols-2 gap-3.5">
                    {/* Monto */}
                    <div>
                      <div className="flex justify-between items-center mb-1 ml-1">
                        <label className="block text-xs font-bold text-slate-400">Monto (Bs)</label>
                        <button
                          type="button"
                          onClick={() => {
                            setShowConverter(true);
                            setConverterTab('calc');
                          }}
                          className="text-slate-600 hover:text-slate-700 font-extrabold text-[10px] tracking-tight bg-slate-50 hover:bg-slate-100 border border-slate-200/50 px-2 py-0.5 rounded-lg flex items-center gap-1 active:scale-95 transition"
                          title="Usar calculadora básica"
                        >
                          <Calculator className="w-2.5 h-2.5" />
                          <span>Calculadora</span>
                        </button>
                      </div>
                      <input
                        type="number"
                        step="any"
                        required
                        value={clientMonto}
                        onChange={(e) => setClientMonto(e.target.value)}
                        placeholder="Ej. 1500"
                        className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                      />
                    </div>

                    {/* Referencia */}
                    <div>
                      <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Últimos 6 dígitos Ref.</label>
                      <input
                        type="text"
                        required
                        pattern="[0-9]*"
                        maxLength={10}
                        value={clientReferencia}
                        onChange={(e) => setClientReferencia(e.target.value.replace(/\D/g, ''))}
                        placeholder="Ej. 352524"
                        className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                      />
                    </div>
                  </div>

                  {/* Drag and Drop File Selector */}
                  <div className="space-y-2">
                    <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Capture o Comprobante de Pago</label>
                    
                    {clientPreviewUrl ? (
                      <div className="relative rounded-2xl overflow-hidden border-2 border-emerald-500 shadow-md">
                        <img src={clientPreviewUrl} alt="Vista previa del capture" className="w-full h-44 object-cover" />
                        <button
                          type="button"
                          onClick={removeSelectedFile}
                          className="absolute top-3 right-3 bg-red-500 text-white p-2 rounded-full shadow-lg hover:bg-red-600 transition duration-200 hover:scale-110 active:scale-90"
                        >
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </div>
                    ) : (
                      <div
                        onDragEnter={handleDrag}
                        onDragOver={handleDrag}
                        onDragLeave={handleDrag}
                        onDrop={handleDrop}
                        className={`w-full h-36 border-2 border-dashed rounded-3xl flex flex-col items-center justify-center cursor-pointer transition-all duration-300 ${
                          dragActive
                            ? 'border-emerald-500 bg-emerald-50/50'
                            : 'border-slate-300 bg-slate-50 hover:bg-slate-100 hover:border-emerald-400'
                        }`}
                      >
                        <input
                          type="file"
                          id="capture-file-input"
                          accept="image/*"
                          className="hidden"
                          onChange={handleFileChange}
                        />
                        <label htmlFor="capture-file-input" className="w-full h-full flex flex-col items-center justify-center cursor-pointer text-center p-4">
                          <Upload className="w-8 h-8 text-slate-400 mb-2" />
                          <span className="text-slate-600 text-xs font-black">Toca para adjuntar Capture</span>
                          <span className="text-[10px] text-slate-400 mt-1">Arrastra o selecciona (Formatos JPG, PNG, WEBP - Máx. 5MB)</span>
                        </label>
                      </div>
                    )}
                  </div>

                  {/* Submit Button */}
                  <button
                    type="submit"
                    disabled={isSubmittingPago}
                    className="w-full bg-slate-950 text-white py-4 rounded-2xl font-black text-base shadow-lg shadow-slate-900/10 hover:bg-slate-800 active:scale-98 transition flex items-center justify-center gap-2"
                  >
                    {isSubmittingPago ? (
                      <>
                        <Loader2 className="w-5 h-5 animate-spin" />
                        <span>Enviando notificación...</span>
                      </>
                    ) : (
                      <>
                        <CheckCircle2 className="w-5 h-5" />
                        <span>Enviar Notificación</span>
                      </>
                    )}
                  </button>
                </form>
              </div>
            )}
          </div>
        )}

        {/* ==========================================
             VIEW: LOGIN / REGISTER (AUTH)
             ========================================== */}
        {currentView === 'auth' && (
          <div className="bg-white rounded-3xl p-6 border border-slate-100 shadow-xl shadow-slate-100/50 animate-fade-in-up">
            <div className="flex flex-col items-center justify-center mb-6 pt-2">
              <PagoYaLogo size="xl" />
              <div className="text-center mt-4">
                <h2 className="text-2xl font-black text-slate-900">
                  {isRegisterMode ? 'Crear Cuenta de Comercio' : 'Ingresar como Comercio'}
                </h2>
                <p className="text-sm text-slate-400 mt-1">
                  {isRegisterMode
                    ? 'Configura tus datos para recibir notificaciones y cobros.'
                    : 'Gestiona tus cobros e ingresos de Pago Móvil en un solo lugar.'}
                </p>
              </div>
            </div>

            <form onSubmit={handleAuthSubmit} className="space-y-4">
              {/* Name (for register mode) */}
              {isRegisterMode && (
                <div>
                  <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Tu Nombre o Empresa</label>
                  <input
                    type="text"
                    required
                    value={authName}
                    onChange={(e) => setAuthName(e.target.value)}
                    placeholder="Ej. Inversiones Pérez C.A."
                    className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                  />
                </div>
              )}

              {/* Email */}
              <div>
                <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Correo Electrónico</label>
                <input
                  type="email"
                  required
                  value={authEmail}
                  onChange={(e) => setAuthEmail(e.target.value)}
                  placeholder="correo@ejemplo.com"
                  className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                />
              </div>

              {/* Password */}
              <div>
                <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Contraseña</label>
                <input
                  type="password"
                  required
                  value={authPassword}
                  onChange={(e) => setAuthPassword(e.target.value)}
                  placeholder="••••••••"
                  className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                />
              </div>

              {/* Submit */}
              <button
                type="submit"
                disabled={authLoading}
                className="w-full bg-emerald-500 text-white py-4 rounded-2xl font-black text-base shadow-lg shadow-emerald-500/20 hover:bg-emerald-600 transition active:scale-98 flex items-center justify-center gap-2"
              >
                {authLoading ? (
                  <>
                    <Loader2 className="w-5 h-5 animate-spin" />
                    <span>Procesando...</span>
                  </>
                ) : (
                  <span>{isRegisterMode ? 'Registrarme' : 'Iniciar Sesión'}</span>
                )}
              </button>
            </form>

            <div className="text-center mt-6">
              <span className="text-xs text-slate-400 font-bold">
                {isRegisterMode ? '¿Ya tienes una cuenta?' : '¿Aún no tienes cuenta?'}
              </span>
              <button
                type="button"
                onClick={() => setIsRegisterMode(!isRegisterMode)}
                className="text-xs text-emerald-500 font-black hover:text-emerald-600 transition ml-1 underline"
              >
                {isRegisterMode ? 'Inicia Sesión' : 'Regístrate'}
              </button>
            </div>
          </div>
        )}

        {/* ==========================================
             VIEW: MERCHANT DASHBOARD
             ========================================== */}
        {currentView === 'dashboard' && (
          <div className="space-y-6 animate-fade-in-up">
            {/* Merchant Identity header */}
            <div className="bg-white rounded-3xl p-6 border border-slate-100 shadow-xl shadow-slate-100/50 flex justify-between items-center gap-4">
              <div className="flex items-center gap-3">
                <PagoYaLogo size="md" />
                <div>
                  <span className="text-[10px] font-bold text-emerald-500 uppercase tracking-widest leading-none">Portal de Control</span>
                  <h2 className="text-xl font-black text-slate-900 leading-tight">
                    {userProfile?.full_name || sessionUser?.email?.split('@')[0] || 'Comercio'}
                  </h2>
                  <div className="flex gap-1.5 mt-0.5">
                    <span className="text-[10px] font-black uppercase text-slate-400">
                      ID: {sessionUser?.id?.substring(0, 8)}...
                    </span>
                  </div>
                </div>
              </div>

              <button
                type="button"
                onClick={handleLogout}
                className="text-red-500 hover:text-red-600 font-bold text-xs bg-red-50 hover:bg-red-100 px-4 py-2.5 rounded-xl transition-all hover:scale-105"
              >
                <span className="flex items-center gap-1.5">
                  <LogOut className="w-3.5 h-3.5" />
                  Salir
                </span>
              </button>
            </div>

            {/* Dashboard Tabs Selectors */}
            <div className="bg-slate-200/60 p-1 rounded-2xl flex gap-1 shadow-sm">
              <button
                type="button"
                onClick={() => setDashboardTab('cobros')}
                className={`flex-1 py-3 text-center font-black text-xs rounded-xl transition ${
                  dashboardTab === 'cobros'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-500 hover:text-slate-700 hover:bg-white/30'
                }`}
              >
                📋 Cobros
              </button>
              <button
                type="button"
                onClick={() => setDashboardTab('perfil')}
                className={`flex-1 py-3 text-center font-black text-xs rounded-xl transition ${
                  dashboardTab === 'perfil'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-500 hover:text-slate-700 hover:bg-white/30'
                }`}
              >
                ⚙️ Mi Pago Móvil
              </button>
              {userProfile?.rol === 'admin' && (
                <button
                  type="button"
                  onClick={() => setDashboardTab('admin')}
                  className={`flex-1 py-3 text-center font-black text-xs rounded-xl transition ${
                    dashboardTab === 'admin'
                      ? 'bg-white text-slate-900 shadow-sm'
                      : 'text-slate-500 hover:text-slate-700 hover:bg-white/30'
                  }`}
                >
                  🛡️ Admin
                </button>
              )}
            </div>

            {/* SUB-VIEW: COBROS */}
            {dashboardTab === 'cobros' && (
              <div className="space-y-5 animate-fade-in">
                {/* Sharing unique dynamic payment link */}
                <div className="bg-gradient-to-r from-emerald-500 to-teal-600 text-white p-5 rounded-3xl shadow-lg shadow-emerald-500/10 space-y-3.5">
                  <div className="flex items-center gap-2 text-white">
                    <Smartphone className="w-5 h-5" />
                    <p className="font-extrabold text-sm uppercase tracking-wide">Tu Link de Cobro Único</p>
                  </div>
                  <p className="text-xs text-emerald-50/90 leading-relaxed">
                    Comparte este enlace a tus clientes por WhatsApp o SMS. Cada enlace generado es de <strong>UN SOLO USO</strong> para mayor seguridad.
                  </p>

                  <div className="flex gap-2">
                    <input
                      type="text"
                      readOnly
                      value={shareLinkInput}
                      className="flex-grow bg-white/20 border border-white/10 rounded-xl px-3 py-2 text-xs font-mono text-white focus:outline-none select-all placeholder-white/50"
                    />
                    <button
                      type="button"
                      onClick={() => copyToClipboard(shareLinkInput, 'shareLink')}
                      className="bg-white text-emerald-600 font-black text-xs px-4 py-2.5 rounded-xl transition hover:bg-emerald-50 shadow-md flex items-center gap-1 hover:scale-102 shrink-0"
                    >
                      {copiedStates['shareLink'] ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                      <span>{copiedStates['shareLink'] ? '¡Copiado!' : 'Copiar'}</span>
                    </button>
                  </div>

                  <div className="grid grid-cols-2 gap-2">
                    <button
                      type="button"
                      onClick={handleRegenerateLink}
                      className="bg-white/10 text-white font-bold text-xs py-2.5 rounded-xl hover:bg-white/25 transition border border-white/20 flex items-center justify-center gap-1"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Nuevo Link</span>
                    </button>

                    <button
                      type="button"
                      onClick={() => setShowQrModal(true)}
                      className="bg-white text-emerald-700 font-extrabold text-xs py-2.5 rounded-xl hover:bg-emerald-50 transition flex items-center justify-center gap-1 shadow-sm"
                    >
                      <QrCode className="w-3.5 h-3.5 text-emerald-600" />
                      <span>Ver mi QR</span>
                    </button>
                  </div>
                </div>

                {/* Historial header */}
                <div className="flex justify-between items-center px-1 pt-1.5">
                  <div className="flex items-center gap-2">
                    <h3 className="font-black text-slate-900 text-base">Historial de Pagos</h3>
                    <span className="bg-emerald-100 text-emerald-800 font-black text-xs px-2.5 py-0.5 rounded-full">
                      {pagosList.length}
                    </span>
                  </div>

                  {pagosList.length > 0 && (
                    <button
                      type="button"
                      onClick={handleExportMerchantExcel}
                      className="flex items-center gap-1.5 bg-slate-900 text-white text-xs font-black px-3.5 py-2 rounded-xl hover:bg-slate-800 transition shadow-sm hover:scale-102"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-400" />
                      <span>Excel</span>
                    </button>
                  )}
                </div>

                {/* History list */}
                <div className="space-y-3">
                  {isPagosLoading ? (
                    <div className="py-12 flex flex-col items-center text-slate-400 gap-2.5">
                      <Loader2 className="w-8 h-8 animate-spin text-emerald-500" />
                      <p className="text-xs font-bold uppercase tracking-wider text-slate-400">Consultando historial...</p>
                    </div>
                  ) : pagosList.length === 0 ? (
                    <div className="bg-white rounded-3xl p-10 border border-slate-100 shadow text-center text-slate-400 flex flex-col items-center justify-center gap-3">
                      <div className="w-16 h-16 bg-slate-50 text-slate-400 rounded-full flex items-center justify-center">
                        <Smartphone className="w-8 h-8" />
                      </div>
                      <div>
                        <h4 className="font-extrabold text-slate-700 text-sm">No has recibido pagos todavía</h4>
                        <p className="text-xs text-slate-400 mt-1 max-w-xs mx-auto leading-relaxed">
                          Envía tu link de cobro único a tus clientes para comenzar a recibir notificaciones automáticas.
                        </p>
                      </div>
                    </div>
                  ) : (
                    pagosList.map((pago, idx) => (
                      <div
                        key={pago.id || idx}
                        onClick={() => handleOpenPagoDetail(pago)}
                        className="bg-white p-4 rounded-3xl border-l-4 border-emerald-500 card-shadow flex justify-between items-center cursor-pointer transition hover:-translate-y-0.5"
                      >
                        <div className="space-y-1 pr-3 max-w-[70%]">
                          <p className="font-extrabold text-slate-900 leading-snug truncate text-sm">
                            {pago.nombre || 'Anónimo'}
                          </p>
                          <p className="text-emerald-600 font-extrabold text-xs">
                            {pago.monto} Bs <span className="text-slate-450 font-normal">| {pago.concepto || 'Sin concepto'}</span>
                          </p>
                          <div className="flex items-center gap-1.5 text-[9px] font-bold text-slate-400">
                            <span>Ref: {pago.referencia}</span>
                            <span>•</span>
                            <span>{pago.fecha_registro ? new Date(pago.fecha_registro).toLocaleString('es-VE') : 'Reciente'}</span>
                          </div>
                        </div>

                        <div className="shrink-0 flex items-center gap-2">
                          {pago.url_imagen ? (
                            <div className="w-12 h-12 rounded-xl overflow-hidden border border-slate-100 bg-slate-50 shadow-sm">
                              <img src={pago.url_imagen} alt="Capture" className="w-full h-full object-cover" />
                            </div>
                          ) : (
                            <div className="w-12 h-12 bg-slate-50 border border-slate-100 rounded-xl flex items-center justify-center text-slate-400">
                              <Upload className="w-4 h-4" />
                            </div>
                          )}
                          <button
                            type="button"
                            className="text-[10px] font-black text-emerald-600 bg-emerald-50 px-2.5 py-1.5 rounded-lg hover:bg-emerald-100 transition"
                          >
                            Ver
                          </button>
                        </div>
                      </div>
                    ))
                  )}
                </div>
              </div>
            )}

            {/* SUB-VIEW: PERFIL COBROS */}
            {dashboardTab === 'perfil' && (
              <div className="bg-white rounded-3xl p-6 border border-slate-100 shadow-xl shadow-slate-100/50 space-y-4 animate-fade-in">
                <div>
                  <h3 className="font-black text-lg text-slate-900">Configura tus Datos de Cobro</h3>
                  <p className="text-xs text-slate-450 mt-1">
                    Estos datos serán mostrados a tus deudores o clientes finales en la pantalla de reporte de pago móvil.
                  </p>
                </div>

                {/* QR IMPORTER SYSTEM */}
                <div className="bg-emerald-50/40 rounded-2xl p-4 border border-emerald-100/80 flex flex-col gap-3">
                  <div className="flex gap-3">
                    <div className="bg-emerald-500 text-white w-9 h-9 rounded-xl flex items-center justify-center shrink-0 shadow-sm">
                      <QrCode className="w-5 h-5" />
                    </div>
                    <div>
                      <h4 className="font-extrabold text-xs text-emerald-900 flex items-center gap-1.5">
                        Importar desde Código QR
                        <span className="bg-emerald-200/50 text-emerald-800 text-[8px] font-black uppercase px-1.5 py-0.5 rounded tracking-wide">Ahorra tiempo</span>
                      </h4>
                      <p className="text-[10px] text-emerald-700/95 font-medium leading-relaxed mt-0.5">
                        Sube la imagen de tu Pago Móvil o usa tu cámara. El sistema rellenará banco, teléfono y cédula al instante.
                      </p>
                    </div>
                  </div>

                  <div className="grid grid-cols-2 gap-2 mt-1">
                    {/* Upload QR Image Button */}
                    <label className="bg-white border border-slate-200 hover:border-emerald-300 rounded-xl px-3 py-2 flex items-center justify-center gap-1.5 cursor-pointer hover:bg-emerald-50/20 transition shadow-sm text-[10px] font-black text-slate-700 h-9.5">
                      <Upload className="w-3.5 h-3.5 text-emerald-500" />
                      <span>Subir Imagen QR</span>
                      <input 
                        type="file" 
                        accept="image/*" 
                        onChange={handleQrFileUpload} 
                        className="hidden" 
                      />
                    </label>

                    {/* Camera QR Scan Button */}
                    <button
                      type="button"
                      onClick={startCameraScanning}
                      className="bg-white border border-slate-200 hover:border-emerald-300 rounded-xl px-3 py-2 flex items-center justify-center gap-1.5 hover:bg-emerald-50/20 transition shadow-sm text-[10px] font-black text-slate-700 h-9.5"
                    >
                      <Camera className="w-3.5 h-3.5 text-emerald-500" />
                      <span>Escanear con Cámara</span>
                    </button>
                  </div>

                  {qrScanError && (
                    <div className="bg-rose-50 border border-rose-100 rounded-xl p-3 flex gap-2 text-rose-800 text-[10px] font-bold mt-1">
                      <AlertTriangle className="w-3.5 h-3.5 shrink-0 text-rose-500 mt-0.5" />
                      <p>{qrScanError}</p>
                    </div>
                  )}
                </div>

                <div className="space-y-4.5">
                  {/* Name */}
                  <div>
                    <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Tu Nombre o Empresa</label>
                    <input
                      type="text"
                      required
                      value={perfName}
                      onChange={(e) => setPerfName(e.target.value)}
                      placeholder="Ej. Inversiones Pérez C.A."
                      className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                    />
                  </div>

                  {/* Banco */}
                  <div>
                    <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Banco Destino</label>
                    <input
                      type="text"
                      value={perfBanco}
                      onChange={(e) => setPerfBanco(e.target.value)}
                      placeholder="Ej. Banesco (0102)"
                      className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                    />
                  </div>

                  {/* Telefono */}
                  <div>
                    <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Teléfono Pago Móvil</label>
                    <input
                      type="text"
                      value={perfTelefono}
                      onChange={(e) => setPerfTelefono(e.target.value)}
                      placeholder="Ej. 04141234567"
                      className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                    />
                  </div>

                  {/* Cedula / RIF */}
                  <div>
                    <label className="block text-xs font-bold text-slate-400 mb-1 ml-1">Cédula o RIF</label>
                    <input
                      type="text"
                      value={perfCedula}
                      onChange={(e) => setPerfCedula(e.target.value)}
                      placeholder="Ej. V-12345678"
                      className="w-full p-3.5 bg-slate-50 border border-slate-200 rounded-2xl font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 transition-all duration-300"
                    />
                  </div>

                  {/* Save profile button */}
                  <button
                    type="button"
                    onClick={handleSaveProfile}
                    disabled={isSavingProfile}
                    className="w-full bg-emerald-500 text-white py-4 rounded-2xl font-black text-base shadow-lg shadow-emerald-500/20 hover:bg-emerald-600 transition active:scale-98 flex items-center justify-center gap-2 mt-2"
                  >
                    {isSavingProfile ? (
                      <>
                        <Loader2 className="w-5 h-5 animate-spin" />
                        <span>Guardando...</span>
                      </>
                    ) : (
                      <span>Guardar Configuración</span>
                    )}
                  </button>

                  {/* Real-time self-updating QR Code */}
                  {perfTelefono && perfBanco && (
                    <div className="mt-4 p-4 bg-slate-50 border border-slate-150 border-dashed rounded-2xl flex flex-col items-center justify-center text-center animate-fade-in">
                      <div className="flex items-center gap-1.5 mb-2.5">
                        <QrCode className="w-4 h-4 text-emerald-500" />
                        <span className="text-[10px] font-black uppercase text-slate-400 tracking-wider">Tu Código QR Generado</span>
                      </div>
                      <div className="bg-white p-3 rounded-xl border border-slate-100 shadow-sm mb-3">
                        <img
                          src={`https://api.qrserver.com/v1/create-qr-code/?size=150x150&data=${encodeURIComponent(generatePagoMovilQrString(perfBanco, perfTelefono, perfCedula))}`}
                          alt="QR Comercio"
                          className="w-32 h-32 object-contain"
                          referrerPolicy="no-referrer"
                        />
                      </div>
                      <p className="text-[10px] text-slate-450 max-w-[200px] leading-relaxed mb-2 font-medium">
                        Este código QR utiliza el estándar interbancario de Suiche 7B para evitar montos por defecto.
                      </p>
                      <button
                        type="button"
                        onClick={() => {
                          const data = generatePagoMovilQrString(perfBanco, perfTelefono, perfCedula);
                          copyToClipboard(data, 'qr_raw_merchant');
                        }}
                        className="text-[10px] font-black text-emerald-600 hover:text-emerald-700 bg-emerald-50 hover:bg-emerald-100 px-3.5 py-1.5 rounded-lg transition"
                      >
                        {copiedStates['qr_raw_merchant'] ? '¡Copiado!' : 'Copiar Texto del QR'}
                      </button>
                    </div>
                  )}
                </div>
              </div>
            )}

            {/* SUB-VIEW: ADMIN */}
            {dashboardTab === 'admin' && userProfile?.rol === 'admin' && (
              <div className="bg-white rounded-3xl p-6 border border-slate-100 shadow-xl shadow-slate-100/50 space-y-6 animate-fade-in">
                <div className="flex items-center gap-2 border-b border-slate-100 pb-3">
                  <Shield className="w-5 h-5 text-amber-500" />
                  <h3 className="font-black text-lg text-slate-900">Panel de Administración</h3>
                </div>

                {/* Statistics counters */}
                <div className="grid grid-cols-3 gap-2 text-center select-none">
                  <div className="bg-slate-50 rounded-2xl p-3 border border-slate-100">
                    <p className="text-2xl font-black text-emerald-600">{adminStats.totalComercios}</p>
                    <p className="text-[10px] font-bold text-slate-450 uppercase">Comercios</p>
                  </div>
                  <div className="bg-slate-50 rounded-2xl p-3 border border-slate-100">
                    <p className="text-2xl font-black text-blue-600">{adminStats.totalPagos}</p>
                    <p className="text-[10px] font-bold text-slate-450 uppercase">Pagos Totales</p>
                  </div>
                  <div className="bg-slate-50 rounded-2xl p-3 border border-slate-100">
                    <p className="text-2xl font-black text-amber-600">{adminStats.pagosHoy}</p>
                    <p className="text-[10px] font-bold text-slate-450 uppercase">Registrados Hoy</p>
                  </div>
                </div>

                {/* Merchants configuration table */}
                <div className="space-y-2.5">
                  <h4 className="font-extrabold text-sm text-slate-800">📋 Comercios Registrados</h4>
                  <div className="overflow-x-auto rounded-2xl border border-slate-100">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead>
                        <tr className="bg-slate-50 border-b border-slate-100 text-slate-500 font-black">
                          <th className="p-3">Comercio</th>
                          <th className="p-3">Contacto</th>
                          <th className="p-3 text-center">Estado</th>
                          <th className="p-3 text-right">Acción</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 font-medium">
                        {isAdminLoading ? (
                          <tr>
                            <td colSpan={4} className="p-4 text-center text-slate-500 animate-pulse">
                              Cargando comercios...
                            </td>
                          </tr>
                        ) : adminComercios.length === 0 ? (
                          <tr>
                            <td colSpan={4} className="p-4 text-center text-slate-400">
                              ℹ️ No hay comercios registrados en el sistema.
                            </td>
                          </tr>
                        ) : (
                          adminComercios.map((comercio) => (
                            <tr key={comercio.id} className="hover:bg-slate-50/55 transition">
                              <td className="p-3 font-bold text-slate-800">{comercio.full_name || 'Sin Nombre'}</td>
                              <td className="p-3 text-slate-450">{comercio.email || 'N/A'}</td>
                              <td className="p-3 text-center">
                                <span className={`inline-block px-2.5 py-0.5 rounded-full font-black text-[9px] ${
                                  comercio.activo
                                    ? 'bg-emerald-50 text-emerald-700'
                                    : 'bg-rose-50 text-rose-700'
                                }`}>
                                  {comercio.activo ? 'Activo' : 'Inactivo'}
                                </span>
                              </td>
                              <td className="p-3 text-right">
                                <button
                                  type="button"
                                  onClick={() => handleToggleMerchantActive(comercio.id, comercio.activo)}
                                  className={`px-2.5 py-1.5 rounded-lg font-black text-[10px] transition ${
                                    comercio.activo
                                      ? 'bg-rose-50 text-rose-600 hover:bg-rose-100'
                                      : 'bg-emerald-50 text-emerald-600 hover:bg-emerald-100'
                                  }`}
                                >
                                  {comercio.activo ? 'Desactivar' : 'Activar'}
                                </button>
                              </td>
                            </tr>
                          ))
                        )}
                      </tbody>
                    </table>
                  </div>
                </div>

                {/* System actions */}
                <div className="border-t border-slate-100 pt-4 space-y-2.5">
                  <h4 className="font-extrabold text-sm text-slate-800">🔧 Herramientas de Administrador</h4>
                  <div className="flex flex-wrap gap-2">
                    <button
                      type="button"
                      onClick={handleAdminGenerateTxtReport}
                      className="bg-slate-800 text-white font-bold text-xs px-4 py-2.5 rounded-xl hover:bg-slate-700 transition"
                    >
                      📊 Reporte TXT
                    </button>
                    <button
                      type="button"
                      onClick={handleAdminExportAllExcel}
                      className="bg-blue-600 text-white font-bold text-xs px-4 py-2.5 rounded-xl hover:bg-blue-700 transition flex items-center gap-1 shadow-sm"
                    >
                      <FileSpreadsheet className="w-4 h-4" />
                      <span>Exportar Todo a Excel</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setShowActivateMerchantForm(!showActivateMerchantForm);
                      }}
                      className="bg-emerald-500 text-white font-bold text-xs px-4 py-2.5 rounded-xl hover:bg-emerald-600 transition"
                    >
                      ✅ Activar Comercio por ID
                    </button>
                  </div>

                  {showActivateMerchantForm && (
                    <div className="bg-slate-50 border border-slate-200/80 rounded-2xl p-4.5 space-y-3 mt-3 shadow-inner max-w-md animate-fade-in">
                      <div className="flex justify-between items-center">
                        <span className="text-[11px] font-black text-slate-500 uppercase tracking-wider">Activar Comercio</span>
                        <button 
                          type="button" 
                          onClick={() => {
                            setShowActivateMerchantForm(false);
                            setMerchantIdToActivate('');
                          }} 
                          className="text-slate-400 hover:text-slate-650 font-extrabold text-[10px]"
                        >
                          Cancelar
                        </button>
                      </div>
                      <div className="flex gap-2">
                        <input
                          type="text"
                          value={merchantIdToActivate}
                          onChange={(e) => setMerchantIdToActivate(e.target.value)}
                          placeholder="Introduce el ID del comercio..."
                          className="flex-1 px-3 py-2.5 bg-white border border-slate-200 rounded-xl font-bold text-slate-800 text-xs focus:outline-none focus:ring-2 focus:ring-emerald-500/20"
                        />
                        <button
                          type="button"
                          onClick={async () => {
                            if (!merchantIdToActivate.trim()) {
                              triggerToast("⚠️ Por favor ingresa un ID", "warning");
                              return;
                            }
                            await handleToggleMerchantActive(merchantIdToActivate, false, true);
                            setMerchantIdToActivate('');
                            setShowActivateMerchantForm(false);
                          }}
                          className="bg-emerald-500 text-white font-extrabold text-xs px-4 py-2.5 rounded-xl hover:bg-emerald-600 transition"
                        >
                          Activar
                        </button>
                      </div>
                      <p className="text-[10px] text-slate-500 italic">
                        El ID de comercio se encuentra en la lista de comercios de arriba, o en el perfil de cada usuario.
                      </p>
                    </div>
                  )}
                </div>

                {/* System diagnostic logs */}
                <div className="border-t border-slate-100 pt-4 space-y-2">
                  <h4 className="font-extrabold text-sm text-slate-800">📜 Logs del Sistema</h4>
                  <div className="bg-slate-900 rounded-2xl p-4 max-h-40 overflow-y-auto font-mono text-[10px] text-slate-300 space-y-1.5">
                    {adminLogs.map((log) => (
                      <div key={log.id} className="flex gap-2">
                        <span className="text-slate-500 shrink-0 select-none">[{log.timestamp}]</span>
                        <span className={
                          log.type === 'success' ? 'text-emerald-400' :
                          log.type === 'error' ? 'text-rose-400' :
                          log.type === 'warning' ? 'text-amber-400' : 'text-slate-300'
                        }>{log.text}</span>
                      </div>
                    ))}
                  </div>
                </div>
              </div>
            )}
          </div>
        )}

      </main>

      {/* ==========================================
           MODAL: CONFIRMACION DE PAGO ENVIADO (DEUDOR)
           ========================================== */}
      {showConfirmModal && confirmPagoData && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white p-6 rounded-3xl w-full max-w-sm border border-slate-100 shadow-2xl text-center relative animate-fade-in-up">
            <div className="w-16 h-16 bg-emerald-50 text-emerald-500 rounded-full flex items-center justify-center mx-auto mb-4 animate-bounce">
              <Check className="w-8 h-8 stroke-[3]" />
            </div>

            <h2 className="text-xl font-black text-slate-900">¡Pago Registrado!</h2>
            <p className="text-xs text-slate-400 mt-1 mb-5">El comercio ha sido notificado exitosamente.</p>

            {/* Receipt Summary Box */}
            <div className="text-left space-y-1.5 bg-slate-50 p-4 rounded-2xl border border-dashed border-slate-200 mb-5 text-xs font-bold text-slate-700">
              <div className="flex justify-between border-b border-slate-200/50 py-1.5">
                <span className="text-slate-400">Cliente</span>
                <span className="text-slate-900">{confirmPagoData.nombre}</span>
              </div>
              <div className="flex justify-between border-b border-slate-200/50 py-1.5">
                <span className="text-slate-400">Concepto</span>
                <span className="text-slate-900">{confirmPagoData.concepto}</span>
              </div>
              <div className="flex justify-between border-b border-slate-200/50 py-1.5">
                <span className="text-slate-400">Monto</span>
                <span className="text-emerald-600 font-extrabold text-sm">{confirmPagoData.monto} Bs</span>
              </div>
              <div className="flex justify-between py-1.5">
                <span className="text-slate-400">Referencia</span>
                <span className="text-slate-900">{confirmPagoData.referencia}</span>
              </div>
            </div>

            <div className="space-y-2">
              <button
                type="button"
                onClick={() => handleDownloadTxtReceipt(confirmPagoData)}
                className="w-full py-4 bg-emerald-500 text-white rounded-2xl font-black text-sm shadow-md hover:bg-emerald-600 transition flex items-center justify-center gap-1.5"
              >
                <Download className="w-4 h-4" />
                <span>Descargar Comprobante</span>
              </button>
              
              <button
                type="button"
                onClick={() => {
                  setShowConfirmModal(false);
                  setConfirmPagoData(null);
                }}
                className="w-full py-3 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-2xl font-extrabold text-sm transition"
              >
                Cerrar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==========================================
           MODAL: DETALLES DE COMPROBANTE (DASHBOARD)
           ========================================== */}
      {showDetailModal && selectedPagoDetail && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white p-6 rounded-3xl w-full max-w-sm border border-slate-100 shadow-2xl flex flex-col max-h-[90vh] relative animate-fade-in-up">
            
            <div className="flex justify-between items-center mb-4 pb-2 border-b border-slate-100">
              <h2 className="text-lg font-black text-slate-900">Comprobante de Pago</h2>
              <button
                type="button"
                onClick={() => {
                  setShowDetailModal(false);
                  setSelectedPagoDetail(null);
                }}
                className="text-slate-400 hover:text-slate-600 transition p-1"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Receipt Summary Box */}
            <div className="text-left space-y-1.5 bg-slate-50 p-4 rounded-2xl border border-slate-100 mb-4 text-xs font-bold text-slate-700">
              <div className="flex justify-between border-b border-slate-200/50 py-1.5">
                <span className="text-slate-400">Cliente</span>
                <span className="text-slate-900">{selectedPagoDetail.nombre}</span>
              </div>
              <div className="flex justify-between border-b border-slate-200/50 py-1.5">
                <span className="text-slate-400">Concepto</span>
                <span className="text-slate-900">{selectedPagoDetail.concepto}</span>
              </div>
              <div className="flex justify-between border-b border-slate-200/50 py-1.5">
                <span className="text-slate-400">Monto</span>
                <span className="text-emerald-600 font-extrabold text-sm">{selectedPagoDetail.monto} Bs</span>
              </div>
              <div className="flex justify-between border-b border-slate-200/50 py-1.5">
                <span className="text-slate-400">Referencia</span>
                <span className="text-slate-900">{selectedPagoDetail.referencia}</span>
              </div>
              <div className="flex justify-between py-1.5">
                <span className="text-slate-400">Registrado</span>
                <span className="text-slate-500 font-bold">
                  {selectedPagoDetail.fecha_registro ? new Date(selectedPagoDetail.fecha_registro).toLocaleString('es-VE') : 'N/A'}
                </span>
              </div>
            </div>

            {/* Full Screen screenshot thumbnail view */}
            {selectedPagoDetail.url_imagen ? (
              <div className="flex-grow overflow-y-auto rounded-2xl border border-slate-150 bg-slate-100 p-2 flex items-center justify-center relative group max-h-[35vh]">
                <img
                  src={selectedPagoDetail.url_imagen}
                  alt="Capture de transferencia"
                  className="max-w-full max-h-full object-contain rounded-xl shadow-md border border-white"
                />
                <a
                  href={selectedPagoDetail.url_imagen}
                  target="_blank"
                  rel="noreferrer"
                  className="absolute bottom-3 right-3 bg-slate-900/80 text-white p-2 rounded-xl backdrop-blur-md opacity-0 group-hover:opacity-100 transition duration-200 hover:scale-105 flex items-center gap-1 text-[10px] font-bold"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  <span>Ampliar</span>
                </a>
              </div>
            ) : (
              <div className="h-28 rounded-2xl border border-slate-100 bg-slate-50 flex flex-col items-center justify-center text-slate-400 gap-1 select-none">
                <Upload className="w-6 h-6 text-slate-350" />
                <span className="text-[10px] font-bold">Sin comprobante digital adjunto</span>
              </div>
            )}

            {/* Actions */}
            <div className="mt-4 space-y-2">
              <button
                type="button"
                onClick={() => handleDownloadTxtReceipt(selectedPagoDetail)}
                className="w-full py-3.5 bg-emerald-500 hover:bg-emerald-600 text-white font-black text-xs rounded-2xl transition shadow-md flex items-center justify-center gap-1.5"
              >
                <Download className="w-4 h-4" />
                <span>Descargar Comprobante</span>
              </button>

              {/* Delete Payment Option */}
              {showDeleteConfirm ? (
                <div className="bg-red-50 border border-red-100 rounded-2xl p-3 text-center space-y-2">
                  <p className="text-[11px] font-extrabold text-red-700 leading-normal">
                    ¿Estás seguro de que deseas eliminar permanentemente este registro de pago?
                  </p>
                  <div className="flex gap-2 justify-center">
                    <button
                      type="button"
                      disabled={isDeletingPago}
                      onClick={() => handleDeletePago(selectedPagoDetail)}
                      className="bg-red-600 hover:bg-red-700 text-white font-black text-[10px] px-3.5 py-2 rounded-xl transition flex items-center gap-1 shadow-sm disabled:opacity-50"
                    >
                      {isDeletingPago ? (
                        <Loader2 className="w-3.5 h-3.5 animate-spin" />
                      ) : (
                        <Trash2 className="w-3.5 h-3.5" />
                      )}
                      <span>Eliminar</span>
                    </button>
                    <button
                      type="button"
                      disabled={isDeletingPago}
                      onClick={() => setShowDeleteConfirm(false)}
                      className="bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold text-[10px] px-3.5 py-2 rounded-xl transition"
                    >
                      Cancelar
                    </button>
                  </div>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => setShowDeleteConfirm(true)}
                  className="w-full py-3 bg-red-50 hover:bg-red-100 text-red-600 rounded-2xl font-black text-xs transition flex items-center justify-center gap-1.5 border border-red-100/50"
                >
                  <Trash2 className="w-4 h-4" />
                  <span>Eliminar Registro</span>
                </button>
              )}

              <button
                type="button"
                onClick={() => {
                  setShowDetailModal(false);
                  setSelectedPagoDetail(null);
                }}
                className="w-full py-3 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-2xl font-extrabold text-xs transition"
              >
                Cerrar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==========================================
           MODAL: CODIGO QR PAGO MOVIL
           ========================================== */}
      {showQrModal && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white p-6 rounded-3xl w-full max-w-sm border border-slate-100 shadow-2xl text-center relative animate-fade-in-up">
            <div className="flex justify-between items-center mb-4 pb-2 border-b border-slate-100">
              <div className="flex items-center gap-1.5">
                <QrCode className="w-5 h-5 text-emerald-500" />
                <h2 className="text-base font-black text-slate-900">QR de Pago Móvil</h2>
              </div>
              <button
                type="button"
                onClick={() => setShowQrModal(false)}
                className="text-slate-400 hover:text-slate-600 transition p-1"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <p className="text-xs text-slate-500 mb-4 leading-relaxed">
              Escanea este código QR con la cámara o desde tu aplicación bancaria para realizar el Pago Móvil.
            </p>

            {/* QR Code Frame */}
            <div className="bg-slate-50 p-6 rounded-2xl border border-slate-100 flex flex-col items-center justify-center mb-4 shadow-inner">
              <div className="bg-white p-4 rounded-xl shadow-md border border-slate-100">
                <img
                  src={`https://api.qrserver.com/v1/create-qr-code/?size=200x200&data=${encodeURIComponent(
                    (() => {
                      const activeQrProfile = currentView === 'deudor' ? merchantProfile : userProfile;
                      return activeQrProfile 
                        ? generatePagoMovilQrString(activeQrProfile.banco || '', activeQrProfile.telefono || '', activeQrProfile.cedula || '')
                        : '';
                    })()
                  )}`}
                  alt="QR Pago Móvil"
                  className="w-44 h-44 object-contain"
                  referrerPolicy="no-referrer"
                />
              </div>
              
              <div className="mt-4 text-center space-y-1 text-xs">
                <p className="font-extrabold text-slate-800">
                  {currentView === 'deudor' ? merchantProfile?.full_name : userProfile?.full_name}
                </p>
                <p className="text-[10px] text-slate-500 font-mono">
                  Banco: {currentView === 'deudor' ? merchantProfile?.banco : userProfile?.banco}
                </p>
                <p className="text-[10px] text-slate-500 font-mono">
                  Teléfono: {currentView === 'deudor' ? merchantProfile?.telefono : userProfile?.telefono}
                </p>
                <p className="text-[10px] text-slate-500 font-mono">
                  CI/RIF: {currentView === 'deudor' ? merchantProfile?.cedula : userProfile?.cedula}
                </p>
              </div>
            </div>

            <button
              type="button"
              onClick={() => {
                const activeQrProfile = currentView === 'deudor' ? merchantProfile : userProfile;
                const dataStr = activeQrProfile 
                  ? generatePagoMovilQrString(activeQrProfile.banco || '', activeQrProfile.telefono || '', activeQrProfile.cedula || '')
                  : '';
                copyToClipboard(dataStr, 'qr_raw');
              }}
              className="w-full py-3.5 bg-slate-950 text-white font-extrabold text-xs rounded-2xl hover:bg-slate-850 active:scale-98 transition flex items-center justify-center gap-1.5"
            >
              <Copy className="w-3.5 h-3.5" />
              <span>Copiar Datos del QR</span>
            </button>
          </div>
        </div>
      )}

      {/* ==========================================
           MODAL: CALCULADORA BÁSICA
           ========================================== */}
      {showConverter && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white p-6 rounded-3xl w-full max-w-sm border border-slate-100 shadow-2xl flex flex-col relative animate-fade-in-up">
            
            <div className="flex justify-between items-center mb-4 pb-2 border-b border-slate-100">
              <div className="flex items-center gap-1.5">
                <Calculator className="w-5 h-5 text-slate-700" />
                <h2 className="text-base font-black text-slate-900">Calculadora</h2>
              </div>
              <button
                type="button"
                onClick={() => setShowConverter(false)}
                className="text-slate-400 hover:text-slate-600 transition p-1"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* CONTENT: MATH CALCULATOR */}
            <div className="space-y-4">
              {/* Calculator Display Screen */}
              <div className="bg-slate-900 rounded-2xl p-4 text-right font-mono text-white min-h-[64px] flex flex-col justify-center shadow-inner relative overflow-hidden">
                <span className="text-[9px] font-bold uppercase tracking-widest text-slate-500 absolute top-2 left-3">Resultado</span>
                <span className="text-lg font-bold mt-1 tracking-tight truncate select-all">
                  {calcDisplay || '0'}
                </span>
              </div>

              {/* Arithmetic Pad Grid */}
              <div className="grid grid-cols-4 gap-2">
                {['C', 'back', '/', '*'].map((char) => (
                  <button
                    key={char}
                    type="button"
                    onClick={() => handleCalcBtn(char)}
                    className={`py-3 font-black text-xs rounded-xl active:scale-95 transition ${
                      char === 'C' ? 'bg-rose-50 text-rose-600 hover:bg-rose-100' :
                      char === 'back' ? 'bg-slate-100 text-slate-600 hover:bg-slate-200' : 'bg-slate-150 text-slate-850 hover:bg-slate-200'
                    }`}
                  >
                    {char === 'back' ? '←' : char}
                  </button>
                ))}

                {['7', '8', '9', '-'].map((char) => (
                  <button
                    key={char}
                    type="button"
                    onClick={() => handleCalcBtn(char)}
                    className={`py-3 font-black text-xs rounded-xl active:scale-95 transition ${
                      char === '-' ? 'bg-slate-150 text-slate-800 hover:bg-slate-200' : 'bg-white border border-slate-200 text-slate-805 hover:bg-slate-50'
                    }`}
                  >
                    {char}
                  </button>
                ))}

                {['4', '5', '6', '+'].map((char) => (
                  <button
                    key={char}
                    type="button"
                    onClick={() => handleCalcBtn(char)}
                    className={`py-3 font-black text-xs rounded-xl active:scale-95 transition ${
                      char === '+' ? 'bg-slate-150 text-slate-800 hover:bg-slate-200' : 'bg-white border border-slate-200 text-slate-805 hover:bg-slate-50'
                    }`}
                  >
                    {char}
                  </button>
                ))}

                <div className="col-span-3 grid grid-cols-3 gap-2">
                  {['1', '2', '3', '0', '.'].map((char) => (
                    <button
                      key={char}
                      type="button"
                      onClick={() => handleCalcBtn(char)}
                      className={`py-3 font-black text-xs rounded-xl active:scale-95 transition bg-white border border-slate-200 text-slate-805 hover:bg-slate-50 ${
                        char === '0' ? 'col-span-2' : ''
                      }`}
                    >
                      {char}
                    </button>
                  ))}
                </div>

                {/* Equals block */}
                <button
                  type="button"
                  onClick={() => handleCalcBtn('=')}
                  className="bg-emerald-500 text-white font-black text-sm rounded-xl hover:bg-emerald-600 active:scale-95 transition flex items-center justify-center h-full"
                >
                  =
                </button>
              </div>

              <button
                type="button"
                disabled={!calcDisplay || calcDisplay === 'Error'}
                onClick={() => applyConvertedAmount(calcDisplay)}
                className="w-full py-3.5 bg-slate-950 disabled:opacity-50 text-white font-black text-xs rounded-2xl shadow-md hover:bg-slate-850 transition flex items-center justify-center gap-1.5"
              >
                <Check className="w-4 h-4 text-white" />
                <span>Aplicar Resultado</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ==========================================
           MODAL: ESCANER DE CAMARA QR
           ========================================== */}
      {showCameraScannerModal && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-50 flex items-center justify-center p-4">
          <div className="bg-white p-6 rounded-3xl w-full max-w-sm border border-slate-100 shadow-2xl flex flex-col relative animate-fade-in-up">
            
            <div className="flex justify-between items-center mb-4 pb-2 border-b border-slate-100">
              <div className="flex items-center gap-1.5">
                <Camera className="w-5 h-5 text-emerald-500 animate-pulse" />
                <h2 className="text-base font-black text-slate-900">Escanear Pago Móvil QR</h2>
              </div>
              <button
                type="button"
                onClick={stopCameraScanning}
                className="text-slate-400 hover:text-slate-600 transition p-1"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <p className="text-xs text-slate-500 mb-4 leading-relaxed font-medium">
              Apunta con tu cámara trasera hacia el código QR de tu Pago Móvil. Se detectará y escaneará automáticamente.
            </p>

            <div className="relative rounded-2xl overflow-hidden bg-slate-950 aspect-square flex items-center justify-center border border-slate-800 shadow-inner">
              {isCameraLoading ? (
                <div className="flex flex-col items-center justify-center text-slate-400 gap-2 p-6 text-center">
                  <Loader2 className="w-8 h-8 animate-spin text-emerald-500" />
                  <p className="text-xs font-black text-slate-300">Iniciando cámara...</p>
                </div>
              ) : (
                <>
                  <video
                    ref={videoRef}
                    className="w-full h-full object-cover"
                    playsInline
                    muted
                  />
                  {/* Subtle target reticle over video to guide alignment */}
                  <div className="absolute inset-8 border-2 border-dashed border-emerald-400/60 rounded-xl pointer-events-none flex items-center justify-center">
                    <div className="w-4 h-4 border-t-2 border-l-2 border-emerald-400 absolute top-0 left-0"></div>
                    <div className="w-4 h-4 border-t-2 border-r-2 border-emerald-400 absolute top-0 right-0"></div>
                    <div className="w-4 h-4 border-b-2 border-l-2 border-emerald-400 absolute bottom-0 left-0"></div>
                    <div className="w-4 h-4 border-b-2 border-r-2 border-emerald-400 absolute bottom-0 right-0"></div>
                  </div>
                </>
              )}
            </div>

            <button
              type="button"
              onClick={stopCameraScanning}
              className="mt-4 w-full py-3.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-extrabold text-xs rounded-2xl transition"
            >
              Cancelar
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
