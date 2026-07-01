export interface PagoMovilData {
  banco: string;
  telefono: string;
  cedula: string;
  raw?: string;
}

export const VENEZUELAN_BANKS = [
  { code: '0102', name: 'Banco de Venezuela', keywords: ['venezuela', 'bdv', '0102', 'banco de venezuela'] },
  { code: '0134', name: 'Banesco', keywords: ['banesco', '0134', 'banesco banco universal'] },
  { code: '0105', name: 'Mercantil', keywords: ['mercantil', '0105', 'banco mercantil'] },
  { code: '0108', name: 'Provincial', keywords: ['provincial', 'bbva', '0108', 'banco provincial'] },
  { code: '0114', name: 'Bancaribe', keywords: ['bancaribe', 'caribe', '0114'] },
  { code: '0115', name: 'Banco Exterior', keywords: ['exterior', '0115', 'banco exterior'] },
  { code: '0128', name: 'Banco Caroní', keywords: ['caroni', '0128', 'banco caroni'] },
  { code: '0151', name: 'BFC Banco Fondo Común', keywords: ['fondo comun', 'bfc', '0151'] },
  { code: '0163', name: 'Banco del Tesoro', keywords: ['tesoro', '0163', 'banco del tesoro'] },
  { code: '0168', name: 'Banplus', keywords: ['banplus', '0168'] },
  { code: '0169', name: 'Mi Banco', keywords: ['mi banco', '0169'] },
  { code: '0171', name: 'Banco Activo', keywords: ['activo', '0171', 'banco activo'] },
  { code: '0172', name: 'Bancamiga', keywords: ['bancamiga', '0172', 'bancamiga banco universal'] },
  { code: '0174', name: 'Banfanb', keywords: ['banfanb', '0174'] },
  { code: '0175', name: 'Banco Bicentenario', keywords: ['bicentenario', '0175', 'banco bicentenario'] },
  { code: '0177', name: 'Bancrecer', keywords: ['bancrecer', '0177'] },
  { code: '0191', name: 'BNC (Banco Nacional de Crédito)', keywords: ['nacional de credito', 'bnc', '0191', 'banco nacional de credito'] }
];

/**
 * Searches for a bank matching a code, name, or keywords.
 */
export function findBank(search: string): { code: string; name: string } | null {
  if (!search) return null;
  const cleanSearch = search.toLowerCase().trim();

  // 1. Direct code search
  const foundByCode = VENEZUELAN_BANKS.find(b => cleanSearch.includes(b.code));
  if (foundByCode) return foundByCode;

  // 2. Keyword search
  const foundByKeyword = VENEZUELAN_BANKS.find(b => 
    b.keywords.some(kw => cleanSearch.includes(kw))
  );
  if (foundByKeyword) return foundByKeyword;

  return null;
}

/**
 * Parses raw text from a Pago Móvil QR code.
 * Handles various interbank formats, CSV format, labeled format, and raw string formats.
 */
export function parsePagoMovilQr(text: string): PagoMovilData | null {
  if (!text) return null;
  
  let banco = '';
  let telefono = '';
  let cedula = '';

  const cleanText = text.trim();

  // --- 1. Try JSON Parsing ---
  try {
    const data = JSON.parse(cleanText);
    if (data && typeof data === 'object') {
      const b = data.banco || data.bank || data.code || data.bankCode || '';
      const t = data.telefono || data.phone || data.celular || data.tel || '';
      const c = data.cedula || data.rif || data.ci || data.id || '';
      
      if (b || t || c) {
        const found = findBank(b.toString());
        return {
          banco: found ? `${found.name} (${found.code})` : b.toString(),
          telefono: t.toString().replace(/\D/g, ''),
          cedula: c.toString().trim(),
          raw: cleanText
        };
      }
    }
  } catch (e) {
    // Continue with text parsing if JSON fails
  }

  // --- 2. Try URL-style/Query Param Parsing ---
  // E.g. "banco=0102&telefono=04141234567&cedula=12345678" or "pagomovil?bco=0102&cel=04141234567..."
  if (cleanText.includes('=') && (cleanText.includes('&') || cleanText.includes(';'))) {
    const params = new URLSearchParams(cleanText.replace(/^[^\?]*\?/, ''));
    const b = params.get('banco') || params.get('bco') || params.get('bank') || '';
    const t = params.get('telefono') || params.get('tel') || params.get('cel') || params.get('phone') || '';
    const c = params.get('cedula') || params.get('ci') || params.get('rif') || '';

    if (b || t || c) {
      const found = findBank(b);
      return {
        banco: found ? `${found.name} (${found.code})` : b,
        telefono: t.replace(/\D/g, ''),
        cedula: c.toUpperCase().trim(),
        raw: cleanText
      };
    }
  }

  // --- 3. Explicit Key-Value Labeled Parsing (Our Generated Format & Others) ---
  // E.g. "Pago Movil: Banco Banesco, Cel: 04141234567, CI: V-12345678"
  
  // Extract Phone: look for cellphone pattern in Venezuela (starting with 0414, 0424, 0412, 0416, 0426)
  const phoneRegex = /(?:cel|tel|telefono|celular|phone|tlf)?\s*[:=]?\s*(0412\d{7}|0414\d{7}|0424\d{7}|0416\d{7}|0426\d{7}|584\d{9}|\+584\d{9})/i;
  const phoneMatch = cleanText.match(phoneRegex);
  if (phoneMatch) {
    telefono = phoneMatch[1].replace(/\D/g, '');
    if (telefono.startsWith('58')) {
      telefono = '0' + telefono.substring(2);
    }
  }

  // Extract Cédula / RIF: look for CI / RIF patterns
  const cedulaRegex = /(?:ci|cedula|rif|id|documento|identificacion|c\.i)\s*[:=]?\s*([vejpgvejpg\-]?\s*\d{6,9})/i;
  const cedulaMatch = cleanText.match(cedulaRegex);
  if (cedulaMatch) {
    cedula = cedulaMatch[1].toUpperCase().replace(/\s+/g, '').replace('-', '');
  }

  // Extract Bank
  const bankRegex = /(?:banco|bank|bco|entidad|destino)\s*[:=]?\s*([a-zA-Z0-9\s\(\)\.\-]{2,30})/i;
  const bankMatch = cleanText.match(bankRegex);
  if (bankMatch) {
    const bankVal = bankMatch[1].trim();
    const found = findBank(bankVal);
    if (found) {
      banco = `${found.name} (${found.code})`;
    } else {
      banco = bankVal;
    }
  }

  // --- 4. Separation Style Parsing (Comma, Semicolon, Pipe separated) ---
  // E.g. "0102,04141234567,V12345678" or "0102;04141234567;12345678"
  if (!telefono || !cedula || !banco) {
    const separators = [',', ';', '|', '\n', '\t'];
    let parts: string[] = [];
    for (const sep of separators) {
      if (cleanText.includes(sep)) {
        parts = cleanText.split(sep).map(p => p.trim());
        break;
      }
    }

    if (parts.length >= 2) {
      for (const part of parts) {
        const digitsOnly = part.replace(/\D/g, '');
        
        // 4-digit bank code starting with 01
        if (/^01\d{2}$/.test(digitsOnly) && !banco) {
          const found = findBank(digitsOnly);
          banco = found ? `${found.name} (${found.code})` : digitsOnly;
        }
        // Phone number
        else if (/^(0412\d{7}|0414\d{7}|0424\d{7}|0416\d{7}|0426\d{7})$/.test(digitsOnly) && !telefono) {
          telefono = digitsOnly;
        }
        else if (/^(584\d{9})$/.test(digitsOnly) && !telefono) {
          telefono = '0' + digitsOnly.substring(2);
        }
        // Cédula or RIF
        else if (/^[vejpgvejpg\-]?\d{6,9}$/i.test(part) && !cedula) {
          cedula = part.toUpperCase().replace('-', '').trim();
        }
      }
    }
  }

  // --- 5. Global RegExp Fallback Search ---
  // If some fields were still not extracted, look anywhere in the string for specific matches
  if (!telefono) {
    const phoneMatchGlobal = cleanText.match(/\b(0412\d{7}|0414\d{7}|0424\d{7}|0416\d{7}|0426\d{7})\b/);
    if (phoneMatchGlobal) telefono = phoneMatchGlobal[1];
  }
  if (!cedula) {
    // Matches 6-9 digits, optionally preceded by V/E/J/G
    const cedulaMatchGlobal = cleanText.match(/\b([vejpgVEJPG]?\s*\d{6,9})\b/);
    if (cedulaMatchGlobal) {
      cedula = cedulaMatchGlobal[1].toUpperCase().replace(/\s+/g, '').replace('-', '');
    }
  }
  if (!banco) {
    // Matches 4 digit starting with 01
    const bankMatchGlobal = cleanText.match(/\b(01\d{2})\b/);
    if (bankMatchGlobal) {
      const found = findBank(bankMatchGlobal[1]);
      banco = found ? `${found.name} (${found.code})` : bankMatchGlobal[1];
    }
  }

  // If we have at least telefono and cedula, or telefono and banco, it's a valid Pago Móvil!
  if (telefono || cedula || banco) {
    return {
      banco,
      telefono,
      cedula: formatCedula(cedula),
      raw: cleanText
    };
  }

  return null;
}

/**
 * Formats a cédula with the standard V- or J- prefix if missing.
 */
function formatCedula(val: string): string {
  if (!val) return '';
  const clean = val.toUpperCase().trim().replace('-', '');
  if (/^\d+$/.test(clean)) {
    // Default to V- if numeric only
    return `V-${clean}`;
  }
  // If it has a prefix, make sure it has a hyphen
  if (/^[VEJGP]\d+$/.test(clean)) {
    return `${clean[0]}-${clean.substring(1)}`;
  }
  return val;
}

/**
 * Generates the standard, official interbank Pago Móvil QR data string.
 * Format: banco,telefono,cedula (no spaces, e.g., "0102,04160656561,V16515351").
 * This ensures maximum compatibility across all banking apps and keeps the amount/concept fields empty.
 */
export function generatePagoMovilQrString(banco: string, telefono: string, cedula: string): string {
  const bankInfo = findBank(banco);
  const bankCode = bankInfo ? bankInfo.code : banco.replace(/\D/g, '').substring(0, 4);
  
  let phone = telefono.replace(/\D/g, '');
  if (phone.startsWith('58')) {
    phone = '0' + phone.substring(2);
  }
  
  const docClean = cedula.toUpperCase().replace('-', '').replace(/\s+/g, '');
  
  if (bankCode && phone && docClean) {
    return `${bankCode},${phone},${docClean}`;
  }
  
  // Fallback to what we have if some parts are missing
  return `${bankCode || ''},${phone || ''},${docClean || ''}`;
}

