const PIN_HASH_PREFIX = 'sha256:';
const PIN_SALT = 'SMA_SITE_GAG_C0013W1_PIN_V1::';

export function isHashedPin(stored: string): boolean {
  return String(stored || '').startsWith(PIN_HASH_PREFIX);
}

export async function hashPin(rawPin: string): Promise<string> {
  const clean = String(rawPin || '').trim();
  if (!clean) return '';
  if (isHashedPin(clean)) return clean;

  try {
    if (typeof crypto !== 'undefined' && crypto.subtle && typeof TextEncoder !== 'undefined') {
      const data = new TextEncoder().encode(`${PIN_SALT}${clean}`);
      const digest = await crypto.subtle.digest('SHA-256', data);
      const hex = Array.from(new Uint8Array(digest))
        .map((b) => b.toString(16).padStart(2, '0'))
        .join('');
      return `${PIN_HASH_PREFIX}${hex}`;
    }
  } catch {
    // Fallback if SubtleCrypto unavailable in insecure context
  }
  return clean;
}

export async function verifyPinMatch(inputPin: string, storedPin: string): Promise<boolean> {
  const cleanInput = String(inputPin || '').trim();
  const cleanStored = String(storedPin || '').trim();
  if (!cleanInput || !cleanStored) return false;
  if (!isHashedPin(cleanStored)) {
    return cleanInput === cleanStored;
  }
  const hashedInput = await hashPin(cleanInput);
  return hashedInput === cleanStored;
}
