const FORMAT = 'notes-encrypted-v1';
const KDF = 'PBKDF2-SHA-256';
const ITERATIONS = 600000;
const AAD = new TextEncoder().encode('Notes|notes-encrypted-v1|1');
const encoder = new TextEncoder();
const MAX_CIPHERTEXT_BYTES = 100 * 1024 * 1024;

// Check the decrypted application structure before returning it to the app.
export function isValidAppData(data) {
  if (!data || typeof data !== 'object' || !Array.isArray(data.projects)) return false;
  if (data.projects.length > 1000) return false;

  for (const project of data.projects) {
    if (!project || typeof project !== 'object') return false;
    if (typeof project.id !== 'string' || typeof project.name !== 'string') return false;
    if (!Array.isArray(project.notes) || project.notes.length > 20) return false;

    for (const note of project.notes) {
      if (!note || typeof note !== 'object') return false;
      if (typeof note.id !== 'string' || typeof note.title !== 'string') return false;
      if (typeof note.content !== 'string') return false;
      if (note.updated !== undefined && typeof note.updated !== 'string') return false;
    }
  }

  if (data.activeProject != null && typeof data.activeProject !== 'string') return false;
  if (data.activeNote != null && typeof data.activeNote !== 'string') return false;
  if (data.theme !== undefined && typeof data.theme !== 'string') return false;
  if (data.language !== undefined && typeof data.language !== 'string') return false;
  return true;
}

function toBase64(bytes) {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return btoa(binary);
}

function fromBase64(value) {
  const binary = atob(value);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

async function deriveKey(password, salt) {
  if (!globalThis.crypto?.subtle) throw new Error('SECURE_CRYPTO_UNAVAILABLE');
  const material = await crypto.subtle.importKey(
    'raw', encoder.encode(password), 'PBKDF2', false, ['deriveKey']
  );
  return crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt, iterations: ITERATIONS, hash: 'SHA-256' },
    material,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
}

export function isEncryptedRecord(record) {
  return record?.format === FORMAT && record?.version === 1;
}

export async function encryptWithKey(data, key, meta) {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const plaintext = encoder.encode(JSON.stringify(data));
  const encrypted = await crypto.subtle.encrypt(
    { name: 'AES-GCM', iv, additionalData: AAD, tagLength: 128 },
    key,
    plaintext
  );
  return {
    id: 'app',
    format: FORMAT,
    version: 1,
    kdf: KDF,
    iterations: ITERATIONS,
    salt: meta.salt,
    iv: toBase64(iv),
    ciphertext: toBase64(new Uint8Array(encrypted)),
    language: meta.language || 'en'
  };
}

export async function createEncryptedRecord(data, password, language = 'en') {
  const saltBytes = crypto.getRandomValues(new Uint8Array(16));
  const salt = toBase64(saltBytes);
  const key = await deriveKey(password, saltBytes);
  const meta = { salt, language };
  const record = await encryptWithKey(data, key, meta);
  return { record, key, meta };
}

export async function decryptEncryptedRecordWithKey(record, key) {
  if (!isEncryptedRecord(record) || record.kdf !== KDF || record.iterations !== ITERATIONS || !key) {
    throw new Error('UNSUPPORTED_ENCRYPTED_FORMAT');
  }
  try {
    const salt = fromBase64(record.salt), iv = fromBase64(record.iv), ciphertext = fromBase64(record.ciphertext);
    if (salt.length !== 16 || iv.length !== 12 || ciphertext.length < 16 || ciphertext.length > MAX_CIPHERTEXT_BYTES) throw new Error('INVALID_ENCRYPTED_RECORD');
    const plaintext = await crypto.subtle.decrypt({ name: 'AES-GCM', iv, additionalData: AAD, tagLength: 128 }, key, ciphertext);
    const data = JSON.parse(new TextDecoder().decode(plaintext));
    if (!isValidAppData(data)) throw new Error('INVALID_APP_DATA');
    return { data, key, meta: { salt: record.salt, language: record.language || 'en' } };
  } catch { throw new Error('DECRYPT_FAILED'); }
}

export async function decryptEncryptedRecord(record, password) {
  if (!isEncryptedRecord(record) || record.kdf !== KDF || record.iterations !== ITERATIONS) {
    throw new Error('UNSUPPORTED_ENCRYPTED_FORMAT');
  }
  try {
    const salt = fromBase64(record.salt);
    const iv = fromBase64(record.iv);
    const ciphertext = fromBase64(record.ciphertext);
    if (salt.length !== 16 || iv.length !== 12 || ciphertext.length < 16 ||
        ciphertext.length > MAX_CIPHERTEXT_BYTES) {
      throw new Error('INVALID_ENCRYPTED_RECORD');
    }
    const key = await deriveKey(password, salt);
    const plaintext = await crypto.subtle.decrypt(
      { name: 'AES-GCM', iv, additionalData: AAD, tagLength: 128 },
      key,
      ciphertext
    );
    const data = JSON.parse(new TextDecoder().decode(plaintext));
    if (!isValidAppData(data)) throw new Error('INVALID_APP_DATA');
    const meta = { salt: record.salt, language: record.language || 'en' };
    return { data, key, meta };
  } catch (error) {
    if (error?.message === 'SECURE_CRYPTO_UNAVAILABLE') throw error;
    throw new Error('DECRYPT_FAILED');
  }
}
