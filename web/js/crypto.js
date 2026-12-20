/**
 * MÔ-ĐUN MÃ HÓA DỮ LIỆU CHUẨN AES-256-GCM (Web Crypto API thuần)
 * - Không cần thư viện ngoài, hoạt động trực tiếp trên trình duyệt (HTTPS / localhost) và Node.js v20+.
 * - Dùng để mã hóa dữ liệu trước khi lưu trữ hoặc xuất bản sao lưu (.nkenc),
 *   đồng thời giải mã lại chính xác 100% khi cần xem hoặc xuất Excel gốc.
 */

const ENVELOPE_FORMAT = "NK_AP1_ENCRYPTED_V1";
const PBKDF2_ITERATIONS = 250000;
const SALT_BYTES = 16;
const IV_BYTES = 12;

function getWebCrypto() {
  const c = globalThis.crypto;
  if (!c || !c.subtle || !c.getRandomValues) {
    throw new Error(
      "Trình duyệt không hỗ trợ Web Crypto API (hãy mở ứng dụng qua HTTPS hoặc http://127.0.0.1)."
    );
  }
  return c;
}

function bytesToBase64(bytes) {
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function base64ToBytes(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

async function deriveAesKey(passphrase, saltBytes, iterations = PBKDF2_ITERATIONS) {
  const cryptoObj = getWebCrypto();
  const encoder = new TextEncoder();
  const keyMaterial = await cryptoObj.subtle.importKey(
    "raw",
    encoder.encode(passphrase),
    "PBKDF2",
    false,
    ["deriveKey"]
  );
  return cryptoObj.subtle.deriveKey(
    {
      name: "PBKDF2",
      salt: saltBytes,
      iterations,
      hash: "SHA-256"
    },
    keyMaterial,
    { name: "AES-GCM", length: 256 },
    false,
    ["encrypt", "decrypt"]
  );
}

function validatePassphrase(passphrase) {
  const s = String(passphrase ?? "");
  if (s.trim().length < 6) {
    throw new Error("Mật khẩu mã hóa / giải mã phải có ít nhất 6 ký tự.");
  }
  return s;
}

/**
 * Mã hóa một object dữ liệu bất kỳ thành gói JSON mã hóa chuẩn AES-256-GCM.
 */
export async function encryptData(payloadObj, passphrase) {
  const validPass = validatePassphrase(passphrase);
  const cryptoObj = getWebCrypto();
  const salt = cryptoObj.getRandomValues(new Uint8Array(SALT_BYTES));
  const iv = cryptoObj.getRandomValues(new Uint8Array(IV_BYTES));
  const key = await deriveAesKey(validPass, salt, PBKDF2_ITERATIONS);

  const encoder = new TextEncoder();
  const plaintextBytes = encoder.encode(JSON.stringify(payloadObj));
  const ciphertextBuffer = await cryptoObj.subtle.encrypt(
    { name: "AES-GCM", iv },
    key,
    plaintextBytes
  );

  const recordCount = Array.isArray(payloadObj?.citizens)
    ? payloadObj.citizens.length
    : Array.isArray(payloadObj)
      ? payloadObj.length
      : 0;

  return {
    format: ENVELOPE_FORMAT,
    alg: "AES-256-GCM",
    kdf: "PBKDF2-SHA256",
    iterations: PBKDF2_ITERATIONS,
    exportedAt: new Date().toISOString(),
    recordCount,
    salt: bytesToBase64(salt),
    iv: bytesToBase64(iv),
    ciphertext: bytesToBase64(new Uint8Array(ciphertextBuffer))
  };
}

/**
 * Giải mã gói JSON .nkenc về object gốc.
 */
export async function decryptData(envelopeObj, passphrase) {
  const validPass = validatePassphrase(passphrase);
  if (!envelopeObj || envelopeObj.format !== ENVELOPE_FORMAT) {
    throw new Error("Định dạng tệp sao lưu mã hóa không hợp lệ (cần tệp .nkenc chuẩn NK_AP1_ENCRYPTED_V1).");
  }
  if (!envelopeObj.salt || !envelopeObj.iv || !envelopeObj.ciphertext) {
    throw new Error("Tệp sao lưu mã hóa bị thiếu dữ liệu hoặc đã bị hỏng.");
  }

  const cryptoObj = getWebCrypto();
  const salt = base64ToBytes(envelopeObj.salt);
  const iv = base64ToBytes(envelopeObj.iv);
  const ciphertext = base64ToBytes(envelopeObj.ciphertext);
  const iterations = Number(envelopeObj.iterations) || PBKDF2_ITERATIONS;

  let plaintextBuffer;
  try {
    const key = await deriveAesKey(validPass, salt, iterations);
    plaintextBuffer = await cryptoObj.subtle.decrypt(
      { name: "AES-GCM", iv },
      key,
      ciphertext
    );
  } catch {
    throw new Error("Sai mật khẩu giải mã hoặc tệp dữ liệu đã bị hỏng.");
  }

  try {
    const decoder = new TextDecoder();
    return JSON.parse(decoder.decode(plaintextBuffer));
  } catch {
    throw new Error("Sai mật khẩu giải mã hoặc tệp dữ liệu đã bị hỏng.");
  }
}

/**
 * Mã hóa danh sách nhân khẩu và tải xuống file sao lưu .nkenc.
 */
export async function downloadEncryptedBackup(
  citizens,
  passphrase,
  filenamePrefix = "NhanKhau_Ap1_MaHoa",
  exportedBy = "",
  extraData = null
) {
  const payload = {
    version: 1,
    exportedBy,
    exportedAt: new Date().toISOString(),
    citizens
  };
  if (extraData && typeof extraData === "object") {
    if (extraData.marksStore) payload.marksStore = extraData.marksStore;
    if (extraData.reportHeader) payload.reportHeader = extraData.reportHeader;
    if (Array.isArray(extraData.meetings)) payload.meetings = extraData.meetings;
  }
  const envelope = await encryptData(payload, passphrase);

  const now = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  const stamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}`;
  const fileName = `${filenamePrefix}_${stamp}.nkenc`;

  const blob = new Blob([JSON.stringify(envelope, null, 2)], {
    type: "application/json;charset=utf-8"
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);

  return { fileName, recordCount: envelope.recordCount };
}
