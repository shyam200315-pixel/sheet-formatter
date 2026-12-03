const CRED_STORAGE_KEY = "shyam_biometric_cred_id";
const DEVICE_ID_KEY = "shyam_device_id";
const APPROVED_CACHE_KEY = "shyam_biometric_approved";

export function isBiometricApprovedCached() {
  if (typeof window === "undefined") return false;
  return localStorage.getItem(APPROVED_CACHE_KEY) === "true";
}

export function setBiometricApprovedCache(isApproved) {
  if (typeof window === "undefined") return;
  if (isApproved) {
    localStorage.setItem(APPROVED_CACHE_KEY, "true");
  } else {
    localStorage.removeItem(APPROVED_CACHE_KEY);
  }
}

export function getOrCreateDeviceId() {
  if (typeof window === "undefined") return "server";
  let id = localStorage.getItem(DEVICE_ID_KEY);
  if (!id) {
    if (window.crypto && typeof window.crypto.randomUUID === "function") {
      id = window.crypto.randomUUID();
    } else {
      id = `dev_${Date.now()}_${Math.random().toString(36).slice(2, 10)}`;
    }
    localStorage.setItem(DEVICE_ID_KEY, id);
  }
  return id;
}

function bufferToBase64Url(buffer) {
  const bytes = new Uint8Array(buffer);
  let str = "";
  for (const byte of bytes) {
    str += String.fromCharCode(byte);
  }
  return btoa(str).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function base64UrlToBuffer(base64Url) {
  const padding = "=".repeat((4 - (base64Url.length % 4)) % 4);
  const base64 = (base64Url + padding).replace(/-/g, "+").replace(/_/g, "/");
  const raw = atob(base64);
  const bytes = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i++) {
    bytes[i] = raw.charCodeAt(i);
  }
  return bytes.buffer;
}

export function isBiometricSupported() {
  return (
    typeof window !== "undefined" &&
    window.isSecureContext &&
    typeof window.PublicKeyCredential !== "undefined" &&
    !!navigator.credentials
  );
}

export function isBiometricEnrolled() {
  if (!isBiometricSupported()) return false;
  return !!localStorage.getItem(CRED_STORAGE_KEY);
}

export async function registerBiometric() {
  if (!isBiometricSupported()) {
    throw new Error("Biometric unlock requires HTTPS or localhost.");
  }

  const challenge = new Uint8Array(32);
  window.crypto.getRandomValues(challenge);

  const userId = new Uint8Array(16);
  window.crypto.getRandomValues(userId);

  const credential = await navigator.credentials.create({
    publicKey: {
      challenge,
      rp: {
        name: "Sheet Formatter",
        id: window.location.hostname,
      },
      user: {
        id: userId,
        name: "shyam",
        displayName: "Shyam",
      },
      pubKeyCredParams: [
        { type: "public-key", alg: -7 }, // ES256
        { type: "public-key", alg: -257 }, // RS256
      ],
      authenticatorSelection: {
        authenticatorAttachment: "platform",
        userVerification: "required",
        residentKey: "preferred",
      },
      timeout: 60000,
    },
  });

  if (!credential || !credential.rawId) {
    throw new Error("Could not create biometric credential.");
  }

  localStorage.setItem(CRED_STORAGE_KEY, bufferToBase64Url(credential.rawId));
  return true;
}

export async function verifyBiometric() {
  if (!isBiometricSupported()) {
    throw new Error("Biometric unlock requires HTTPS or localhost.");
  }

  const storedCredId = localStorage.getItem(CRED_STORAGE_KEY);
  if (!storedCredId) {
    throw new Error("Fingerprint is not set up on this device yet.");
  }

  const challenge = new Uint8Array(32);
  window.crypto.getRandomValues(challenge);

  const assertion = await navigator.credentials.get({
    publicKey: {
      challenge,
      rpId: window.location.hostname,
      allowCredentials: [
        {
          id: base64UrlToBuffer(storedCredId),
          type: "public-key",
          transports: ["internal"],
        },
      ],
      userVerification: "required",
      timeout: 60000,
    },
  });

  return !!assertion;
}

export function clearBiometric() {
  localStorage.removeItem(CRED_STORAGE_KEY);
  localStorage.removeItem(APPROVED_CACHE_KEY);
}
