// This file replaces the Firebase integration with a custom NestJS REST API backend.
// We kept the file name `firebaseConfig.js` temporarily so we don't have to change 
// import statements across the frontend codebase, ensuring a smooth transition.

const API_BASE = import.meta.env.VITE_API_URL || 'http://localhost:3000/api/sync';

// Sync event listeners for UI status indicators
let syncListeners = [];
let currentSyncState = {
  status: "idle", // 'idle' | 'syncing' | 'synced' | 'error'
  lastSyncedAt: null,
  errorMsg: null,
  cloudRowCount: 0
};

export function subscribeSyncStatus(listener) {
  syncListeners.push(listener);
  listener(currentSyncState);
  return () => {
    syncListeners = syncListeners.filter(l => l !== listener);
  };
}

function updateSyncStatus(update) {
  currentSyncState = { ...currentSyncState, ...update };
  syncListeners.forEach(listener => {
    try {
      listener(currentSyncState);
    } catch (e) {
      console.warn("Sync listener error", e);
    }
  });
}

export function getSyncStatus() {
  return currentSyncState;
}

let targetListeners = [];
let deadStockListeners = [];
let loyaltyListeners = [];
let stockListeners = [];
let biometricListeners = [];

export function subscribeToTargetUpdates(listener) {
  targetListeners.push(listener);
  return () => {
    targetListeners = targetListeners.filter(l => l !== listener);
  };
}

export function subscribeToDeadStockUpdates(listener) {
  deadStockListeners.push(listener);
  return () => {
    deadStockListeners = deadStockListeners.filter(l => l !== listener);
  };
}

export function subscribeToLoyaltyUpdates(listener) {
  loyaltyListeners.push(listener);
  return () => {
    loyaltyListeners = loyaltyListeners.filter(l => l !== listener);
  };
}

export function subscribeToStockUpdates(listener) {
  stockListeners.push(listener);
  return () => {
    stockListeners = stockListeners.filter(l => l !== listener);
  };
}

export function subscribeToBiometricUpdates(listener) {
  biometricListeners.push(listener);
  return () => {
    biometricListeners = biometricListeners.filter(l => l !== listener);
  };
}

export function subscribeToCloudUpdates(onUpdate) {
  const eventSource = new EventSource(`${API_BASE}/updates`);
  eventSource.onmessage = (event) => {
    try {
      const parsedData = JSON.parse(event.data);
      if (parsedData.type === 'target_update') {
        targetListeners.forEach(listener => {
          try { listener(parsedData.data); } catch (err) { console.warn("Target listener error:", err); }
        });
      } else if (parsedData.type === 'deadstock_update') {
        deadStockListeners.forEach(listener => {
          try { listener(parsedData.data); } catch (err) { console.warn("DeadStock listener error:", err); }
        });
      } else if (parsedData.type === 'loyalty_update') {
        cachedLoyaltyData = null;
        loyaltyListeners.forEach(listener => {
          try { listener(parsedData.data); } catch (err) { console.warn("Loyalty listener error:", err); }
        });
      } else if (parsedData.type === 'stock_update') {
        stockListeners.forEach(listener => {
          try { listener(parsedData.data); } catch (err) { console.warn("Stock listener error:", err); }
        });
      } else if (parsedData.type === 'biometric_update') {
        biometricListeners.forEach(listener => {
          try { listener(parsedData.data); } catch (err) { console.warn("Biometric listener error:", err); }
        });
      } else if (parsedData.type === 'update') {
        onUpdate();
      }
    } catch (e) {
      console.warn("SSE Parse Error:", e);
    }
  };
  eventSource.onerror = (e) => {
    console.warn("SSE Error", e);
  };
  return () => {
    eventSource.close();
  };
}

export async function saveTargetsToCloud(targets) {
  try {
    const response = await fetch(`${API_BASE}/targets`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ targets }),
    });
    if (!response.ok) {
      throw new Error(`Failed to save targets: ${await response.text()}`);
    }
    return await response.json();
  } catch (err) {
    console.warn("API Save Targets Warning:", err.message);
    throw err;
  }
}

export async function loadTargetsFromCloud() {
  try {
    const response = await fetch(`${API_BASE}/targets`, {
      method: 'GET',
      cache: 'no-store',
      headers: {
        'Cache-Control': 'no-cache, no-store, must-revalidate',
        'Pragma': 'no-cache',
      }
    });
    if (response.ok) {
      return await response.json();
    }
    return null;
  } catch (err) {
    console.warn("API Load Targets Warning:", err.message);
    return null;
  }
}

export async function saveToCloud(data, onProgress = null, appendMode = false) {
  updateSyncStatus({ status: "syncing", errorMsg: null });

  try {
    if (!data || !Array.isArray(data) || data.length === 0) {
      if (!appendMode) await clearFromCloud();
      return true;
    }

    const batchSize = 10000;
    const totalBatches = Math.ceil(data.length / batchSize);
    
    // Send data in batches
    for (let i = 0; i < totalBatches; i++) {
      const batchData = data.slice(i * batchSize, (i + 1) * batchSize);
      
      if (onProgress) {
        onProgress({ 
          uploadedChunks: i + 1, 
          totalChunks: totalBatches, 
          uploadedRows: Math.min((i + 1) * batchSize, data.length), 
          totalRows: data.length 
        });
      }

      // If appendMode is true, ALWAYS append. Otherwise, only append after the first batch.
      const isAppend = appendMode ? true : (i > 0);

      const response = await fetch(`${API_BASE}/upload`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ data: batchData, isAppend }),
      });

      if (!response.ok) {
        throw new Error(`Server returned ${response.status}: ${await response.text()}`);
      }
    }

    // After all batches, get the final metadata update
    const metadataResp = await fetch(`${API_BASE}/metadata`);
    if (metadataResp.ok) {
      const result = await metadataResp.json();
      updateSyncStatus({
        status: "synced",
        lastSyncedAt: result.updatedAt || new Date().toISOString(),
        cloudRowCount: data.length
      });
    }

    return true;
  } catch (e) {
    console.warn("API Save Warning:", e.message);
    updateSyncStatus({
      status: "error",
      errorMsg: e.message
    });
    throw e;
  }
}

export async function loadFromCloud() {
  try {
    updateSyncStatus({ status: "syncing", errorMsg: null });

    const response = await fetch(`${API_BASE}/download`, {
      method: 'GET',
      cache: 'no-store', // Prevent browser from caching the GET request
      headers: {
        'Cache-Control': 'no-cache, no-store, must-revalidate',
        'Pragma': 'no-cache',
        'Expires': '0'
      }
    });
    
    if (response.status === 404) {
      updateSyncStatus({ status: "idle", cloudRowCount: 0 });
      return null;
    }

    if (!response.ok) {
      throw new Error(`Server returned ${response.status}: ${await response.text()}`);
    }

    const result = await response.json();
    const allRows = result.data || [];

    updateSyncStatus({
      status: "synced",
      lastSyncedAt: result.updatedAt || new Date().toISOString(),
      cloudRowCount: allRows.length
    });

    return allRows.length > 0 ? allRows : null;
  } catch (e) {
    console.warn("API Load Warning (IndexedDB will be used):", e.message);
    updateSyncStatus({ status: "error", errorMsg: e.message });
    return null;
  }
}

export async function getCloudMetadata() {
  try {
    const response = await fetch(`${API_BASE}/metadata`);
    if (response.ok) {
      return await response.json();
    }
    return null;
  } catch (e) {
    return null;
  }
}

export async function clearFromCloud() {
  try {
    const response = await fetch(`${API_BASE}/clear`, { method: 'DELETE' });
    if (response.ok) {
      updateSyncStatus({ status: "idle", cloudRowCount: 0, lastSyncedAt: null });
      return true;
    }
    return false;
  } catch (e) {
    console.warn("API Clear Warning:", e.message);
    return false;
  }
}

export async function deleteFileFromCloud(fileId) {
  try {
    const response = await fetch(`${API_BASE}/file/${encodeURIComponent(fileId)}`, { method: 'DELETE' });
    if (!response.ok) {
      console.warn("Delete file failed:", response.status, await response.text());
      return false;
    }
    const result = await response.json();
    console.log(`[deleteFileFromCloud] fileId=${fileId}, deletedCount=${result.deletedCount}`);
    return result;
  } catch (e) {
    console.warn("API Delete File Warning:", e.message);
    return { success: false, deletedCount: 0, error: e.message };
  }
}

export async function deleteDateFromCloud(dateStr) {
  try {
    const response = await fetch(`${API_BASE}/date/${dateStr}`, { method: 'DELETE' });
    return response.ok;
  } catch (e) {
    console.warn("API Delete Date Warning:", e.message);
    return false;
  }
}

// =========================================================================
// TABLE 2: DEAD STOCK SALES RECORD CLOUD API
// =========================================================================

export async function saveDeadStockToCloud(data, onProgress = null, appendMode = false) {
  try {
    if (!data || !Array.isArray(data) || data.length === 0) {
      if (!appendMode) await clearDeadStockFromCloud();
      return true;
    }

    const batchSize = 10000;
    const totalBatches = Math.ceil(data.length / batchSize);

    for (let i = 0; i < totalBatches; i++) {
      const batchData = data.slice(i * batchSize, (i + 1) * batchSize);
      if (onProgress) {
        onProgress({
          uploadedChunks: i + 1,
          totalChunks: totalBatches,
          uploadedRows: Math.min((i + 1) * batchSize, data.length),
          totalRows: data.length
        });
      }

      const isAppend = appendMode ? true : (i > 0);
      const response = await fetch(`${API_BASE}/deadstock/upload`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ data: batchData, isAppend })
      });

      if (!response.ok) {
        throw new Error(`Server returned ${response.status}: ${await response.text()}`);
      }
    }

    return true;
  } catch (err) {
    console.warn("DeadStock Save Cloud Warning:", err.message);
    throw err;
  }
}

export async function loadDeadStockFromCloud() {
  try {
    const response = await fetch(`${API_BASE}/deadstock/download`, {
      method: 'GET',
      cache: 'no-store',
      headers: {
        'Cache-Control': 'no-cache, no-store, must-revalidate',
        'Pragma': 'no-cache',
      }
    });

    if (response.status === 404) return null;
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    return await response.json();
  } catch (e) {
    console.warn("DeadStock Cloud Load Warning:", e.message);
    if (e.name === 'TypeError' || (e.message && e.message.toLowerCase().includes('fetch'))) {
      throw new Error(`Cannot reach Cloud Backend (${API_BASE}). Please verify the backend server is running.`);
    }
    return null;
  }
}

export async function getDeadStockCloudMetadata() {
  try {
    const response = await fetch(`${API_BASE}/deadstock/metadata`, {
      method: 'GET',
      cache: 'no-store'
    });
    if (response.ok) return await response.json();
    return null;
  } catch (e) {
    console.warn("DeadStock Cloud Metadata Warning:", e.message);
    if (e.name === 'TypeError' || (e.message && e.message.toLowerCase().includes('fetch'))) {
      throw new Error(`Cannot reach Cloud Backend (${API_BASE}). Please verify the backend server is running.`);
    }
    return null;
  }
}

export async function clearDeadStockFromCloud() {
  try {
    const response = await fetch(`${API_BASE}/deadstock/clear`, {
      method: 'DELETE'
    });
    return response.ok;
  } catch (e) {
    console.warn("DeadStock Cloud Clear Warning:", e.message);
    return false;
  }
}

export async function deleteDeadStockFileFromCloud(fileId) {
  try {
    const response = await fetch(`${API_BASE}/deadstock/file/${encodeURIComponent(fileId)}`, {
      method: 'DELETE'
    });
    if (!response.ok) return false;
    return await response.json();
  } catch (e) {
    console.warn("DeadStock Cloud Delete File Warning:", e.message);
    return { success: false, deletedCount: 0 };
  }
}

export async function deleteDeadStockDateFromCloud(dateStr) {
  try {
    const response = await fetch(`${API_BASE}/deadstock/date/${encodeURIComponent(dateStr)}`, {
      method: 'DELETE'
    });
    if (!response.ok) return false;
    return await response.json();
  } catch (e) {
    console.warn("DeadStock Cloud Delete Date Warning:", e.message);
    return { success: false, deletedCount: 0 };
  }
}

// =========================================================================
// TABLE 3: LOYALTY & CUSTOMER AUDIT CLOUD API (WITH IN-MEMORY CACHE)
// =========================================================================

let cachedLoyaltyData = null;

export function invalidateLoyaltyCache() {
  cachedLoyaltyData = null;
}

export async function saveLoyaltyToCloud(data, onProgress = null, appendMode = false) {
  cachedLoyaltyData = null;
  try {
    if (!data || data.length === 0) {
      if (!appendMode) await clearLoyaltyFromCloud();
      return true;
    }

    const batchSize = 5000;
    const totalBatches = Math.ceil(data.length / batchSize);

    for (let i = 0; i < totalBatches; i++) {
      const batchData = data.slice(i * batchSize, (i + 1) * batchSize);
      if (onProgress) {
        onProgress({
          uploadedChunks: i + 1,
          totalChunks: totalBatches,
          uploadedRows: Math.min((i + 1) * batchSize, data.length),
          totalRows: data.length
        });
      }

      const isAppend = appendMode ? true : (i > 0);
      const response = await fetch(`${API_BASE}/loyalty/upload`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ data: batchData, isAppend })
      });

      if (!response.ok) {
        throw new Error(`Server returned ${response.status}: ${await response.text()}`);
      }
    }

    return true;
  } catch (err) {
    console.warn("Loyalty Save Cloud Warning:", err.message);
    throw err;
  }
}

export async function loadLoyaltyFromCloud(forceRefresh = false) {
  if (!forceRefresh && cachedLoyaltyData && cachedLoyaltyData.length > 0) {
    return cachedLoyaltyData;
  }

  try {
    const response = await fetch(`${API_BASE}/loyalty/download`, {
      method: 'GET',
      cache: 'no-store',
      headers: {
        'Cache-Control': 'no-cache, no-store, must-revalidate',
        'Pragma': 'no-cache',
      }
    });

    if (response.status === 404) return [];
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    const data = await response.json();
    cachedLoyaltyData = data;
    return data;
  } catch (e) {
    console.warn("Loyalty Cloud Load Warning:", e.message);
    return cachedLoyaltyData || [];
  }
}

export async function getLoyaltyCloudMetadata() {
  try {
    const response = await fetch(`${API_BASE}/loyalty/metadata`, {
      method: 'GET',
      cache: 'no-store'
    });
    if (response.ok) return await response.json();
    return null;
  } catch (e) {
    console.warn("Loyalty Cloud Metadata Warning:", e.message);
    return null;
  }
}

export async function clearLoyaltyFromCloud() {
  cachedLoyaltyData = null;
  try {
    const response = await fetch(`${API_BASE}/loyalty/clear`, {
      method: 'DELETE'
    });
    return response.ok;
  } catch (e) {
    console.warn("Loyalty Cloud Clear Warning:", e.message);
    return false;
  }
}

export async function deleteLoyaltyFileFromCloud(fileId) {
  cachedLoyaltyData = null;
  try {
    const response = await fetch(`${API_BASE}/loyalty/file/${encodeURIComponent(fileId)}`, {
      method: 'DELETE'
    });
    if (!response.ok) return false;
    return await response.json();
  } catch (e) {
    console.warn("Loyalty Cloud Delete File Warning:", e.message);
    return { success: false, deletedCount: 0 };
  }
}

export async function deleteLoyaltyDateFromCloud(dateStr) {
  cachedLoyaltyData = null;
  try {
    const response = await fetch(`${API_BASE}/loyalty/date/${encodeURIComponent(dateStr)}`, {
      method: 'DELETE'
    });
    if (!response.ok) return false;
    return await response.json();
  } catch (e) {
    console.warn("Loyalty Cloud Delete Date Warning:", e.message);
    return { success: false, deletedCount: 0 };
  }
}

export async function getCloudStorageStats() {
  try {
    const response = await fetch(`${API_BASE}/storage`);
    if (!response.ok) {
      throw new Error(`Storage API error: HTTP ${response.status}`);
    }
    return await response.json();
  } catch (error) {
    console.error("Storage Stats Fetch Error:", error);
    throw error;
  }
}

export async function saveStockToCloud(records, fileName, onProgress) {
  const CHUNK_SIZE = 5000;
  let lastResult = null;
  for (let i = 0; i < records.length; i += CHUNK_SIZE) {
    const chunk = records.slice(i, i + CHUNK_SIZE);
    const isAppend = i > 0;
    const response = await fetch(`${API_BASE}/stock/upload`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ data: chunk, fileName, isAppend }),
    });
    if (!response.ok) {
      throw new Error(`Stock upload failed: ${await response.text()}`);
    }
    lastResult = await response.json();
    if (onProgress) {
      onProgress(Math.min(100, Math.round(((i + chunk.length) / records.length) * 100)));
    }
  }
  return lastResult;
}

export async function loadStockFromCloud() {
  try {
    const response = await fetch(`${API_BASE}/stock/download`, {
      method: 'GET',
      cache: 'no-store',
      headers: {
        'Cache-Control': 'no-cache, no-store, must-revalidate',
        'Pragma': 'no-cache',
      },
    });
    if (response.status === 404 || !response.ok) return [];
    return await response.json();
  } catch (e) {
    console.warn("Stock Cloud Load Warning:", e.message);
    return [];
  }
}

export async function clearStockFromCloud() {
  try {
    const response = await fetch(`${API_BASE}/stock/clear`, {
      method: 'DELETE',
    });
    return response.ok;
  } catch (e) {
    console.warn("Stock Cloud Clear Warning:", e.message);
    return false;
  }
}

export async function requestBiometricAccess(deviceId, deviceName) {
  const response = await fetch(`${API_BASE}/biometric/request`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ deviceId, deviceName }),
  });
  if (!response.ok) {
    throw new Error(`Request failed: ${await response.text()}`);
  }
  return await response.json();
}

export async function getBiometricStatus(deviceId) {
  try {
    const response = await fetch(`${API_BASE}/biometric/status/${encodeURIComponent(deviceId)}`, {
      method: 'GET',
      cache: 'no-store',
    });
    if (!response.ok) return { status: 'none', deviceName: null };
    return await response.json();
  } catch (e) {
    console.warn("Biometric status warning:", e.message);
    return { status: 'none', deviceName: null };
  }
}

export async function getBiometricDevices() {
  const response = await fetch(`${API_BASE}/biometric/devices`, {
    method: 'GET',
    cache: 'no-store',
  });
  if (!response.ok) return [];
  return await response.json();
}

export async function approveBiometricDevice(deviceId) {
  const response = await fetch(`${API_BASE}/biometric/approve/${encodeURIComponent(deviceId)}`, {
    method: 'POST',
  });
  if (!response.ok) throw new Error("Failed to approve device");
  return await response.json();
}

export async function rejectBiometricDevice(deviceId) {
  const response = await fetch(`${API_BASE}/biometric/reject/${encodeURIComponent(deviceId)}`, {
    method: 'POST',
  });
  if (!response.ok) throw new Error("Failed to reject device");
  return await response.json();
}

export async function deleteBiometricDevice(deviceId) {
  const response = await fetch(`${API_BASE}/biometric/${encodeURIComponent(deviceId)}`, {
    method: 'DELETE',
  });
  return response.ok;
}

// Dummy exports to prevent crashes if other files imported Firebase specific stuff
export const db = null;
export function getFirebaseConfig() { return null; }
