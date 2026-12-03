import React, { useState, useEffect, useRef } from "react";
import toast from "react-hot-toast";
import { Lock, Fingerprint, ArrowLeft, Clock, ShieldAlert, CheckCircle2 } from "lucide-react";
import {
  getOrCreateDeviceId,
  isBiometricSupported,
  isBiometricEnrolled,
  isBiometricApprovedCached,
  setBiometricApprovedCache,
  registerBiometric,
  verifyBiometric,
  clearBiometric,
} from "../utils/biometricAuth";
import {
  getBiometricStatus,
  requestBiometricAccess,
  subscribeToBiometricUpdates,
} from "../firebaseConfig";

export default function PasswordLockScreen({
  featureName,
  unlockButtonText,
  onUnlock,
  onBack,
  accent = "indigo",
  validPassword = "shyam",
}) {
  const expectedPassword = String(validPassword || "shyam").trim().toLowerCase();
  const [password, setPassword] = useState("");
  const [deviceName, setDeviceName] = useState("");
  const [showRequestForm, setShowRequestForm] = useState(false);
  const [enrolled, setEnrolled] = useState(() => isBiometricEnrolled());
  const [approvalStatus, setApprovalStatus] = useState(() =>
    isBiometricEnrolled() && isBiometricApprovedCached() ? "approved" : "loading"
  ); // 'loading' | 'none' | 'pending' | 'approved' | 'rejected'
  const [isBiometricBusy, setIsBiometricBusy] = useState(false);
  const autoPromptedRef = useRef(false);
  const approvalCheckPromiseRef = useRef(null);
  const supported = isBiometricSupported();
  const deviceId = getOrCreateDeviceId();

  const refreshApprovalStatus = async () => {
    if (!supported) {
      setApprovalStatus("none");
      setBiometricApprovedCache(false);
      return "none";
    }
    const res = await getBiometricStatus(deviceId);
    const status = res?.status || "none";
    setApprovalStatus(status);
    setBiometricApprovedCache(status === "approved");
    if (status !== "approved" && isBiometricEnrolled()) {
      clearBiometric();
      setEnrolled(false);
    }
    return status;
  };

  useEffect(() => {
    approvalCheckPromiseRef.current = refreshApprovalStatus();
    const unsub = subscribeToBiometricUpdates(() => {
      approvalCheckPromiseRef.current = refreshApprovalStatus();
    });
    return () => unsub();
  }, []);

  // Auto-open fingerprint prompt immediately when approved & enrolled
  useEffect(() => {
    if (
      supported &&
      approvalStatus === "approved" &&
      enrolled &&
      !autoPromptedRef.current
    ) {
      autoPromptedRef.current = true;
      (async () => {
        setIsBiometricBusy(true);
        try {
          const ok = await verifyBiometric();
          if (ok) {
            // Confirm in parallel that admin hasn't revoked this device
            const latestStatus = approvalCheckPromiseRef.current
              ? await approvalCheckPromiseRef.current
              : "approved";
            if (latestStatus === "approved") {
              toast.success("Fingerprint Verified!");
              onUnlock();
            } else {
              toast.error("Fingerprint access was revoked by Admin.");
            }
          }
        } catch {
          // Silently fall back to manual "Unlock with Fingerprint" button / password
        } finally {
          setIsBiometricBusy(false);
        }
      })();
    }
  }, [supported, approvalStatus, enrolled]);

  const handleLogin = (e) => {
    e.preventDefault();
    if (password.trim().toLowerCase() === expectedPassword) {
      toast.success("Access Granted");
      onUnlock();
    } else {
      toast.error("Incorrect Password");
    }
    setPassword("");
  };

  const handleRequestFingerprint = async (e) => {
    e.preventDefault();
    if (password.trim().toLowerCase() !== expectedPassword) {
      toast.error("Please enter the correct password first.");
      return;
    }
    if (!deviceName.trim()) {
      toast.error("Please enter your device name (e.g. Shyam Phone).");
      return;
    }

    setIsBiometricBusy(true);
    try {
      await requestBiometricAccess(deviceId, deviceName.trim());
      setApprovalStatus("pending");
      setShowRequestForm(false);
      setPassword("");
      toast.success("Request sent! Admin approval ke baad fingerprint enable hoga.");
    } catch (err) {
      console.error(err);
      toast.error("Failed to send fingerprint request.");
    } finally {
      setIsBiometricBusy(false);
    }
  };

  const handleSetupApprovedFingerprint = async () => {
    setIsBiometricBusy(true);
    try {
      await registerBiometric();
      setEnrolled(true);
      toast.success("Fingerprint registered! Unlocking...");
      onUnlock();
    } catch (err) {
      console.warn("Biometric registration error:", err);
      toast.error("Fingerprint setup cancelled or failed.");
    } finally {
      setIsBiometricBusy(false);
    }
  };

  const handleFingerprintUnlock = async () => {
    if (approvalStatus !== "approved") {
      toast.error("Admin approval required for fingerprint unlock.");
      return;
    }
    setIsBiometricBusy(true);
    try {
      const ok = await verifyBiometric();
      if (ok) {
        toast.success("Fingerprint Verified!");
        onUnlock();
      }
    } catch (err) {
      console.warn("Biometric verify error:", err);
      toast.error("Fingerprint verification cancelled or failed. Use password.");
    } finally {
      setIsBiometricBusy(false);
    }
  };

  const isBlue = accent === "blue";

  return (
    <div className="flex items-center justify-center min-h-[60vh] px-4">
      <div className="bg-white/70 dark:bg-slate-900/70 backdrop-blur-xl p-8 rounded-3xl border border-white/80 dark:border-slate-800 shadow-2xl max-w-md w-full relative">
        {onBack && (
          <button
            onClick={onBack}
            className="absolute top-6 left-6 p-2 rounded-full hover:bg-gray-100 dark:hover:bg-slate-800 text-gray-500 transition-colors cursor-pointer"
            title="Go Back"
          >
            <ArrowLeft size={20} />
          </button>
        )}

        <div className="flex justify-center mb-6">
          <div
            className={`w-16 h-16 rounded-2xl flex items-center justify-center shadow-inner border ${
              isBlue
                ? "bg-gradient-to-br from-blue-100 to-indigo-100 dark:from-blue-950/80 dark:to-indigo-950/80 border-blue-200 dark:border-blue-800"
                : "bg-gradient-to-br from-indigo-100 to-purple-100 dark:from-indigo-950/80 dark:to-purple-950/80 border-indigo-200 dark:border-indigo-800"
            }`}
          >
            <Lock
              className={`w-8 h-8 ${
                isBlue
                  ? "text-[#1a73e8] dark:text-blue-400"
                  : "text-indigo-600 dark:text-indigo-400"
              }`}
            />
          </div>
        </div>

        <h2 className="text-2xl font-bold text-center text-gray-900 dark:text-white mb-2">
          Restricted Access
        </h2>
        <p className="text-sm text-gray-500 dark:text-gray-400 text-center mb-6">
          Please enter the password to access <strong>{featureName}</strong>.
        </p>

        {/* Approved Device: Unlock or Complete Setup */}
        {supported && approvalStatus === "approved" && (
          <div className="mb-5">
            {enrolled ? (
              <button
                type="button"
                onClick={handleFingerprintUnlock}
                disabled={isBiometricBusy}
                className="w-full py-3 px-4 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white rounded-xl font-semibold shadow-lg shadow-emerald-500/20 flex items-center justify-center gap-2.5 transition-all hover:scale-[1.01] active:scale-[0.99] cursor-pointer"
              >
                <Fingerprint size={20} />
                <span>{isBiometricBusy ? "Verifying..." : "Unlock with Fingerprint"}</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={handleSetupApprovedFingerprint}
                disabled={isBiometricBusy}
                className="w-full py-3 px-4 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white rounded-xl font-semibold shadow-lg shadow-emerald-500/20 flex items-center justify-center gap-2.5 transition-all cursor-pointer"
              >
                <CheckCircle2 size={19} />
                <span>{isBiometricBusy ? "Setting up..." : "Approved! Tap to Setup Fingerprint"}</span>
              </button>
            )}
            <div className="flex items-center justify-between mt-3 mb-2">
              <div className="h-px bg-gray-200 dark:bg-gray-700 flex-1" />
              <span className="px-3 text-[11px] uppercase tracking-wider text-gray-400">
                or use password
              </span>
              <div className="h-px bg-gray-200 dark:bg-gray-700 flex-1" />
            </div>
          </div>
        )}

        {/* Pending Status Banner */}
        {supported && approvalStatus === "pending" && (
          <div className="mb-5 p-3 rounded-xl bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-800/60 flex items-center gap-2.5 text-xs text-amber-800 dark:text-amber-300">
            <Clock size={16} className="shrink-0" />
            <span>
              Fingerprint request <strong>Pending Admin Approval</strong> (Cloud Storage Manager se approve karein).
            </span>
          </div>
        )}

        {/* Rejected Status Banner */}
        {supported && approvalStatus === "rejected" && (
          <div className="mb-5 p-3 rounded-xl bg-red-50 dark:bg-red-950/40 border border-red-200 dark:border-red-800/60 flex items-center justify-between gap-2 text-xs text-red-700 dark:text-red-300">
            <div className="flex items-center gap-2">
              <ShieldAlert size={16} className="shrink-0" />
              <span>Fingerprint access rejected/revoked by Admin.</span>
            </div>
          </div>
        )}

        {!showRequestForm ? (
          <form onSubmit={handleLogin} className="space-y-4">
            <div>
              <input
                type="password"
                value={password}
                onChange={(e) => {
                  const val = e.target.value;
                  setPassword(val);
                  if (val.trim().toLowerCase() === expectedPassword) {
                    toast.success("Access Granted");
                    onUnlock();
                  }
                }}
                placeholder="Enter password..."
                className={`w-full px-4 py-3 rounded-xl border border-gray-200 dark:border-gray-700 bg-white/60 dark:bg-slate-800/60 focus:ring-2 focus:border-transparent outline-none transition-all text-gray-900 dark:text-white shadow-sm ${
                  isBlue ? "focus:ring-[#1a73e8]" : "focus:ring-indigo-500"
                }`}
                autoFocus={!enrolled && (approvalStatus === "none" || approvalStatus === "rejected")}
              />
            </div>

            <button
              type="submit"
              className={`w-full py-3 px-4 text-white rounded-xl font-semibold shadow-lg transition-all hover:scale-[1.01] active:scale-[0.99] cursor-pointer ${
                isBlue
                  ? "bg-[#1a73e8] hover:bg-[#1557b0] shadow-blue-500/25"
                  : "bg-gradient-to-r from-indigo-600 to-purple-600 hover:from-indigo-700 hover:to-purple-700 shadow-indigo-500/25"
              }`}
            >
              {unlockButtonText || `Unlock ${featureName}`}
            </button>

            {supported && (approvalStatus === "none" || approvalStatus === "rejected") && (
              <div className="text-center pt-1">
                <button
                  type="button"
                  onClick={() => {
                    setPassword("");
                    setShowRequestForm(true);
                  }}
                  className="inline-flex items-center gap-1.5 text-xs font-medium text-[#1a73e8] dark:text-blue-400 hover:underline cursor-pointer"
                >
                  <Fingerprint size={14} />
                  <span>Request Fingerprint Access for this device</span>
                </button>
              </div>
            )}

            {enrolled && approvalStatus === "approved" && (
              <div className="text-center pt-1">
                <button
                  type="button"
                  onClick={() => {
                    clearBiometric();
                    setEnrolled(false);
                    toast("Fingerprint reset on this device.");
                  }}
                  className="text-[11px] text-gray-400 hover:text-red-500 transition-colors cursor-pointer"
                >
                  Reset Fingerprint on this device
                </button>
              </div>
            )}
          </form>
        ) : (
          <form onSubmit={handleRequestFingerprint} className="space-y-4">
            <div>
              <label className="block text-xs font-medium text-gray-600 dark:text-gray-300 mb-1">
                Device Name
              </label>
              <input
                type="text"
                value={deviceName}
                onChange={(e) => setDeviceName(e.target.value)}
                placeholder="e.g. Shyam's Phone"
                className="w-full px-4 py-2.5 rounded-xl border border-gray-200 dark:border-gray-700 bg-white/60 dark:bg-slate-800/60 focus:ring-2 focus:ring-[#1a73e8] outline-none text-sm text-gray-900 dark:text-white"
                autoFocus
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-gray-600 dark:text-gray-300 mb-1">
                Confirm Password
              </label>
              <input
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="Enter password..."
                className="w-full px-4 py-2.5 rounded-xl border border-gray-200 dark:border-gray-700 bg-white/60 dark:bg-slate-800/60 focus:ring-2 focus:ring-[#1a73e8] outline-none text-sm text-gray-900 dark:text-white"
              />
            </div>
            <div className="flex gap-2">
              <button
                type="button"
                onClick={() => {
                  setShowRequestForm(false);
                  setPassword("");
                }}
                className="flex-1 py-2.5 px-4 rounded-xl text-sm font-medium bg-gray-100 dark:bg-slate-800 text-gray-700 dark:text-gray-300 hover:bg-gray-200 dark:hover:bg-slate-700 cursor-pointer"
              >
                Back
              </button>
              <button
                type="submit"
                disabled={isBiometricBusy}
                className="flex-1 py-2.5 px-4 rounded-xl text-sm font-semibold bg-[#1a73e8] hover:bg-[#1557b0] text-white shadow-sm disabled:opacity-60 cursor-pointer"
              >
                {isBiometricBusy ? "Sending..." : "Send Request"}
              </button>
            </div>
          </form>
        )}
      </div>
    </div>
  );
}
