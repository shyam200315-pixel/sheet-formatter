import React, { useState } from "react";
import toast from "react-hot-toast";
import { Lock, Fingerprint, ArrowLeft } from "lucide-react";
import {
  isBiometricSupported,
  isBiometricEnrolled,
  registerBiometric,
  verifyBiometric,
  clearBiometric,
} from "../utils/biometricAuth";

export default function PasswordLockScreen({
  featureName,
  unlockButtonText,
  onUnlock,
  onBack,
  accent = "indigo",
}) {
  const [password, setPassword] = useState("");
  const [enableBiometric, setEnableBiometric] = useState(false);
  const [isBiometricBusy, setIsBiometricBusy] = useState(false);
  const [enrolled, setEnrolled] = useState(() => isBiometricEnrolled());
  const supported = isBiometricSupported();

  const completePasswordUnlock = async (shouldEnroll) => {
    if (shouldEnroll && supported && !enrolled) {
      try {
        setIsBiometricBusy(true);
        await registerBiometric();
        setEnrolled(true);
        toast.success("Fingerprint Unlock enabled & Access Granted!");
      } catch (err) {
        console.warn("Biometric registration skipped/failed:", err);
        toast.success("Access Granted (Fingerprint setup cancelled)");
      } finally {
        setIsBiometricBusy(false);
      }
    } else {
      toast.success("Access Granted");
    }
    onUnlock();
  };

  const handleLogin = async (e) => {
    e.preventDefault();
    if (password.trim().toLowerCase() === "shyam") {
      await completePasswordUnlock(enableBiometric);
    } else {
      toast.error("Incorrect Password");
    }
    setPassword("");
  };

  const handleFingerprintUnlock = async () => {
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

        {enrolled && (
          <div className="mb-5">
            <button
              type="button"
              onClick={handleFingerprintUnlock}
              disabled={isBiometricBusy}
              className="w-full py-3 px-4 bg-emerald-600 hover:bg-emerald-700 disabled:opacity-60 text-white rounded-xl font-semibold shadow-lg shadow-emerald-500/20 flex items-center justify-center gap-2.5 transition-all hover:scale-[1.01] active:scale-[0.99] cursor-pointer"
            >
              <Fingerprint size={20} />
              <span>{isBiometricBusy ? "Verifying..." : "Unlock with Fingerprint"}</span>
            </button>
            <div className="flex items-center justify-between mt-3 mb-2">
              <div className="h-px bg-gray-200 dark:bg-gray-700 flex-1" />
              <span className="px-3 text-[11px] uppercase tracking-wider text-gray-400">
                or use password
              </span>
              <div className="h-px bg-gray-200 dark:bg-gray-700 flex-1" />
            </div>
          </div>
        )}

        <form onSubmit={handleLogin} className="space-y-4">
          <div>
            <input
              type="password"
              value={password}
              onChange={(e) => {
                const val = e.target.value;
                setPassword(val);
                if (val.trim().toLowerCase() === "shyam") {
                  completePasswordUnlock(enableBiometric);
                }
              }}
              placeholder="Enter password..."
              className={`w-full px-4 py-3 rounded-xl border border-gray-200 dark:border-gray-700 bg-white/60 dark:bg-slate-800/60 focus:ring-2 focus:border-transparent outline-none transition-all text-gray-900 dark:text-white shadow-sm ${
                isBlue ? "focus:ring-[#1a73e8]" : "focus:ring-indigo-500"
              }`}
              autoFocus={!enrolled}
            />
          </div>

          {supported && !enrolled && (
            <label className="flex items-center gap-2.5 text-xs text-gray-600 dark:text-gray-300 cursor-pointer select-none px-1">
              <input
                type="checkbox"
                checked={enableBiometric}
                onChange={(e) => setEnableBiometric(e.target.checked)}
                className="rounded border-gray-300 text-[#1a73e8] focus:ring-[#1a73e8]"
              />
              <Fingerprint size={15} className="text-emerald-600 dark:text-emerald-400 shrink-0" />
              <span>Enable Fingerprint Unlock on this device</span>
            </label>
          )}

          <button
            type="submit"
            disabled={isBiometricBusy}
            className={`w-full py-3 px-4 text-white rounded-xl font-semibold shadow-lg transition-all hover:scale-[1.01] active:scale-[0.99] cursor-pointer ${
              isBlue
                ? "bg-[#1a73e8] hover:bg-[#1557b0] shadow-blue-500/25"
                : "bg-gradient-to-r from-indigo-600 to-purple-600 hover:from-indigo-700 hover:to-purple-700 shadow-indigo-500/25"
            }`}
          >
            {unlockButtonText || `Unlock ${featureName}`}
          </button>

          {enrolled && (
            <div className="text-center pt-1">
              <button
                type="button"
                onClick={() => {
                  clearBiometric();
                  setEnrolled(false);
                  toast("Fingerprint removed for this device.");
                }}
                className="text-[11px] text-gray-400 hover:text-red-500 transition-colors cursor-pointer"
              >
                Reset Fingerprint on this device
              </button>
            </div>
          )}
        </form>
      </div>
    </div>
  );
}
