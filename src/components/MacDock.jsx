import React, { useState } from 'react';
import { 
  Home, 
  Calculator, 
  TrendingUp, 
  ShoppingCart, 
  ListChecks, 
  BarChart2, 
  PackageCheck, 
  Tags, 
  FileText,
  AlertTriangle,
  Lock,
  Wallet,
  FileCheck,
  Database,
  ShieldAlert,
  BarChart3,
  Target,
  Warehouse,
  Gift
} from 'lucide-react';

const DOCK_ITEMS = [
  { id: 'home', label: 'Home', icon: Home, color: 'text-blue-500' },
  { id: 'validator', label: 'Daily Sales', icon: Calculator, color: 'text-sky-500' },
  { id: 'store-kpi', label: 'Store KPI Hub', icon: BarChart3, color: 'text-blue-600' },
  { id: 'target-tracker', label: 'Target Tracker', icon: Target, color: 'text-indigo-600' },
  { id: 'combo-tracker-2027', label: '2027 Combo', icon: Gift, color: 'text-sky-600 dark:text-sky-400' },
  { id: 'loyalty-audit', label: 'Loyalty Audit', icon: ShieldAlert, color: 'text-pink-500' },
  { id: 'storage-manager', label: 'Cloud Storage', icon: Database, color: 'text-indigo-600' },
  { id: 'wooqer-reports', label: 'Wooqer Reports', icon: FileCheck, color: 'text-blue-600' },
  { id: 'store-cash', label: 'Store Cash', icon: Wallet, color: 'text-emerald-500' },
  { id: 'institutional', label: 'Institutional', icon: Lock, color: 'text-amber-500' },
  { id: 'dead-stock', label: 'Dead Stock', icon: AlertTriangle, color: 'text-rose-500' },
  { id: 'best-sellers', label: 'Best Sellers', icon: TrendingUp, color: 'text-fuchsia-500' },
  { id: 'orders', label: 'Orders', icon: ShoppingCart, color: 'text-indigo-500' },
  { id: 'generator', label: 'Requirements', icon: ListChecks, color: 'text-emerald-500' },
  { id: 'stock', label: 'Stock', icon: BarChart2, color: 'text-violet-500' },
  { id: 'inward-tracker', label: 'Inward', icon: PackageCheck, color: 'text-cyan-500' },
  { id: 'mwh-stock-lookup', label: 'MWH Stock', icon: Warehouse, color: 'text-cyan-600' },
  { id: 'mrp', label: 'MRP', icon: Tags, color: 'text-amber-500' },
  { id: 'quotation', label: 'Proforma', icon: FileText, color: 'text-rose-500' },
  { id: 'secret', label: 'SECRET', icon: Lock, color: 'text-slate-600 dark:text-slate-300' }
];

export default function MacDock({ activeTab, setActiveTab }) {
  const [hoveredTooltip, setHoveredTooltip] = useState(null);

  const handleMouseEnter = (e, label) => {
    const rect = e.currentTarget.getBoundingClientRect();
    setHoveredTooltip({
      label,
      x: rect.left + rect.width / 2,
      y: rect.top - 10,
    });
  };

  return (
    <>
      {/* Floating Tooltip rendered outside overflow-x-auto so it is never clipped */}
      {hoveredTooltip && (
        <div
          style={{ left: `${hoveredTooltip.x}px`, top: `${hoveredTooltip.y}px` }}
          className="fixed -translate-x-1/2 -translate-y-full z-[60] pointer-events-none"
        >
          <div className="relative bg-slate-900 dark:bg-slate-950 text-white text-xs font-semibold py-1.5 px-3 rounded-lg shadow-xl border border-slate-700/80 whitespace-nowrap">
            {hoveredTooltip.label}
            <div className="absolute left-1/2 -translate-x-1/2 top-full w-0 h-0 border-x-[5px] border-x-transparent border-t-[5px] border-t-slate-900 dark:border-t-slate-950" />
          </div>
        </div>
      )}

      <div className="fixed bottom-4 left-1/2 -translate-x-1/2 z-50 w-[calc(100%-2rem)] sm:w-auto max-w-full px-2 sm:px-0 transform-gpu">
        <div className="macos-dock flex items-center justify-start lg:justify-center gap-1 sm:gap-2 px-2 sm:px-4 py-2 sm:py-3 bg-white/75 dark:bg-slate-800/75 backdrop-blur-md border border-white/40 dark:border-white/10 shadow-2xl rounded-2xl overflow-x-auto scrollbar-hide">
          {DOCK_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activeTab === item.id;

            return (
              <div key={item.id} className="relative flex flex-col items-center group shrink-0">
                <button
                  onClick={() => setActiveTab(item.id)}
                  onMouseEnter={(e) => handleMouseEnter(e, item.label)}
                  onMouseLeave={() => setHoveredTooltip(null)}
                  onFocus={(e) => handleMouseEnter(e, item.label)}
                  onBlur={() => setHoveredTooltip(null)}
                  aria-label={item.label}
                  className={`relative w-10 h-10 sm:w-12 sm:h-12 rounded-xl flex items-center justify-center transition-transform duration-150 will-change-transform z-10 cursor-pointer
                    ${isActive 
                      ? 'bg-white dark:bg-slate-900 shadow-md ring-1 ring-slate-200/50 dark:ring-slate-600/50 scale-110' 
                      : 'bg-transparent hover:bg-white/50 dark:hover:bg-white/10 hover:scale-110'
                    }`}
                >
                  <Icon size={20} className={`sm:w-6 sm:h-6 ${item.color}`} />
                </button>
                
                {/* Active Indicator (Pill) */}
                {isActive && (
                  <div className="absolute -bottom-1 sm:-bottom-1.5 w-3 sm:w-4 h-0.5 sm:h-1 bg-slate-800 dark:bg-white rounded-full" />
                )}
              </div>
            );
          })}
        </div>
      </div>
    </>
  );
}
