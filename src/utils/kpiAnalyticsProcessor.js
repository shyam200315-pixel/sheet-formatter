import { parseBillDate, normalizeStoreName } from "../helpers.js";
import { getStoreTargetValue } from "../targetManager.js";

const MONTH_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const STORE_KEYS = ["STORE NAME", "BRANCH NAME", "FROM BRANCH NAME", "TO STORE", "BRANCH", "STORE"];
const QTY_KEYS = ["SOLD QTY", "QTY", "QUANTITY", "NET QTY", "TOTAL QTY", "SOLD QUANTITY"];
const AMOUNT_KEYS = ["NET AMOUNT", "SALES AMOUNT", "AMOUNT", "TOTAL", "NET SALE AMOUNT", "GROSS AMOUNT", "TOTAL AMOUNT", "NET SALES"];
const BILL_KEYS = [
  "NEW VOUCHER NO.", "NEW VOUCHER NO", "NEW VOUCHER_NO", "NEW VOUCHERNO",
  "NEW BILL NO.", "NEW BILL NO", "NEW INVOICE NO.", "NEW INVOICE NO",
  "VOUCHER NO.", "VOUCHER NO", "VOUCHER_NO", "VOUCHERNO", "VOUCHER",
  "BILL NO.", "BILL NO", "BILL_NO", "BILLNO", "BILL",
  "INVOICE NO.", "INVOICE NO", "INVOICE_NO", "INVOICE NUMBER", "BILL NUMBER", "VOUCHER NUMBER",
  "DOC NO.", "DOC NO", "DOC_NO", "DOCUMENT NO", "DOCUMENT NO.",
  "TRANS NO", "TRANSACTION NO", "SL NO", "SL. NO."
];
const SERIES_EXTRA_KEYS = [
  "NEW VOUCHER NO.", "NEW VOUCHER NO", "VOUCHER NO.", "VOUCHER NO",
  "VOUCHER TYPE", "BILL SERIES", "SERIES", "BILL NO.", "BILL NO", "INVOICE NO."
];
const DATE_KEYS = ["BILL DATE", "DATE", "BILLDATE", "VOUCHER DATE", "INVOICE DATE", "DOC DATE", "TRANSACTION DATE"];
const CATEGORY_KEYS = ["CATEGORY", "ITEM CATEGORY", "PRODUCT CATEGORY", "GROUP"];

function findColumnKey(sampleRow, candidateKeys) {
  if (!sampleRow || typeof sampleRow !== "object") return null;
  for (const cand of candidateKeys) {
    if (sampleRow[cand] !== undefined && sampleRow[cand] !== null && sampleRow[cand] !== "") return cand;
  }
  const rKeys = Object.keys(sampleRow);
  for (const cand of candidateKeys) {
    const target = cand.trim().toUpperCase();
    const found = rKeys.find(rk => rk.trim().toUpperCase() === target);
    if (found && sampleRow[found] !== undefined) return found;
  }
  const cleanTargets = candidateKeys.map(c => c.replace(/[\s._-]+/g, "").toUpperCase());
  for (const rk of rKeys) {
    const cleanRk = rk.replace(/[\s._-]+/g, "").toUpperCase();
    if (cleanTargets.includes(cleanRk) && sampleRow[rk] !== undefined) return rk;
  }
  return null;
}

function findMatchingColumns(sampleRow, candidateKeys) {
  if (!sampleRow || typeof sampleRow !== "object") return [];
  const rKeys = Object.keys(sampleRow);
  const cleanTargets = new Set(candidateKeys.map(c => c.replace(/[\s._-]+/g, "").toUpperCase()));
  return rKeys.filter(rk => cleanTargets.has(rk.replace(/[\s._-]+/g, "").toUpperCase()));
}

/**
 * Checks whether a voucher / bill string belongs to the Bulk (BI-) or Exchange (EX-) series.
 */
export function classifyVoucherSeries(text) {
  if (!text) return { isBulk: false, isExchange: false };
  const upper = String(text).toUpperCase();
  const isBulk =
    upper.includes("BI-") ||
    upper.includes("BI/") ||
    /(^|[\s/\\_-])BI\d+/.test(upper) ||
    upper.includes("BULK INVOICE") ||
    upper === "BI";
  const isExchange =
    upper.includes("EX-") ||
    upper.includes("EX/") ||
    /(^|[\s/\\_-])EX\d+/.test(upper);
  return { isBulk, isExchange };
}

export function getStoreState(storeName) {
  const upper = String(storeName || "").toUpperCase();
  if (upper.startsWith("WMP") || upper.includes(" WMP")) return "MP";
  if (upper.startsWith("WMH") || upper.includes(" WMH")) return "MH";
  return "OTHER";
}

export function toDateInputStr(d) {
  if (!d || isNaN(d.getTime())) return "";
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

export function formatShortDate(d) {
  if (!d || isNaN(d.getTime())) return "";
  return `${d.getDate()} ${MONTH_SHORT[d.getMonth()]}`;
}

export function formatFullDate(d) {
  if (!d || isNaN(d.getTime())) return "";
  return `${String(d.getDate()).padStart(2, "0")} ${MONTH_SHORT[d.getMonth()]} ${d.getFullYear()}`;
}

function getFieldFast(row, primaryKey, candidateKeys) {
  if (primaryKey && row[primaryKey] !== undefined && row[primaryKey] !== null && row[primaryKey] !== "") {
    return row[primaryKey];
  }
  const fallbackKey = findColumnKey(row, candidateKeys);
  return fallbackKey ? row[fallbackKey] : undefined;
}

/**
 * Single-pass indexer that turns raw cloud or Excel sales rows into compact analytics records.
 */
export function indexSalesRows(rawRows) {
  if (!rawRows || !Array.isArray(rawRows) || rawRows.length === 0) {
    return { records: [], stores: [], months: [], minDate: null, maxDate: null, hasCategories: false };
  }

  // Sample up to 30 distributed rows to discover all schema variations across multi-month files
  const storeCandidates = new Set();
  const qtyCandidates = new Set();
  const amtCandidates = new Set();
  const dateCandidates = new Set();
  const billCandidates = new Set();
  const catCandidates = new Set();
  const seriesKeySet = new Set();

  const step = Math.max(1, Math.floor(rawRows.length / 30));
  for (let i = 0; i < rawRows.length; i += step) {
    const r = rawRows[i];
    if (!r || typeof r !== "object") continue;
    const sk = findColumnKey(r, STORE_KEYS); if (sk) storeCandidates.add(sk);
    const qk = findColumnKey(r, QTY_KEYS); if (qk) qtyCandidates.add(qk);
    const ak = findColumnKey(r, AMOUNT_KEYS); if (ak) amtCandidates.add(ak);
    const dk = findColumnKey(r, DATE_KEYS); if (dk) dateCandidates.add(dk);
    const bk = findColumnKey(r, BILL_KEYS); if (bk) billCandidates.add(bk);
    const ck = findColumnKey(r, CATEGORY_KEYS); if (ck) catCandidates.add(ck);
    findMatchingColumns(r, SERIES_EXTRA_KEYS).forEach(k => seriesKeySet.add(k));
  }

  const storeKey = Array.from(storeCandidates)[0] || null;
  const qtyKey = Array.from(qtyCandidates)[0] || null;
  const amtKey = Array.from(amtCandidates)[0] || null;
  const dateKey = Array.from(dateCandidates)[0] || null;
  const billKey = Array.from(billCandidates)[0] || null;
  const catKey = Array.from(catCandidates)[0] || null;
  const seriesKeys = Array.from(seriesKeySet);

  const pickFast = (row, primary, candidateList, rawCandidates) => {
    if (primary && row[primary] !== undefined && row[primary] !== null && row[primary] !== "") {
      return row[primary];
    }
    for (let j = 0; j < candidateList.length; j++) {
      const val = row[candidateList[j]];
      if (val !== undefined && val !== null && val !== "") return val;
    }
    return getFieldFast(row, null, rawCandidates);
  };

  const storeList = Array.from(storeCandidates);
  const qtyList = Array.from(qtyCandidates);
  const amtList = Array.from(amtCandidates);
  const dateList = Array.from(dateCandidates);
  const billList = Array.from(billCandidates);
  const catList = Array.from(catCandidates);

  const records = [];
  const storeSet = new Set();
  const monthMap = new Map();
  let minDate = null;
  let maxDate = null;
  let hasCategories = false;

  for (let i = 0; i < rawRows.length; i++) {
    const row = rawRows[i];
    if (!row || typeof row !== "object") continue;

    const rawStore = pickFast(row, storeKey, storeList, STORE_KEYS);
    if (!rawStore) continue;
    const sName = normalizeStoreName(String(rawStore)).trim().toUpperCase();
    if (!sName) continue;

    const rawDate = pickFast(row, dateKey, dateList, DATE_KEYS);
    let parsedDate = parseBillDate(rawDate);
    if (!parsedDate && rawDate) {
      const fallback = new Date(rawDate);
      if (!isNaN(fallback.getTime())) parsedDate = fallback;
    }
    if (!parsedDate || isNaN(parsedDate.getTime())) continue;

    const year = parsedDate.getFullYear();
    const monthIdx = parsedDate.getMonth();
    const day = parsedDate.getDate();
    const timeMs = new Date(year, monthIdx, day).getTime();

    if (!minDate || parsedDate < minDate) minDate = parsedDate;
    if (!maxDate || parsedDate > maxDate) maxDate = parsedDate;

    const mKey = `${year}-${String(monthIdx + 1).padStart(2, "0")}`;
    const mLabel = `${MONTH_SHORT[monthIdx]} ${year}`;
    const dKey = `${mKey}-${String(day).padStart(2, "0")}`;

    if (!monthMap.has(mKey)) {
      monthMap.set(mKey, {
        key: mKey,
        label: mLabel,
        year,
        monthIdx,
        minDate: parsedDate,
        maxDate: parsedDate,
        maxDay: day
      });
    } else {
      const mInfo = monthMap.get(mKey);
      if (parsedDate < mInfo.minDate) mInfo.minDate = parsedDate;
      if (parsedDate > mInfo.maxDate) {
        mInfo.maxDate = parsedDate;
        mInfo.maxDay = Math.max(mInfo.maxDay, day);
      }
    }

    const rawQty = pickFast(row, qtyKey, qtyList, QTY_KEYS);
    const q = rawQty !== undefined && rawQty !== "" ? (Number(String(rawQty).replace(/,/g, "")) || 0) : 0;

    const rawAmt = pickFast(row, amtKey, amtList, AMOUNT_KEYS);
    const a = rawAmt !== undefined && rawAmt !== "" ? (Number(String(rawAmt).replace(/,/g, "")) || 0) : 0;

    const rawBillVal = pickFast(row, billKey, billList, BILL_KEYS);
    const rawBill = rawBillVal !== undefined && rawBillVal !== null ? String(rawBillVal).trim() : "";
    const billId = rawBill ? `${sName}::${rawBill}` : `${sName}::__row_${i}`;

    // Inspect primary bill & any voucher/series columns to accurately tag BI- (Bulk) and EX- (Exchange)
    let seriesStr = rawBill;
    for (let kIdx = 0; kIdx < seriesKeys.length; kIdx++) {
      const val = row[seriesKeys[kIdx]];
      if (val) seriesStr += ` ${String(val)}`;
    }
    const { isBulk, isExchange } = classifyVoucherSeries(seriesStr);

    const rawCatVal = pickFast(row, catKey, catList, CATEGORY_KEYS);
    const catRaw = rawCatVal ? String(rawCatVal).trim().toUpperCase() : "";
    if (catRaw) hasCategories = true;

    const state = getStoreState(sName);
    storeSet.add(sName);

    records.push({
      s: sName,
      st: state,
      d: parsedDate,
      t: timeMs,
      day,
      mKey,
      mLabel,
      dKey,
      q,
      a,
      b: billId,
      isBulk,
      isEx: isExchange,
      cat: catRaw
    });
  }

  const months = Array.from(monthMap.values()).sort((a, b) => a.key.localeCompare(b.key));
  const stores = Array.from(storeSet).sort();

  return { records, stores, months, minDate, maxDate, hasCategories };
}

/**
 * Filter records by timeframe mode, month, till-day cutoff, state division, and bill series mode.
 */
export function filterSalesRecords(records, months, options = {}) {
  if (!records || records.length === 0) return { periodRecords: [], modeRecords: [], prevPeriodRecords: [], activePeriodLabel: "" };

  const {
    timeframeMode = "till_date", // 'till_date' | 'monthly' | 'all_time' | 'custom'
    selectedMonth = "LATEST",
    tillDayCutoff = 0, // 0 = no cutoff, >0 = filter rec.day <= tillDayCutoff
    customStart = "",
    customEnd = "",
    stateFilter = "ALL", // 'ALL' | 'MH' | 'MP'
    billMode = "retail" // 'retail' | 'total' | 'bulk'
  } = options;

  const latestMonthObj = months.length > 0 ? months[months.length - 1] : null;
  const targetMonthKey = selectedMonth === "LATEST" && latestMonthObj ? latestMonthObj.key : selectedMonth;

  let startMs = -Infinity;
  let endMs = Infinity;
  let prevStartMs = -Infinity;
  let prevEndMs = -Infinity;
  let filterMonthKey = null;
  let prevMonthKey = null;
  let dayLimit = tillDayCutoff > 0 ? tillDayCutoff : 31;
  let activePeriodLabel = "";

  if (timeframeMode === "till_date" && latestMonthObj) {
    filterMonthKey = latestMonthObj.key;
    dayLimit = latestMonthObj.maxDay;
    activePeriodLabel = `${latestMonthObj.label} (Till ${formatShortDate(latestMonthObj.maxDate)})`;

    const latestIdx = months.findIndex(m => m.key === latestMonthObj.key);
    if (latestIdx > 0) {
      prevMonthKey = months[latestIdx - 1].key;
    }
  } else if (timeframeMode === "monthly") {
    if (targetMonthKey && targetMonthKey !== "ALL") {
      filterMonthKey = targetMonthKey;
      const mObj = months.find(m => m.key === targetMonthKey);
      const mIdx = months.findIndex(m => m.key === targetMonthKey);
      if (mIdx > 0) prevMonthKey = months[mIdx - 1].key;
      activePeriodLabel = mObj
        ? (tillDayCutoff > 0 ? `${mObj.label} (Days 1–${tillDayCutoff})` : `${mObj.label} (Till ${formatShortDate(mObj.maxDate)})`)
        : targetMonthKey;
    } else {
      activePeriodLabel = tillDayCutoff > 0 ? `All Months (1st–${tillDayCutoff}th Comparison)` : "All Months Combined";
    }
  } else if (timeframeMode === "custom" && customStart && customEnd) {
    const [sy, sm, sd] = customStart.split("-").map(Number);
    const [ey, em, ed] = customEnd.split("-").map(Number);
    startMs = new Date(sy, sm - 1, sd).getTime();
    endMs = new Date(ey, em - 1, ed, 23, 59, 59, 999).getTime();
    activePeriodLabel = `${formatFullDate(new Date(sy, sm - 1, sd))} – ${formatFullDate(new Date(ey, em - 1, ed))}`;
    const spanMs = endMs - startMs;
    prevEndMs = startMs - 1;
    prevStartMs = prevEndMs - spanMs;
  } else {
    if (months.length > 0) {
      const firstD = months[0].minDate;
      const lastD = months[months.length - 1].maxDate;
      activePeriodLabel = `All Time (${formatFullDate(firstD)} – ${formatFullDate(lastD)} • ${months.length} Months)`;
    } else {
      activePeriodLabel = "All Time Cumulative";
    }
  }

  const periodRecords = [];
  const modeRecords = [];
  const prevPeriodRecords = [];

  for (let i = 0; i < records.length; i++) {
    const rec = records[i];

    // State filter applies across period & prevPeriod
    if (stateFilter !== "ALL" && rec.st !== stateFilter) continue;

    // Previous period matching (for MoM growth badges)
    let inPrev = false;
    if (prevMonthKey && rec.mKey === prevMonthKey && rec.day <= dayLimit) {
      inPrev = true;
    } else if (!prevMonthKey && prevStartMs > -Infinity && rec.t >= prevStartMs && rec.t <= prevEndMs) {
      inPrev = true;
    }

    if (inPrev) {
      if (
        billMode === "total" ||
        (billMode === "retail" && !rec.isBulk) ||
        (billMode === "bulk" && rec.isBulk)
      ) {
        prevPeriodRecords.push(rec);
      }
    }

    // Current period matching
    if (filterMonthKey && rec.mKey !== filterMonthKey) continue;
    if (rec.day > dayLimit) continue;
    if (rec.t < startMs || rec.t > endMs) continue;

    periodRecords.push(rec);

    if (
      billMode === "total" ||
      (billMode === "retail" && !rec.isBulk) ||
      (billMode === "bulk" && rec.isBulk)
    ) {
      modeRecords.push(rec);
    }
  }

  return { periodRecords, modeRecords, prevPeriodRecords, activePeriodLabel, dayLimit };
}

/**
 * Compute comprehensive store leaderboard & network-level KPIs.
 */
export function computeNetworkAndStoreKPIs(modeRecords, periodRecordsAllBills, prevPeriodRecords, storeTargetsMap = null) {
  const storeBuckets = new Map();
  const periodSplitBuckets = new Map();
  const prevBuckets = new Map();

  // 1. Track Retail vs Bulk split across ALL period bills (before billMode filter)
  for (let i = 0; i < periodRecordsAllBills.length; i++) {
    const r = periodRecordsAllBills[i];
    let sb = periodSplitBuckets.get(r.s);
    if (!sb) {
      sb = {
        retailSales: 0,
        retailQty: 0,
        retailBills: new Set(),
        bulkSales: 0,
        bulkQty: 0,
        bulkBills: new Set(),
        exBills: new Set()
      };
      periodSplitBuckets.set(r.s, sb);
    }
    if (r.isBulk) {
      sb.bulkSales += r.a;
      sb.bulkQty += r.q;
      sb.bulkBills.add(r.b);
    } else {
      sb.retailSales += r.a;
      sb.retailQty += r.q;
      sb.retailBills.add(r.b);
    }
    if (r.isEx) sb.exBills.add(r.b);
  }

  // 2. Previous period store buckets for MoM comparisons
  for (let i = 0; i < prevPeriodRecords.length; i++) {
    const r = prevPeriodRecords[i];
    let pb = prevBuckets.get(r.s);
    if (!pb) {
      pb = { sales: 0, qty: 0, bills: new Set() };
      prevBuckets.set(r.s, pb);
    }
    pb.sales += r.a;
    pb.qty += r.q;
    pb.bills.add(r.b);
  }

  // 3. Active mode aggregation
  let totalSales = 0;
  let totalQty = 0;
  const globalBills = new Set();
  const globalDays = new Set();
  let minDate = null;
  let maxDate = null;

  for (let i = 0; i < modeRecords.length; i++) {
    const r = modeRecords[i];
    totalSales += r.a;
    totalQty += r.q;
    globalBills.add(r.b);
    globalDays.add(r.dKey);
    if (!minDate || r.d < minDate) minDate = r.d;
    if (!maxDate || r.d > maxDate) maxDate = r.d;

    let b = storeBuckets.get(r.s);
    if (!b) {
      b = {
        store: r.s,
        state: r.st,
        sales: 0,
        qty: 0,
        bills: new Set(),
        days: new Set(),
        months: new Set(),
        minDate: r.d,
        maxDate: r.d,
        exBills: new Set()
      };
      storeBuckets.set(r.s, b);
    }
    b.sales += r.a;
    b.qty += r.q;
    b.bills.add(r.b);
    b.days.add(r.dKey);
    b.months.add(r.mKey);
    if (r.d < b.minDate) b.minDate = r.d;
    if (r.d > b.maxDate) b.maxDate = r.d;
    if (r.isEx) b.exBills.add(r.b);
  }

  const totalBills = globalBills.size;
  const activeStoreCount = storeBuckets.size;
  const perStoreAverage = activeStoreCount > 0 ? totalSales / activeStoreCount : 0;
  const networkABV = totalBills > 0 ? totalSales / totalBills : 0;
  const networkUPT = totalBills > 0 ? totalQty / totalBills : 0;
  const networkASP = totalQty > 0 ? totalSales / totalQty : 0;

  // Build initial store rows
  const storeRows = Array.from(storeBuckets.values()).map(b => {
    const uniqueBills = b.bills.size;
    const activeDays = b.days.size;
    const abv = uniqueBills > 0 ? b.sales / uniqueBills : 0;
    const upt = uniqueBills > 0 ? b.qty / uniqueBills : 0;
    const asp = b.qty > 0 ? b.sales / b.qty : 0;
    const dailyAvgSale = activeDays > 0 ? b.sales / activeDays : 0;
    const dailyAvgBills = activeDays > 0 ? uniqueBills / activeDays : 0;
    const contributionPct = totalSales > 0 ? (b.sales / totalSales) * 100 : 0;
    const vsPerStoreAvgPct = perStoreAverage > 0 ? ((b.sales - perStoreAverage) / perStoreAverage) * 100 : 0;
    const vsAbvDiff = abv - networkABV;
    const vsUptDiff = upt - networkUPT;

    const split = periodSplitBuckets.get(b.store);
    const retailSales = split ? split.retailSales : 0;
    const retailBills = split ? split.retailBills.size : 0;
    const bulkSales = split ? split.bulkSales : 0;
    const bulkBills = split ? split.bulkBills.size : 0;

    const prev = prevBuckets.get(b.store);
    const prevSales = prev ? prev.sales : 0;
    const prevBills = prev ? prev.bills.size : 0;
    const prevUpt = prevBills > 0 ? prev.qty / prevBills : 0;
    const prevAbv = prevBills > 0 ? prev.sales / prevBills : 0;
    const salesGrowthPct = prevSales > 0 ? ((b.sales - prevSales) / prevSales) * 100 : null;
    const uptDelta = prevBills > 0 ? upt - prevUpt : null;
    const abvDelta = prevBills > 0 ? abv - prevAbv : null;

    const target = storeTargetsMap ? getStoreTargetValue(b.store, storeTargetsMap) : null;
    const targetAchievedPct = target && target > 0 ? (b.sales / target) * 100 : null;

    let quadrant = "Needs Attention";
    if (abv >= networkABV && upt >= networkUPT) quadrant = "Star Performer";
    else if (abv >= networkABV && upt < networkUPT) quadrant = "High Ticket";
    else if (abv < networkABV && upt >= networkUPT) quadrant = "Volume Driver";

    return {
      store: b.store,
      shortName: b.store.replace(/^WM[HP]\d{3}\s*-\s*/i, ""),
      code: b.store.split(" ")[0],
      state: b.state,
      totalSales: b.sales,
      totalQty: b.qty,
      uniqueBills,
      activeDays,
      monthsCount: b.months.size,
      minDate: b.minDate,
      maxDate: b.maxDate,
      dateSpanLabel: `${formatFullDate(b.minDate)} – ${formatFullDate(b.maxDate)}`,
      exBillsCount: b.exBills.size,
      abv,
      upt,
      asp,
      dailyAvgSale,
      dailyAvgBills,
      contributionPct,
      vsPerStoreAvgPct,
      vsAbvDiff,
      vsUptDiff,
      retailSales,
      retailBills,
      bulkSales,
      bulkBills,
      prevSales,
      salesGrowthPct,
      uptDelta,
      abvDelta,
      target,
      targetAchievedPct,
      quadrant
    };
  });

  // Assign ranks across key dimensions
  const bySales = [...storeRows].sort((a, b) => b.totalSales - a.totalSales);
  bySales.forEach((r, idx) => { r.rankSales = idx + 1; });

  const byUPT = [...storeRows].sort((a, b) => b.upt - a.upt);
  byUPT.forEach((r, idx) => { r.rankUPT = idx + 1; });

  const byABV = [...storeRows].sort((a, b) => b.abv - a.abv);
  byABV.forEach((r, idx) => { r.rankABV = idx + 1; });

  const byBills = [...storeRows].sort((a, b) => b.uniqueBills - a.uniqueBills);
  byBills.forEach((r, idx) => { r.rankBills = idx + 1; });

  const byASP = [...storeRows].sort((a, b) => b.asp - a.asp);
  byASP.forEach((r, idx) => { r.rankASP = idx + 1; });

  // Regional breakdowns
  const buildStateStats = (stateCode) => {
    const list = storeRows.filter(s => s.state === stateCode);
    const sSales = list.reduce((acc, s) => acc + s.totalSales, 0);
    const sQty = list.reduce((acc, s) => acc + s.totalQty, 0);
    const sBills = list.reduce((acc, s) => acc + s.uniqueBills, 0);
    return {
      state: stateCode,
      storeCount: list.length,
      totalSales: sSales,
      totalQty: sQty,
      totalBills: sBills,
      perStoreAverage: list.length > 0 ? sSales / list.length : 0,
      abv: sBills > 0 ? sSales / sBills : 0,
      upt: sBills > 0 ? sQty / sBills : 0,
      asp: sQty > 0 ? sSales / sQty : 0
    };
  };

  // Previous network totals
  let prevTotalSales = 0;
  let prevTotalQty = 0;
  const prevTotalBillsSet = new Set();
  for (let i = 0; i < prevPeriodRecords.length; i++) {
    prevTotalSales += prevPeriodRecords[i].a;
    prevTotalQty += prevPeriodRecords[i].q;
    prevTotalBillsSet.add(prevPeriodRecords[i].b);
  }
  const prevTotalBills = prevTotalBillsSet.size;
  const prevActiveStores = prevBuckets.size;
  const prevPerStoreAvg = prevActiveStores > 0 ? prevTotalSales / prevActiveStores : 0;

  // Bulk stats summary for the whole period (always insightful!)
  let totalPeriodRetailSales = 0;
  let totalPeriodBulkSales = 0;
  let totalPeriodBulkBills = 0;
  let totalPeriodRetailBills = 0;
  periodSplitBuckets.forEach(sb => {
    totalPeriodRetailSales += sb.retailSales;
    totalPeriodBulkSales += sb.bulkSales;
    totalPeriodBulkBills += sb.bulkBills.size;
    totalPeriodRetailBills += sb.retailBills.size;
  });

  const growthCandidates = storeRows.filter(s => s.salesGrowthPct !== null && s.prevSales > 10000);
  growthCandidates.sort((a, b) => b.salesGrowthPct - a.salesGrowthPct);

  return {
    summary: {
      totalSales,
      totalQty,
      totalBills,
      activeStoreCount,
      perStoreAverage,
      networkABV,
      networkUPT,
      networkASP,
      daysActive: globalDays.size,
      minDate,
      maxDate,
      prevTotalSales,
      prevPerStoreAvg,
      salesGrowthPct: prevTotalSales > 0 ? ((totalSales - prevTotalSales) / prevTotalSales) * 100 : null,
      psaGrowthPct: prevPerStoreAvg > 0 ? ((perStoreAverage - prevPerStoreAvg) / prevPerStoreAvg) * 100 : null,
      prevUPT: prevTotalBills > 0 ? prevTotalQty / prevTotalBills : null,
      prevABV: prevTotalBills > 0 ? prevTotalSales / prevTotalBills : null,
      totalPeriodRetailSales,
      totalPeriodBulkSales,
      totalPeriodRetailBills,
      totalPeriodBulkBills,
      mh: buildStateStats("MH"),
      mp: buildStateStats("MP"),
      uptChampion: byUPT[0] || null,
      abvChampion: byABV[0] || null,
      salesChampion: bySales[0] || null,
      billsChampion: byBills[0] || null,
      growthChampion: growthCandidates[0] || null
    },
    storeRows: bySales
  };
}

/**
 * Compute Month-over-Month historical breakdown (Network OR Single Store).
 */
export function computeMonthlyBreakdown(records, { stateFilter = "ALL", billMode = "retail", tillDayCutoff = 0, singleStore = "ALL" } = {}) {
  if (!records || records.length === 0) return [];

  const monthMap = new Map();

  for (let i = 0; i < records.length; i++) {
    const r = records[i];
    if (stateFilter !== "ALL" && r.st !== stateFilter) continue;
    if (tillDayCutoff > 0 && r.day > tillDayCutoff) continue;

    let mBucket = monthMap.get(r.mKey);
    if (!mBucket) {
      mBucket = {
        mKey: r.mKey,
        mLabel: r.mLabel,
        maxDate: r.d,
        // All-store buckets for champions & network avg comparison
        netSales: 0,
        netQty: 0,
        netBills: new Set(),
        stores: new Map(),
        // Single-store split tracking
        singleRetailSales: 0,
        singleRetailBills: new Set(),
        singleBulkSales: 0,
        singleBulkBills: new Set(),
        singleModeSales: 0,
        singleModeQty: 0,
        singleModeBills: new Set(),
        singleDays: new Set()
      };
      monthMap.set(r.mKey, mBucket);
    }
    if (r.d > mBucket.maxDate) mBucket.maxDate = r.d;

    // Single-store Retail vs Bulk split (before billMode filter)
    if (singleStore !== "ALL" && r.s === singleStore) {
      if (r.isBulk) {
        mBucket.singleBulkSales += r.a;
        mBucket.singleBulkBills.add(r.b);
      } else {
        mBucket.singleRetailSales += r.a;
        mBucket.singleRetailBills.add(r.b);
      }
    }

    // Apply billMode filter
    if (billMode === "retail" && r.isBulk) continue;
    if (billMode === "bulk" && !r.isBulk) continue;

    // Accumulate network metrics for this month
    mBucket.netSales += r.a;
    mBucket.netQty += r.q;
    mBucket.netBills.add(r.b);

    let sObj = mBucket.stores.get(r.s);
    if (!sObj) {
      sObj = { name: r.s, state: r.st, sales: 0, qty: 0, bills: new Set() };
      mBucket.stores.set(r.s, sObj);
    }
    sObj.sales += r.a;
    sObj.qty += r.q;
    sObj.bills.add(r.b);

    if (singleStore !== "ALL" && r.s === singleStore) {
      mBucket.singleModeSales += r.a;
      mBucket.singleModeQty += r.q;
      mBucket.singleModeBills.add(r.b);
      mBucket.singleDays.add(r.dKey);
    }
  }

  const sorted = Array.from(monthMap.values()).sort((a, b) => a.mKey.localeCompare(b.mKey));

  return sorted.map((m, idx) => {
    const storeList = Array.from(m.stores.values()).map(s => {
      const bills = s.bills.size;
      return {
        name: s.name,
        shortName: s.name.replace(/^WM[HP]\d{3}\s*-\s*/i, ""),
        code: s.name.split(" ")[0],
        state: s.state,
        sales: s.sales,
        qty: s.qty,
        bills,
        upt: bills > 0 ? s.qty / bills : 0,
        abv: bills > 0 ? s.sales / bills : 0,
        asp: s.qty > 0 ? s.sales / s.qty : 0
      };
    });

    const activeStores = storeList.length;
    const perStoreAverage = activeStores > 0 ? m.netSales / activeStores : 0;
    const netBillsCount = m.netBills.size;
    const networkABV = netBillsCount > 0 ? m.netSales / netBillsCount : 0;
    const networkUPT = netBillsCount > 0 ? m.netQty / netBillsCount : 0;
    const networkASP = m.netQty > 0 ? m.netSales / m.netQty : 0;

    // Champions for this month
    const topUptStore = [...storeList].filter(s => s.bills >= 5).sort((a, b) => b.upt - a.upt)[0] || [...storeList].sort((a, b) => b.upt - a.upt)[0] || null;
    const topAbvStore = [...storeList].filter(s => s.bills >= 5).sort((a, b) => b.abv - a.abv)[0] || [...storeList].sort((a, b) => b.abv - a.abv)[0] || null;
    const topSalesStore = [...storeList].sort((a, b) => b.sales - a.sales)[0] || null;

    const mhStores = storeList.filter(s => s.state === "MH");
    const mpStores = storeList.filter(s => s.state === "MP");
    const mhPerStoreAvg = mhStores.length > 0 ? mhStores.reduce((a, b) => a + b.sales, 0) / mhStores.length : 0;
    const mpPerStoreAvg = mpStores.length > 0 ? mpStores.reduce((a, b) => a + b.sales, 0) / mpStores.length : 0;

    // Single store ranks within this month
    let storeRankUPT = null;
    let storeRankABV = null;
    let storeRankSales = null;
    if (singleStore !== "ALL") {
      const sSalesSorted = [...storeList].sort((a, b) => b.sales - a.sales);
      const sUptSorted = [...storeList].sort((a, b) => b.upt - a.upt);
      const sAbvSorted = [...storeList].sort((a, b) => b.abv - a.abv);
      const idxS = sSalesSorted.findIndex(x => x.name === singleStore);
      const idxU = sUptSorted.findIndex(x => x.name === singleStore);
      const idxA = sAbvSorted.findIndex(x => x.name === singleStore);
      storeRankSales = idxS >= 0 ? idxS + 1 : null;
      storeRankUPT = idxU >= 0 ? idxU + 1 : null;
      storeRankABV = idxA >= 0 ? idxA + 1 : null;
    }

    const singleBillsCount = m.singleModeBills.size;
    const singleABV = singleBillsCount > 0 ? m.singleModeSales / singleBillsCount : 0;
    const singleUPT = singleBillsCount > 0 ? m.singleModeQty / singleBillsCount : 0;
    const singleASP = m.singleModeQty > 0 ? m.singleModeSales / m.singleModeQty : 0;

    // MoM Growth
    const prev = idx > 0 ? sorted[idx - 1] : null;
    let momGrowthPct = null;
    if (prev) {
      if (singleStore !== "ALL") {
        if (prev.singleModeSales > 0) momGrowthPct = ((m.singleModeSales - prev.singleModeSales) / prev.singleModeSales) * 100;
      } else {
        const prevPSA = prev.stores.size > 0 ? prev.netSales / prev.stores.size : 0;
        if (prevPSA > 0) momGrowthPct = ((perStoreAverage - prevPSA) / prevPSA) * 100;
      }
    }

    return {
      mKey: m.mKey,
      mLabel: m.mLabel,
      tillLabel: `Till ${formatShortDate(m.maxDate)}`,
      activeStores,
      totalSales: m.netSales,
      totalQty: m.netQty,
      totalBills: netBillsCount,
      perStoreAverage,
      networkABV,
      networkUPT,
      networkASP,
      mhPerStoreAvg,
      mpPerStoreAvg,
      topUptStore,
      topAbvStore,
      topSalesStore,
      momGrowthPct,
      // Single store fields
      storeSales: m.singleModeSales,
      storeQty: m.singleModeQty,
      storeBills: singleBillsCount,
      storeABV: singleABV,
      storeUPT: singleUPT,
      storeASP: singleASP,
      storeActiveDays: m.singleDays.size,
      storeDailyAvg: m.singleDays.size > 0 ? m.singleModeSales / m.singleDays.size : 0,
      storeRetailSales: m.singleRetailSales,
      storeRetailBills: m.singleRetailBills.size,
      storeBulkSales: m.singleBulkSales,
      storeBulkBills: m.singleBulkBills.size,
      storeRankSales,
      storeRankUPT,
      storeRankABV
    };
  });
}

/**
 * Compute deep-dive analytics for a single selected store in the active period.
 */
export function computeSingleStoreDeepDive(allRecords, periodRecordsAllBills, modeRecords, prevPeriodRecords, storeName, storeTargetsMap = null, options = {}) {
  const networkKPIs = computeNetworkAndStoreKPIs(modeRecords, periodRecordsAllBills, prevPeriodRecords, storeTargetsMap);
  const storeRow = networkKPIs.storeRows.find(s => s.store === storeName) || null;

  // Retail vs Bulk breakdown strictly for this store in this period
  const retail = { sales: 0, qty: 0, bills: new Set() };
  const bulk = { sales: 0, qty: 0, bills: new Set() };
  const combined = { sales: 0, qty: 0, bills: new Set() };

  for (let i = 0; i < periodRecordsAllBills.length; i++) {
    const r = periodRecordsAllBills[i];
    if (r.s !== storeName) continue;
    combined.sales += r.a;
    combined.qty += r.q;
    combined.bills.add(r.b);
    if (r.isBulk) {
      bulk.sales += r.a;
      bulk.qty += r.q;
      bulk.bills.add(r.b);
    } else {
      retail.sales += r.a;
      retail.qty += r.q;
      retail.bills.add(r.b);
    }
  }

  const formatBucket = (b) => {
    const bills = b.bills.size;
    return {
      sales: b.sales,
      qty: b.qty,
      bills,
      abv: bills > 0 ? b.sales / bills : 0,
      upt: bills > 0 ? b.qty / bills : 0,
      asp: b.qty > 0 ? b.sales / b.qty : 0
    };
  };

  // Daily breakdown & Category breakdown from active modeRecords for this store
  const dailyMap = new Map();
  const catMap = new Map();
  let modeStoreSales = 0;

  for (let i = 0; i < modeRecords.length; i++) {
    const r = modeRecords[i];
    if (r.s !== storeName) continue;
    modeStoreSales += r.a;

    let dEntry = dailyMap.get(r.dKey);
    if (!dEntry) {
      dEntry = { dKey: r.dKey, label: formatShortDate(r.d), fullLabel: formatFullDate(r.d), date: r.d, sales: 0, qty: 0, bills: new Set() };
      dailyMap.set(r.dKey, dEntry);
    }
    dEntry.sales += r.a;
    dEntry.qty += r.q;
    dEntry.bills.add(r.b);

    if (r.cat) {
      let cEntry = catMap.get(r.cat);
      if (!cEntry) {
        cEntry = { category: r.cat, sales: 0, qty: 0, bills: new Set() };
        catMap.set(r.cat, cEntry);
      }
      cEntry.sales += r.a;
      cEntry.qty += r.q;
      cEntry.bills.add(r.b);
    }
  }

  const dailySeries = Array.from(dailyMap.values())
    .sort((a, b) => a.dKey.localeCompare(b.dKey))
    .map(d => {
      const bills = d.bills.size;
      return {
        dKey: d.dKey,
        label: d.label,
        fullLabel: d.fullLabel,
        sales: d.sales,
        qty: d.qty,
        bills,
        abv: bills > 0 ? d.sales / bills : 0,
        upt: bills > 0 ? d.qty / bills : 0
      };
    });

  const bestDay = [...dailySeries].sort((a, b) => b.sales - a.sales)[0] || null;
  const bestUptDay = [...dailySeries].filter(d => d.bills >= 2).sort((a, b) => b.upt - a.upt)[0] || dailySeries[0] || null;

  const categories = Array.from(catMap.values())
    .map(c => ({
      category: c.category,
      sales: c.sales,
      qty: c.qty,
      bills: c.bills.size,
      sharePct: modeStoreSales > 0 ? (c.sales / modeStoreSales) * 100 : 0
    }))
    .sort((a, b) => b.sales - a.sales);

  const monthlyHistory = computeMonthlyBreakdown(allRecords, {
    ...options,
    stateFilter: "ALL",
    singleStore: storeName
  });

  return {
    storeRow,
    networkSummary: networkKPIs.summary,
    retailStats: formatBucket(retail),
    bulkStats: formatBucket(bulk),
    combinedStats: formatBucket(combined),
    dailySeries,
    bestDay,
    bestUptDay,
    categories,
    monthlyHistory
  };
}

/**
 * Resolve Indian Financial Year (Apr - Mar), Quarter (Q1-Q4), and Half (H1/H2) from a Date.
 */
export function getIndianFYInfo(d) {
  const year = d.getFullYear();
  const monthIdx = d.getMonth(); // 0=Jan..11=Dec
  const fyStartYear = monthIdx >= 3 ? year : year - 1;
  const fyLabel = `FY ${fyStartYear}-${String(fyStartYear + 1).slice(-2)}`;

  let qtr = 4;
  if (monthIdx >= 3 && monthIdx <= 5) qtr = 1;       // Apr - Jun
  else if (monthIdx >= 6 && monthIdx <= 8) qtr = 2;  // Jul - Sep
  else if (monthIdx >= 9 && monthIdx <= 11) qtr = 3; // Oct - Dec

  const half = qtr <= 2 ? "H1" : "H2";
  return { fyStartYear, fyLabel, qtr, half };
}

const QUARTER_META = [
  { id: "Q1", label: "Q1 (Apr–Jun)", qtrs: [1], desc: "First Quarter" },
  { id: "Q2", label: "Q2 (Jul–Sep)", qtrs: [2], desc: "Second Quarter" },
  { id: "Q3", label: "Q3 (Oct–Dec)", qtrs: [3], desc: "Third Quarter (Festive)" },
  { id: "Q4", label: "Q4 (Jan–Mar)", qtrs: [4], desc: "Fourth Quarter" },
  { id: "H1", label: "H1 (Q1+Q2: Apr–Sep)", qtrs: [1, 2], desc: "First Half-Year" },
  { id: "H2", label: "H2 (Q3+Q4: Oct–Mar)", qtrs: [3, 4], desc: "Second Half-Year" },
  { id: "Q2_Q3", label: "Q2+Q3 (Jul–Dec)", qtrs: [2, 3], desc: "Mid & Festive Season (Q2+Q3)" },
  { id: "FY_TOTAL", label: "Full FY (Q1–Q4: Apr–Mar)", qtrs: [1, 2, 3, 4], desc: "Complete Financial Year" }
];

function summarizeBucketRecords(recList, singleStore = "ALL") {
  if (!recList || recList.length === 0) {
    return {
      hasData: false,
      sales: 0,
      qty: 0,
      bills: 0,
      activeStores: 0,
      monthsCount: 0,
      activeDays: 0,
      perStoreTotal: 0,
      monthlyTotalAvg: 0,
      monthlyPerStoreAvg: 0,
      abv: 0,
      upt: 0,
      asp: 0,
      mhMonthlyPerStoreAvg: 0,
      mpMonthlyPerStoreAvg: 0,
      topSalesStore: null,
      topUptStore: null,
      topAbvStore: null,
      storeSales: 0,
      storeMonthlyAvg: 0,
      storeBills: 0,
      storeQty: 0,
      storeABV: 0,
      storeUPT: 0,
      storeASP: 0,
      storeRows: [],
      minDate: null,
      maxDate: null
    };
  }

  let totalSales = 0;
  let totalQty = 0;
  const billsSet = new Set();
  const daysSet = new Set();
  const monthBuckets = new Map();
  const storeBuckets = new Map();
  let minDate = null;
  let maxDate = null;

  for (let i = 0; i < recList.length; i++) {
    const r = recList[i];
    totalSales += r.a;
    totalQty += r.q;
    billsSet.add(r.b);
    daysSet.add(r.dKey);
    if (!minDate || r.d < minDate) minDate = r.d;
    if (!maxDate || r.d > maxDate) maxDate = r.d;

    let mb = monthBuckets.get(r.mKey);
    if (!mb) {
      mb = { sales: 0, stores: new Set(), mhSales: 0, mhStores: new Set(), mpSales: 0, mpStores: new Set() };
      monthBuckets.set(r.mKey, mb);
    }
    mb.sales += r.a;
    mb.stores.add(r.s);
    if (r.st === "MH") {
      mb.mhSales += r.a;
      mb.mhStores.add(r.s);
    } else if (r.st === "MP") {
      mb.mpSales += r.a;
      mb.mpStores.add(r.s);
    }

    let sb = storeBuckets.get(r.s);
    if (!sb) {
      sb = {
        store: r.s,
        shortName: r.s.replace(/^WM[HP]\d{3}\s*-\s*/i, ""),
        code: r.s.split(" ")[0],
        state: r.st,
        sales: 0,
        qty: 0,
        bills: new Set(),
        months: new Set(),
        days: new Set()
      };
      storeBuckets.set(r.s, sb);
    }
    sb.sales += r.a;
    sb.qty += r.q;
    sb.bills.add(r.b);
    sb.months.add(r.mKey);
    sb.days.add(r.dKey);
  }

  const monthsCount = monthBuckets.size;
  const activeStores = storeBuckets.size;
  const bills = billsSet.size;
  const perStoreTotal = activeStores > 0 ? totalSales / activeStores : 0;
  const monthlyTotalAvg = monthsCount > 0 ? totalSales / monthsCount : 0;

  // Compute true monthly average per store (average of each month's Per-Store Avg so new/mid-year stores are handled fairly)
  let sumMonthlyPSA = 0;
  let mhPSASum = 0;
  let mhMonthCount = 0;
  let mpPSASum = 0;
  let mpMonthCount = 0;
  monthBuckets.forEach(mb => {
    if (mb.stores.size > 0) sumMonthlyPSA += mb.sales / mb.stores.size;
    if (mb.mhStores.size > 0) {
      mhPSASum += mb.mhSales / mb.mhStores.size;
      mhMonthCount += 1;
    }
    if (mb.mpStores.size > 0) {
      mpPSASum += mb.mpSales / mb.mpStores.size;
      mpMonthCount += 1;
    }
  });

  const monthlyPerStoreAvg = monthsCount > 0 ? sumMonthlyPSA / monthsCount : 0;
  const mhMonthlyPerStoreAvg = mhMonthCount > 0 ? mhPSASum / mhMonthCount : 0;
  const mpMonthlyPerStoreAvg = mpMonthCount > 0 ? mpPSASum / mpMonthCount : 0;

  const storeRows = Array.from(storeBuckets.values())
    .map(sb => {
      const sBills = sb.bills.size;
      const sMonths = sb.months.size;
      return {
        store: sb.store,
        shortName: sb.shortName,
        code: sb.code,
        state: sb.state,
        sales: sb.sales,
        monthlyAvg: sMonths > 0 ? sb.sales / sMonths : 0,
        qty: sb.qty,
        bills: sBills,
        monthsCount: sMonths,
        activeDays: sb.days.size,
        abv: sBills > 0 ? sb.sales / sBills : 0,
        upt: sBills > 0 ? sb.qty / sBills : 0,
        asp: sb.qty > 0 ? sb.sales / sb.qty : 0,
        vsAvgPct: monthlyPerStoreAvg > 0 && sMonths > 0 ? ((sb.sales / sMonths - monthlyPerStoreAvg) / monthlyPerStoreAvg) * 100 : 0
      };
    })
    .sort((a, b) => b.sales - a.sales);

  const byUpt = [...storeRows].filter(s => s.bills >= 5).sort((a, b) => b.upt - a.upt);
  const byAbv = [...storeRows].filter(s => s.bills >= 5).sort((a, b) => b.abv - a.abv);

  const singleObj = singleStore !== "ALL" ? storeRows.find(s => s.store === singleStore) : null;

  return {
    hasData: true,
    sales: totalSales,
    qty: totalQty,
    bills,
    activeStores,
    monthsCount,
    activeDays: daysSet.size,
    perStoreTotal,
    monthlyTotalAvg,
    monthlyPerStoreAvg,
    abv: bills > 0 ? totalSales / bills : 0,
    upt: bills > 0 ? totalQty / bills : 0,
    asp: totalQty > 0 ? totalSales / totalQty : 0,
    mhMonthlyPerStoreAvg,
    mpMonthlyPerStoreAvg,
    topSalesStore: storeRows[0] || null,
    topUptStore: byUpt[0] || storeRows[0] || null,
    topAbvStore: byAbv[0] || storeRows[0] || null,
    storeSales: singleObj ? singleObj.sales : 0,
    storeMonthlyAvg: singleObj ? singleObj.monthlyAvg : 0,
    storeBills: singleObj ? singleObj.bills : 0,
    storeQty: singleObj ? singleObj.qty : 0,
    storeABV: singleObj ? singleObj.abv : 0,
    storeUPT: singleObj ? singleObj.upt : 0,
    storeASP: singleObj ? singleObj.asp : 0,
    storeRows,
    minDate,
    maxDate
  };
}

/**
 * Full Quarter-wise, Half-Yearly, Custom Multi-Quarter Combo & Financial Year Comparison Engine.
 */
export function computeQuarterlyFYAnalysis(
  records,
  { stateFilter = "ALL", billMode = "retail", singleStore = "ALL", customSelectedFY = "LATEST", customQuarters = [2, 3] } = {}
) {
  if (!records || records.length === 0) {
    return {
      fyList: [],
      currentFY: null,
      previousFY: null,
      fyDataMap: {},
      comparisonRows: [],
      customComboResult: null,
      judgments: []
    };
  }

  // Group records by fyStartYear & quarter
  const fyGrouped = new Map();
  const fyLabels = new Map();

  for (let i = 0; i < records.length; i++) {
    const r = records[i];
    if (stateFilter !== "ALL" && r.st !== stateFilter) continue;
    if (billMode === "retail" && r.isBulk) continue;
    if (billMode === "bulk" && !r.isBulk) continue;

    const { fyStartYear, fyLabel, qtr } = getIndianFYInfo(r.d);
    fyLabels.set(fyStartYear, fyLabel);

    let fEntry = fyGrouped.get(fyStartYear);
    if (!fEntry) {
      fEntry = { 1: [], 2: [], 3: [], 4: [], all: [] };
      fyGrouped.set(fyStartYear, fEntry);
    }
    fEntry[qtr].push(r);
    fEntry.all.push(r);
  }

  const fyYears = Array.from(fyGrouped.keys()).sort((a, b) => a - b);
  const fyList = fyYears.map(y => ({ fyStartYear: y, fyLabel: fyLabels.get(y) }));

  if (fyYears.length === 0) {
    return { fyList: [], currentFY: null, previousFY: null, fyDataMap: {}, comparisonRows: [], customComboResult: null, judgments: [] };
  }

  const currentFYYear = fyYears[fyYears.length - 1];
  const previousFYYear = fyYears.length >= 2 ? fyYears[fyYears.length - 2] : null;
  const currentFY = { fyStartYear: currentFYYear, fyLabel: fyLabels.get(currentFYYear) };
  const previousFY = previousFYYear ? { fyStartYear: previousFYYear, fyLabel: fyLabels.get(previousFYYear) } : null;

  // Compute all 8 standard periods (Q1..Q4, H1, H2, Q2+Q3, Full FY) for every FY
  const fyDataMap = {};
  fyYears.forEach(fyY => {
    const fEntry = fyGrouped.get(fyY);
    const periods = {};
    QUARTER_META.forEach(meta => {
      const merged = [];
      meta.qtrs.forEach(q => {
        const arr = fEntry[q];
        for (let idx = 0; idx < arr.length; idx++) merged.push(arr[idx]);
      });
      periods[meta.id] = {
        ...meta,
        ...summarizeBucketRecords(merged, singleStore)
      };
    });
    fyDataMap[fyY] = periods;
  });

  // Side-by-Side Comparison Matrix: Current FY vs Previous FY across all 8 periods
  const comparisonRows = QUARTER_META.map(meta => {
    const cur = fyDataMap[currentFYYear]?.[meta.id] || null;
    const prev = previousFYYear ? fyDataMap[previousFYYear]?.[meta.id] : null;

    const curPace = singleStore !== "ALL" ? (cur?.storeMonthlyAvg || 0) : (cur?.monthlyPerStoreAvg || 0);
    const prevPace = singleStore !== "ALL" ? (prev?.storeMonthlyAvg || 0) : (prev?.monthlyPerStoreAvg || 0);
    const yoyPacePct = cur?.hasData && prev?.hasData && prevPace > 0 ? ((curPace - prevPace) / prevPace) * 100 : null;

    const curTotal = singleStore !== "ALL" ? (cur?.storeSales || 0) : (cur?.sales || 0);
    const prevTotal = singleStore !== "ALL" ? (prev?.storeSales || 0) : (prev?.sales || 0);
    const yoyTotalPct = cur?.hasData && prev?.hasData && prevTotal > 0 ? ((curTotal - prevTotal) / prevTotal) * 100 : null;

    return {
      id: meta.id,
      label: meta.label,
      desc: meta.desc,
      qtrs: meta.qtrs,
      cur,
      prev,
      yoyPacePct,
      yoyTotalPct
    };
  });

  // Custom Multi-Quarter Combination Result (user picks FY + any subset of Q1, Q2, Q3, Q4)
  const targetFYYear = customSelectedFY === "LATEST"
    ? currentFYYear
    : customSelectedFY === "PREVIOUS" && previousFYYear
    ? previousFYYear
    : Number(customSelectedFY) || currentFYYear;

  const customQList = Array.isArray(customQuarters) && customQuarters.length > 0 ? [...customQuarters].sort((a, b) => a - b) : [1];
  let customRecords = [];
  if (customSelectedFY === "ALL_FY") {
    fyYears.forEach(fyY => {
      customQList.forEach(q => {
        customRecords = customRecords.concat(fyGrouped.get(fyY)[q]);
      });
    });
  } else if (fyGrouped.has(targetFYYear)) {
    const fEntry = fyGrouped.get(targetFYYear);
    customQList.forEach(q => {
      customRecords = customRecords.concat(fEntry[q]);
    });
  }

  const customComboSummary = summarizeBucketRecords(customRecords, singleStore);
  const customComboLabel = `${customSelectedFY === "ALL_FY" ? "All FYs" : fyLabels.get(targetFYYear) || ""} • ${customQList.map(q => `Q${q}`).join(" + ")}`;

  // Automated Judgment & Business Verdict Engine
  const judgments = [];
  const evalFYYear = previousFYYear && (!fyDataMap[currentFYYear]?.Q4?.hasData && fyDataMap[previousFYYear]?.Q4?.hasData)
    ? previousFYYear // Full completed FY gives best complete 4-quarter pattern, while also judging current FY YoY!
    : currentFYYear;
  const evalFYLabel = fyLabels.get(evalFYYear);
  const evalPeriods = fyDataMap[evalFYYear];

  if (evalPeriods) {
    const qList = ["Q1", "Q2", "Q3", "Q4"].map(id => evalPeriods[id]).filter(q => q && q.hasData);
    if (qList.length >= 2) {
      const getVal = (p) => (singleStore !== "ALL" ? p.storeMonthlyAvg : p.monthlyPerStoreAvg);
      const bestQ = [...qList].sort((a, b) => getVal(b) - getVal(a))[0];
      const weakQ = [...qList].sort((a, b) => getVal(a) - getVal(b))[0];
      const gapPct = getVal(weakQ) > 0 ? ((getVal(bestQ) - getVal(weakQ)) / getVal(weakQ)) * 100 : 0;

      judgments.push({
        type: "best_qtr",
        tone: "emerald",
        title: `Strongest Quarter (${evalFYLabel})`,
        summary: `${bestQ.label} led with ${Math.round(getVal(bestQ)).toLocaleString("en-IN")} monthly avg/store — ${gapPct.toFixed(1)}% stronger than ${weakQ.label}.`
      });
    }

    const h1 = evalPeriods.H1;
    const h2 = evalPeriods.H2;
    if (h1?.hasData && h2?.hasData) {
      const p1 = singleStore !== "ALL" ? h1.storeMonthlyAvg : h1.monthlyPerStoreAvg;
      const p2 = singleStore !== "ALL" ? h2.storeMonthlyAvg : h2.monthlyPerStoreAvg;
      const diffPct = p1 > 0 ? ((p2 - p1) / p1) * 100 : 0;
      judgments.push({
        type: "half_balance",
        tone: diffPct >= 0 ? "blue" : "amber",
        title: `H1 vs H2 Balance (${evalFYLabel})`,
        summary: diffPct >= 0
          ? `Second Half (H2: Oct–Mar) outperforms First Half (H1: Apr–Sep) by +${diffPct.toFixed(1)}% in monthly run-rate per store.`
          : `First Half (H1: Apr–Sep) is stronger than Second Half (H2: Oct–Mar) by ${Math.abs(diffPct).toFixed(1)}% in monthly pace.`
      });
    }

    const q23 = evalPeriods.Q2_Q3;
    const fullFY = evalPeriods.FY_TOTAL;
    if (q23?.hasData && fullFY?.hasData) {
      const q23Pace = singleStore !== "ALL" ? q23.storeMonthlyAvg : q23.monthlyPerStoreAvg;
      const fyPace = singleStore !== "ALL" ? fullFY.storeMonthlyAvg : fullFY.monthlyPerStoreAvg;
      const lift = fyPace > 0 ? ((q23Pace - fyPace) / fyPace) * 100 : 0;
      const share = fullFY.sales > 0 ? ((singleStore !== "ALL" ? q23.storeSales / fullFY.storeSales : q23.sales / fullFY.sales) * 100) : 0;
      judgments.push({
        type: "q2_q3_season",
        tone: "violet",
        title: `Q2 + Q3 Combined (Jul–Dec) Benchmark (${evalFYLabel})`,
        summary: `Q2+Q3 delivers ${share.toFixed(1)}% of ${evalFYLabel} sales, pacing ${lift >= 0 ? `+${lift.toFixed(1)}% above` : `${Math.abs(lift).toFixed(1)}% below`} the full-year monthly store average.`
      });
    }
  }

  // Current FY vs Previous FY YoY Judgment
  if (previousFYYear && currentFYYear !== previousFYYear) {
    const curFull = fyDataMap[currentFYYear]?.FY_TOTAL;
    const prevFull = fyDataMap[previousFYYear]?.FY_TOTAL;
    const curH1 = fyDataMap[currentFYYear]?.H1;
    const prevH1 = fyDataMap[previousFYYear]?.H1;

    if (curH1?.hasData && prevH1?.hasData) {
      const cPace = singleStore !== "ALL" ? curH1.storeMonthlyAvg : curH1.monthlyPerStoreAvg;
      const pPace = singleStore !== "ALL" ? prevH1.storeMonthlyAvg : prevH1.monthlyPerStoreAvg;
      const h1Growth = pPace > 0 ? ((cPace - pPace) / pPace) * 100 : 0;
      judgments.push({
        type: "yoy_h1",
        tone: h1Growth >= 0 ? "emerald" : "rose",
        title: `YoY Verdict: ${currentFY.fyLabel} H1 vs ${previousFY.fyLabel} H1`,
        summary: `${currentFY.fyLabel} First Half (Apr–Sep) is ${h1Growth >= 0 ? `UP +${h1Growth.toFixed(1)}%` : `DOWN ${h1Growth.toFixed(1)}%`} compared to ${previousFY.fyLabel} H1 on monthly per-store average.`
      });
    } else if (curFull?.hasData && prevFull?.hasData) {
      const cPace = singleStore !== "ALL" ? curFull.storeMonthlyAvg : curFull.monthlyPerStoreAvg;
      const pPace = singleStore !== "ALL" ? prevFull.storeMonthlyAvg : prevFull.monthlyPerStoreAvg;
      const fyGrowth = pPace > 0 ? ((cPace - pPace) / pPace) * 100 : 0;
      judgments.push({
        type: "yoy_pace",
        tone: fyGrowth >= 0 ? "emerald" : "rose",
        title: `Overall FY Run-Rate (${currentFY.fyLabel} vs ${previousFY.fyLabel})`,
        summary: `${currentFY.fyLabel} YTD monthly store pace is ${fyGrowth >= 0 ? `+${fyGrowth.toFixed(1)}% higher` : `${Math.abs(fyGrowth).toFixed(1)}% lower`} than ${previousFY.fyLabel}'s full-year monthly store average.`
      });
    }
  }

  return {
    fyList,
    currentFY,
    previousFY,
    fyDataMap,
    comparisonRows,
    customComboResult: {
      label: customComboLabel,
      ...customComboSummary
    },
    judgments
  };
}

/**
 * Compute Store-to-Store (multi-store side-by-side) AND Group A vs Group B (e.g. 4 stores vs 4 stores) comparison.
 */
export function computeStoreComparison(
  modeRecords,
  periodRecordsAllBills,
  allRecords,
  { individualStores = [], groupAStores = [], groupBStores = [], billMode = "retail" } = {}
) {
  const indSet = new Set(individualStores);
  const groupASet = new Set(groupAStores);
  const groupBSet = new Set(groupBStores);

  // 1. Individual Store-to-Store breakdown in current period
  const indMap = new Map();
  individualStores.forEach(st => {
    indMap.set(st, {
      store: st,
      shortName: st.replace(/^WM[HP]\d{3}\s*-\s*/i, ""),
      code: st.split(" ")[0],
      state: getStoreState(st),
      sales: 0,
      qty: 0,
      bills: new Set(),
      days: new Set(),
      months: new Set(),
      retailSales: 0,
      retailBills: new Set(),
      bulkSales: 0,
      bulkBills: new Set()
    });
  });

  for (let i = 0; i < periodRecordsAllBills.length; i++) {
    const r = periodRecordsAllBills[i];
    const b = indMap.get(r.s);
    if (!b) continue;
    if (r.isBulk) {
      b.bulkSales += r.a;
      b.bulkBills.add(r.b);
    } else {
      b.retailSales += r.a;
      b.retailBills.add(r.b);
    }
  }

  for (let i = 0; i < modeRecords.length; i++) {
    const r = modeRecords[i];
    const b = indMap.get(r.s);
    if (!b) continue;
    b.sales += r.a;
    b.qty += r.q;
    b.bills.add(r.b);
    b.days.add(r.dKey);
    b.months.add(r.mKey);
  }

  const individualCards = Array.from(indMap.values()).map(b => {
    const billsCount = b.bills.size;
    const daysCount = b.days.size;
    const monthsCount = b.months.size;
    return {
      store: b.store,
      shortName: b.shortName,
      code: b.code,
      state: b.state,
      sales: b.sales,
      qty: b.qty,
      bills: billsCount,
      activeDays: daysCount,
      monthsCount,
      monthlyAvg: monthsCount > 0 ? b.sales / monthsCount : 0,
      dailyAvg: daysCount > 0 ? b.sales / daysCount : 0,
      abv: billsCount > 0 ? b.sales / billsCount : 0,
      upt: billsCount > 0 ? b.qty / billsCount : 0,
      asp: b.qty > 0 ? b.sales / b.qty : 0,
      retailSales: b.retailSales,
      retailBills: b.retailBills.size,
      bulkSales: b.bulkSales,
      bulkBills: b.bulkBills.size
    };
  });

  // 2. Group A vs Group B in current period
  const groupARecords = [];
  const groupBRecords = [];
  for (let i = 0; i < modeRecords.length; i++) {
    const r = modeRecords[i];
    if (groupASet.has(r.s)) groupARecords.push(r);
    if (groupBSet.has(r.s)) groupBRecords.push(r);
  }
  const groupASummary = summarizeBucketRecords(groupARecords, "ALL");
  const groupBSummary = summarizeBucketRecords(groupBRecords, "ALL");

  // 3. Monthly Trends across ALL loaded months for Individual Stores & Groups
  const monthTrendMap = new Map();
  for (let i = 0; i < allRecords.length; i++) {
    const r = allRecords[i];
    if (billMode === "retail" && r.isBulk) continue;
    if (billMode === "bulk" && !r.isBulk) continue;

    const inInd = indSet.has(r.s);
    const inA = groupASet.has(r.s);
    const inB = groupBSet.has(r.s);
    if (!inInd && !inA && !inB) continue;

    let mEntry = monthTrendMap.get(r.mKey);
    if (!mEntry) {
      mEntry = {
        mKey: r.mKey,
        mLabel: r.mLabel,
        indSales: {},
        groupASales: 0,
        groupAStores: new Set(),
        groupBSales: 0,
        groupBStores: new Set()
      };
      monthTrendMap.set(r.mKey, mEntry);
    }
    if (inInd) {
      const code = r.s.split(" ")[0];
      mEntry.indSales[code] = (mEntry.indSales[code] || 0) + r.a;
    }
    if (inA) {
      mEntry.groupASales += r.a;
      mEntry.groupAStores.add(r.s);
    }
    if (inB) {
      mEntry.groupBSales += r.a;
      mEntry.groupBStores.add(r.s);
    }
  }

  const monthlySeries = Array.from(monthTrendMap.values())
    .sort((a, b) => a.mKey.localeCompare(b.mKey))
    .map(m => ({
      mKey: m.mKey,
      mLabel: m.mLabel,
      ...m.indSales,
      groupASales: Math.round(m.groupASales),
      groupBSales: Math.round(m.groupBSales),
      groupAPerStore: m.groupAStores.size > 0 ? Math.round(m.groupASales / m.groupAStores.size) : 0,
      groupBPerStore: m.groupBStores.size > 0 ? Math.round(m.groupBSales / m.groupBStores.size) : 0
    }));

  return {
    individualCards,
    groupASummary,
    groupBSummary,
    monthlySeries
  };
}
