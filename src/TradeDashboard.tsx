import React, { useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import {
  Upload,
  TrendingUp,
  CalendarDays,
  BarChart3,
  Target,
  Brain,
  FileSpreadsheet,
  Clock3,
  ShieldAlert,
  Eraser,
  X,
  Layers3,
} from "lucide-react";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Badge } from "@/components/ui/badge";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";

const SAMPLE_IMPORTS = [
  {
    date: "2026-03-16",
    rows: [
      { ticker: "CLIK", side: "BUY", qty: 65, price: 4.52, time: "05:39:15", fees: 1.03 },
      { ticker: "CLIK", side: "SELL", qty: 65, price: 4.4618, time: "05:49:56", fees: 1.05 },
      { ticker: "CTMX", side: "BUY", qty: 40, price: 7.01, time: "08:30:55", fees: 1.03 },
      { ticker: "CTMX", side: "SELL", qty: 40, price: 7.1401, time: "09:03:26", fees: 1.04 },
      { ticker: "HCWB", side: "BUY", qty: 200, price: 1.1499, time: "13:01:38", fees: 1.03 },
      { ticker: "HCWB", side: "SELL", qty: 200, price: 1.04, time: "13:07:37", fees: 1.07 },
    ],
  },
  {
    date: "2026-03-17",
    rows: [
      { ticker: "BIAF", side: "BUY", qty: 200, price: 2.55, time: "09:36:30", fees: 1.03 },
      { ticker: "BIAF", side: "SELL", qty: 100, price: 2.6, time: "09:37:16", fees: 1.06 },
      { ticker: "BIAF", side: "BUY", qty: 100, price: 2.61, time: "09:37:24", fees: 1.03 },
      { ticker: "BIAF", side: "SELL", qty: 200, price: 2.64, time: "09:37:40", fees: 1.07 },
    ],
  },
  {
    date: "2026-03-18",
    rows: [
      { ticker: "ARTL", side: "BUY", qty: 100, price: 7.44, time: "15:43:20", fees: 1.03 },
      { ticker: "ARTL", side: "SELL", qty: 100, price: 7.54, time: "15:44:51", fees: 1.07 },
      { ticker: "ARTL", side: "BUY", qty: 100, price: 7.62, time: "15:45:10", fees: 1.03 },
      { ticker: "ARTL", side: "BUY", qty: 100, price: 7.59, time: "15:46:01", fees: 1.03 },
      { ticker: "ARTL", side: "SELL", qty: 200, price: 7.07, time: "15:55:13", fees: 1.11 },
    ],
  },
  {
    date: "2026-03-19",
    rows: [
      { ticker: "CHNR", side: "BUY", qty: 100, price: 5.04, time: "07:22:36", fees: 1.03 },
      { ticker: "CHNR", side: "SELL", qty: 50, price: 5.15, time: "07:23:05", fees: 1.04 },
      { ticker: "CHNR", side: "BUY", qty: 100, price: 5.12, time: "07:23:16", fees: 1.03 },
      { ticker: "CHNR", side: "SELL", qty: 150, price: 5.27, time: "07:44:13", fees: 1.06 },
      { ticker: "CHNR", side: "BUY", qty: 100, price: 5.21, time: "09:38:27", fees: 1.03 },
      { ticker: "CHNR", side: "SELL", qty: 300, price: 5.33, time: "09:44:52", fees: 1.12 },
    ],
  },
  {
    date: "2026-03-20",
    rows: [
      { ticker: "ANNA", side: "BUY", qty: 100, price: 5.22, time: "10:14:36", fees: 1.03 },
      { ticker: "ANNA", side: "BUY", qty: 100, price: 5.15, time: "10:15:51", fees: 1.03 },
      { ticker: "ANNA", side: "BUY", qty: 100, price: 5.03, time: "10:16:55", fees: 1.03 },
      { ticker: "ANNA", side: "SELL", qty: 150, price: 5.26, time: "10:19:28", fees: 1.05 },
      { ticker: "ANNA", side: "SELL", qty: 150, price: 5.28, time: "10:20:52", fees: 1.05 },
      { ticker: "ANNA", side: "BUY", qty: 100, price: 7.71, time: "14:33:21", fees: 1.03 },
      { ticker: "ANNA", side: "SELL", qty: 400, price: 7.21, time: "14:34:35", fees: 1.14 },
    ],
  },
  {
    date: "2026-03-23",
    rows: [
      { ticker: "BIAF", side: "BUY", qty: 200, price: 3.69, time: "10:48:16", fees: 1.03 },
      { ticker: "BIAF", side: "SELL", qty: 200, price: 3.74, time: "10:48:58", fees: 1.07 },
    ],
  },
  {
    date: "2026-03-24",
    rows: [
      { ticker: "ANNA", side: "BUY", qty: 400, price: 7.32, time: "09:31:42", fees: 1.03 },
      { ticker: "ANNA", side: "SELL", qty: 200, price: 7.42, time: "09:32:10", fees: 1.07 },
      { ticker: "ANNA", side: "BUY", qty: 200, price: 7.4, time: "09:32:27", fees: 1.03 },
      { ticker: "ANNA", side: "SELL", qty: 200, price: 7.43, time: "09:32:36", fees: 1.07 },
      { ticker: "ANNA", side: "SELL", qty: 200, price: 7.42, time: "09:32:54", fees: 1.07 },
      { ticker: "ANNA", side: "BUY", qty: 300, price: 8.18, time: "10:30:19", fees: 1.03 },
      { ticker: "ANNA", side: "SELL", qty: 300, price: 8.22, time: "10:30:48", fees: 1.09 },
    ],
  },
  {
    date: "2026-03-25",
    rows: [
      { ticker: "UGRO", side: "BUY", qty: 100, price: 13.82, time: "08:14:02", fees: 1.03 },
      { ticker: "UGRO", side: "BUY", qty: 100, price: 14.25, time: "08:17:10", fees: 1.03 },
      { ticker: "UGRO", side: "SELL", qty: 200, price: 14.47, time: "08:19:55", fees: 1.08 },
      { ticker: "FEED", side: "BUY", qty: 100, price: 2.82, time: "09:01:10", fees: 1.03 },
      { ticker: "FEED", side: "SELL", qty: 100, price: 2.78, time: "09:02:12", fees: 1.05 },
      { ticker: "UGRO", side: "BUY", qty: 100, price: 8.5, time: "10:15:12", fees: 1.03 },
      { ticker: "UGRO", side: "SELL", qty: 100, price: 8.96, time: "10:28:14", fees: 1.05 },
    ],
  },
  {
    date: "2026-03-26",
    rows: [
      { ticker: "EEIQ", side: "BUY", qty: 300, price: 8.34, time: "08:17:41", fees: 1.03 },
      { ticker: "EEIQ", side: "BUY", qty: 300, price: 8.42, time: "08:18:02", fees: 1.03 },
      { ticker: "EEIQ", side: "SELL", qty: 300, price: 8.33, time: "08:19:27", fees: 1.08 },
      { ticker: "EEIQ", side: "BUY", qty: 100, price: 9.08, time: "11:23:54", fees: 1.03 },
      { ticker: "EEIQ", side: "SELL", qty: 200, price: 9.09, time: "11:29:25", fees: 1.07 },
      { ticker: "BATL", side: "BUY", qty: 100, price: 6.48, time: "08:19:41", fees: 1.03 },
      { ticker: "BATL", side: "SELL", qty: 100, price: 6.29, time: "08:22:29", fees: 1.05 },
      { ticker: "FCHL", side: "BUY", qty: 200, price: 3.84, time: "08:11:09", fees: 1.03 },
      { ticker: "FCHL", side: "SELL", qty: 200, price: 3.87, time: "08:16:41", fees: 1.07 },
    ],
  },
  {
    date: "2026-03-28",
    rows: [
      { ticker: "ARTL", side: "BUY", qty: 100, price: 7.84, time: "08:41:11", fees: 1.03 },
      { ticker: "ARTL", side: "SELL", qty: 100, price: 7.98, time: "08:45:25", fees: 1.05 },
      { ticker: "ARTL", side: "BUY", qty: 100, price: 8.32, time: "09:02:17", fees: 1.03 },
      { ticker: "ARTL", side: "SELL", qty: 100, price: 8.26, time: "09:03:03", fees: 1.05 },
      { ticker: "ARTL", side: "BUY", qty: 200, price: 8.05, time: "10:05:09", fees: 1.03 },
      { ticker: "ARTL", side: "SELL", qty: 200, price: 8.44, time: "10:10:52", fees: 1.08 },
    ],
  },
];

const MONTH_DAYS = 31;
const START_OFFSET = 0;
const MARKET_OPEN_HOUR = 9;
const SIZE_BUCKETS = [
  { key: "0-100", min: 0, max: 100 },
  { key: "101-300", min: 101, max: 300 },
  { key: "301-500", min: 301, max: 500 },
  { key: "500+", min: 501, max: Infinity },
];

type TradeRow = {
  id?: string;
  date: string;
  ticker: string;
  side: "BUY" | "SELL";
  qty: number;
  price: number;
  time: string;
  fees: number;
  imported?: boolean;
};

type DailyRow = { date: number; pnl: number; fees: number; trades: number; shares: number };

function currency(value: number) {
  const sign = value > 0 ? "+" : value < 0 ? "-" : "";
  return `${sign}$${Math.abs(value).toFixed(2)}`;
}

function formatShareEdge(value: number) {
  const sign = value > 0 ? "+" : value < 0 ? "-" : "";
  return `${sign}${Math.abs(value).toFixed(3)}$/sh`;
}

function valueColor(value: number) {
  if (value > 0) return "text-emerald-400";
  if (value < 0) return "text-rose-400";
  return "text-slate-400";
}

function dayStyle(pnl: number) {
  if (pnl > 0) return "bg-emerald-500/15 border-emerald-500/30";
  if (pnl < 0) return "bg-rose-500/15 border-rose-500/30";
  return "bg-slate-900/80 border-slate-800";
}

function getBehaviorBarClass(value: number) {
  if (value >= 75) return "bg-gradient-to-r from-emerald-600 to-emerald-400";
  if (value >= 45) return "bg-gradient-to-r from-amber-500 to-yellow-400";
  return "bg-gradient-to-r from-rose-600 to-rose-400";
}

function BehaviorBar({ value }: { value: number }) {
  return (
    <div className="w-full h-3 rounded-full bg-slate-800 overflow-hidden">
      <div className={`h-full ${getBehaviorBarClass(value)}`} style={{ width: `${Math.max(0, Math.min(100, value))}%` }} />
    </div>
  );
}

function toMarketHourLabel(hourLabel: string) {
  const startHour = Number(hourLabel.split("–")[0].split(":")[0]);
  const endHour = startHour + 1;
  const marketStart = startHour - MARKET_OPEN_HOUR;
  const marketEnd = endHour - MARKET_OPEN_HOUR;
  const formatMH = (n: number) => `M${n >= 0 ? "+" : ""}${n}`;
  return `${formatMH(marketStart)}–${formatMH(marketEnd)}`;
}

function cleanNumber(value: unknown) {
  return String(value ?? "").replace(/[$,]/g, "").trim();
}

function normalizeHeader(header: unknown) {
  return String(header || "")
    .trim()
    .toLowerCase()
    .replace(/[.$]/g, "")
    .replace(/\s+/g, "_");
}

function normalizeDate(value: unknown) {
  const text = String(value || "").trim().replace(/\./g, "/");
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return text;
  if (/^\d{4}\/\d{2}\/\d{2}$/.test(text)) return text.replace(/\//g, "-");
  const parts = text.split(/[\/\-]/);
  if (parts.length === 3) {
    if (parts[0].length === 4) return `${parts[0]}-${parts[1].padStart(2, "0")}-${parts[2].padStart(2, "0")}`;
    return `${parts[2].padStart(4, "20")}-${parts[0].padStart(2, "0")}-${parts[1].padStart(2, "0")}`;
  }
  return "2026-03-01";
}

function normalizeTime(value: unknown) {
  const raw = String(value || "09:30:00").trim();
  const timePart = raw.includes(" ") ? raw.split(" ").pop() || raw : raw;
  const clean = timePart.replace(/\..*$/, "");
  const parts = clean.split(":");
  if (parts.length === 3) return clean;
  if (parts.length === 2) return `${parts[0].padStart(2, "0")}:${parts[1].padStart(2, "0")}:00`;
  return "09:30:00";
}

function estimateFees(qty: number) {
  return Math.max(0.99, qty * 0.005) + 0.04;
}

function splitRow(line: string, delimiter: string) {
  if (delimiter === "\t") return line.split("\t");
  return line.split(/,(?=(?:[^\"]*\"[^\"]*\")*[^\"]*$)/).map((cell) => cell.replace(/^"|"$/g, ""));
}

function mapRawRecord(raw: Record<string, unknown>, filename: string, index: number): TradeRow {
  const date = raw.date || raw["t/d"] || raw.trade_date || raw.updated_date || raw.day || raw.updated || raw.created || "2026-03-01";
  const sideRaw = raw.side || raw.action || "";
  const side = /sell|s/i.test(String(sideRaw)) ? "SELL" : "BUY";
  const qty = Number(cleanNumber(raw.qty || raw.quantity || raw.executed || raw.shares || 0));
  const price = Number(cleanNumber(raw.price || raw.avg_price || raw["avg_price"] || raw["avg._price"] || raw.last_price || 0));
  const time = raw.time || raw.exec_time || raw["exec_time"] || raw.updated || raw.created || "09:30:00";
  const ticker = String(raw.symbol || raw.ticker || raw["symbol/contract"] || raw.symbol_contract || raw.traded_symbol || "UNKNOWN").toUpperCase();
  const explicitFees =
    Number(cleanNumber(raw.fees || 0)) +
    Number(cleanNumber(raw.comm || 0)) +
    Number(cleanNumber(raw.sec || 0)) +
    Number(cleanNumber(raw.taf || 0)) +
    Number(cleanNumber(raw.nscc || 0)) +
    Number(cleanNumber(raw.nasdaq || 0)) +
    Number(cleanNumber(raw.ecn_remove || 0)) +
    Number(cleanNumber(raw.ecn_add || 0));
  const fees = explicitFees > 0 ? explicitFees : estimateFees(qty);

  return {
    id: `${filename}-${index}-${ticker}-${side}-${String(time)}`,
    date: normalizeDate(date),
    ticker,
    side,
    qty,
    price,
    time: normalizeTime(time),
    fees,
    imported: true,
  };
}

function parseDelimitedText(text: string, filename: string) {
  const lines = text.split(/\r?\n/).filter((line) => line.trim().length > 0);
  if (lines.length < 2) throw new Error(`File ${filename} does not contain enough rows.`);
  const delimiter = lines[0].includes("\t") ? "\t" : ",";
  const headers = splitRow(lines[0], delimiter).map(normalizeHeader);
  return lines
    .slice(1)
    .map((line, index) => {
      const cells = splitRow(line, delimiter);
      const raw = Object.fromEntries(headers.map((header, i) => [header, cells[i] ?? ""]));
      return mapRawRecord(raw, filename, index);
    })
    .filter((row) => row.qty > 0 && row.price > 0);
}

function parseJsonRows(rows: Record<string, unknown>[], filename: string) {
  if (!rows.length) throw new Error(`File ${filename} does not contain any rows.`);
  return rows
    .map((row, index) => {
      const raw = Object.fromEntries(Object.entries(row).map(([key, value]) => [normalizeHeader(key), value]));
      return mapRawRecord(raw, filename, index);
    })
    .filter((row) => row.qty > 0 && row.price > 0);
}

async function parseImportedFile(file: File) {
  const lowerName = String(file.name || "").toLowerCase();
  if (lowerName.endsWith(".xlsx") || lowerName.endsWith(".xls")) {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    if (!firstSheetName) throw new Error(`File ${file.name} has no sheets.`);
    const sheet = workbook.Sheets[firstSheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" }) as Record<string, unknown>[];
    return parseJsonRows(rows, file.name);
  }
  const text = await file.text();
  return parseDelimitedText(text, file.name);
}

function buildDailyRows(trades: TradeRow[], clearedDates: Set<number>) {
  const dailyMap = new Map<number, DailyRow>();
  for (let day = 1; day <= MONTH_DAYS; day += 1) {
    dailyMap.set(day, { date: day, pnl: 0, fees: 0, trades: 0, shares: 0 });
  }

  const grouped = new Map<string, { day: number; rows: TradeRow[] }>();
  trades.forEach((trade) => {
    if (!trade.date.startsWith("2026-03-")) return;
    const day = Number(trade.date.split("-")[2]);
    if (clearedDates.has(day) || !dailyMap.has(day)) return;
    const key = `${trade.date}__${trade.ticker}`;
    if (!grouped.has(key)) grouped.set(key, { day, rows: [] });
    grouped.get(key)!.rows.push(trade);
  });

  grouped.forEach(({ day, rows }) => {
    const summary = dailyMap.get(day);
    if (!summary) return;
    rows.sort((a, b) => a.time.localeCompare(b.time));

    let netShares = 0;
    let costBasis = 0;
    let groupedTrades = 0;

    rows.forEach((row) => {
      summary.fees += Number(row.fees || 0);
      summary.shares += Number(row.qty || 0);

      if (row.side === "BUY") {
        netShares += row.qty;
        costBasis += row.qty * row.price;
      } else {
        const avgCost = netShares > 0 ? costBasis / netShares : row.price;
        const matchedQty = Math.min(netShares > 0 ? netShares : row.qty, row.qty);
        summary.pnl += (row.price - avgCost) * matchedQty;

        if (netShares > 0) {
          const remaining = netShares - matchedQty;
          costBasis = remaining > 0 ? avgCost * remaining : 0;
          netShares = remaining;
        }
        groupedTrades += 1;
      }
    });

    summary.trades += groupedTrades;
  });

  return Array.from(dailyMap.values());
}

function buildWeeks(days: DailyRow[]) {
  const weeks: (DailyRow | null)[][] = [];
  let current: (DailyRow | null)[] = [];
  for (let i = 0; i < START_OFFSET; i += 1) current.push(null);
  days.forEach((day) => {
    current.push(day);
    if (current.length === 7) {
      weeks.push(current);
      current = [];
    }
  });
  while (current.length && current.length < 7) current.push(null);
  if (current.length) weeks.push(current);
  return weeks;
}

function classifySetup(trade: TradeRow) {
  if (trade.time < "09:00:00") return "Premarket breakout";
  if (trade.time < "10:00:00") return "Open momentum";
  if (trade.time < "11:00:00") return "Pullback continuation";
  return "Late-session scalp";
}

function classifyEmotion(trade: TradeRow) {
  if (trade.qty >= 500) return "Aggressive sizing";
  if (trade.time >= "10:00:00") return "Impatience";
  if (trade.side === "BUY") return "Controlled";
  return "Reactive exit";
}

function classifyStrategy(trade: TradeRow) {
  if (trade.time < "09:30:00") return "Premarket momentum";
  if (trade.time < "10:30:00") return "Scalp long";
  return "Late continuation";
}

export default function TradeDashboardApp() {
  const [monthLabel] = useState("March 2026");
  const [imports, setImports] = useState(SAMPLE_IMPORTS);
  const [clearedDates, setClearedDates] = useState<Set<number>>(new Set());
  const [selectedDay, setSelectedDay] = useState<number>(16);
  const [feeCalcShares, setFeeCalcShares] = useState<number>(200);
  const [feeCalcPrice, setFeeCalcPrice] = useState<number>(5);
  const [sellPercent, setSellPercent] = useState<number>(100);
  const [importError, setImportError] = useState("");
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const allTrades = useMemo(() => {
    return imports.flatMap((batch, batchIndex) =>
      (batch.rows || []).map((row, rowIndex) => ({
        ...row,
        id: row.id || `batch-${batchIndex}-row-${rowIndex}`,
        date: row.date || batch.date,
        fees: Number(row.fees || 0),
      }))
    ) as TradeRow[];
  }, [imports]);

  const days = useMemo(() => buildDailyRows(allTrades, clearedDates), [allTrades, clearedDates]);
  const weeks = useMemo(() => buildWeeks(days), [days]);

  const weeklyTotals = useMemo(
    () =>
      weeks.map((week) => ({
        pnl: week.filter(Boolean).reduce((acc, row) => acc + (row?.pnl || 0), 0),
        fees: week.filter(Boolean).reduce((acc, row) => acc + (row?.fees || 0), 0),
        trades: week.filter(Boolean).reduce((acc, row) => acc + (row?.trades || 0), 0),
      })),
    [weeks]
  );

  const stats = useMemo(() => {
    const total = days.reduce((acc, d) => acc + d.pnl, 0);
    const totalFees = days.reduce((acc, d) => acc + d.fees, 0);
    const totalTrades = days.reduce((acc, d) => acc + d.trades, 0);
    const totalShares = days.reduce((acc, d) => acc + d.shares, 0);
    const green = days.filter((d) => d.pnl > 0).length;
    const red = days.filter((d) => d.pnl < 0).length;
    const avgTrade = totalTrades ? total / totalTrades : 0;
    const avgPerShare = totalShares ? total / totalShares : 0;
    return { total, totalFees, totalTrades, totalShares, green, red, avgTrade, avgPerShare };
  }, [days]);

  const hourPerformance = useMemo(() => {
    const slots = new Map<string, { label: string; pnl: number; trades: number; shares: number; avgPerShare?: number }>();
    allTrades.forEach((trade) => {
      const day = Number(trade.date.split("-")[2]);
      if (clearedDates.has(day)) return;
      const hour = Number(trade.time.slice(0, 2));
      const label = `${String(hour).padStart(2, "0")}:00–${String(hour + 1).padStart(2, "0")}:00`;
      if (!slots.has(label)) slots.set(label, { label, pnl: 0, trades: 0, shares: 0 });
      const slot = slots.get(label)!;
      slot.shares += trade.qty;
      if (trade.side === "SELL") {
        slot.pnl += trade.qty * trade.price - trade.fees;
        slot.trades += 1;
      } else {
        slot.pnl -= trade.qty * trade.price + trade.fees;
      }
    });
    return Array.from(slots.values())
      .map((slot) => ({ ...slot, avgPerShare: slot.shares ? slot.pnl / slot.shares : 0 }))
      .sort((a, b) => a.label.localeCompare(b.label));
  }, [allTrades, clearedDates]);

  const sizePerformance = useMemo(() => {
    return SIZE_BUCKETS.map((bucket) => {
      const rows = allTrades.filter((trade) => {
        const day = Number(trade.date.split("-")[2]);
        return !clearedDates.has(day) && trade.qty >= bucket.min && trade.qty <= bucket.max;
      });
      const pnl = rows.reduce((acc, row) => acc + (row.side === "SELL" ? row.qty * row.price - row.fees : -(row.qty * row.price + row.fees)), 0);
      const shares = rows.reduce((acc, row) => acc + row.qty, 0);
      const trades = rows.filter((row) => row.side === "SELL").length;
      return { label: bucket.key, pnl, shares, trades, avgPerShare: shares ? pnl / shares : 0 };
    });
  }, [allTrades, clearedDates]);

  const bestHour = useMemo(() => (hourPerformance.length ? [...hourPerformance].sort((a, b) => b.pnl - a.pnl)[0] : null), [hourPerformance]);
  const worstHour = useMemo(() => (hourPerformance.length ? [...hourPerformance].sort((a, b) => a.pnl - b.pnl)[0] : null), [hourPerformance]);

  const enrichedTrades = useMemo(() => {
    return allTrades
      .filter((trade) => !clearedDates.has(Number(trade.date.split("-")[2])))
      .slice(0, 30)
      .map((trade, index) => ({
        id: `${trade.date}-${trade.ticker}-${trade.time}-${index}`,
        ticker: trade.ticker,
        setup: classifySetup(trade),
        emotion: classifyEmotion(trade),
        strategy: classifyStrategy(trade),
        pnl: trade.side === "SELL" ? trade.qty * trade.price - trade.fees : -(trade.qty * trade.price + trade.fees),
        rating: trade.time < "10:00:00" ? "A" : trade.time < "11:00:00" ? "B" : "C",
      }));
  }, [allTrades, clearedDates]);

  const aggregatedSetupTickers = useMemo(() => {
    const grouped = new Map<string, { ticker: string; pnl: number; setups: Set<string>; emotions: Set<string>; strategies: Set<string>; rating: string; count: number }>();
    enrichedTrades.forEach((trade) => {
      if (!grouped.has(trade.ticker)) {
        grouped.set(trade.ticker, {
          ticker: trade.ticker,
          pnl: 0,
          setups: new Set(),
          emotions: new Set(),
          strategies: new Set(),
          rating: trade.rating,
          count: 0,
        });
      }
      const item = grouped.get(trade.ticker)!;
      item.pnl += trade.pnl;
      item.setups.add(trade.setup);
      item.emotions.add(trade.emotion);
      item.strategies.add(trade.strategy);
      item.count += 1;
      if (trade.rating < item.rating) item.rating = trade.rating;
    });
    return Array.from(grouped.values()).map((item) => ({
      ...item,
      setupText: Array.from(item.setups).join(", "),
      emotionText: Array.from(item.emotions).join(", "),
      strategyText: Array.from(item.strategies).join(", "),
    }));
  }, [enrichedTrades]);

  const selectedDayTrades = useMemo(() => {
    return allTrades.filter((trade) => Number(trade.date.split("-")[2]) === selectedDay && !clearedDates.has(selectedDay));
  }, [allTrades, clearedDates, selectedDay]);

  const selectedDaySummary = useMemo(() => {
    const day = days.find((d) => d.date === selectedDay) || { date: selectedDay, pnl: 0, fees: 0, trades: 0, shares: 0 };
    const tickers = Array.from(new Set(selectedDayTrades.map((t) => t.ticker)));
    const firstTrade = selectedDayTrades.length ? selectedDayTrades.map((t) => t.time).sort()[0] : null;
    const lastTrade = selectedDayTrades.length ? selectedDayTrades.map((t) => t.time).sort().slice(-1)[0] : null;
    return { ...day, tickers, firstTrade, lastTrade };
  }, [days, selectedDay, selectedDayTrades]);

  const profileSummary = useMemo(() => {
    const overtradingDays = days.filter((d) => d.trades > 15).length;
    return [
      `Strength: your best results are concentrated early, especially around ${bestHour ? `${toMarketHourLabel(bestHour.label)} (${bestHour.label})` : "your strongest market hour"}.`,
      `Weakness: ${overtradingDays} day(s) exceeded the ideal trade count, which usually reduces profit quality.`,
      `Emotional pattern: late-session trades show more impatience and reactive entries, especially around ${worstHour ? `${toMarketHourLabel(worstHour.label)} (${worstHour.label})` : "your weakest market hour"}.`,
      `Improvement: keep a hard cap on position adds and stop trading after the best market-hour window loses quality.`,
    ];
  }, [days, bestHour, worstHour]);

  const dayReview = useMemo(() => {
    const pnl = selectedDaySummary.pnl;
    const trades = selectedDaySummary.trades;
    const tickers = selectedDaySummary.tickers.join(", ") || "no tickers";
    const firstTrade = selectedDaySummary.firstTrade || "no trade";
    const lastTrade = selectedDaySummary.lastTrade || "no trade";

    const well = pnl > 0
      ? `Day ${selectedDay}: positive session with ${currency(pnl)}, ${trades} trades, focused on ${tickers}. Best part of the day ran from ${firstTrade} to ${lastTrade}.`
      : `Day ${selectedDay}: no positive edge captured. Review whether the session should have been skipped earlier or sized down faster.`;

    const wrong = trades > 15
      ? `This selected day shows trade frequency pressure. ${trades} trades is above the ideal range and usually means reduced selectivity.`
      : `Main issue on this selected day is not frequency, but whether the best setup was pressed hard enough and weak setups were avoided.`;

    const improve = pnl < 0
      ? `Stop earlier after the first clear sign that your edge quality dropped.`
      : `Keep the same focus, but try to extract more with fewer executions and cleaner sizing.`;

    return { well, wrong, improve };
  }, [selectedDay, selectedDaySummary]);

  const feeCalc = useMemo(() => {
    const oneWayCost = estimateFees(feeCalcShares);
    const roundTripCost = oneWayCost * 2;
    const breakevenPerShare = feeCalcShares ? roundTripCost / feeCalcShares : 0;
    const sellShares = Math.max(1, Math.round(feeCalcShares * (sellPercent / 100)));
    const grossSellValue = sellShares * feeCalcPrice;
    const sellSideCost = estimateFees(sellShares);
    const netPnlIfSold = grossSellValue - sellSideCost;
    return { oneWayCost, roundTripCost, breakevenPerShare, netPnlIfSold };
  }, [feeCalcShares, feeCalcPrice, sellPercent]);

  async function handleImport(event: React.ChangeEvent<HTMLInputElement>) {
    const files = Array.from(event.target.files || []);
    if (!files.length) return;
    setImportError("");
    try {
      const parsedBatches = await Promise.all(
        files.map(async (file) => ({
          date: "2026-03-01",
          rows: await parseImportedFile(file),
        }))
      );
      setImports((current) => [...current, ...parsedBatches]);
    } catch (error) {
      setImportError(error instanceof Error ? error.message : "Could not import file.");
    } finally {
      if (event.target) event.target.value = "";
    }
  }

  function triggerImport() {
    fileInputRef.current?.click();
  }

  function clearDay(day: number) {
    setClearedDates((current) => {
      const next = new Set(current);
      if (next.has(day)) next.delete(day);
      else next.add(day);
      return next;
    });
  }

  function resetClears() {
    setClearedDates(new Set());
  }

  const discipline = Math.max(20, 100 - Math.min(60, Math.max(0, selectedDaySummary.trades - 15) * 8));
  const riskControl = Math.max(20, 100 - Math.min(70, selectedDaySummary.pnl < -150 ? 70 : selectedDaySummary.pnl < 0 ? 35 : 0));
  const setupQuality = Math.min(100, Math.max(20, selectedDaySummary.pnl > 0 ? 80 : selectedDaySummary.trades ? 45 : 60));

  return (
    <div className="min-h-screen bg-slate-950 text-slate-100 p-6">
      <input ref={fileInputRef} type="file" accept=".csv,.txt,.xlsx,.xls" multiple className="hidden" onChange={handleImport} />
      <div className="max-w-7xl mx-auto space-y-6">
        <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
          <div>
            <h1 className="text-3xl font-bold tracking-tight">Trading Dashboard</h1>
            <p className="text-slate-400 mt-1">Dynamic monthly calendar, auto-recomputed analysis, avg gain per share, best hours, and position-size performance.</p>
          </div>
          <div className="flex flex-wrap gap-3">
            <Button onClick={triggerImport} className="rounded-2xl bg-cyan-600 hover:bg-cyan-500 text-white shadow-lg shadow-cyan-900/30">
              <Upload className="w-4 h-4 mr-2" /> Import Excel / CSV
            </Button>
            <Button onClick={resetClears} variant="outline" className="rounded-2xl border-slate-700 bg-slate-900 text-slate-200 hover:bg-slate-800">
              <Eraser className="w-4 h-4 mr-2" /> Reset Cleared Days
            </Button>
            <Button variant="outline" className="rounded-2xl border-slate-700 bg-slate-900 text-slate-200 hover:bg-slate-800">
              <FileSpreadsheet className="w-4 h-4 mr-2" /> Export Report
            </Button>
          </div>
        </div>

        {importError ? (
          <Card className="bg-rose-950/40 border-rose-800 rounded-3xl">
            <CardContent className="p-4 text-rose-200">{importError}</CardContent>
          </Card>
        ) : null}

        <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-7 gap-4">
          <Card className="bg-slate-900 border-slate-800 rounded-3xl xl:col-span-2">
            <CardHeader><CardTitle className="text-slate-300 text-sm flex items-center gap-2"><TrendingUp className="w-4 h-4 text-emerald-400" /> Monthly P&L</CardTitle></CardHeader>
            <CardContent>
              <div className={`text-4xl font-bold ${valueColor(stats.total)}`}>{currency(stats.total)}</div>
              <div className="text-sm text-slate-400 mt-2">Without fees · With fees: <span className={valueColor(stats.total - stats.totalFees)}>{currency(stats.total - stats.totalFees)}</span></div>
            </CardContent>
          </Card>
          <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="text-slate-300 text-sm">Trades</CardTitle></CardHeader><CardContent><div className="text-3xl font-semibold text-white">{stats.totalTrades}</div></CardContent></Card>
          <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="text-slate-300 text-sm">Green Days</CardTitle></CardHeader><CardContent><div className="text-3xl font-semibold text-emerald-400">{stats.green}</div></CardContent></Card>
          <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="text-slate-300 text-sm">Red Days</CardTitle></CardHeader><CardContent><div className="text-3xl font-semibold text-rose-400">{stats.red}</div></CardContent></Card>
          <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="text-slate-300 text-sm">Avg / Trade</CardTitle></CardHeader><CardContent><div className={`text-3xl font-semibold ${valueColor(stats.avgTrade)}`}>{currency(stats.avgTrade)}</div></CardContent></Card>
          <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="text-slate-300 text-sm">Avg / Share</CardTitle></CardHeader><CardContent><div className={`text-3xl font-semibold ${valueColor(stats.avgPerShare)}`}>{formatShareEdge(stats.avgPerShare)}</div></CardContent></Card>
        </div>

        <Tabs defaultValue="calendar" className="space-y-4">
          <TabsList className="bg-slate-900 border border-slate-800 rounded-2xl p-1 h-auto flex flex-wrap gap-1">
            <TabsTrigger value="calendar">Calendar</TabsTrigger>
            <TabsTrigger value="day-review">Day Review</TabsTrigger>
            <TabsTrigger value="hours">Best Hours</TabsTrigger>
            <TabsTrigger value="size">Position Size</TabsTrigger>
            <TabsTrigger value="profile">Trader Profile</TabsTrigger>
            <TabsTrigger value="setups">Setups</TabsTrigger>
          </TabsList>

          <TabsContent value="calendar">
            <Card className="bg-slate-950 border-slate-800 rounded-3xl overflow-hidden">
              <CardHeader className="border-b border-slate-800 bg-slate-950/80">
                <div className="flex items-center justify-between gap-4">
                  <CardTitle className="text-4xl font-semibold flex items-center gap-3 text-white"><CalendarDays className="w-8 h-8 text-cyan-400" /> {monthLabel}</CardTitle>
                  <div className="text-right"><div className="text-slate-400 text-sm">Monthly P&L</div><div className={`text-2xl font-bold ${valueColor(stats.total)}`}>{currency(stats.total)}</div></div>
                </div>
              </CardHeader>
              <CardContent className="p-0">
                <div className="grid grid-cols-8 border-b border-slate-800 text-sm text-slate-400 bg-slate-900/50">
                  {["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Week Total"].map((label) => <div key={label} className="p-4 border-r border-slate-800 last:border-r-0 font-medium">{label}</div>)}
                </div>
                {weeks.map((week, index) => (
                  <div key={index} className="grid grid-cols-8 border-b border-slate-800 last:border-b-0">
                    {week.map((day, i) => (
                      <div key={i} className={`min-h-[166px] border-r border-slate-800 p-4 ${day ? dayStyle(day.pnl) : "bg-slate-950"}`}>
                        {day ? (
                          <>
                            <div className="flex items-start justify-between gap-2">
                              <button className="text-2xl font-semibold text-white text-left" onClick={() => setSelectedDay(day.date)}>{day.date}</button>
                              <Button size="icon" variant="ghost" className="h-8 w-8 rounded-xl text-slate-400 hover:text-white hover:bg-slate-800" onClick={() => clearDay(day.date)}>
                                <X className="w-4 h-4" />
                              </Button>
                            </div>
                            <div className={`mt-5 text-2xl font-semibold ${valueColor(day.pnl)}`}>{currency(day.pnl)}</div>
                            <div className="text-slate-300 mt-1 text-sm">{day.trades} trades</div>
                            <div className="text-slate-400 mt-1 text-xs">{formatShareEdge(day.shares ? day.pnl / day.shares : 0)}</div>
                            {clearedDates.has(day.date) ? <Badge className="mt-3 bg-slate-700 text-slate-200 border border-slate-600 rounded-xl">CLEARED</Badge> : null}
                            {day.trades > 20 ? <Badge className="mt-2 bg-amber-500/20 text-amber-300 border border-amber-500/40 rounded-xl">OVERTRADING</Badge> : null}
                            {day.pnl < -150 ? <Badge className="mt-2 bg-rose-500/20 text-rose-300 border border-rose-500/40 rounded-xl">LOSS CONTROL FAIL</Badge> : null}
                            {day.pnl > 200 && day.trades <= 20 ? <Badge className="mt-2 bg-emerald-500/20 text-emerald-300 border border-emerald-500/40 rounded-xl">A+ DAY</Badge> : null}
                          </>
                        ) : null}
                      </div>
                    ))}
                    <div className={`min-h-[166px] p-4 ${dayStyle(weeklyTotals[index].pnl)}`}>
                      <div className="text-2xl font-semibold text-white">Week {index + 1}</div>
                      <div className={`mt-5 text-2xl font-semibold ${valueColor(weeklyTotals[index].pnl)}`}>{currency(weeklyTotals[index].pnl)}</div>
                      <div className="text-slate-300 mt-1 text-sm">{weeklyTotals[index].trades} trades</div>
                      <div className="text-slate-400 mt-1 text-xs">Fees: {currency(-weeklyTotals[index].fees)}</div>
                    </div>
                  </div>
                ))}
              </CardContent>
            </Card>
          </TabsContent>

          <TabsContent value="day-review">
            <div className="grid grid-cols-1 gap-4">
              <Card className="bg-slate-900 border-slate-800 rounded-3xl">
                <CardHeader><CardTitle className="text-white text-2xl">Day Timeline</CardTitle></CardHeader>
                <CardContent>
                  <div className="flex flex-wrap gap-2">
                    {days.map((day) => (
                      <Button key={day.date} variant={selectedDay === day.date ? "default" : "outline"} className={selectedDay === day.date ? "rounded-2xl bg-cyan-600 hover:bg-cyan-500" : "rounded-2xl border-slate-700 bg-slate-950 text-slate-200"} onClick={() => setSelectedDay(day.date)}>
                        {day.date}
                      </Button>
                    ))}
                  </div>
                </CardContent>
              </Card>

              <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
                <Card className="bg-slate-900 border-slate-800 rounded-3xl xl:col-span-2 shadow-2xl shadow-slate-950/50">
                  <CardHeader><CardTitle className="text-white text-2xl">Daily Analysis — Day {selectedDay}</CardTitle></CardHeader>
                  <CardContent className="space-y-4 text-base leading-7 text-slate-100">
                    <div className="rounded-2xl border border-emerald-500/20 bg-emerald-500/10 p-5"><p className="text-emerald-300 font-semibold mb-2">What went well</p><p>{dayReview.well}</p></div>
                    <div className="rounded-2xl border border-rose-500/20 bg-rose-500/10 p-5"><p className="text-rose-300 font-semibold mb-2">What went wrong</p><p>{dayReview.wrong}</p></div>
                    <div className="rounded-2xl border border-cyan-500/20 bg-cyan-500/10 p-5"><p className="text-cyan-300 font-semibold mb-2">Improvement plan</p><p>{dayReview.improve}</p></div>
                  </CardContent>
                </Card>
                <Card className="bg-slate-900 border-slate-800 rounded-3xl shadow-2xl shadow-slate-950/50">
                  <CardHeader><CardTitle className="text-white text-2xl">Behavior Score</CardTitle></CardHeader>
                  <CardContent className="space-y-5 text-slate-100">
                    <div><div className="flex justify-between text-sm mb-2 text-slate-200"><span>Discipline</span><span>{discipline}%</span></div><BehaviorBar value={discipline} /></div>
                    <div><div className="flex justify-between text-sm mb-2 text-slate-200"><span>Risk Control</span><span>{riskControl}%</span></div><BehaviorBar value={riskControl} /></div>
                    <div><div className="flex justify-between text-sm mb-2 text-slate-200"><span>Setup Quality</span><span>{setupQuality}%</span></div><BehaviorBar value={setupQuality} /></div>
                    <div className="rounded-2xl border border-amber-500/20 bg-amber-500/10 p-4 text-slate-100">Best improvement opportunity: <span className="font-semibold text-amber-300">{dayReview.improve}</span></div>
                  </CardContent>
                </Card>
              </div>
            </div>
          </TabsContent>

          <TabsContent value="hours">
            <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
              <Card className="bg-slate-900 border-slate-800 rounded-3xl xl:col-span-2">
                <CardHeader><CardTitle className="text-white text-2xl flex items-center gap-2"><Clock3 className="w-5 h-5 text-cyan-400" /> Performance by Hour</CardTitle></CardHeader>
                <CardContent className="space-y-3">
                  {hourPerformance.map((slot) => (
                    <div key={slot.label} className="rounded-2xl border border-slate-800 bg-slate-950 px-4 py-4 flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
                      <div><div className="text-white font-semibold">{toMarketHourLabel(slot.label)} · {slot.label}</div><div className="text-sm text-slate-400">{slot.trades} trades · {slot.shares.toLocaleString()} shares · {formatShareEdge(slot.avgPerShare || 0)}</div></div>
                      <div className="flex items-center gap-3"><div className={`text-xl font-semibold ${valueColor(slot.pnl)}`}>{currency(slot.pnl)}</div><div className="w-28 h-2 rounded-full bg-slate-800 overflow-hidden"><div className={`h-full ${slot.pnl >= 0 ? "bg-emerald-400" : "bg-rose-400"}`} style={{ width: `${Math.min(100, Math.max(12, Math.abs(slot.pnl) / 5))}%` }} /></div></div>
                    </div>
                  ))}
                </CardContent>
              </Card>
              <Card className="bg-slate-900 border-slate-800 rounded-3xl">
                <CardHeader><CardTitle className="text-white text-2xl">Hour Insight</CardTitle></CardHeader>
                <CardContent className="space-y-4 text-slate-100">
                  <div className="rounded-2xl border border-emerald-500/20 bg-emerald-500/10 p-4"><div className="text-sm text-emerald-300 font-semibold mb-1">Best Hour</div><div className="text-lg font-semibold">{bestHour ? `${toMarketHourLabel(bestHour.label)} · ${bestHour.label}` : "No data"}</div><div className="text-slate-200 mt-1">{bestHour ? `${currency(bestHour.pnl)} · ${bestHour.trades} trades · ${formatShareEdge(bestHour.avgPerShare || 0)}` : "No data"}</div></div>
                  <div className="rounded-2xl border border-rose-500/20 bg-rose-500/10 p-4"><div className="text-sm text-rose-300 font-semibold mb-1">Worst Hour</div><div className="text-lg font-semibold">{worstHour ? `${toMarketHourLabel(worstHour.label)} · ${worstHour.label}` : "No data"}</div><div className="text-slate-200 mt-1">{worstHour ? `${currency(worstHour.pnl)} · ${worstHour.trades} trades · ${formatShareEdge(worstHour.avgPerShare || 0)}` : "No data"}</div></div>
                  <div className="rounded-2xl border border-cyan-500/20 bg-cyan-500/10 p-4"><div className="text-sm text-cyan-300 font-semibold mb-1">Interpretation</div><p className="text-slate-100 leading-7">Your best performance appears early in market-hour terms, and the strongest edge per share comes from the hours where you combine momentum with fewer reactive re-entries.</p></div>
                </CardContent>
              </Card>
            </div>
          </TabsContent>

          <TabsContent value="size">
            <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
              <Card className="bg-slate-900 border-slate-800 rounded-3xl xl:col-span-2">
                <CardHeader><CardTitle className="text-white text-2xl flex items-center gap-2"><Layers3 className="w-5 h-5 text-cyan-400" /> Performance by Position Size</CardTitle></CardHeader>
                <CardContent className="space-y-3">
                  {sizePerformance.map((bucket) => (
                    <div key={bucket.label} className="rounded-2xl border border-slate-800 bg-slate-950 px-4 py-4 flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
                      <div><div className="text-white font-semibold">{bucket.label} shares</div><div className="text-sm text-slate-400">{bucket.trades} trades · {bucket.shares.toLocaleString()} shares · {formatShareEdge(bucket.avgPerShare)}</div></div>
                      <div className={`text-xl font-semibold ${valueColor(bucket.pnl)}`}>{currency(bucket.pnl)}</div>
                    </div>
                  ))}
                </CardContent>
              </Card>
              <div className="space-y-4">
                <Card className="bg-slate-900 border-slate-800 rounded-3xl">
                  <CardHeader><CardTitle className="text-white text-2xl">Size Insight</CardTitle></CardHeader>
                  <CardContent className="space-y-4 text-slate-100">
                    <div className="rounded-2xl border border-cyan-500/20 bg-cyan-500/10 p-4"><div className="text-sm text-cyan-300 font-semibold mb-1">Global avg / share</div><div className={`text-lg font-semibold ${valueColor(stats.avgPerShare)}`}>{formatShareEdge(stats.avgPerShare)}</div></div>
                    <div className="rounded-2xl border border-amber-500/20 bg-amber-500/10 p-4"><div className="text-sm text-amber-300 font-semibold mb-1">What to watch</div><p className="leading-7">The best bucket is the one with positive P&L and the strongest average gain per share, not just the biggest dollar result.</p></div>
                  </CardContent>
                </Card>
                <Card className="bg-slate-900 border-slate-800 rounded-3xl">
                  <CardHeader><CardTitle className="text-white text-2xl">Fees Calculator</CardTitle></CardHeader>
                  <CardContent className="space-y-4 text-slate-100">
                    <div>
                      <label className="text-sm text-slate-300">Shares</label>
                      <input type="number" value={feeCalcShares} onChange={(e) => setFeeCalcShares(Number(e.target.value) || 0)} className="mt-1 w-full rounded-xl border border-slate-700 bg-slate-950 px-3 py-2" />
                    </div>
                    <div>
                      <label className="text-sm text-slate-300">Sell Price</label>
                      <input type="number" step="0.01" value={feeCalcPrice} onChange={(e) => setFeeCalcPrice(Number(e.target.value) || 0)} className="mt-1 w-full rounded-xl border border-slate-700 bg-slate-950 px-3 py-2" />
                    </div>
                    <div>
                      <label className="text-sm text-slate-300">Sell %</label>
                      <div className="mt-2 flex gap-2">
                        {[100, 50, 25].map((pct) => (
                          <Button key={pct} variant={sellPercent === pct ? "default" : "outline"} className={sellPercent === pct ? "rounded-2xl bg-cyan-600 hover:bg-cyan-500" : "rounded-2xl border-slate-700 bg-slate-950 text-slate-200"} onClick={() => setSellPercent(pct)}>
                            {pct}%
                          </Button>
                        ))}
                      </div>
                    </div>
                    <div className="rounded-2xl border border-slate-700 bg-slate-950 p-4 space-y-2">
                      <div>Cost each way: <span className="font-semibold">{currency(-feeCalc.oneWayCost)}</span></div>
                      <div>Round trip cost: <span className="font-semibold">{currency(-feeCalc.roundTripCost)}</span></div>
                      <div>Minimum profit/share to cover costs: <span className="font-semibold">{formatShareEdge(feeCalc.breakevenPerShare)}</span></div>
                      <div>Net PnL if {sellPercent}% is sold: <span className={`font-semibold ${valueColor(feeCalc.netPnlIfSold)}`}>{currency(feeCalc.netPnlIfSold)}</span></div>
                    </div>
                  </CardContent>
                </Card>
              </div>
            </div>
          </TabsContent>

          <TabsContent value="profile">
            <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
              <Card className="bg-slate-900 border-slate-800 rounded-3xl xl:col-span-2"><CardHeader><CardTitle className="flex items-center gap-2 text-white text-2xl"><Brain className="w-5 h-5 text-violet-400" /> Trader Profile</CardTitle></CardHeader><CardContent className="space-y-4">{profileSummary.map((item) => <div key={item} className="p-4 rounded-2xl bg-slate-950 border border-slate-800 text-slate-100 leading-7">{item}</div>)}</CardContent></Card>
              <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="text-white text-2xl">Style Snapshot</CardTitle></CardHeader><CardContent className="space-y-3 text-slate-100"><div className="flex items-center justify-between"><span>Primary style</span><Badge className="rounded-xl bg-cyan-500/20 text-cyan-300">Momentum Scalper</Badge></div><div className="flex items-center justify-between"><span>Main strength</span><Badge className="rounded-xl bg-emerald-500/20 text-emerald-300">Fast recognition</Badge></div><div className="flex items-center justify-between"><span>Main weakness</span><Badge className="rounded-xl bg-rose-500/20 text-rose-300">FOMO adds</Badge></div><div className="flex items-center justify-between"><span>Best setup</span><Badge className="rounded-xl bg-sky-500/20 text-sky-300">Breakout</Badge></div><div className="flex items-center justify-between"><span>Best time</span><Badge className="rounded-xl bg-violet-500/20 text-violet-300">{bestHour ? toMarketHourLabel(bestHour.label) : "No data"}</Badge></div></CardContent></Card>
            </div>
          </TabsContent>

          <TabsContent value="setups">
            <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
              <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="flex items-center gap-2 text-white text-2xl"><Target className="w-5 h-5 text-emerald-400" /> Setup Review</CardTitle></CardHeader><CardContent className="space-y-4">
                <div className="rounded-2xl border border-slate-800 bg-slate-950 p-4 text-sm text-slate-300">
                  <div className="font-semibold text-white mb-2">Legend</div>
                  <div>A = clean execution, strong context, best quality</div>
                  <div>B = valid trade, but not maximized</div>
                  <div>C = weaker execution or lower-quality context</div>
                </div>
                {aggregatedSetupTickers.map((trade) => (
                  <details key={trade.ticker} className="rounded-2xl border border-slate-800 bg-slate-950 p-4">
                    <summary className="flex cursor-pointer items-center justify-between gap-4 list-none">
                      <div>
                        <div className="font-semibold text-white">{trade.ticker}</div>
                        <div className="text-sm text-slate-400">{trade.count} grouped records · Rating {trade.rating}</div>
                      </div>
                      <div className={`font-semibold ${valueColor(trade.pnl)}`}>{currency(trade.pnl)}</div>
                    </summary>
                    <div className="mt-4 space-y-2 text-sm text-slate-300">
                      <div><span className="text-slate-400">Setups:</span> {trade.setupText}</div>
                      <div><span className="text-slate-400">Strategies:</span> {trade.strategyText}</div>
                      <div><span className="text-slate-400">Emotions:</span> {trade.emotionText}</div>
                      <div><span className="text-slate-400">Overall analysis:</span> {trade.pnl > 0 ? "Ticker contributed positively overall. Keep focusing on the conditions that created this edge." : "Ticker was a net drag. Review whether it should have been avoided or traded smaller."}</div>
                    </div>
                  </details>
                ))}
              </CardContent></Card>
              <Card className="bg-slate-900 border-slate-800 rounded-3xl"><CardHeader><CardTitle className="flex items-center gap-2 text-white text-2xl"><ShieldAlert className="w-5 h-5 text-amber-400" /> Key Warnings</CardTitle></CardHeader><CardContent className="space-y-3 text-slate-100"><div className="p-4 rounded-2xl bg-amber-500/10 border border-amber-500/20">Overtrading appears on the same days where profit quality drops.</div><div className="p-4 rounded-2xl bg-rose-500/10 border border-rose-500/20">Biggest damage comes from adding to weak positions after extended moves.</div><div className="p-4 rounded-2xl bg-cyan-500/10 border border-cyan-500/20">Best results come when you focus one ticker and one clean setup.</div><div className="p-4 rounded-2xl bg-violet-500/10 border border-violet-500/20">Average gain per share is recalculated after every import, so edge quality updates automatically.</div></CardContent></Card>
            </div>
          </TabsContent>
        </Tabs>

        <Card className="bg-slate-900 border-slate-800 rounded-3xl">
          <CardHeader><CardTitle className="flex items-center gap-2 text-white text-2xl"><BarChart3 className="w-5 h-5 text-cyan-400" /> Dashboard Scope</CardTitle></CardHeader>
          <CardContent className="grid md:grid-cols-2 xl:grid-cols-4 gap-4 text-slate-100">
            <div className="p-4 rounded-2xl bg-slate-950 border border-slate-800">Import new days or full periods and regenerate the full analysis automatically.</div>
            <div className="p-4 rounded-2xl bg-slate-950 border border-slate-800">Clear any specific day from the calendar with one click and recalculate totals instantly.</div>
            <div className="p-4 rounded-2xl bg-slate-950 border border-slate-800">Analyze avg gain per share overall, by hour, and by position size.</div>
            <div className="p-4 rounded-2xl bg-slate-950 border border-slate-800">Refresh trader profile, day review, warnings, and setup classification after every import.</div>
          </CardContent>
        </Card>
      </div>
    </div>
  );
}
