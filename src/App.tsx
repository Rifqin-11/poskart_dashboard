import { useEffect, useMemo, useState } from "react";
import {
  Boxes,
  Building2,
  CalendarClock,
  CircleDollarSign,
  ClipboardCheck,
  FileSpreadsheet,
  LayoutDashboard,
  Megaphone,
  Search,
  Sparkles,
  TrendingUp,
} from "lucide-react";

type CellValue = string | number | boolean | null;
type SpreadsheetRow = Record<string, CellValue>;
type RawSheetRow = SpreadsheetRow | CellValue[];

type WorkbookSheet = {
  name: string;
  rows: SpreadsheetRow[];
};

type AppsScriptSheet = {
  name?: string;
  sheetName?: string;
  title?: string;
  data?: RawSheetRow[];
  rows?: RawSheetRow[];
  values?: CellValue[][];
  displayValues?: CellValue[][];
};

type AppsScriptResponse = {
  status?: string;
  data?: RawSheetRow[] | Record<string, RawSheetRow[]>;
  sheets?: AppsScriptSheet[] | Record<string, RawSheetRow[]>;
};

type UnifiedRow = {
  amount: number;
  category: string;
  date: string;
  notes: string;
  sheet: string;
  status: string;
  title: string;
};

const dashboardView = "__dashboard__";

const defaultSpreadsheetUrl =
  "https://script.google.com/macros/s/AKfycbwXSgcibQGdYBtluH5JsBu1v3Qcv2Z934Ho727zEH3q0ikuOk9UZlkVSaFeEcP8m-ERSg/exec";

const spreadsheetUrl =
  import.meta.env.VITE_SPREADSHEET_URL?.trim() || defaultSpreadsheetUrl;

const currencyFormatter = new Intl.NumberFormat("id-ID");

const preferredSheetOrder = [
  "Vendor",
  "Concept",
  "What should we prepare",
  "Operational Checklist",
  "Expense Tracker",
  "Financial Analysis",
  "Booth Equipment",
  "Cafe Partnership",
  "Marketing Tracker",
  "Moodboard",
];

const moneyKeys = [
  "price",
  "harga",
  "hargarp",
  "amount",
  "jumlah",
  "omzetrp",
  "anggaranrp",
  "value",
  "modal",
  "cost",
  "revenue",
];

const statusPattern =
  /belum|pending|terjadwal|restock|segera|needs work|open|progress|overdue|ide|proses|rencana/i;

function normalizeKey(value: string) {
  return value
    .toLowerCase()
    .replace(/\([^)]*\)/g, "")
    .replace(/[^a-z0-9]+/g, "");
}

function isMoneyColumn(header: string) {
  const normalized = normalizeKey(header);
  return moneyKeys.some((key) => normalized.includes(key));
}

function isDateColumn(header: string) {
  const normalized = normalizeKey(header);
  return (
    normalized.includes("tanggal") ||
    normalized.includes("date") ||
    normalized.includes("updated") ||
    normalized.includes("followup") ||
    normalized.includes("maintenance")
  );
}

function getIconForSheet(sheetName: string) {
  const normalized = normalizeKey(sheetName);

  if (normalized.includes("vendor")) return Building2;
  if (normalized.includes("expense") || normalized.includes("financial")) {
    return CircleDollarSign;
  }
  if (normalized.includes("operational") || normalized.includes("prepare")) {
    return ClipboardCheck;
  }
  if (normalized.includes("booth")) return Boxes;
  if (normalized.includes("cafe")) return Building2;
  if (normalized.includes("marketing")) return Megaphone;
  if (normalized.includes("concept")) return Sparkles;
  return FileSpreadsheet;
}

function parseAmount(value: CellValue) {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }

  const numericText = String(value ?? "")
    .replace(/[^\d,.-]/g, "")
    .trim();

  if (!/\d/.test(numericText)) {
    return 0;
  }

  const isNegative = numericText.startsWith("-");
  const unsignedText = numericText.replace(/-/g, "");
  const lastComma = unsignedText.lastIndexOf(",");
  const lastDot = unsignedText.lastIndexOf(".");
  const decimalSeparator =
    lastComma > lastDot ? "," : lastDot > lastComma ? "." : "";

  let normalized = unsignedText;

  if (decimalSeparator) {
    const parts = unsignedText.split(decimalSeparator);
    const trailingPart = parts.at(-1) ?? "";
    const isDecimal = trailingPart.length > 0 && trailingPart.length <= 2;

    normalized = isDecimal
      ? `${parts.slice(0, -1).join("").replace(/[,.]/g, "")}.${trailingPart}`
      : unsignedText.replace(/[,.]/g, "");
  }

  const amount = Number(normalized);
  return Number.isFinite(amount) ? amount * (isNegative ? -1 : 1) : 0;
}

function formatDate(value: CellValue) {
  if (value === null || value === undefined || value === "") return "-";

  const numericDate = Number(value);
  if (Number.isFinite(numericDate) && numericDate > 1000) {
    const excelEpoch = Date.UTC(1899, 11, 30);
    const date = new Date(excelEpoch + numericDate * 24 * 60 * 60 * 1000);
    return date.toLocaleDateString("id-ID");
  }

  const date = new Date(String(value));
  if (!Number.isNaN(date.getTime())) return date.toLocaleDateString("id-ID");

  return String(value);
}

function formatCell(header: string, value: CellValue) {
  if (value === null || value === undefined || value === "") return "-";
  if (isDateColumn(header)) return formatDate(value);
  if (isMoneyColumn(header)) {
    return `Rp ${currencyFormatter.format(parseAmount(value))}`;
  }
  if (typeof value === "boolean") return value ? "Ya" : "Tidak";
  return String(value);
}

function toCsvUrl(sourceUrl: string) {
  try {
    const url = new URL(sourceUrl);

    if (!url.hostname.includes("docs.google.com")) return sourceUrl;

    if (url.pathname.includes("/pub")) {
      url.searchParams.set("output", "csv");
      return url.toString();
    }

    const spreadsheetId = url.pathname.match(/\/spreadsheets\/d\/([^/]+)/)?.[1];
    if (!spreadsheetId) return sourceUrl;

    const gid =
      url.searchParams.get("gid") ?? sourceUrl.match(/[&#]gid=([^&]+)/)?.[1];

    const csvUrl = new URL(
      `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export`,
    );
    csvUrl.searchParams.set("format", "csv");
    if (gid) csvUrl.searchParams.set("gid", gid);

    return csvUrl.toString();
  } catch {
    return sourceUrl;
  }
}

function parseCsv(text: string) {
  const rows: string[][] = [];
  let field = "";
  let currentRow: string[] = [];
  let inQuotes = false;

  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    const nextChar = text[index + 1];

    if (char === '"' && nextChar === '"') {
      field += '"';
      index += 1;
      continue;
    }

    if (char === '"') {
      inQuotes = !inQuotes;
      continue;
    }

    if (char === "," && !inQuotes) {
      currentRow.push(field);
      field = "";
      continue;
    }

    if ((char === "\n" || char === "\r") && !inQuotes) {
      if (char === "\r" && nextChar === "\n") index += 1;
      currentRow.push(field);
      rows.push(currentRow);
      field = "";
      currentRow = [];
      continue;
    }

    field += char;
  }

  currentRow.push(field);
  rows.push(currentRow);
  return rowsFromValues(rows);
}

function findHeaderRowIndex(rows: CellValue[][]) {
  return rows.findIndex((row) => {
    const filledCells = row.filter((cell) => String(cell ?? "").trim());
    return filledCells.length >= 2;
  });
}

function rowsFromValues(values: CellValue[][]) {
  const headerRowIndex = findHeaderRowIndex(values);
  if (headerRowIndex === -1) return [];

  const headers = values[headerRowIndex].map((header, index) => {
    return String(header ?? "").trim() || `Column ${index + 1}`;
  });

  return values.slice(headerRowIndex + 1).map((row) =>
    headers.reduce<SpreadsheetRow>((record, header, index) => {
      record[header] = row[index] ?? "";
      return record;
    }, {}),
  );
}

function rowsFromUnknown(rows: RawSheetRow[]) {
  if (rows.length === 0) return [];
  if (Array.isArray(rows[0])) return rowsFromValues(rows as CellValue[][]);
  return rows as SpreadsheetRow[];
}

function cleanRows(rows: RawSheetRow[]) {
  return rowsFromUnknown(rows)
    .map((row) =>
      Object.entries(row).reduce<SpreadsheetRow>((record, [key, value]) => {
        const trimmedKey = key.trim();
        if (!trimmedKey || /^Column \d+$/.test(trimmedKey)) return record;
        record[trimmedKey] = value;
        return record;
      }, {}),
    )
    .filter((row) => Object.values(row).some((value) => String(value).trim()));
}

function fromSheetRecord(record: Record<string, RawSheetRow[]>) {
  return Object.entries(record).map<WorkbookSheet>(([name, rows]) => ({
    name,
    rows: cleanRows(rows),
  }));
}

function parseSheetsPayload(payload: AppsScriptResponse) {
  if (payload.status && payload.status !== "success") {
    throw new Error("Response spreadsheet tidak berstatus success.");
  }

  if (Array.isArray(payload.sheets)) {
    return payload.sheets.map<WorkbookSheet>((sheet, index) => ({
      name: sheet.name ?? sheet.sheetName ?? sheet.title ?? `Sheet ${index + 1}`,
      rows: cleanRows(
        sheet.rows ?? sheet.data ?? sheet.displayValues ?? sheet.values ?? [],
      ),
    }));
  }

  if (payload.sheets && !Array.isArray(payload.sheets)) {
    return fromSheetRecord(payload.sheets);
  }

  if (payload.data && !Array.isArray(payload.data)) {
    return fromSheetRecord(payload.data);
  }

  if (Array.isArray(payload.data)) {
    return [{ name: "Spreadsheet", rows: cleanRows(payload.data) }];
  }

  return [];
}

function parseWorkbook(text: string) {
  const trimmed = text.trim();

  if (trimmed.startsWith("{")) {
    return parseSheetsPayload(JSON.parse(trimmed) as AppsScriptResponse);
  }

  if (trimmed.startsWith("[")) {
    const rows = JSON.parse(trimmed) as RawSheetRow[];
    return [{ name: "Spreadsheet", rows: cleanRows(rows) }];
  }

  return [{ name: "Spreadsheet", rows: cleanRows(parseCsv(text)) }];
}

function getColumns(rows: SpreadsheetRow[]) {
  const columns = new Set<string>();
  rows.forEach((row) => {
    Object.keys(row).forEach((key) => {
      if (String(row[key] ?? "").trim()) columns.add(key);
    });
  });
  return Array.from(columns);
}

function readFirstCell(row: SpreadsheetRow, aliases: string[]) {
  const normalizedAliases = aliases.map(normalizeKey);
  const key = Object.keys(row).find((candidate) =>
    normalizedAliases.includes(normalizeKey(candidate)),
  );
  const value = key ? row[key] : "";
  return String(value ?? "").trim();
}

function getRowAmount(row: SpreadsheetRow) {
  return Object.entries(row).reduce((total, [key, value]) => {
    return isMoneyColumn(key) ? total + parseAmount(value) : total;
  }, 0);
}

function getSheetAmount(sheet: WorkbookSheet) {
  return sheet.rows.reduce((total, row) => total + getRowAmount(row), 0);
}

function getPendingCount(sheet: WorkbookSheet) {
  return sheet.rows.filter((row) =>
    Object.entries(row).some(([key, value]) => {
      const normalized = normalizeKey(key);
      return (
        /status|checklist|priority|prioritas|alert/.test(normalized) &&
        statusPattern.test(String(value ?? ""))
      );
    }),
  ).length;
}

function getStatus(row: SpreadsheetRow) {
  return (
    readFirstCell(row, [
      "Status Pembayaran",
      "Status",
      "Status Proposal",
      "Status Kemitraan",
      "Status Stok",
      "Checklist",
      "Priority",
      "Prioritas",
      "Alert Maintenance",
    ]) || "-"
  );
}

function toUnifiedRows(sheets: WorkbookSheet[]) {
  return sheets.flatMap((sheet) =>
    sheet.rows.map<UnifiedRow>((row) => ({
      amount: getRowAmount(row),
      category:
        readFirstCell(row, [
          "Kategori",
          "Category",
          "Lokasi",
          "Fase",
          "Saluran",
          "Owner",
          "Tujuan",
        ]) || sheet.name,
      date: formatDate(
        readFirstCell(row, [
          "Tanggal",
          "Date",
          "Due Date",
          "Last Updated",
          "Last Follow Up",
          "Terakhir Maintenance",
        ]),
      ),
      notes:
        readFirstCell(row, ["Catatan", "Notes", "pros & cons", "paket"]) || "-",
      sheet: sheet.name,
      status: getStatus(row),
      title:
        readFirstCell(row, [
          "Deskripsi",
          "Task",
          "Vendor",
          "Item",
          "Nama Cafe",
          "Aktivitas",
          "Kampanye",
          "phobooth feature",
          "Input / Metric",
        ]) || "-",
    })),
  );
}

function sortSheets(sheets: WorkbookSheet[]) {
  return [...sheets]
    .filter((sheet) => sheet.rows.length > 0)
    .sort((a, b) => {
      const indexA = preferredSheetOrder.indexOf(a.name);
      const indexB = preferredSheetOrder.indexOf(b.name);
      const rankA = indexA === -1 ? preferredSheetOrder.length : indexA;
      const rankB = indexB === -1 ? preferredSheetOrder.length : indexB;
      return rankA - rankB || a.name.localeCompare(b.name);
    });
}

function getStatusClass(status: string) {
  if (/done|lunas|selesai|diterima|ok|bagus/i.test(status)) {
    return "border-emerald-100 bg-emerald-50 text-emerald-700";
  }

  if (/belum|pending|restock|segera|overdue|needs/i.test(status)) {
    return "border-rose-100 bg-rose-50 text-rose-700";
  }

  if (/progress|proses|terjadwal|rencana|medium/i.test(status)) {
    return "border-amber-100 bg-amber-50 text-amber-700";
  }

  return "border-slate-200 bg-slate-50 text-slate-600";
}

function getSheetDescription(sheetName: string) {
  const normalized = normalizeKey(sheetName);
  if (normalized.includes("vendor")) return "Riset vendor, harga, kontak, dan lokasi.";
  if (normalized.includes("expense")) return "Pengeluaran, payment, dan status pembayaran.";
  if (normalized.includes("operational")) return "Checklist launch dan tugas harian.";
  if (normalized.includes("booth")) return "Inventori, stok, kondisi, dan maintenance.";
  if (normalized.includes("cafe")) return "Pipeline kemitraan cafe dan follow up.";
  if (normalized.includes("marketing")) return "Campaign, budget, reach, dan engagement.";
  if (normalized.includes("financial")) return "Model finansial dan asumsi bisnis.";
  if (normalized.includes("concept")) return "Konsep brand dan fitur photobooth.";
  return "Data dari workbook POSKART.";
}

function matchesSearch(values: CellValue[], searchTerm: string) {
  const query = searchTerm.trim().toLowerCase();
  if (!query) return true;
  return values.some((value) => String(value ?? "").toLowerCase().includes(query));
}

export default function PoskartDashboard() {
  const [sheets, setSheets] = useState<WorkbookSheet[]>([]);
  const [activeView, setActiveView] = useState(dashboardView);
  const [loading, setLoading] = useState(Boolean(spreadsheetUrl));
  const [error, setError] = useState("");
  const [searchTerm, setSearchTerm] = useState("");

  useEffect(() => {
    if (!spreadsheetUrl) return;

    const fetchData = async () => {
      try {
        setError("");
        const res = await fetch(toCsvUrl(spreadsheetUrl));
        if (!res.ok) {
          throw new Error(`Gagal mengambil data spreadsheet (${res.status}).`);
        }

        setSheets(sortSheets(parseWorkbook(await res.text())));
      } catch (fetchError) {
        setError(
          fetchError instanceof Error
            ? fetchError.message
            : "Gagal mengambil data spreadsheet.",
        );
      } finally {
        setLoading(false);
      }
    };

    fetchData();
  }, []);

  const allRows = useMemo(() => toUnifiedRows(sheets), [sheets]);

  const summary = useMemo(() => {
    const totalRows = sheets.reduce((total, sheet) => total + sheet.rows.length, 0);
    const totalAmount = sheets.reduce(
      (total, sheet) => total + getSheetAmount(sheet),
      0,
    );
    const pendingRows = sheets.reduce(
      (total, sheet) => total + getPendingCount(sheet),
      0,
    );
    const averageValue = totalRows > 0 ? totalAmount / totalRows : 0;

    return {
      averageValue,
      pendingRows,
      totalAmount,
      totalRows,
      totalSheets: sheets.length,
    };
  }, [sheets]);

  const categoryTotals = useMemo(() => {
    const totals = allRows.reduce<Record<string, number>>((groups, row) => {
      const value = row.amount > 0 ? row.amount : 1;
      groups[row.category] = (groups[row.category] ?? 0) + value;
      return groups;
    }, {});

    return Object.entries(totals)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 8);
  }, [allRows]);

  const activeSheet = sheets.find((sheet) => sheet.name === activeView);
  const activeColumns = activeSheet ? getColumns(activeSheet.rows) : [];

  const filteredAllRows = allRows.filter((row) =>
    matchesSearch(
      [row.sheet, row.title, row.category, row.status, row.date, row.notes],
      searchTerm,
    ),
  );

  const filteredSheetRows =
    activeSheet?.rows.filter((row) =>
      matchesSearch(Object.values(row), searchTerm),
    ) ?? [];

  if (loading) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50 font-mono text-sm text-slate-500">
        MENGAMBIL DATA SPREADSHEET...
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#f6f7fb] text-slate-900">
      <div className="mx-auto max-w-[1500px] px-4 py-6 sm:px-6 lg:px-8">
        <header className="mb-6 flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
          <div>
            <div className="mb-3 inline-flex items-center gap-2 rounded-full border border-indigo-100 bg-white px-3 py-1 text-xs font-semibold uppercase tracking-[0.18em] text-indigo-600 shadow-sm">
              <LayoutDashboard className="h-4 w-4" />
              POSKART Workbook
            </div>
            <h1 className="text-3xl font-black tracking-tight text-slate-950 sm:text-4xl">
              Operations Dashboard
            </h1>
            <p className="mt-2 max-w-2xl text-sm text-slate-500">
              Semua sheet dari spreadsheet dirangkum sebagai dashboard operasional
              dengan tabel data yang tetap lengkap.
            </p>
          </div>

          <div className="relative w-full lg:w-[360px]">
            <Search className="pointer-events-none absolute left-4 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" />
            <input
              className="h-12 w-full rounded-2xl border border-slate-200 bg-white pl-11 pr-4 text-sm font-medium outline-none shadow-sm transition focus:border-indigo-300 focus:ring-4 focus:ring-indigo-100"
              onChange={(event) => setSearchTerm(event.target.value)}
              placeholder="Cari vendor, status, task, campaign..."
              value={searchTerm}
            />
          </div>
        </header>

        {error ? (
          <div className="mb-6 rounded-2xl border border-rose-200 bg-rose-50 p-4 text-sm font-medium text-rose-700">
            {error}
          </div>
        ) : null}

        <section className="mb-6 grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-4">
          <KpiCard
            description={`${summary.totalSheets} sheet / ${summary.totalRows} baris`}
            icon={CircleDollarSign}
            label="Nilai Terdata"
            tone="indigo"
            value={`Rp ${currencyFormatter.format(summary.totalAmount)}`}
          />
          <KpiCard
            description="Rata-rata nilai dari seluruh record"
            icon={TrendingUp}
            label="Rata-rata Data"
            tone="emerald"
            value={`Rp ${currencyFormatter.format(summary.averageValue)}`}
          />
          <KpiCard
            description="Status pending, restock, overdue, atau proses"
            icon={CalendarClock}
            label="Perlu Follow Up"
            tone="rose"
            value={String(summary.pendingRows)}
          />
          <KpiCard
            description="Total record dari semua tab spreadsheet"
            icon={FileSpreadsheet}
            label="Data Terbaca"
            tone="amber"
            value={String(summary.totalRows)}
          />
        </section>

        <div className="grid gap-6 xl:grid-cols-[360px_1fr]">
          <aside className="space-y-6">
            <section className="rounded-3xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-4 flex items-center justify-between">
                <h2 className="text-sm font-black uppercase tracking-wide">
                  Sheet Data
                </h2>
                <span className="rounded-full bg-slate-100 px-2.5 py-1 text-xs font-bold text-slate-500">
                  {sheets.length}
                </span>
              </div>

              <div className="space-y-2">
                <button
                  className={`w-full rounded-2xl border px-4 py-3 text-left transition ${
                    activeView === allDataView
                      ? "border-indigo-200 bg-indigo-50 text-indigo-700"
                      : "border-transparent bg-slate-50 text-slate-700 hover:border-slate-200 hover:bg-white"
                  }`}
                  onClick={() => setActiveView(allDataView)}
                  type="button"
                >
                  <div className="flex items-center gap-3">
                    <LayoutDashboard className="h-5 w-5" />
                    <div>
                      <p className="font-bold">Semua Data</p>
                      <p className="text-xs text-slate-500">
                        {allRows.length} gabungan record
                      </p>
                    </div>
                  </div>
                </button>

                {sheets.map((sheet) => {
                  const Icon = getIconForSheet(sheet.name);
                  const isActive = activeView === sheet.name;

                  return (
                    <button
                      className={`w-full rounded-2xl border px-4 py-3 text-left transition ${
                        isActive
                          ? "border-indigo-200 bg-indigo-50 text-indigo-700"
                          : "border-transparent bg-slate-50 text-slate-700 hover:border-slate-200 hover:bg-white"
                      }`}
                      key={sheet.name}
                      onClick={() => setActiveView(sheet.name)}
                      type="button"
                    >
                      <div className="flex items-center gap-3">
                        <Icon className="h-5 w-5 shrink-0" />
                        <div className="min-w-0 flex-1">
                          <p className="truncate font-bold">{sheet.name}</p>
                          <p className="text-xs text-slate-500">
                            {sheet.rows.length} baris
                          </p>
                        </div>
                      </div>
                    </button>
                  );
                })}
              </div>
            </section>

            <section className="rounded-3xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-4 flex items-center justify-between">
                <h2 className="text-sm font-black uppercase tracking-wide">
                  Ringkasan Kategori
                </h2>
                <Sparkles className="h-5 w-5 text-indigo-500" />
              </div>
              <div className="space-y-4">
                {categoryTotals.map(([category, total]) => {
                  const max = categoryTotals[0]?.[1] ?? 1;
                  const width = `${Math.max((total / max) * 100, 6)}%`;

                  return (
                    <div key={category}>
                      <div className="mb-1 flex items-center justify-between gap-3 text-sm">
                        <p className="truncate font-bold text-slate-700">
                          {category}
                        </p>
                        <p className="whitespace-nowrap text-xs font-semibold text-slate-500">
                          {total > 1000
                            ? `Rp ${currencyFormatter.format(total)}`
                            : currencyFormatter.format(total)}
                        </p>
                      </div>
                      <div className="h-2 overflow-hidden rounded-full bg-slate-100">
                        <div
                          className="h-full rounded-full bg-indigo-500"
                          style={{ width }}
                        />
                      </div>
                    </div>
                  );
                })}
              </div>
            </section>
          </aside>

          <main className="min-w-0 space-y-6">
            <section className="rounded-3xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-5 flex flex-col gap-2 border-b border-slate-100 pb-4 sm:flex-row sm:items-end sm:justify-between">
                <div>
                  <h2 className="text-xl font-black text-slate-950">
                    {activeView === allDataView ? "Semua Data" : activeSheet?.name}
                  </h2>
                  <p className="mt-1 text-sm text-slate-500">
                    {activeView === allDataView
                      ? "Gabungan record penting dari seluruh sheet."
                      : getSheetDescription(activeSheet?.name ?? "")}
                  </p>
                </div>
                <span className="rounded-full bg-slate-100 px-3 py-1.5 text-xs font-bold text-slate-500">
                  {activeView === allDataView
                    ? `${filteredAllRows.length} record`
                    : `${filteredSheetRows.length} baris / ${activeColumns.length} kolom`}
                </span>
              </div>

              {activeView === allDataView ? (
                <UnifiedTable rows={filteredAllRows} />
              ) : (
                <RawSheetTable columns={activeColumns} rows={filteredSheetRows} />
              )}
            </section>
          </main>
        </div>
      </div>
    </div>
  );
}

type IconType = typeof CircleDollarSign;

function KpiCard({
  description,
  icon: Icon,
  label,
  tone,
  value,
}: {
  description: string;
  icon: IconType;
  label: string;
  tone: "amber" | "emerald" | "indigo" | "rose";
  value: string;
}) {
  const toneClass = {
    amber: "bg-amber-50 text-amber-600",
    emerald: "bg-emerald-50 text-emerald-600",
    indigo: "bg-indigo-50 text-indigo-600",
    rose: "bg-rose-50 text-rose-600",
  }[tone];

  return (
    <article className="rounded-3xl border border-slate-200 bg-white p-5 shadow-sm">
      <div className="mb-5 flex items-start justify-between gap-4">
        <p className="text-xs font-black uppercase tracking-[0.14em] text-slate-400">
          {label}
        </p>
        <div className={`rounded-2xl p-3 ${toneClass}`}>
          <Icon className="h-5 w-5" />
        </div>
      </div>
      <p className="text-2xl font-black tracking-tight text-slate-950">{value}</p>
      <p className="mt-3 text-sm text-slate-500">{description}</p>
    </article>
  );
}

function UnifiedTable({ rows }: { rows: UnifiedRow[] }) {
  return (
    <div className="overflow-x-auto">
      <table className="w-full min-w-[920px] text-left text-sm">
        <thead className="text-xs uppercase tracking-wide text-slate-400">
          <tr>
            <th className="px-4 py-3">Data</th>
            <th className="px-4 py-3">Sheet</th>
            <th className="px-4 py-3">Kategori</th>
            <th className="px-4 py-3">Status</th>
            <th className="px-4 py-3">Tanggal</th>
            <th className="px-4 py-3 text-right">Nilai</th>
          </tr>
        </thead>
        <tbody>
          {rows.length > 0 ? (
            rows.map((row, index) => (
              <tr
                className="border-t border-slate-100 transition hover:bg-slate-50"
                key={`${row.sheet}-${row.title}-${index}`}
              >
                <td className="px-4 py-4">
                  <p className="font-bold text-slate-900">{row.title}</p>
                  <p className="mt-1 line-clamp-2 text-xs text-slate-500">
                    {row.notes}
                  </p>
                </td>
                <td className="px-4 py-4">
                  <span className="rounded-full bg-slate-100 px-3 py-1 text-xs font-bold text-slate-600">
                    {row.sheet}
                  </span>
                </td>
                <td className="px-4 py-4 text-slate-600">{row.category}</td>
                <td className="px-4 py-4">
                  <span
                    className={`rounded-full border px-3 py-1 text-xs font-bold ${getStatusClass(
                      row.status,
                    )}`}
                  >
                    {row.status}
                  </span>
                </td>
                <td className="px-4 py-4 font-mono text-xs text-slate-500">
                  {row.date}
                </td>
                <td className="px-4 py-4 text-right font-black text-slate-900">
                  {row.amount > 0
                    ? `Rp ${currencyFormatter.format(row.amount)}`
                    : "-"}
                </td>
              </tr>
            ))
          ) : (
            <tr>
              <td className="px-4 py-10 text-center text-slate-500" colSpan={6}>
                Tidak ada data yang cocok.
              </td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

function RawSheetTable({
  columns,
  rows,
}: {
  columns: string[];
  rows: SpreadsheetRow[];
}) {
  return (
    <div className="overflow-x-auto">
      <table className="w-full min-w-[920px] text-left text-sm">
        <thead className="text-xs uppercase tracking-wide text-slate-400">
          <tr>
            {columns.map((column) => (
              <th className="whitespace-nowrap px-4 py-3" key={column}>
                {column}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.length > 0 ? (
            rows.map((row, rowIndex) => (
              <tr
                className="border-t border-slate-100 transition hover:bg-slate-50"
                key={rowIndex}
              >
                {columns.map((column) => (
                  <td
                    className={`max-w-[360px] px-4 py-4 align-top text-slate-700 ${
                      isMoneyColumn(column)
                        ? "whitespace-nowrap text-right font-black text-slate-900"
                        : ""
                    }`}
                    key={column}
                  >
                    <p className="whitespace-pre-line">
                      {formatCell(column, row[column])}
                    </p>
                  </td>
                ))}
              </tr>
            ))
          ) : (
            <tr>
              <td
                className="px-4 py-10 text-center text-slate-500"
                colSpan={Math.max(columns.length, 1)}
              >
                Tidak ada data yang cocok.
              </td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}
