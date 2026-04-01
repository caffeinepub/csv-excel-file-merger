import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { ScrollArea } from "@/components/ui/scroll-area";
import {
  ArrowRight,
  Download,
  FileSpreadsheet,
  Layers,
  Merge,
  Shield,
  Upload,
  X,
  Zap,
} from "lucide-react";
import { AnimatePresence, motion } from "motion/react";
import { useCallback, useEffect, useId, useRef, useState } from "react";

interface FileSlot {
  fileName: string;
  headers: string[];
  rows: Record<string, string>[];
  selectedRows: Set<number>;
}

type FileSlotState = FileSlot | null;

// ── Minimal CSV parser ───────────────────────────────────────────────────────
function parseCSV(text: string): {
  headers: string[];
  rows: Record<string, string>[];
} {
  const lines: string[] = [];
  let cur = "";
  let inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"') {
      if (inQ && text[i + 1] === '"') {
        cur += '"';
        i++;
      } else inQ = !inQ;
    } else if ((ch === "\n" || ch === "\r") && !inQ) {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      if (cur || lines.length > 0) lines.push(cur);
      cur = "";
    } else {
      cur += ch;
    }
  }
  if (cur) lines.push(cur);

  const splitLine = (line: string): string[] => {
    const cols: string[] = [];
    let col = "";
    let q = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (q && line[i + 1] === '"') {
          col += '"';
          i++;
        } else q = !q;
      } else if (ch === "," && !q) {
        cols.push(col);
        col = "";
      } else {
        col += ch;
      }
    }
    cols.push(col);
    return cols;
  };

  if (lines.length === 0) return { headers: [], rows: [] };
  const headers = splitLine(lines[0]);
  const rows = lines
    .slice(1)
    .filter((l) => l.trim())
    .map((l) => {
      const vals = splitLine(l);
      const obj: Record<string, string> = {};
      headers.forEach((h, i) => {
        obj[h] = vals[i] ?? "";
      });
      return obj;
    });
  return { headers, rows };
}

// ── Minimal XLSX/XLS parser (binary) via SheetJS loaded from CDN ─────────────
// We declare a minimal global type so TypeScript is happy
declare global {
  interface Window {
    XLSX: any;
  }
}

let xlsxLoadPromise: Promise<void> | null = null;
function loadXLSX(): Promise<void> {
  if (window.XLSX) return Promise.resolve();
  if (xlsxLoadPromise) return xlsxLoadPromise;
  xlsxLoadPromise = new Promise((resolve, reject) => {
    const s = document.createElement("script");
    s.src = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
    s.onload = () => resolve();
    s.onerror = () => reject(new Error("Failed to load SheetJS"));
    document.head.appendChild(s);
  });
  return xlsxLoadPromise;
}

function parseXLSXBuffer(buffer: ArrayBuffer): {
  headers: string[];
  rows: Record<string, string>[];
} {
  const XLSX = window.XLSX;
  const wb = XLSX.read(buffer, { type: "array" });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const raw: string[][] = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  if (raw.length === 0) return { headers: [], rows: [] };
  const headers = raw[0].map((h) => String(h ?? ""));
  const rows = raw.slice(1).map((r) => {
    const obj: Record<string, string> = {};
    headers.forEach((h, i) => {
      obj[h] = String(r[i] ?? "");
    });
    return obj;
  });
  return { headers, rows };
}
// ─────────────────────────────────────────────────────────────────────────────

function addRowIds(rows: Record<string, string>[]): Record<string, string>[] {
  return rows.map((r, i) => ({ ...r, __rowId: String(i) }));
}

function computeSelectedRows(
  rows: Record<string, string>[],
  headers: string[],
  cutoff: string,
): Set<number> {
  const colA = headers[0];
  if (!colA || !cutoff.trim()) return new Set(rows.map((_, i) => i));
  const cutoffIdx = rows.findIndex(
    (row) => (row[colA] ?? "").trim() === cutoff.trim(),
  );
  if (cutoffIdx === -1) return new Set(rows.map((_, i) => i));
  return new Set(Array.from({ length: cutoffIdx }, (_, i) => i));
}

function unparseCSV(rows: Record<string, string>[], columns: string[]): string {
  const csvEscape = (v: string) =>
    v.includes(",") || v.includes('"') || v.includes("\n")
      ? `"${v.replace(/"/g, '""')}"`
      : v;
  const header = columns.map(csvEscape).join(",");
  const body = rows
    .map((r) => columns.map((c) => csvEscape(r[c] ?? "")).join(","))
    .join("\n");
  return `${header}
${body}`;
}

function MergeIcon() {
  return (
    <svg
      width="24"
      height="24"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M8 6H4a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h4" />
      <path d="M16 6h4a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2h-4" />
      <path d="M12 2v20" />
      <path d="M9 9l3-3 3 3" />
      <path d="M9 15l3 3 3-3" />
    </svg>
  );
}

function UploadZone({
  slot,
  index,
  cutoff,
  onFileLoad,
  onClear,
}: {
  slot: FileSlotState;
  index: number;
  cutoff: string;
  onFileLoad: (index: number, file: File) => void;
  onClear: (index: number) => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const inputId = useId();
  const [dragging, setDragging] = useState(false);

  const handleDrop = useCallback(
    (e: React.DragEvent) => {
      e.preventDefault();
      setDragging(false);
      const file = e.dataTransfer.files[0];
      if (file) onFileLoad(index, file);
    },
    [index, onFileLoad],
  );

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setDragging(true);
  };

  const handleDragLeave = () => setDragging(false);

  const handleFileInput = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) onFileLoad(index, file);
    e.target.value = "";
  };

  const includedCount = slot ? slot.selectedRows.size : 0;
  const totalCount = slot ? slot.rows.length : 0;

  const cutoffRowIdx =
    slot?.headers[0] && cutoff.trim()
      ? slot.rows.findIndex(
          (row) => (row[slot.headers[0]] ?? "").trim() === cutoff.trim(),
        )
      : -1;

  return (
    <div className="flex flex-col gap-3">
      <div
        data-ocid={`file.dropzone.${index + 1}` as string}
        onDrop={handleDrop}
        onDragOver={handleDragOver}
        onDragLeave={handleDragLeave}
        className={[
          "relative rounded-xl border-2 border-dashed transition-all duration-200",
          "flex flex-col items-center justify-center gap-3 p-6 min-h-[140px]",
          dragging
            ? "border-primary bg-primary/10 shadow-glow-sm"
            : "border-border bg-card",
        ].join(" ")}
      >
        <input
          ref={inputRef}
          id={inputId}
          type="file"
          accept=".csv,.xlsx,.xls"
          className="hidden"
          onChange={handleFileInput}
          data-ocid={`file.upload_button.${index + 1}` as string}
        />

        {slot ? (
          <>
            <div className="flex items-center gap-3 w-full">
              <div className="p-2 rounded-lg bg-primary/20">
                <FileSpreadsheet className="w-5 h-5 text-primary" />
              </div>
              <div className="flex-1 min-w-0">
                <p className="text-sm font-semibold text-foreground truncate">
                  {slot.fileName}
                </p>
                <p className="text-xs text-muted-foreground">
                  {totalCount} rows · {slot.headers.length} columns
                </p>
              </div>
              <button
                type="button"
                onClick={() => onClear(index)}
                data-ocid={`file.delete_button.${index + 1}` as string}
                className="p-1.5 rounded-lg hover:bg-destructive/20 text-muted-foreground hover:text-destructive transition-colors"
                aria-label="Remove file"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <label
              htmlFor={inputId}
              className="text-xs text-muted-foreground hover:text-primary transition-colors cursor-pointer"
            >
              Click to replace file
            </label>
          </>
        ) : (
          <label
            htmlFor={inputId}
            className="flex flex-col items-center gap-3 cursor-pointer w-full h-full justify-center"
          >
            <div className="p-3 rounded-xl bg-primary/10">
              <Upload className="w-6 h-6 text-primary" />
            </div>
            <div className="text-center">
              <p className="text-sm font-semibold text-foreground">
                File {index + 1}
              </p>
              <p className="text-xs text-muted-foreground mt-1">
                Drop a CSV or Excel file here
              </p>
              <p className="text-xs text-muted-foreground">
                .csv · .xlsx · .xls
              </p>
            </div>
          </label>
        )}
      </div>

      <AnimatePresence>
        {slot && (
          <motion.div
            initial={{ opacity: 0, height: 0 }}
            animate={{ opacity: 1, height: "auto" }}
            exit={{ opacity: 0, height: 0 }}
            transition={{ duration: 0.25 }}
            className="overflow-hidden"
          >
            <div className="rounded-xl border border-border bg-card overflow-hidden">
              <div className="flex items-center justify-between px-4 py-3 border-b border-border">
                <span
                  className="text-xs font-semibold text-muted-foreground"
                  data-ocid={`file.row.${index + 1}` as string}
                >
                  {includedCount} rows included
                </span>
                {cutoffRowIdx === -1 && cutoff.trim() && (
                  <span className="text-xs text-amber-500/80 font-medium">
                    Cutoff not found — all rows included
                  </span>
                )}
              </div>

              <ScrollArea className="h-[280px]">
                <table className="w-full text-xs">
                  <thead className="sticky top-0 bg-card z-10">
                    <tr className="border-b border-border">
                      {slot.headers.slice(0, 4).map((h) => (
                        <th
                          key={h}
                          className="px-3 py-2 text-left font-semibold text-muted-foreground whitespace-nowrap"
                        >
                          <span className="block max-w-[120px] truncate">
                            {h}
                          </span>
                        </th>
                      ))}
                      {slot.headers.length > 4 && (
                        <th className="px-3 py-2 text-left text-muted-foreground">
                          +{slot.headers.length - 4} more
                        </th>
                      )}
                    </tr>
                  </thead>
                  <tbody>
                    {slot.rows.map((row, rowIdx) => {
                      const rowKey = row.__rowId ?? String(rowIdx);
                      const isIncluded = slot.selectedRows.has(rowIdx);
                      const isCutoff = rowIdx === cutoffRowIdx;
                      return (
                        <tr
                          key={rowKey}
                          data-ocid={`file.item.${rowIdx + 1}` as string}
                          className={[
                            "border-b border-border/50 transition-colors",
                            isIncluded ? "" : "opacity-40",
                          ].join(" ")}
                        >
                          {slot.headers.slice(0, 4).map((h, hIdx) => (
                            <td key={h} className="px-3 py-2 whitespace-nowrap">
                              <span
                                className={[
                                  "block max-w-[120px] truncate",
                                  isIncluded
                                    ? "text-foreground/80"
                                    : "text-muted-foreground",
                                ].join(" ")}
                              >
                                {row[h] ?? ""}
                              </span>
                              {isCutoff && hIdx === 0 && (
                                <span className="inline-flex items-center ml-1.5 px-1.5 py-0.5 rounded text-[10px] font-semibold bg-amber-500/20 text-amber-500 border border-amber-500/30">
                                  Cutoff
                                </span>
                              )}
                            </td>
                          ))}
                          {slot.headers.length > 4 && (
                            <td className="px-3 py-2" />
                          )}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </ScrollArea>
            </div>
          </motion.div>
        )}
      </AnimatePresence>
    </div>
  );
}

const FEATURES = [
  {
    icon: <Layers className="w-5 h-5" />,
    title: "Multi-Format Support",
    desc: "Works with CSV, XLSX, and XLS files seamlessly.",
  },
  {
    icon: <Zap className="w-5 h-5" />,
    title: "Smart Cutoff",
    desc: "Automatically includes all rows above a specified Column A value.",
  },
  {
    icon: <Shield className="w-5 h-5" />,
    title: "100% Client-Side",
    desc: "Your data never leaves your browser. Private and instant.",
  },
];

export default function App() {
  const [slots, setSlots] = useState<
    [FileSlotState, FileSlotState, FileSlotState]
  >([null, null, null]);
  const [cutoff, setCutoff] = useState("p-2");

  useEffect(() => {
    setSlots(
      (prev) =>
        prev.map((slot) => {
          if (!slot) return null;
          return {
            ...slot,
            selectedRows: computeSelectedRows(slot.rows, slot.headers, cutoff),
          };
        }) as [FileSlotState, FileSlotState, FileSlotState],
    );
  }, [cutoff]);

  const parseFile = useCallback(
    (index: number, file: File) => {
      const ext = file.name.split(".").pop()?.toLowerCase();

      const applyParsed = (
        headers: string[],
        rawRows: Record<string, string>[],
      ) => {
        const rows = addRowIds(rawRows);
        setSlots((prev) => {
          const next = [...prev] as typeof prev;
          next[index] = {
            fileName: file.name,
            headers,
            rows,
            selectedRows: computeSelectedRows(rows, headers, cutoff),
          };
          return next;
        });
      };

      if (ext === "csv") {
        const reader = new FileReader();
        reader.onload = (e) => {
          const text = e.target?.result as string;
          if (!text) return;
          const { headers, rows } = parseCSV(text);
          applyParsed(headers, rows);
        };
        reader.readAsText(file);
      } else if (ext === "xlsx" || ext === "xls") {
        const reader = new FileReader();
        reader.onload = async (e) => {
          const buffer = e.target?.result as ArrayBuffer;
          if (!buffer) return;
          await loadXLSX();
          const { headers, rows } = parseXLSXBuffer(buffer);
          applyParsed(headers, rows);
        };
        reader.readAsArrayBuffer(file);
      }
    },
    [cutoff],
  );

  const clearSlot = useCallback((index: number) => {
    setSlots((prev) => {
      const next = [...prev] as typeof prev;
      next[index] = null;
      return next;
    });
  }, []);

  const totalSelectedRows = slots.reduce((acc, slot) => {
    if (!slot) return acc;
    return acc + slot.selectedRows.size;
  }, 0);

  const loadedFiles = slots.filter(Boolean).length;

  const mergeAndDownload = () => {
    const allHeaders = Array.from(
      new Set(
        slots
          .filter(Boolean)
          .flatMap((slot) => slot!.headers.filter((h) => h !== "__rowId")),
      ),
    );

    const mergedRows: Record<string, string>[] = [];
    for (const slot of slots) {
      if (!slot) continue;
      for (const rowIdx of Array.from(slot.selectedRows).sort(
        (a, b) => a - b,
      )) {
        const row = slot.rows[rowIdx];
        const normalized: Record<string, string> = {};
        for (const h of allHeaders) {
          normalized[h] = row[h] ?? "";
        }
        mergedRows.push(normalized);
      }
    }

    const csv = unparseCSV(mergedRows, allHeaders);
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "merged.csv";
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen bg-background flex flex-col">
      <header className="sticky top-0 z-50 border-b border-border bg-background/80 backdrop-blur-md">
        <div className="max-w-6xl mx-auto px-6 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-full bg-primary/20 flex items-center justify-center">
              <MergeIcon />
            </div>
            <span className="font-display font-bold text-foreground text-lg tracking-tight">
              File Merger
            </span>
          </div>

          <nav className="hidden md:flex items-center gap-6">
            <a
              href="#tool"
              data-ocid="nav.link"
              className="text-sm text-muted-foreground hover:text-foreground transition-colors"
            >
              Tool
            </a>
            <a
              href="#features"
              data-ocid="features.link"
              className="text-sm text-muted-foreground hover:text-foreground transition-colors"
            >
              Features
            </a>
          </nav>

          <a href="#tool">
            <Button
              size="sm"
              data-ocid="header.primary_button"
              className="bg-primary text-primary-foreground hover:bg-primary/90 shadow-glow-sm"
            >
              Get Started
              <ArrowRight className="w-3.5 h-3.5 ml-1.5" />
            </Button>
          </a>
        </div>
      </header>

      <main className="flex-1">
        <section className="relative py-20 px-6 text-center overflow-hidden">
          <div
            className="absolute inset-0 pointer-events-none"
            aria-hidden="true"
          >
            <div className="absolute top-0 left-1/4 w-96 h-96 rounded-full bg-primary/10 blur-3xl" />
            <div className="absolute bottom-0 right-1/4 w-80 h-80 rounded-full bg-purple-500/10 blur-3xl" />
          </div>

          <motion.div
            initial={{ opacity: 0, y: 20 }}
            animate={{ opacity: 1, y: 0 }}
            transition={{ duration: 0.6 }}
            className="relative max-w-3xl mx-auto"
          >
            <Badge className="mb-6 bg-primary/20 text-primary border-primary/30 text-xs px-3 py-1">
              Up to 3 files · CSV &amp; Excel
            </Badge>
            <h1 className="font-display text-5xl md:text-6xl font-bold text-foreground leading-tight tracking-tight mb-6">
              Merge CSV &amp;{" "}
              <span className="bg-gradient-to-r from-primary to-cyan-400 bg-clip-text text-transparent">
                Excel Files
              </span>
            </h1>
            <p className="text-lg text-muted-foreground max-w-xl mx-auto">
              Upload up to three spreadsheet files, set a Column A cutoff value,
              and download a clean merged CSV — all in your browser.
            </p>
          </motion.div>
        </section>

        <section id="features" className="py-10 px-6">
          <div className="max-w-6xl mx-auto grid grid-cols-1 md:grid-cols-3 gap-4">
            {FEATURES.map((f, i) => (
              <motion.div
                key={f.title}
                initial={{ opacity: 0, y: 16 }}
                animate={{ opacity: 1, y: 0 }}
                transition={{ duration: 0.4, delay: i * 0.1 }}
                className="p-5 rounded-xl border border-border bg-card flex gap-4 items-start"
              >
                <div className="p-2.5 rounded-lg bg-primary/15 text-primary shrink-0">
                  {f.icon}
                </div>
                <div>
                  <h3 className="text-sm font-semibold text-foreground mb-1">
                    {f.title}
                  </h3>
                  <p className="text-xs text-muted-foreground">{f.desc}</p>
                </div>
              </motion.div>
            ))}
          </div>
        </section>

        <section id="tool" className="py-12 px-6">
          <div className="max-w-6xl mx-auto">
            <div className="mb-8">
              <h2 className="font-display text-2xl font-bold text-foreground mb-2">
                Upload Your Files
              </h2>
              <p className="text-sm text-muted-foreground mb-6">
                Add up to 3 CSV or Excel files. Rows above the cutoff value in
                Column A will be included in the output.
              </p>

              <div className="inline-flex flex-wrap items-center gap-3 p-4 rounded-xl border border-border bg-card">
                <Label
                  htmlFor="cutoff-input"
                  className="text-sm font-semibold text-foreground whitespace-nowrap"
                >
                  Stop at Column A value
                </Label>
                <Input
                  id="cutoff-input"
                  value={cutoff}
                  onChange={(e) => setCutoff(e.target.value)}
                  placeholder="e.g. p-2"
                  data-ocid="cutoff.input"
                  className="w-36 h-8 text-sm font-mono"
                />
                <span className="text-xs text-muted-foreground">
                  All rows before this value in Column A are included
                </span>
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-5">
              {([0, 1, 2] as const).map((i) => (
                <UploadZone
                  key={i}
                  index={i}
                  slot={slots[i]}
                  cutoff={cutoff}
                  onFileLoad={parseFile}
                  onClear={clearSlot}
                />
              ))}
            </div>

            <AnimatePresence>
              {loadedFiles > 0 && (
                <motion.div
                  initial={{ opacity: 0, y: 16 }}
                  animate={{ opacity: 1, y: 0 }}
                  exit={{ opacity: 0, y: 8 }}
                  transition={{ duration: 0.3 }}
                  className="mt-8 p-6 rounded-xl border border-border bg-card flex flex-col md:flex-row items-center justify-between gap-4"
                  data-ocid="merge.panel"
                >
                  <div>
                    <p className="text-sm font-semibold text-foreground">
                      Merge Summary
                    </p>
                    <p className="text-sm text-muted-foreground mt-0.5">
                      {loadedFiles} file{loadedFiles !== 1 ? "s" : ""} loaded
                      {" · "}
                      <span className="text-foreground font-medium">
                        {totalSelectedRows} rows
                      </span>{" "}
                      included for merge
                    </p>
                  </div>

                  <Button
                    onClick={mergeAndDownload}
                    disabled={totalSelectedRows === 0}
                    data-ocid="merge.primary_button"
                    className="bg-primary text-primary-foreground hover:bg-primary/90 shadow-glow disabled:opacity-40 disabled:shadow-none px-6 h-12 text-sm font-semibold"
                  >
                    <Download className="w-4 h-4 mr-2" />
                    Merge &amp; Download CSV
                  </Button>
                </motion.div>
              )}
            </AnimatePresence>
          </div>
        </section>
      </main>

      <footer className="py-8 px-6 border-t border-border">
        <div className="max-w-6xl mx-auto flex flex-col md:flex-row items-center justify-between gap-3">
          <div className="flex items-center gap-2">
            <div className="w-6 h-6 rounded-full bg-primary/20 flex items-center justify-center">
              <Merge className="w-3 h-3 text-primary" />
            </div>
            <span className="text-sm font-semibold text-foreground">
              File Merger
            </span>
          </div>
          <p className="text-xs text-muted-foreground">
            © {new Date().getFullYear()}. Built with ❤️ using{" "}
            <a
              href={`https://caffeine.ai?utm_source=caffeine-footer&utm_medium=referral&utm_content=${encodeURIComponent(window.location.hostname)}`}
              target="_blank"
              rel="noopener noreferrer"
              className="text-primary hover:underline"
            >
              caffeine.ai
            </a>
          </p>
        </div>
      </footer>
    </div>
  );
}
