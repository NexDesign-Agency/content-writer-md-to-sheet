import { ChangeEvent, useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { marked } from "marked";

type ArticleRow = {
  sourceFile: string;
  postTitle: string;
  metaDescription: string;
  urlSlug: string;
  focusKeyword: string;
  breadcrumbHtml: string;
  judulArtikel: string;
  konten: string;
  imageUrl: string;
  altText: string;
};

const sheetColumns = [
  "POST TITLE",
  "Meta Description",
  "URL Slug",
  "Focus Keyword",
  "breadcrumb_html",
  "JUDUL ARTIKEL",
  "KONTEN",
  "IMAGE URL",
  "ALT TEXT",
] as const;

const stripFence = (value: string) => value.replace(/^```[a-zA-Z]*\n?/, "").replace(/```$/, "").trim();

const cleanTitleTag = (value: string) =>
  value
    .replace(/\([^)]*karakter[^)]*\)/gi, "")
    .replace(/\s{2,}/g, " ")
    .trim();

const findLineValue = (text: string, label: string) => {
  const regex = new RegExp(`(?:^|\\n)\\s*${label}\\s*:\\s*(.+)`, "i");
  const match = text.match(regex);
  return match?.[1]?.trim() ?? "";
};

const findSection = (text: string, startPattern: RegExp, endPatterns: RegExp[]) => {
  const start = text.search(startPattern);
  if (start === -1) return "";

  const tail = text.slice(start);
  let endIndex = tail.length;

  for (const pattern of endPatterns) {
    const idx = tail.search(pattern);
    if (idx !== -1 && idx < endIndex) endIndex = idx;
  }

  return tail.slice(0, endIndex).trim();
};

const cutoffByPatterns = (value: string, patterns: RegExp[]) => {
  let end = value.length;
  for (const pattern of patterns) {
    const idx = value.search(pattern);
    if (idx !== -1 && idx < end) end = idx;
  }
  return value.slice(0, end).trim();
};

const normalizeSlug = (slug: string) => slug.replace(/^\/+|\/+$/g, "").trim();

const decodeEscapedAngleBrackets = (value: string) => value.replace(/\\</g, "<").replace(/\\>/g, ">");

const cleanHeadingPrefix = (value: string) => value.replace(/^#{1,6}\s+/, "").trim();

const cleanMarkdownDecorators = (value: string) =>
  value
    .replace(/^\*+|\*+$/g, "")
    .replace(/^_+|_+$/g, "")
    .replace(/^`+|`+$/g, "")
    .trim();

const markdownToHtml = (value: string) => {
  if (!value.trim()) return "";

  // Remove only decorative separators at the top so content starts cleanly in HTML output.
  const normalized = value.replace(/^\s*[-_*]{3,}\s*\n+/, "").trim();
  return String(marked.parse(normalized, { gfm: true, breaks: true }));
};

const normalizeSectionLine = (line: string) =>
  line
    .trim()
    .replace(/^#{1,6}\s*/, "")
    .replace(/^\*+\s*|\s*\*+$/g, "")
    .replace(/^[-*>\s]+/, "")
    .replace(/\s+/g, " ")
    .trim();

const isArticleMarkerLine = (line: string) => {
  const normalized = normalizeSectionLine(line).replace(/^📝\s*/, "").trim();

  // Accept variants like "ARTIKEL", "ARTIKEL:", and "ARTIKEL LENGKAP (3000 KATA)".
  if (/^ARTIKEL(?:\s+LENGKAP(?:\s*\([^)]*\))?)?\s*:?$/i.test(normalized)) {
    return true;
  }

  return false;
};

const isPostArticleStopLine = (line: string) => {
  const normalized = normalizeSectionLine(line).replace(/^[📌🖼️📊]\s*/, "").trim();
  return /^(IMAGE\s+SUGGESTIONS?|KEYWORD\s+USAGE\s+CHECKLIST)\s*:?$/i.test(normalized);
};

const isSkippableIntroLine = (line: string) => {
  const trimmed = line.trim();
  if (!trimmed) return true;
  if (/^[-_*]{3,}$/.test(trimmed)) return true;
  if (isArticleMarkerLine(trimmed)) return true;
  return false;
};

const extractArticleSection = (text: string) => {
  const lines = text.split("\n");
  const startIndex = lines.findIndex((line) => isArticleMarkerLine(line));
  if (startIndex === -1) return "";

  const endIndex = lines.findIndex((line, idx) => {
    if (idx <= startIndex) return false;
    return isPostArticleStopLine(line);
  });

  const sliceEnd = endIndex === -1 ? lines.length : endIndex;
  return lines.slice(startIndex + 1, sliceEnd).join("\n").trim();
};

const splitArticleTitleAndContent = (articleBlock: string) => {
  const lines = articleBlock.split("\n");
  const firstNonEmptyIndex = lines.findIndex((line) => !isSkippableIntroLine(line));

  if (firstNonEmptyIndex === -1) {
    return { title: "", content: "" };
  }

  const rawFirstLine = lines[firstNonEmptyIndex].trim();
  const titleFromLabel = rawFirstLine.match(/^Judul\s+Artikel\s*:\s*(.+)$/i)?.[1]?.trim() ?? "";
  const title = cleanMarkdownDecorators(cleanHeadingPrefix(titleFromLabel || rawFirstLine));

  const contentLines = [...lines];
  contentLines.splice(0, firstNonEmptyIndex + 1);
  const content = contentLines.join("\n").trim();

  return { title, content };
};

const extractBreadcrumbHtml = (text: string) => {
  const normalized = decodeEscapedAngleBrackets(text);
  const navMatch = normalized.match(/<nav[\s\S]*?<\/nav>/i)?.[0]?.trim() ?? "";
  const scriptMatch =
    normalized.match(/<script[^>]*application\/ld\+json[^>]*>[\s\S]*?<\/script>/i)?.[0]?.trim() ?? "";

  if (navMatch || scriptMatch) {
    return [navMatch, scriptMatch].filter(Boolean).join("\n\n").trim();
  }

  const schemaSection = findSection(normalized, /(?:^|\n).*BREADCRUMB.*SCHEMA.*(?:\n|$)/i, [
    /(?:^|\n).*ARTIKEL.*(?:\n|$)/i,
  ]);

  if (!schemaSection) return "";

  const cleanedSection = stripFence(schemaSection)
    .replace(/^\s*#{1,6}\s*\*{0,2}📌?\s*BREADCRUMB\s*&\s*SCHEMA.*$/gim, "")
    .replace(/^\s*#{1,6}\s*\*{0,2}\d+\.?\s*Visual\s+Breadcrumb\s*\(HTML\)\s*:?.*$/gim, "")
    .replace(/^\s*#{1,6}\s*\*{0,2}\d+\.?\s*Combined\s+Schema\s*\(JSON-LD\)\s*:?.*$/gim, "")
    .replace(/^\s*HTML\s*$/gim, "")
    .trim();

  const sectionNav = cleanedSection.match(/<nav[\s\S]*?<\/nav>/i)?.[0]?.trim() ?? "";
  const sectionScript =
    cleanedSection.match(/<script[^>]*application\/ld\+json[^>]*>[\s\S]*?<\/script>/i)?.[0]?.trim() ?? "";

  if (sectionNav || sectionScript) {
    return [sectionNav, sectionScript].filter(Boolean).join("\n\n").trim();
  }

  return cleanedSection;
};

const parseMarkdownToRow = (fileName: string, rawText: string): ArticleRow => {
  const text = rawText.replace(/\r\n/g, "\n").trim();

  const titleTag = cleanTitleTag(findLineValue(text, "Title Tag"));
  const metaDescription = findLineValue(text, "Meta Description");
  const urlSlug = normalizeSlug(findLineValue(text, "URL Slug"));
  const focusKeyword = findLineValue(text, "Focus Keyword");

  const breadcrumbHtml = extractBreadcrumbHtml(text);

  const articleRaw = extractArticleSection(text);

  let articleBlock = articleRaw.replace(/^HTML\s*$/gim, "").trim();

  // Fallback: jika tidak ada label "ARTIKEL:", ambil dari H1 pertama lalu isi di bawahnya.
  if (!articleBlock) {
    articleBlock = extractArticleSection(text);
  }

  if (!articleBlock) {
    const h1Match = text.match(/^#\s+(.+)$/m);
    if (h1Match && h1Match.index !== undefined) {
      const startIdx = h1Match.index;
      const fromH1 = text.slice(startIdx).trim();
      articleBlock = cutoffByPatterns(fromH1, [
        /(?:^|\n)(?:🖼️\s*)?IMAGE\s+SUGGESTIONS\s*:/i,
        /(?:^|\n)(?:📊\s*)?KEYWORD\s+USAGE\s+CHECKLIST\s*:/i,
        /(?:^|\n)(?:📌\s*)?KEYWORD\s+USAGE\s+CHECKLIST\s*:/i,
      ]);
    }
  }

  // Fallback tambahan untuk format "Judul Artikel: ..." tanpa heading markdown.
  if (!articleBlock) {
    const judulBaris = findLineValue(text, "Judul Artikel");
    if (judulBaris) {
      const escaped = judulBaris.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const start = text.search(new RegExp(`(?:^|\\n)\\s*Judul\\s+Artikel\\s*:\\s*${escaped}`, "i"));
      if (start !== -1) {
        const fromTitleLine = text.slice(start).trim();
        articleBlock = cutoffByPatterns(fromTitleLine, [
          /(?:^|\n)(?:🖼️\s*)?IMAGE\s+SUGGESTIONS\s*:/i,
          /(?:^|\n)(?:📊\s*)?KEYWORD\s+USAGE\s+CHECKLIST\s*:/i,
        ])
          .replace(/(?:^|\n)\s*Judul\s+Artikel\s*:\s*/i, "\n")
          .trim();
      }
    }
  }

  const explicitJudul = findLineValue(text, "Judul Artikel");
  const h1Judul = text.match(/^#\s+(.+)$/m)?.[1]?.trim() ?? "";
  const articleSplit = splitArticleTitleAndContent(articleBlock);
  const judulArtikel = cleanMarkdownDecorators(articleSplit.title || explicitJudul || h1Judul || titleTag);

  const contentWithoutHeading = articleSplit.content || articleBlock;

  const imageUrl = urlSlug ? `/${urlSlug}.webp` : "";
  const altText = judulArtikel || titleTag;

  return {
    sourceFile: fileName,
    postTitle: titleTag,
    metaDescription,
    urlSlug,
    focusKeyword,
    breadcrumbHtml,
    judulArtikel,
    konten: markdownToHtml(contentWithoutHeading || articleBlock),
    imageUrl,
    altText,
  };
};

const toSheetData = (rows: ArticleRow[]) =>
  rows.map((row) => ({
    [sheetColumns[0]]: row.postTitle,
    [sheetColumns[1]]: row.metaDescription,
    [sheetColumns[2]]: row.urlSlug,
    [sheetColumns[3]]: row.focusKeyword,
    [sheetColumns[4]]: row.breadcrumbHtml,
    [sheetColumns[5]]: row.judulArtikel,
    [sheetColumns[6]]: row.konten,
    [sheetColumns[7]]: row.imageUrl,
    [sheetColumns[8]]: row.altText,
  }));

const downloadBlob = (blob: Blob, fileName: string) => {
  // Keep this synchronous so browser still treats it as direct user action.
  const objectUrl = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = objectUrl;
  link.download = fileName;
  link.rel = "noopener";
  link.style.display = "none";
  document.body.appendChild(link);
  link.click();
  link.remove();

  // Keep URL alive longer for larger files.
  setTimeout(() => URL.revokeObjectURL(objectUrl), 10_000);
};

export default function App() {
  const [rows, setRows] = useState<ArticleRow[]>([]);
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [error, setError] = useState("");

  const selectedRow = rows[selectedIndex];

  const totalWords = useMemo(() => {
    return rows.reduce((acc, row) => acc + row.konten.split(/\s+/).filter(Boolean).length, 0);
  }, [rows]);

  const handleUpload = async (event: ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(event.target.files ?? []);
    if (!files.length) return;

    try {
      setError("");
      const parsed = await Promise.all(
        files.map(async (file) => {
          const text = await file.text();
          return parseMarkdownToRow(file.name, text);
        })
      );
      setRows((prev) => [...prev, ...parsed]);
      setSelectedIndex(0);
    } catch {
      setError("Gagal membaca file. Pastikan file berformat .md atau .txt.");
    }
  };

  const updateSelectedRow = (key: keyof ArticleRow, value: string) => {
    setRows((prev) => prev.map((row, idx) => (idx === selectedIndex ? { ...row, [key]: value } : row)));
  };

  const handleDownloadCsv = () => {
    if (!rows.length) return;
    try {
      const csvRows = [sheetColumns.join(",")];

      for (const row of toSheetData(rows)) {
        const values = sheetColumns.map((column) => {
          const raw = String(row[column] ?? "").replace(/"/g, '""');
          return `"${raw}"`;
        });
        csvRows.push(values.join(","));
      }

      const bom = "\uFEFF";
      const blob = new Blob([bom + csvRows.join("\n")], { type: "text/csv;charset=utf-8" });
      downloadBlob(blob, "hasil-seo-sheet.csv");
      setError("");
    } catch (err) {
      const reason = err instanceof Error ? err.message : "Unknown error";
      setError(`Download CSV gagal. ${reason}`);
    }
  };

  const handleDownloadXlsx = () => {
    if (!rows.length) return;
    try {
      const workbook = XLSX.utils.book_new();
      const worksheet = XLSX.utils.json_to_sheet(toSheetData(rows), {
        header: [...sheetColumns],
      });

      worksheet["!cols"] = [
        { wch: 36 },
        { wch: 60 },
        { wch: 28 },
        { wch: 26 },
        { wch: 80 },
        { wch: 42 },
        { wch: 110 },
        { wch: 32 },
        { wch: 42 },
      ];

      XLSX.utils.book_append_sheet(workbook, worksheet, "SEO Import");
      const xlsxArray = XLSX.write(workbook, { bookType: "xlsx", type: "array" });
      const blob = new Blob([xlsxArray], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      downloadBlob(blob, "hasil-seo-sheet.xlsx");
      setError("");
    } catch (err) {
      const reason = err instanceof Error ? err.message : "Unknown error";
      setError(`Download XLSX gagal. ${reason}`);
    }
  };

  const handleClear = () => {
    setRows([]);
    setSelectedIndex(0);
    setError("");
  };

  const handleCopyTsv = async () => {
    if (!rows.length) return;

    try {
      const lines = [sheetColumns.join("\t")];
      for (const row of toSheetData(rows)) {
        lines.push(
          sheetColumns
            .map((column) => String(row[column] ?? "").replace(/\t/g, " ").replace(/\r?\n/g, " "))
            .join("\t")
        );
      }

      await navigator.clipboard.writeText(lines.join("\n"));
      setError("TSV berhasil disalin. Buka Google Sheets lalu paste di A1.");
    } catch {
      setError("Gagal copy TSV. Browser memblokir clipboard.");
    }
  };

  return (
    <main className="min-h-screen bg-slate-950 text-slate-100">
      <section className="mx-auto max-w-7xl px-4 py-10 md:px-8 md:py-14">
        <div className="space-y-8 rounded-3xl border border-white/10 bg-gradient-to-b from-slate-900 via-slate-900 to-indigo-950/80 p-6 shadow-2xl shadow-indigo-900/20 transition-all duration-500 md:p-8">
          <header className="space-y-3">
            <p className="text-xs font-semibold uppercase tracking-[0.2em] text-indigo-300">MD to Google Sheet</p>
            <h1 className="text-3xl font-bold leading-tight text-white md:text-5xl">Upload file .MD lalu generate kolom A-I siap import</h1>
            <p className="max-w-3xl text-sm text-slate-300 md:text-base">
              Struktur SEO otomatis diekstrak, dan kolom G (Konten) otomatis dikonversi dari Markdown ke HTML supaya siap dipakai di
              editor yang butuh HTML.
            </p>
          </header>

          <div className="space-y-4 border border-dashed border-indigo-300/40 bg-slate-900/50 p-5 transition duration-300 hover:border-indigo-300">
            <label htmlFor="md-upload" className="block text-sm font-medium text-slate-200">
              Upload satu atau banyak file (.md/.txt)
            </label>
            <input
              id="md-upload"
              type="file"
              accept=".md,.txt"
              multiple
              onChange={handleUpload}
              className="block w-full cursor-pointer text-sm text-slate-300 file:mr-4 file:cursor-pointer file:border-0 file:bg-indigo-500 file:px-4 file:py-2 file:text-sm file:font-semibold file:text-white hover:file:bg-indigo-400"
            />
            <div className="flex flex-wrap gap-3 text-sm">
              <button
                onClick={handleDownloadXlsx}
                disabled={!rows.length}
                className="bg-indigo-500 px-4 py-2 font-semibold text-white transition hover:bg-indigo-400 disabled:cursor-not-allowed disabled:bg-slate-700"
              >
                Download XLSX
              </button>
              <button
                onClick={handleDownloadCsv}
                disabled={!rows.length}
                className="bg-emerald-500 px-4 py-2 font-semibold text-white transition hover:bg-emerald-400 disabled:cursor-not-allowed disabled:bg-slate-700"
              >
                Download CSV
              </button>
              <button
                onClick={handleClear}
                disabled={!rows.length}
                className="bg-slate-700 px-4 py-2 font-semibold text-white transition hover:bg-slate-600 disabled:cursor-not-allowed disabled:bg-slate-800"
              >
                Reset
              </button>
              <button
                onClick={handleCopyTsv}
                disabled={!rows.length}
                className="bg-amber-500 px-4 py-2 font-semibold text-black transition hover:bg-amber-400 disabled:cursor-not-allowed disabled:bg-slate-700 disabled:text-slate-200"
              >
                Copy TSV (Sheets)
              </button>
            </div>
            <p className="text-xs text-slate-400">
              Total file: {rows.length} | Total kata konten: {totalWords.toLocaleString("id-ID")} | Jika download diblokir preview,
              pakai Copy TSV lalu paste ke Google Sheets.
            </p>
            {error ? <p className="text-sm text-rose-300">{error}</p> : null}
          </div>

          {!!rows.length && (
            <div className="grid gap-6 lg:grid-cols-[360px_1fr]">
              <aside className="max-h-[70vh] overflow-auto border border-white/10 bg-slate-900/60 p-3">
                <p className="mb-3 text-sm font-semibold text-indigo-300">Daftar file terdeteksi</p>
                <div className="space-y-2">
                  {rows.map((row, idx) => (
                    <button
                      key={`${row.sourceFile}-${idx}`}
                      onClick={() => setSelectedIndex(idx)}
                      className={`w-full p-3 text-left transition ${
                        idx === selectedIndex ? "bg-indigo-500/30 text-white" : "bg-slate-800/70 text-slate-300 hover:bg-slate-700"
                      }`}
                    >
                      <p className="truncate text-sm font-semibold">{row.sourceFile}</p>
                      <p className="truncate text-xs text-slate-300">{row.urlSlug || "slug-kosong"}</p>
                    </button>
                  ))}
                </div>
              </aside>

              {selectedRow && (
                <section className="space-y-4 border border-white/10 bg-slate-900/50 p-4">
                  <Field label="A. POST TITLE" value={selectedRow.postTitle} onChange={(v) => updateSelectedRow("postTitle", v)} />
                  <TextareaField
                    label="B. META DESCRIPTION"
                    value={selectedRow.metaDescription}
                    onChange={(v) => updateSelectedRow("metaDescription", v)}
                    rows={3}
                  />
                  <div className="grid gap-4 md:grid-cols-2">
                    <Field label="C. URL SLUG" value={selectedRow.urlSlug} onChange={(v) => updateSelectedRow("urlSlug", normalizeSlug(v))} />
                    <Field label="D. FOCUS KEYWORD" value={selectedRow.focusKeyword} onChange={(v) => updateSelectedRow("focusKeyword", v)} />
                  </div>
                  <TextareaField
                    label="E. BREADCRUMB_HTML"
                    value={selectedRow.breadcrumbHtml}
                    onChange={(v) => updateSelectedRow("breadcrumbHtml", v)}
                    rows={8}
                  />
                  <Field label="F. JUDUL ARTIKEL" value={selectedRow.judulArtikel} onChange={(v) => updateSelectedRow("judulArtikel", v)} />
                  <TextareaField
                    label="G. KONTEN (HTML)"
                    value={selectedRow.konten}
                    onChange={(v) => updateSelectedRow("konten", v)}
                    rows={10}
                  />
                  <div className="grid gap-4 md:grid-cols-2">
                    <Field label="H. IMAGE URL" value={selectedRow.imageUrl} onChange={(v) => updateSelectedRow("imageUrl", v)} />
                    <Field label="I. ALT TEXT" value={selectedRow.altText} onChange={(v) => updateSelectedRow("altText", v)} />
                  </div>
                </section>
              )}
            </div>
          )}
        </div>
      </section>
    </main>
  );
}

type FieldProps = {
  label: string;
  value: string;
  onChange: (value: string) => void;
};

function Field({ label, value, onChange }: FieldProps) {
  return (
    <label className="block space-y-1">
      <span className="text-xs font-semibold text-slate-300">{label}</span>
      <input
        value={value}
        onChange={(event) => onChange(event.target.value)}
        className="w-full border border-white/15 bg-slate-950 px-3 py-2 text-sm text-white outline-none transition focus:border-indigo-400"
      />
    </label>
  );
}

type TextareaFieldProps = FieldProps & {
  rows?: number;
};

function TextareaField({ label, value, onChange, rows = 4 }: TextareaFieldProps) {
  return (
    <label className="block space-y-1">
      <span className="text-xs font-semibold text-slate-300">{label}</span>
      <textarea
        value={value}
        rows={rows}
        onChange={(event) => onChange(event.target.value)}
        className="w-full border border-white/15 bg-slate-950 px-3 py-2 text-sm text-white outline-none transition focus:border-indigo-400"
      />
    </label>
  );
}
