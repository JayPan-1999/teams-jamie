import * as path from "path";
import { Attachment } from "@microsoft/teams.api";
import * as mammoth from "mammoth";
import JSZip from "jszip";
import PDFParser from "pdf2json";
import * as XLSX from "xlsx";

/** Text-readable file extensions */
const TEXT_EXTENSIONS = new Set([
    ".txt",
    ".csv",
    ".json",
    ".xml",
    ".md",
    ".log",
    ".yaml",
    ".yml",
    ".html",
    ".htm",
    ".css",
    ".js",
    ".ts",
    ".jsx",
    ".tsx",
    ".py",
    ".java",
    ".c",
    ".cpp",
    ".h",
    ".hpp",
    ".cs",
    ".go",
    ".rs",
    ".rb",
    ".php",
    ".sql",
    ".sh",
    ".bat",
    ".ps1",
    ".env",
    ".config",
    ".ini",
    ".toml",
    ".cfg",
    ".svg",
]);

/** Max file content size (characters) to include in the prompt */
const MAX_FILE_CHARS = 100_000;

// ─── Download helpers ────────────────────────────────────────────────

/**
 * Download a file from a URL and return the raw Buffer.
 * For SharePoint/OneDrive pre-authenticated URLs, uses plain fetch.
 * For Bot Framework blob URLs, uses the authenticated API client.
 */
export async function downloadFile(
    url: string,
    apiClient?: any,
): Promise<Buffer> {
    const isSharePointUrl =
        url.includes(".sharepoint.com") || url.includes("1drv.ms");

    // Pre-authenticated SharePoint/OneDrive URLs: use plain fetch first
    if (isSharePointUrl) {
        try {
            const res = await fetch(url);
            if (res.ok) {
                const arrayBuf = await res.arrayBuffer();
                console.log(
                    `  ✅ Downloaded via plain fetch (${arrayBuf.byteLength} bytes)`,
                );
                return Buffer.from(arrayBuf);
            }
            console.warn(
                `  ⚠️ Plain fetch returned HTTP ${res.status}, trying authenticated download...`,
            );
        } catch (err: any) {
            console.warn(
                `  ⚠️ Plain fetch failed (${err?.message}), trying authenticated download...`,
            );
        }
    }

    // Bot Framework API client (for blob URLs or as fallback)
    if (apiClient?.http) {
        try {
            const response = await apiClient.http.get(url, {
                responseType: "arraybuffer",
            });
            console.log(
                `  ✅ Downloaded via authenticated API client (${response.data?.byteLength ?? 0} bytes)`,
            );
            return Buffer.from(response.data);
        } catch (err: any) {
            console.warn(
                `  ⚠️ Authenticated download failed (${err?.message})`,
            );
            if (isSharePointUrl) {
                throw new Error(
                    `Failed to download file from SharePoint: both plain and authenticated requests failed`,
                );
            }
        }
    }

    // Final fallback: plain fetch (for non-SharePoint URLs not yet tried)
    const res = await fetch(url);
    if (!res.ok) {
        throw new Error(
            `Download failed: HTTP ${res.status} ${res.statusText}`,
        );
    }
    const arrayBuf = await res.arrayBuffer();
    console.log(
        `  ✅ Downloaded via plain fetch fallback (${arrayBuf.byteLength} bytes)`,
    );
    return Buffer.from(arrayBuf);
}

// ─── Text extraction helpers ────────────────────────────────────────

/** Extract text from a PDF buffer using pdf2json in pure Node.js. */
export async function extractPdfText(buffer: Buffer): Promise<string> {
    const parser = new PDFParser(undefined, true);

    return await new Promise<string>((resolve, reject) => {
        const cleanup = () => {
            parser.removeAllListeners("pdfParser_dataReady");
            parser.removeAllListeners("pdfParser_dataError");
            parser.destroy();
        };

        parser.on("pdfParser_dataReady", () => {
            try {
                const text = parser.getRawTextContent().trim();
                cleanup();
                resolve(text);
            } catch (error) {
                cleanup();
                reject(error);
            }
        });

        parser.on("pdfParser_dataError", (error) => {
            cleanup();
            reject(error instanceof Error ? error : error.parserError);
        });

        parser.parseBuffer(buffer);
    });
}

/** Extract text from a DOCX buffer using mammoth. */
export async function extractDocxText(buffer: Buffer): Promise<string> {
    const result = await mammoth.extractRawText({ buffer });
    return result.value;
}

/** Extract text from a PPTX buffer by reading slide XML from the ZIP. */
export async function extractPptxText(buffer: Buffer): Promise<string> {
    const zip = await JSZip.loadAsync(buffer);
    const slideTexts: string[] = [];

    const slideFiles = Object.keys(zip.files)
        .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
        .sort((a, b) => {
            const numA = parseInt(a.match(/slide(\d+)/)?.[1] || "0");
            const numB = parseInt(b.match(/slide(\d+)/)?.[1] || "0");
            return numA - numB;
        });

    for (const slideFile of slideFiles) {
        const xml = await zip.files[slideFile].async("text");
        const texts = xml
            .match(/<a:t[^>]*>([^<]*)<\/a:t>/g)
            ?.map((tag) => tag.replace(/<[^>]+>/g, ""))
            .filter((t) => t.trim().length > 0);
        if (texts && texts.length > 0) {
            const slideNum = slideFile.match(/slide(\d+)/)?.[1] || "?";
            slideTexts.push(`[Slide ${slideNum}]\n${texts.join(" ")}`);
        }
    }

    return slideTexts.join("\n\n");
}

/** Extract text from an XLSX/XLS buffer using xlsx. */
export function extractXlsxText(buffer: Buffer): string {
    const workbook = XLSX.read(buffer, { type: "buffer" });
    const sheetTexts: string[] = [];

    for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        const csv = XLSX.utils.sheet_to_csv(sheet);
        if (csv.trim().length > 0) {
            sheetTexts.push(`[Sheet: ${sheetName}]\n${csv}`);
        }
    }

    return sheetTexts.join("\n\n");
}

// ─── Attachment utilities ───────────────────────────────────────────

/** Determine the download URL from a Teams attachment. */
function getDownloadUrl(attachment: Attachment): string | undefined {
    if (
        attachment.contentType ===
        "application/vnd.microsoft.teams.file.download.info"
    ) {
        return attachment.content?.downloadUrl ?? attachment.contentUrl;
    }
    return attachment.contentUrl;
}

/** Determine if a file is text-readable based on extension or content type. */
function isTextFile(fileName: string, contentType?: string): boolean {
    const ext = path.extname(fileName).toLowerCase();
    return (
        TEXT_EXTENSIONS.has(ext) ||
        (contentType?.startsWith("text/") ?? false) ||
        contentType === "application/json"
    );
}

/** Helper: wrap extracted text into a formatted block with truncation. */
function formatExtractedText(
    fileName: string,
    text: string,
    emptyMsg: string,
): string {
    if (text.trim().length === 0) {
        return `📄 [File: ${fileName} – ${emptyMsg}]`;
    }
    if (text.length > MAX_FILE_CHARS) {
        return `📄 [File: ${fileName}]\n${text.substring(0, MAX_FILE_CHARS)}\n... (truncated, total ${text.length} chars)\n[End of file: ${fileName}]`;
    }
    return `📄 [File: ${fileName}]\n${text}\n[End of file: ${fileName}]`;
}

// ─── Main processing function ───────────────────────────────────────

/**
 * Download and extract text content from message attachments.
 * Supports: plain text files, PDF, DOCX, PPTX, XLSX, and common code files.
 * Binary/image files are noted but content is not extracted.
 */
export async function processAttachments(
    attachments?: Attachment[],
    apiClient?: any,
): Promise<string> {
    if (!attachments || attachments.length === 0) return "";

    const parts: string[] = [];

    for (const attachment of attachments) {
        const fileName = attachment.name || "unknown";
        const ext = path.extname(fileName).toLowerCase();

        try {
            const downloadUrl = getDownloadUrl(attachment);
            if (!downloadUrl) continue; // Inline content (e.g. adaptive cards) – skip

            console.log(
                `Processing attachment: "${fileName}", contentType: ${attachment.contentType}, url: ${downloadUrl.substring(0, 100)}...`,
            );

            // --- PDF ---
            if (
                ext === ".pdf" ||
                attachment.contentType === "application/pdf"
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = await extractPdfText(buffer);
                parts.push(
                    formatExtractedText(
                        fileName,
                        text,
                        "PDF has no extractable text (may be scanned/image-based)",
                    ),
                );
                continue;
            }

            // --- DOCX ---
            if (
                ext === ".docx" ||
                attachment.contentType ===
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = await extractDocxText(buffer);
                parts.push(
                    formatExtractedText(
                        fileName,
                        text,
                        "DOCX has no extractable text",
                    ),
                );
                continue;
            }

            // --- PPTX ---
            if (
                ext === ".pptx" ||
                attachment.contentType ===
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation"
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = await extractPptxText(buffer);
                parts.push(
                    formatExtractedText(
                        fileName,
                        text,
                        "PPTX has no extractable text",
                    ),
                );
                continue;
            }

            // --- XLSX / XLS ---
            if (
                [".xlsx", ".xls"].includes(ext) ||
                attachment.contentType?.includes("spreadsheet")
            ) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = extractXlsxText(buffer);
                parts.push(
                    formatExtractedText(
                        fileName,
                        text,
                        "spreadsheet has no extractable text",
                    ),
                );
                continue;
            }

            // --- Text / code files ---
            if (isTextFile(fileName, attachment.contentType)) {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = buffer.toString("utf-8");
                parts.push(formatExtractedText(fileName, text, ""));
                continue;
            }

            // --- Images ---
            if (attachment.contentType?.startsWith("image/")) {
                parts.push(
                    `🖼️ [Image uploaded: ${fileName} – image content analysis is not supported yet]`,
                );
                continue;
            }

            // --- Other files – try to read as UTF-8 ---
            try {
                const buffer = await downloadFile(downloadUrl, apiClient);
                const text = new TextDecoder("utf-8", { fatal: true }).decode(
                    buffer,
                );
                parts.push(formatExtractedText(fileName, text, ""));
            } catch {
                parts.push(
                    `📎 [File: ${fileName} (${attachment.contentType || "unknown type"}) – binary file, content extraction not supported]`,
                );
            }
        } catch (err) {
            console.error(`Error processing attachment "${fileName}":`, err);
            parts.push(`⚠️ [Error processing file: ${fileName}]`);
        }
    }

    return parts.join("\n\n");
}
