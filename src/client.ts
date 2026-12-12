import { google, drive_v3 } from "googleapis";
import { OAuth2Client } from "google-auth-library";
import { GaxiosError } from "gaxios";
import { saveDownload, type DownloadOptions } from "./download.js";

const FILE_FIELDS =
  "id, name, mimeType, size, modifiedTime, createdTime, owners, parents, webViewLink, description, starred, trashed, shortcutDetails(targetId, targetMimeType)";

const LIST_FIELDS = `nextPageToken, files(${FILE_FIELDS})`;

const DOWNLOAD_FIELDS =
  "id,name,mimeType,size,sha256Checksum,capabilities(canDownload),shortcutDetails(targetId)";

const DOWNLOAD_EXPORTS: Record<string, { mimeType: string; extension: string }> = {
  "application/vnd.google-apps.document": {
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    extension: ".docx",
  },
  "application/vnd.google-apps.spreadsheet": {
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    extension: ".xlsx",
  },
  "application/vnd.google-apps.presentation": {
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    extension: ".pptx",
  },
  "application/vnd.google-apps.drawing": { mimeType: "image/png", extension: ".png" },
};

const GOOGLE_EXPORT_MAP: Record<string, string> = {
  "application/vnd.google-apps.document": "text/markdown",
  "application/vnd.google-apps.spreadsheet": "text/csv",
  "application/vnd.google-apps.presentation": "text/plain",
  "application/vnd.google-apps.drawing": "image/png",
};

const TEXT_MIME_PREFIXES = [
  "text/",
  "application/json",
  "application/xml",
  "application/javascript",
  "application/typescript",
  "application/x-yaml",
  "application/toml",
  "application/x-sh",
];

const ERROR_MESSAGES: Record<number, string> = {
  400: "Bad request — check your query parameters.",
  401: "Authentication expired. Re-run 'gdrive-mcp auth'.",
  403: "Insufficient permissions — check your OAuth scopes.",
  404: "Not found — the requested file or folder does not exist.",
  429: "Rate limit exceeded — try again in a moment.",
  500: "Google Drive server error — try again later.",
  503: "Google Drive service temporarily unavailable — try again later.",
};

export class DriveAPIError extends Error {
  statusCode: number | undefined;
  constructor(message: string, statusCode?: number) {
    super(message);
    this.name = "DriveAPIError";
    this.statusCode = statusCode;
  }
}

export interface FileSummary {
  id: string;
  name: string;
  mimeType: string;
  size?: string;
  modifiedTime?: string;
  createdTime?: string;
  webViewLink?: string;
  parents?: string[];
  owners?: Array<{ displayName: string; emailAddress: string }>;
  description?: string;
  starred?: boolean;
  trashed?: boolean;
  shortcutTarget?: { id: string; mimeType: string };
}

function formatFile(file: drive_v3.Schema$File): FileSummary {
  const summary: FileSummary = {
    id: file.id!,
    name: file.name!,
    mimeType: file.mimeType!,
    size: file.size ?? undefined,
    modifiedTime: file.modifiedTime ?? undefined,
    createdTime: file.createdTime ?? undefined,
    webViewLink: file.webViewLink ?? undefined,
    parents: file.parents ?? undefined,
    owners: file.owners?.map((o) => ({
      displayName: o.displayName!,
      emailAddress: o.emailAddress!,
    })),
    description: file.description ?? undefined,
    starred: file.starred ?? undefined,
    trashed: file.trashed ?? undefined,
  };
  if (file.shortcutDetails?.targetId) {
    summary.shortcutTarget = {
      id: file.shortcutDetails.targetId,
      mimeType: file.shortcutDetails.targetMimeType!,
    };
  }
  return summary;
}

function isTextMime(mimeType: string): boolean {
  return TEXT_MIME_PREFIXES.some((prefix) => mimeType.startsWith(prefix));
}

const DRIVE_QUERY_PATTERN =
  /\b(fullText|name|mimeType|modifiedTime|createdTime|trashed|starred|parents|owners|writers|readers|sharedWithMe)\s*(contains|=|!=|<|>|<=|>=|\b(in|has)\b)/;

export function buildSearchQuery(userQuery: string): string {
  const isDriveQuery = DRIVE_QUERY_PATTERN.test(userQuery);
  const q = isDriveQuery
    ? userQuery
    : `fullText contains '${userQuery.replace(/\\/g, "\\\\").replace(/'/g, "\\'")}'`;
  if (/\btrashed\b/i.test(q)) return q;
  const wrapped = isDriveQuery && /\bor\b/i.test(q) ? `(${q})` : q;
  return `${wrapped} and trashed = false`;
}

export function handleApiError(
  err: unknown,
  serviceLabel: string = "Google Drive",
): never {
  if (err instanceof GaxiosError) {
    const status = err.response?.status;
    const detail = extractApiErrorDetail(err);
    const baseMessage =
      status && ERROR_MESSAGES[status]
        ? ERROR_MESSAGES[status]
        : `${serviceLabel} API error: ${err.message}`;
    const message =
      detail && !baseMessage.includes(detail)
        ? `${baseMessage} Google says: ${detail}`
        : baseMessage;
    throw new DriveAPIError(message, status);
  }
  throw err;
}

function extractApiErrorDetail(err: GaxiosError): string | undefined {
  const responseData = err.response?.data;
  if (typeof responseData === "string" && responseData.trim().length > 0) {
    return responseData.trim();
  }
  if (!responseData || typeof responseData !== "object") {
    return undefined;
  }

  const data = responseData as {
    error?: { message?: unknown; errors?: Array<{ message?: unknown }> };
    error_description?: unknown;
  };
  if (typeof data.error?.message === "string" && data.error.message.trim().length > 0) {
    return data.error.message.trim();
  }
  const nestedMessage = data.error?.errors?.find(
    (entry) => typeof entry.message === "string" && entry.message.trim().length > 0,
  )?.message;
  if (typeof nestedMessage === "string") {
    return nestedMessage.trim();
  }
  if (typeof data.error_description === "string" && data.error_description.trim().length > 0) {
    return data.error_description.trim();
  }
  return undefined;
}

function isExportTooLarge(err: unknown): boolean {
  if (!(err instanceof GaxiosError)) return false;
  // Gaxios can return the error body as a string for streaming requests.
  return /exportSizeLimitExceeded|too large for export/i.test(
    `${err.message} ${extractApiErrorDetail(err) ?? ""}`,
  );
}

export class DriveClient {
  private drive: drive_v3.Drive;

  constructor(auth: OAuth2Client) {
    this.drive = google.drive({ version: "v3", auth });
  }

  async search(
    query: string,
    maxResults: number = 20,
    pageToken?: string,
  ): Promise<{ files: FileSummary[]; nextPageToken?: string }> {
    try {
      const res = await this.drive.files.list({
        q: buildSearchQuery(query),
        pageSize: maxResults,
        pageToken: pageToken,
        fields: LIST_FIELDS,
        supportsAllDrives: true,
        includeItemsFromAllDrives: true,
      });
      return {
        files: (res.data.files ?? []).map(formatFile),
        nextPageToken: res.data.nextPageToken ?? undefined,
      };
    } catch (err) {
      handleApiError(err);
    }
  }

  async getFile(fileId: string): Promise<FileSummary> {
    try {
      const res = await this.drive.files.get({
        fileId,
        fields: FILE_FIELDS,
        supportsAllDrives: true,
      });
      return formatFile(res.data);
    } catch (err) {
      handleApiError(err);
    }
  }

  async readFile(
    fileId: string,
    maxChars: number = 100_000,
  ): Promise<{ content: string; mimeType: string; truncated: boolean }> {
    const meta = await this.getFile(fileId);

    if (meta.mimeType === "application/vnd.google-apps.shortcut") {
      if (!meta.shortcutTarget) {
        throw new DriveAPIError(
          "Shortcut target not available. Use gdrive_get_file for metadata.",
        );
      }
      return this.readFile(meta.shortcutTarget.id, maxChars);
    }

    const exportMime = GOOGLE_EXPORT_MAP[meta.mimeType];

    if (exportMime) {
      return this.exportGoogleFile(fileId, exportMime, maxChars, meta.mimeType);
    }

    if (isTextMime(meta.mimeType)) {
      return this.downloadTextFile(fileId, meta.mimeType, maxChars);
    }

    if (meta.mimeType === "application/vnd.google-apps.folder") {
      throw new DriveAPIError("Use gdrive_list_files to inspect the contents of a folder.");
    }
    if (meta.mimeType.startsWith("application/vnd.google-apps.")) {
      throw new DriveAPIError(`Unsupported Google Workspace type (${meta.mimeType}). Use gdrive_get_file for metadata.`);
    }

    throw new DriveAPIError(
      `Cannot read binary file (${meta.mimeType}). ` +
        "Use gdrive_download_file to save it locally or gdrive_get_file for metadata." +
        (meta.webViewLink ? ` Open in browser: ${meta.webViewLink}` : ""),
    );
  }

  async downloadFile(fileId: string, options: DownloadOptions = {}) {
    const { signal } = options;
    try {
      const visited = new Set<string>();
      let file: drive_v3.Schema$File;
      while (true) {
        signal?.throwIfAborted();
        if (visited.has(fileId)) throw new DriveAPIError("Circular Drive shortcut.");
        visited.add(fileId);
        const response = await this.drive.files.get(
          { fileId, fields: DOWNLOAD_FIELDS, supportsAllDrives: true },
          { signal },
        );
        file = response.data;
        if (file.mimeType !== "application/vnd.google-apps.shortcut") break;
        const target = file.shortcutDetails?.targetId;
        if (!target) throw new DriveAPIError("Shortcut target not available.");
        fileId = target;
      }

      if (!file.name || !file.mimeType) {
        throw new DriveAPIError("Drive did not return the file name and MIME type.");
      }
      if (file.mimeType === "application/vnd.google-apps.folder") {
        throw new DriveAPIError("Cannot download a folder. Use gdrive_list_files to select a file.");
      }
      const format = DOWNLOAD_EXPORTS[file.mimeType];
      if (!format && file.mimeType.startsWith("application/vnd.google-apps.")) {
        throw new DriveAPIError(`Unsupported Google Workspace download type (${file.mimeType}).`);
      }
      if (file.capabilities?.canDownload === false) {
        throw new DriveAPIError("Google Drive does not allow this account to download the file.", 403);
      }

      const mimeType = format?.mimeType ?? file.mimeType;
      const streamOptions = { responseType: "stream" as const, signal };
      const saved = await saveDownload(
        {
          name: file.name,
          extension: format?.extension,
          // Workspace metadata describes the native document, not its exported bytes.
          size: format ? undefined : file.size,
          sha256Checksum: format ? undefined : file.sha256Checksum,
          openStream: async () => {
            const response = format
              ? await this.drive.files.export({ fileId, mimeType }, streamOptions)
              : await this.drive.files.get(
                  { fileId, alt: "media", supportsAllDrives: true },
                  streamOptions,
                );
            return response.data;
          },
        },
        options,
      );
      return { fileId, mimeType, ...saved };
    } catch (err) {
      if (isExportTooLarge(err)) {
        throw new DriveAPIError("Google Drive limits Workspace exports to 10 MB.");
      }
      handleApiError(err);
    }
  }

  async listFiles(
    folderId: string = "root",
    maxResults: number = 50,
    pageToken?: string,
    orderBy: string = "modifiedTime desc",
  ): Promise<{ files: FileSummary[]; nextPageToken?: string }> {
    try {
      const res = await this.drive.files.list({
        q: `'${folderId}' in parents and trashed = false`,
        pageSize: maxResults,
        pageToken: pageToken,
        orderBy,
        fields: LIST_FIELDS,
        supportsAllDrives: true,
        includeItemsFromAllDrives: true,
      });
      return {
        files: (res.data.files ?? []).map(formatFile),
        nextPageToken: res.data.nextPageToken ?? undefined,
      };
    } catch (err) {
      handleApiError(err);
    }
  }

  private async exportGoogleFile(
    fileId: string,
    exportMime: string,
    maxChars: number,
    sourceMime: string,
  ): Promise<{ content: string; mimeType: string; truncated: boolean }> {
    try {
      const res = await this.drive.files.export({
        fileId,
        mimeType: exportMime,
      });

      if (exportMime === "image/png") {
        return {
          content: `[Drawing exported as PNG — binary content not shown. Use gdrive_download_file to save it locally.]`,
          mimeType: exportMime,
          truncated: false,
        };
      }

      let text = typeof res.data === "string" ? res.data : String(res.data);
      let truncated = false;

      if (sourceMime === "application/vnd.google-apps.spreadsheet") {
        text = `[Note: CSV export contains the first sheet only.]\n\n${text}`;
      }

      if (text.length > maxChars) {
        text = text.slice(0, maxChars) + "\n[truncated]";
        truncated = true;
      }

      return { content: text, mimeType: exportMime, truncated };
    } catch (err) {
      if (isExportTooLarge(err)) {
        throw new DriveAPIError(
          "File too large for export (Google limits exports to 10 MB). " +
            "Use gdrive_get_file for metadata and open in browser.",
        );
      }
      handleApiError(err);
    }
  }

  private async downloadTextFile(
    fileId: string,
    mimeType: string,
    maxChars: number,
  ): Promise<{ content: string; mimeType: string; truncated: boolean }> {
    try {
      const res = await this.drive.files.get(
        { fileId, alt: "media", supportsAllDrives: true },
        { responseType: "text" },
      );

      let text = typeof res.data === "string" ? res.data : String(res.data);
      let truncated = false;

      if (text.length > maxChars) {
        text = text.slice(0, maxChars) + "\n[truncated]";
        truncated = true;
      }

      return { content: text, mimeType, truncated };
    } catch (err) {
      handleApiError(err);
    }
  }
}
