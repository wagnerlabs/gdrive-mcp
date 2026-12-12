import { createHash, randomUUID } from "node:crypto";
import { link, lstat, mkdir, open, unlink } from "node:fs/promises";
import { homedir } from "node:os";
import { isAbsolute, join, win32 } from "node:path";
import type { Readable } from "node:stream";
import { pipeline } from "node:stream/promises";

export interface DownloadOptions {
  filename?: string;
  signal?: AbortSignal;
  onProgress?: (bytesWritten: number, totalBytes?: number) => void | Promise<void>;
}

interface DownloadSource {
  name: string;
  extension?: string;
  size?: string | null;
  sha256Checksum?: string | null;
  openStream: () => Promise<Readable>;
}

function downloadName(filename: string, extension?: string): string {
  // Drive permits slashes in file titles. Neither titles nor overrides are paths.
  if (
    !filename.trim() || filename === "." || filename === ".." ||
    /[\\/\x00-\x1f\x7f]/.test(filename) || win32.parse(filename).root
  ) {
    throw new Error("Invalid download filename. Provide a single filename without a directory.");
  }
  return extension && !filename.toLowerCase().endsWith(extension)
    ? filename + extension
    : filename;
}

export async function saveDownload(
  source: DownloadSource,
  { filename, signal, onProgress }: DownloadOptions,
): Promise<{ path: string; bytesWritten: number }> {
  signal?.throwIfAborted();
  const directory = process.env.GDRIVE_DOWNLOAD_DIR ?? join(homedir(), "Downloads");
  if (!isAbsolute(directory)) {
    throw new Error("GDRIVE_DOWNLOAD_DIR must be an absolute directory path.");
  }
  const path = join(directory, downloadName(filename ?? source.name, source.extension));
  const conflict = () => new Error(`File already exists at ${path}. Choose a different filename.`);
  await mkdir(directory, { recursive: true, mode: 0o700 });
  // Avoid transferring a large file when the destination is already occupied.
  const existing = await lstat(path).catch((err: NodeJS.ErrnoException) => {
    if (err.code !== "ENOENT") throw err;
  });
  if (existing) throw conflict();

  const expectedSize = source.size == null ? undefined : Number(source.size);
  const hash = source.sha256Checksum ? createHash("sha256") : undefined;
  let bytesWritten = 0;
  let lastProgress = 0;
  let nextUpdate = 0;

  async function* measure(chunks: AsyncIterable<Buffer>) {
    for await (const chunk of chunks) {
      hash?.update(chunk);
      bytesWritten += chunk.length;
      yield chunk;
      if (onProgress && bytesWritten > lastProgress && Date.now() >= nextUpdate) {
        await onProgress(bytesWritten, expectedSize);
        lastProgress = bytesWritten;
        nextUpdate = Date.now() + 1000;
      }
    }
  }

  const temporary = join(directory, `.gdrive-${randomUUID()}.part`);
  const handle = await open(temporary, "wx", 0o600);
  try {
    signal?.throwIfAborted();
    const stream = await source.openStream();
    await pipeline(stream, measure, handle.createWriteStream(), { signal });
    if (expectedSize !== undefined && bytesWritten !== expectedSize) {
      throw new Error(`Download size mismatch. Expected ${expectedSize} bytes, received ${bytesWritten}.`);
    }
    if (hash && hash.digest("hex") !== source.sha256Checksum?.toLowerCase()) {
      throw new Error("Download SHA-256 checksum mismatch. Try downloading the file again.");
    }
    if (onProgress && bytesWritten > lastProgress) {
      await onProgress(bytesWritten, expectedSize);
    }
    signal?.throwIfAborted();
    // Linking within the same directory publishes only complete files and never
    // replaces an entry created after the initial check, including a symlink.
    try {
      await link(temporary, path);
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === "EEXIST") throw conflict();
      throw err;
    }
    return { path, bytesWritten };
  } finally {
    try {
      await handle.close();
    } finally {
      await unlink(temporary);
    }
  }
}
