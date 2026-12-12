import { createHash } from "node:crypto";
import { mkdtemp, readFile, readdir, rm, stat, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Readable } from "node:stream";
import { GaxiosError } from "gaxios";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { drive_v3 } from "googleapis";
import { DriveClient } from "../src/client.js";

let root: string;
beforeEach(async () => {
  root = await mkdtemp(join(tmpdir(), "gdrive-download-"));
  vi.stubEnv("GDRIVE_DOWNLOAD_DIR", root);
});

afterEach(async () => {
  vi.unstubAllEnvs();
  await rm(root, { recursive: true, force: true });
});

function clientFor(files: drive_v3.Schema$File[], media: Readable = Readable.from([])) {
  const drive = {
    files: {
      get: vi.fn(async (params: drive_v3.Params$Resource$Files$Get) => {
        if (params.alt === "media") return { data: media };
        const file = files.shift();
        if (!file) throw new Error("unexpected metadata request");
        return { data: file };
      }),
      export: vi.fn(async () => ({ data: media })),
    },
  };
  const client = new DriveClient({} as any);
  (client as any).drive = drive;
  return { client, drive };
}

function chunks(...parts: string[]) {
  return Readable.from(parts.map(part => Buffer.from(part)));
}

describe("DriveClient.downloadFile", () => {
  it("writes exact bytes from a multi-chunk media stream and reports progress", async () => {
    const parts = [Buffer.from([0, 1, 255]), Buffer.from("MP4\0"), Buffer.from([9, 8, 7])];
    const bytes = Buffer.concat(parts);
    const { client, drive } = clientFor([{
      id: "vid", name: "clip.mp4", mimeType: "video/mp4", size: String(bytes.length),
      sha256Checksum: createHash("sha256").update(bytes).digest("hex"),
    }], Readable.from(parts));
    const onProgress = vi.fn();
    const result = await client.downloadFile("vid", { onProgress });
    expect(result).toEqual({
      fileId: "vid", path: join(root, "clip.mp4"), mimeType: "video/mp4", bytesWritten: bytes.length,
    });
    expect(await readFile(result.path)).toEqual(bytes);
    expect((await stat(result.path)).mode & 0o777).toBe(0o600);
    expect(onProgress).toHaveBeenLastCalledWith(bytes.length, bytes.length);
    expect(drive.files.get).toHaveBeenCalledWith(
      { fileId: "vid", supportsAllDrives: true, alt: "media" },
      expect.objectContaining({ responseType: "stream" }),
    );
  });

  it("uses the requested filename and creates a missing downloads directory", async () => {
    vi.stubEnv("GDRIVE_DOWNLOAD_DIR", join(root, "new"));
    const { client } = clientFor([{ id: "f", name: "original.txt", mimeType: "text/plain" }], chunks("ok"));
    const result = await client.downloadFile("f", { filename: "chosen.bin" });
    expect(result.path).toBe(join(root, "new", "chosen.bin"));
    expect(await readFile(result.path, "utf8")).toBe("ok");
  });

  it("streams an uploaded video beyond the Workspace export limit", async () => {
    const block = Buffer.alloc(1024 * 1024, 0xab);
    function* blocks() {
      for (let i = 0; i < 12; i++) yield block;
    }
    const { client } = clientFor([
      { id: "video", name: "film.mp4", mimeType: "video/mp4" },
    ], Readable.from(blocks()));
    const result = await client.downloadFile("video");
    expect((await stat(result.path)).size).toBe(12 * block.length);
  });

  it.each([
    ["application/vnd.google-apps.folder", true, /folder/i],
    ["application/vnd.google-apps.form", true, /unsupported/i],
    ["application/octet-stream", false, /allow/i],
  ] as const)("rejects unavailable %s before requesting bytes", async (mimeType, canDownload, message) => {
    const { client, drive } = clientFor([{ id: "f", name: "test", mimeType, capabilities: { canDownload } }]);
    await expect(client.downloadFile("f")).rejects.toThrow(message);
    expect(drive.files.get).toHaveBeenCalledTimes(1);
    expect(drive.files.export).not.toHaveBeenCalled();
    expect(await readdir(root)).toEqual([]);
  });

  it("resolves shortcuts to their target and detects missing and cyclic targets", async () => {
    const { client } = clientFor([
      { id: "shortcut", name: "alias", mimeType: "application/vnd.google-apps.shortcut", shortcutDetails: { targetId: "target" } },
      { id: "target", name: "target.bin", mimeType: "application/octet-stream" },
    ], chunks("target"));
    expect(await client.downloadFile("shortcut")).toMatchObject({
      fileId: "target", path: join(root, "target.bin"),
    });

    const { client: missing } = clientFor([
      { id: "s", name: "alias", mimeType: "application/vnd.google-apps.shortcut" },
    ]);
    await expect(missing.downloadFile("s")).rejects.toThrow(/shortcut target/i);

    const { client: cycle } = clientFor([
      { id: "a", name: "a", mimeType: "application/vnd.google-apps.shortcut", shortcutDetails: { targetId: "b" } },
      { id: "b", name: "b", mimeType: "application/vnd.google-apps.shortcut", shortcutDetails: { targetId: "a" } },
    ]);
    await expect(cycle.downloadFile("a")).rejects.toThrow(/circular/i);
  });

  it.each([
    ["document", "docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document"],
    ["spreadsheet", "xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"],
    ["presentation", "pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation"],
    ["drawing", "png", "image/png"],
  ])("exports %s as %s without using native size or checksum", async (type, ext, mimeType) => {
    const { client, drive } = clientFor([{
      id: "native", name: "Project", mimeType: "application/vnd.google-apps." + type,
      size: "999", sha256Checksum: "native",
    }], chunks("exported"));
    const result = await client.downloadFile("native");
    expect(result).toMatchObject({ path: join(root, "Project." + ext), mimeType, bytesWritten: 8 });
    expect(await readFile(result.path, "utf8")).toBe("exported");
    expect(drive.files.export).toHaveBeenCalledWith(
      { fileId: "native", mimeType },
      expect.objectContaining({ responseType: "stream" }),
    );
  });

  it.each([["Report", "Report.docx"], ["Report.DOCX", "Report.DOCX"]])(
    "adds the export extension to %s only if needed", async (filename, expected) => {
      const { client } = clientFor([{
        id: "doc", name: "Original", mimeType: "application/vnd.google-apps.document",
      }], chunks("bytes"));
      expect((await client.downloadFile("doc", { filename })).path).toBe(join(root, expected));
    },
  );

  it("explains the Workspace export size limit and leaves no partial file", async () => {
    const { client, drive } = clientFor([{
      id: "doc", name: "Oversized", mimeType: "application/vnd.google-apps.document",
    }]);
    const url = "https://www.googleapis.com/drive/v3/files/doc/export";
    drive.files.export.mockRejectedValueOnce(new GaxiosError("Forbidden", { url }, {
      config: { url }, request: { responseURL: url }, status: 403, statusText: "Forbidden", headers: {},
      data: JSON.stringify({ error: { errors: [{ reason: "exportSizeLimitExceeded" }] } }),
    }));
    await expect(client.downloadFile("doc")).rejects.toThrow(/10 MB/);
    expect(await readdir(root)).toEqual([]);
  });

  const file = { id: "f", name: "test.bin", mimeType: "application/octet-stream" };

  it("saves an empty file", async () => {
    const { client } = clientFor([{ ...file, size: "0" }]);
    const result = await client.downloadFile("f");
    expect(result.bytesWritten).toBe(0);
    expect((await stat(result.path)).size).toBe(0);
  });

  it.each(["../escape", "sub/file", "sub\\file", "/absolute", ".", "..", "", "  ", "bad\0name"])(
    "rejects unsafe explicit filename %j", async (filename) => {
      const { client } = clientFor([file]);
      await expect(client.downloadFile("f", { filename })).rejects.toThrow(/filename/i);
      expect(await readdir(root)).toEqual([]);
    },
  );

  it("rejects a relative download directory", async () => {
    vi.stubEnv("GDRIVE_DOWNLOAD_DIR", "relative");
    const { client } = clientFor([file]);
    await expect(client.downloadFile("f")).rejects.toThrow(/absolute/i);
  });

  it("rejects a path supplied as the Drive name unless a safe override is provided", async () => {
    const unsafe = { ...file, name: "../bad.bin" };
    const { client } = clientFor([unsafe, unsafe], chunks("bytes"));
    await expect(client.downloadFile("f")).rejects.toThrow(/filename/i);
    await client.downloadFile("f", { filename: "safe.bin" });
    expect(await readdir(root)).toEqual(["safe.bin"]);
  });

  it("rejects existing files and dangling symlinks before starting the transfer", async () => {
    const taken = join(root, "taken.bin");
    await writeFile(taken, "keep");
    await symlink(join(root, "missing.bin"), join(root, "link.bin"));
    for (const filename of ["taken.bin", "link.bin"]) {
      const { client, drive } = clientFor([file], chunks("replacement"));
      await expect(client.downloadFile("f", { filename })).rejects.toThrow(/already exists/i);
      expect(drive.files.get).toHaveBeenCalledTimes(1);
    }
    expect(await readFile(taken, "utf8")).toBe("keep");
    expect((await readdir(root)).sort()).toEqual(["link.bin", "taken.bin"]);
  });

  it("never replaces a file created while a transfer is running", async () => {
    const { client } = clientFor([file], chunks("first", "second"));
    const path = join(root, file.name);
    const onProgress = async () => writeFile(path, "keep", { flag: "wx" });
    await expect(client.downloadFile("f", { onProgress: vi.fn().mockImplementationOnce(onProgress) }))
      .rejects.toThrow(/already exists/i);
    expect(await readFile(path, "utf8")).toBe("keep");
    expect(await readdir(root)).toEqual([file.name]);
  });

  it("allows only one concurrent download to the same name", async () => {
    const attempts = ["one", "two"].map(bytes => clientFor([file], chunks(bytes)).client.downloadFile("f"));
    const results = await Promise.allSettled(attempts);
    expect(results.filter(r => r.status === "fulfilled")).toHaveLength(1);
    expect(await readdir(root)).toEqual([file.name]);
    expect(["one", "two"]).toContain(await readFile(join(root, file.name), "utf8"));
  });

  it.each([
    [{ size: "99" }, /size mismatch/i],
    [{ sha256Checksum: "0".repeat(64) }, /checksum mismatch/i],
  ] as const)("removes partial files on integrity failure %j", async (expected, error) => {
    const { client } = clientFor([{ ...file, ...expected }], chunks("bytes"));
    await expect(client.downloadFile("f")).rejects.toThrow(error);
    expect(await readdir(root)).toEqual([]);
  });

  it("cleans up if the media request fails before streaming starts", async () => {
    const { client, drive } = clientFor([file]);
    drive.files.get.mockResolvedValueOnce({ data: file }).mockRejectedValueOnce(new Error("fetch failed"));
    await expect(client.downloadFile("f")).rejects.toThrow("fetch failed");
    expect(await readdir(root)).toEqual([]);
  });

  it("removes partial files after stream errors", async () => {
    async function* fail() {
      yield Buffer.from("partial");
      throw new Error("stream failure");
    }
    const { client } = clientFor([file], Readable.from(fail()));
    await expect(client.downloadFile("f")).rejects.toThrow("stream failure");
    expect(await readdir(root)).toEqual([]);
  });

  it("cancels a transfer in progress and removes partial files", async () => {
    const media = chunks("partial", "tail");
    const { client } = clientFor([file], media);
    const controller = new AbortController();
    const pending = client.downloadFile("f", {
      signal: controller.signal,
      onProgress: () => controller.abort(),
    });
    await expect(pending).rejects.toThrow(/abort/i);
    expect(media.destroyed).toBe(true);
    expect(await readdir(root)).toEqual([]);
  });
});
