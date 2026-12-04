import { readdirSync, realpathSync } from "node:fs";
import { readFile } from "node:fs/promises";
import { isAbsolute, relative, resolve, sep } from "node:path";
import { WASI } from "node:wasi";

const workspace = realpathSync(process.cwd());
const wasi = new WASI({
  version: "preview1",
  args: ["tssae-engine", ...process.argv.slice(2)],
  preopens: { "/fixture": workspace },
  returnOnExit: true,
});
const imports = wasi.getImportObject();
const native = imports.wasi_snapshot_preview1;

// Node's uvwasi returns ENOSYS for fd_readdir on Windows. Keep the native
// descriptor table and fall back to Node directory reads for that call only.
const errno = {
  success: 0,
  badf: 8,
  fault: 21,
  io: 29,
  nosys: 52,
  notcapable: 76,
};
const filesystemErrno = { EACCES: 2, ENOENT: 44, ENOTDIR: 54, EPERM: 63 };
const readDirRight = 1n << 14n;
const direntSize = 24;
const directories = new Map([[3, workspace]]);
const decoder = new TextDecoder("utf-8", { fatal: true });
let instance;

function withinWorkspace(path) {
  const suffix = relative(workspace, path);
  return (
    suffix !== ".." && !suffix.startsWith(".." + sep) && !isAbsolute(suffix)
  );
}

function direntType(entry) {
  if (entry.isDirectory()) return 3;
  if (entry.isFile()) return 4;
  if (entry.isSymbolicLink()) return 7;
  if (entry.isCharacterDevice()) return 2;
  if (entry.isBlockDevice()) return 1;
  if (entry.isSocket()) return 6;
  return 0;
}

imports.wasi_snapshot_preview1 = {
  ...native,
  path_open(...args) {
    const status = native.path_open(...args);
    const [base, , pathStart, length, , rights, , , descriptorOut] = args;
    const parent = directories.get(base);
    if (
      status === errno.success &&
      parent !== undefined &&
      rights & readDirRight
    ) {
      const memory = instance.exports.memory.buffer;
      try {
        const requested = decoder.decode(
          new Uint8Array(memory, pathStart >>> 0, length >>> 0),
        );
        const directory = resolve(parent, requested);
        if (withinWorkspace(directory)) {
          const fd = new DataView(memory).getUint32(descriptorOut >>> 0, true);
          directories.set(fd, directory);
        }
      } catch {
        // The native open result is authoritative if we cannot track its path.
      }
    }
    return status;
  },
  fd_close(fd) {
    const status = native.fd_close(fd);
    if (status === errno.success) directories.delete(fd);
    return status;
  },
  fd_renumber(source, destination) {
    const status = native.fd_renumber(source, destination);
    if (status === errno.success && source !== destination) {
      const directory = directories.get(source);
      directories.delete(source);
      directories.delete(destination);
      if (directory !== undefined) directories.set(destination, directory);
    }
    return status;
  },
  fd_fdstat_set_rights(fd, rights, inheriting) {
    const status = native.fd_fdstat_set_rights(fd, rights, inheriting);
    if (status === errno.success && !(rights & readDirRight))
      directories.delete(fd);
    return status;
  },
  fd_readdir(fd, bufferStart, length, cookie, sizeOut) {
    const status = native.fd_readdir(fd, bufferStart, length, cookie, sizeOut);
    if (status !== errno.nosys) return status;

    const directory = directories.get(fd);
    if (directory === undefined) return errno.badf;

    let entries;
    try {
      const target = realpathSync(directory);
      if (!withinWorkspace(target)) return errno.notcapable;
      entries = readdirSync(target, { withFileTypes: true });
    } catch (error) {
      return filesystemErrno[error.code] ?? errno.io;
    }

    const memory = instance.exports.memory.buffer;
    const start = bufferStart >>> 0;
    const capacity = length >>> 0;
    const output = sizeOut >>> 0;
    if (start + capacity > memory.byteLength || output + 4 > memory.byteLength)
      return errno.fault;

    // A preview1 dirent contains the next entry cookie, inode, UTF-8 name
    // length and file type. As in uvwasi, the inode is unavailable from Dirent.
    const view = new DataView(memory);
    const buffer = new Uint8Array(memory, start, capacity);
    const header = new Uint8Array(direntSize);
    const fields = new DataView(header.buffer);
    const first = Number(BigInt.asUintN(64, cookie));
    let written = 0;
    for (
      let index = first;
      index < entries.length && written < capacity;
      index++
    ) {
      const entry = entries[index];
      const name = Buffer.from(entry.name, "utf8");
      fields.setBigUint64(0, BigInt(index + 1), true);
      fields.setUint32(16, name.length, true);
      fields.setUint8(20, direntType(entry));

      const headerBytes = Math.min(direntSize, capacity - written);
      buffer.set(header.subarray(0, headerBytes), written);
      written += headerBytes;
      const nameBytes = Math.min(name.length, capacity - written);
      buffer.set(name.subarray(0, nameBytes), written);
      written += nameBytes;
    }
    view.setUint32(output, written, true);
    return errno.success;
  },
};

const module = await WebAssembly.compile(
  await readFile(new URL("./engine.wasm", import.meta.url)),
);
instance = await WebAssembly.instantiate(module, imports);
process.exitCode = wasi.start(instance);
