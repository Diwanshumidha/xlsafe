import fs from "node:fs";
import zlib from "node:zlib";
import { Readable } from "node:stream";
import { UserError } from "./fsguard.js";

/**
 * Minimal zip reader/writer for .xlsx files, on Node's native zlib.
 *
 * JSZip inflates and deflates in JavaScript; for a 130 MB sheet that is seconds each way.
 * This reads the central directory, inflates entries natively (whole or as a stream), and
 * when saving copies every unchanged entry's compressed bytes as they are, so only replaced
 * entries are compressed again. Zip64 archives (over 4 GB) are not supported.
 */

export interface ZipEntry {
  name: string;
  method: number; // 0 stored, 8 deflate
  crc: number;
  compressedSize: number;
  size: number;
  /** Raw central-directory record (patched on save). */
  central: Buffer;
  localOffset: number;
}

const SIG_EOCD = 0x06054b50,
  SIG_CENTRAL = 0x02014b50,
  SIG_LOCAL = 0x04034b50;

export class ZipFile {
  private replaced = new Map<string, Buffer>();
  private constructor(
    readonly buf: Buffer,
    readonly entries: ZipEntry[],
    private comment: Buffer,
  ) {}

  static async open(file: string): Promise<ZipFile> {
    return ZipFile.fromBuffer(await fs.promises.readFile(file));
  }

  static fromBuffer(buf: Buffer): ZipFile {
    const bad = () => new UserError("This file couldn't be opened as an .xlsx workbook.");
    let eocd = -1;
    for (let i = buf.length - 22; i >= Math.max(0, buf.length - 22 - 65535); i--) {
      if (buf.readUInt32LE(i) === SIG_EOCD) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) throw bad();
    const count = buf.readUInt16LE(eocd + 10);
    const cdSize = buf.readUInt32LE(eocd + 12);
    const cdOffset = buf.readUInt32LE(eocd + 16);
    if (count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
      throw new UserError("This workbook is stored in a format (zip64) XLSafe's fast tools don't support.");
    }
    const entries: ZipEntry[] = [];
    let p = cdOffset;
    for (let i = 0; i < count; i++) {
      if (p + 46 > buf.length || buf.readUInt32LE(p) !== SIG_CENTRAL) throw bad();
      const nameLen = buf.readUInt16LE(p + 28),
        extraLen = buf.readUInt16LE(p + 30),
        commentLen = buf.readUInt16LE(p + 32);
      const len = 46 + nameLen + extraLen + commentLen;
      const e: ZipEntry = {
        name: buf.toString("utf8", p + 46, p + 46 + nameLen),
        method: buf.readUInt16LE(p + 10),
        crc: buf.readUInt32LE(p + 16),
        compressedSize: buf.readUInt32LE(p + 20),
        size: buf.readUInt32LE(p + 24),
        central: Buffer.from(buf.subarray(p, p + len)),
        localOffset: buf.readUInt32LE(p + 42),
      };
      if (e.compressedSize === 0xffffffff || e.size === 0xffffffff || e.localOffset === 0xffffffff) {
        throw new UserError("This workbook is stored in a format (zip64) XLSafe's fast tools don't support.");
      }
      entries.push(e);
      p += len;
    }
    return new ZipFile(buf, entries, Buffer.from(buf.subarray(eocd + 22, eocd + 22 + buf.readUInt16LE(eocd + 20))));
  }

  entry(name: string): ZipEntry | undefined {
    return this.entries.find((e) => e.name === name);
  }

  has(name: string): boolean {
    return this.replaced.has(name) || !!this.entry(name);
  }

  private raw(e: ZipEntry): Buffer {
    const lp = e.localOffset;
    if (this.buf.readUInt32LE(lp) !== SIG_LOCAL) throw new UserError("This workbook's zip structure is damaged.");
    const start = lp + 30 + this.buf.readUInt16LE(lp + 26) + this.buf.readUInt16LE(lp + 28);
    return this.buf.subarray(start, start + e.compressedSize);
  }

  /** Whole entry, decompressed. */
  read(name: string): Buffer | null {
    const r = this.replaced.get(name);
    if (r) return r;
    const e = this.entry(name);
    if (!e) return null;
    if (e.method === 0) return this.raw(e);
    if (e.method === 8) return zlib.inflateRawSync(this.raw(e));
    throw new UserError(`This workbook uses a compression method (${e.method}) XLSafe doesn't support.`);
  }

  text(name: string): string | null {
    return this.read(name)?.toString("utf8") ?? null;
  }

  /** Entry as a stream of decompressed chunks (low memory for very large sheets). */
  stream(name: string): AsyncIterable<Buffer> {
    const r = this.replaced.get(name);
    if (r) return Readable.from([r]);
    const e = this.entry(name);
    if (!e) throw new UserError(`Missing part '${name}' in the workbook.`);
    const raw = this.raw(e);
    if (e.method === 0) return Readable.from([raw]);
    if (e.method !== 8) throw new UserError(`This workbook uses a compression method (${e.method}) XLSafe doesn't support.`);
    const inflate = zlib.createInflateRaw({ chunkSize: 1 << 20 });
    inflate.end(raw);
    return inflate;
  }

  replace(name: string, data: string | Buffer): void {
    if (!this.entry(name)) throw new UserError(`Missing part '${name}' in the workbook.`);
    this.replaced.set(name, typeof data === "string" ? Buffer.from(data, "utf8") : data);
  }

  /** Write the archive: unchanged entries byte for byte, replaced ones deflated natively. Atomic. */
  async save(file: string): Promise<void> {
    const out: Buffer[] = [];
    const centrals: Buffer[] = [];
    let offset = 0;
    for (const e of this.entries) {
      const lp = e.localOffset;
      const localLen = 30 + this.buf.readUInt16LE(lp + 26) + this.buf.readUInt16LE(lp + 28);
      const local = Buffer.from(this.buf.subarray(lp, lp + localLen));
      const central = Buffer.from(e.central);
      let data: Buffer,
        crc = e.crc,
        size = e.size,
        method = e.method;
      const r = this.replaced.get(e.name);
      if (r) {
        data = zlib.deflateRawSync(r, { level: 6 });
        crc = crc32(r);
        size = r.length;
        method = 8;
      } else {
        data = this.raw(e);
      }
      // Sizes and CRC go in the headers, so no data descriptor (flag bit 3) is needed.
      for (const [b, flagsAt, methodAt, crcAt] of [
        [local, 6, 8, 14],
        [central, 8, 10, 16],
      ] as const) {
        b.writeUInt16LE(b.readUInt16LE(flagsAt) & ~0x0008, flagsAt);
        b.writeUInt16LE(method, methodAt);
        b.writeUInt32LE(crc >>> 0, crcAt);
        b.writeUInt32LE(data.length, crcAt + 4);
        b.writeUInt32LE(size, crcAt + 8);
      }
      central.writeUInt32LE(offset, 42);
      out.push(local, data);
      centrals.push(central);
      offset += local.length + data.length;
      if (offset > 0xfffffff0) throw new UserError("The workbook would be larger than 4 GB, which XLSafe's fast tools don't support.");
    }
    const cd = Buffer.concat(centrals);
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(SIG_EOCD, 0);
    eocd.writeUInt16LE(this.entries.length, 8);
    eocd.writeUInt16LE(this.entries.length, 10);
    eocd.writeUInt32LE(cd.length, 12);
    eocd.writeUInt32LE(offset, 16);
    eocd.writeUInt16LE(this.comment.length, 20);
    const tmp = file + ".xlsafe-tmp";
    const fh = await fs.promises.open(tmp, "w");
    try {
      for (const b of [...out, cd, eocd, this.comment]) await fh.write(b);
      await fh.sync();
    } finally {
      await fh.close();
    }
    await fs.promises.rename(tmp, file);
  }
}

let table: Int32Array | null = null;
export function crc32(buf: Buffer): number {
  const native = (zlib as unknown as { crc32?: (b: Buffer) => number }).crc32;
  if (native) return native(buf) >>> 0;
  if (!table) {
    table = new Int32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      table[n] = c;
    }
  }
  let c = -1;
  for (let i = 0; i < buf.length; i++) c = table[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}
