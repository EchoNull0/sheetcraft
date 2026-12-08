// Minimal ZIP reader/writer with no dependencies.
// Uses the platform's CompressionStream("deflate-raw"), available in Node 18+ and modern browsers.

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

/** CRC-32 of data; pass the CRC so far to continue it over another chunk. */
export function crc32(data: Uint8Array, crc = 0): number {
  let c = (crc ^ 0xffffffff) >>> 0;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

async function pipe(data: Uint8Array, stream: CompressionStream | DecompressionStream): Promise<Uint8Array> {
  const writer = stream.writable.getWriter();
  // Errors surface through the reader below; keep these from becoming unhandled rejections.
  writer.write(data as unknown as BufferSource).catch(() => {});
  writer.close().catch(() => {});
  const chunks: Uint8Array[] = [];
  const reader = stream.readable.getReader();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
  }
  return concat(chunks);
}

export function concat(chunks: Uint8Array[]): Uint8Array {
  let len = 0;
  for (const c of chunks) len += c.length;
  const out = new Uint8Array(len);
  let off = 0;
  for (const c of chunks) {
    out.set(c, off);
    off += c.length;
  }
  return out;
}

export const deflateRaw = (d: Uint8Array) => pipe(d, new CompressionStream("deflate-raw"));
export const inflateRaw = (d: Uint8Array) => pipe(d, new DecompressionStream("deflate-raw"));

export interface ZipEntry {
  name: string;
  data: Uint8Array;
}

// Fixed timestamp (1980-01-01 00:00) so identical workbooks produce identical bytes.
const DOS_TIME = 0;
const DOS_DATE = (0 << 9) | (1 << 5) | 1;
const MAX32 = 0xffffffff;
const enc = new TextEncoder();

/** Where a ZipWriter puts its bytes. Writes are awaited in order, so a slow sink slows the writer. */
export interface ByteSink {
  write(chunk: Uint8Array): Promise<void> | void;
}

interface Central {
  name: Uint8Array;
  method: number;
  /** General purpose flags: UTF-8 names, plus bit 3 when sizes follow the data. */
  flags: number;
  crc: number;
  csize: number;
  usize: number;
  offset: number;
}

/**
 * A local file header. With zip64, the sizes live in a ZIP64 extra field (0xFFFFFFFF in the
 * header), which also tells readers that a data descriptor after the data has 8-byte sizes.
 */
function localHeader(c: Omit<Central, "offset">, zip64: boolean): Uint8Array {
  const extra = zip64 ? 20 : 0;
  const local = new Uint8Array(30 + c.name.length + extra);
  const lv = new DataView(local.buffer);
  lv.setUint32(0, 0x04034b50, true);
  lv.setUint16(4, zip64 ? 45 : 20, true);
  lv.setUint16(6, c.flags, true);
  lv.setUint16(8, c.method, true);
  lv.setUint16(10, DOS_TIME, true);
  lv.setUint16(12, DOS_DATE, true);
  lv.setUint32(14, c.crc, true);
  lv.setUint32(18, zip64 ? MAX32 : c.csize, true);
  lv.setUint32(22, zip64 ? MAX32 : c.usize, true);
  lv.setUint16(26, c.name.length, true);
  lv.setUint16(28, extra, true);
  local.set(c.name, 30);
  if (zip64) {
    const p = 30 + c.name.length;
    lv.setUint16(p, 0x0001, true);
    lv.setUint16(p + 2, 16, true);
    lv.setBigUint64(p + 4, BigInt(c.usize), true);
    lv.setBigUint64(p + 12, BigInt(c.csize), true);
  }
  return local;
}

/**
 * Writes a ZIP file front to back, so it can be sent while it is being made. Entries are added
 * whole (add) or streamed (entry); ZIP64 records are used where sizes or offsets pass 4 GiB.
 */
export class ZipWriter {
  private offset = 0;
  private readonly central: Central[] = [];
  private open = false;
  private done = false;
  constructor(
    private readonly sink: ByteSink,
    /**
     * Use ZIP64 records everywhere, even for small files. Needed for a streamed entry that may pass
     * 4 GiB, since whether it is ZIP64 has to be said before its data.
     */
    private readonly forceZip64 = false,
  ) {}

  /** Bytes written so far. */
  get size(): number {
    return this.offset;
  }

  private async out(b: Uint8Array) {
    this.offset += b.length;
    await this.sink.write(b);
  }

  private claim() {
    if (this.done) throw new Error("the ZIP file is already finished");
    if (this.open) throw new Error("finish the open ZIP entry first");
  }

  /** Add an entry whose data is all here. Stored instead of deflated when that is smaller. */
  async add(name: string, data: Uint8Array): Promise<void> {
    this.claim();
    this.open = true;
    try {
      const crc = crc32(data);
      let body = await deflateRaw(data);
      let method = 8;
      if (body.length >= data.length) {
        body = data;
        method = 0;
      }
      if (body.length >= MAX32 || data.length >= MAX32) throw new Error(`${name}: an entry of 4 GiB or more must be streamed`);
      const c: Central = { name: enc.encode(name), method, flags: 0x0800, crc, csize: body.length, usize: data.length, offset: this.offset };
      await this.out(localHeader(c, this.forceZip64));
      await this.out(body);
      this.central.push(c);
    } finally {
      this.open = false;
    }
  }

  /**
   * Start a deflated entry of unknown size. Write its data with the returned write(), then close();
   * nothing else can be added until then. The sizes and CRC follow the data (a data descriptor).
   */
  async entry(name: string): Promise<{ write(chunk: Uint8Array): Promise<void>; close(): Promise<void> }> {
    this.claim();
    this.open = true;
    const c: Central = { name: enc.encode(name), method: 8, flags: 0x0808, crc: 0, csize: 0, usize: 0, offset: this.offset };
    await this.out(localHeader(c, this.forceZip64));
    const cs = new CompressionStream("deflate-raw");
    const w = cs.writable.getWriter();
    const r = cs.readable.getReader();
    const pump = (async () => {
      for (;;) {
        const { done, value } = await r.read();
        if (done) return;
        c.csize += value.length;
        await this.out(value);
      }
    })();
    // If the sink fails, pending writes into the compressor must fail too instead of waiting forever.
    pump.catch((e) => w.abort(e).catch(() => {}));
    let closed = false;
    return {
      write: async (chunk: Uint8Array) => {
        if (closed) throw new Error(`${name}: entry already closed`);
        if (!chunk.length) return;
        c.crc = crc32(chunk, c.crc);
        c.usize += chunk.length;
        await w.write(chunk as unknown as BufferSource);
      },
      close: async () => {
        if (closed) throw new Error(`${name}: entry already closed`);
        closed = true;
        await w.close();
        await pump;
        // 8-byte sizes when the local header said ZIP64, or (as Java's zip writer does) when they
        // do not fit; readers that go by the central directory accept the latter, strict ones may not.
        const big = this.forceZip64 || c.csize >= MAX32 || c.usize >= MAX32;
        const dd = new Uint8Array(big ? 24 : 16);
        const dv = new DataView(dd.buffer);
        dv.setUint32(0, 0x08074b50, true);
        dv.setUint32(4, c.crc, true);
        if (big) {
          dv.setBigUint64(8, BigInt(c.csize), true);
          dv.setBigUint64(16, BigInt(c.usize), true);
        } else {
          dv.setUint32(8, c.csize, true);
          dv.setUint32(12, c.usize, true);
        }
        await this.out(dd);
        this.central.push(c);
        this.open = false;
      },
    };
  }

  /** Write the central directory. The ZIP file is complete after this. */
  async finish(): Promise<void> {
    this.claim();
    this.done = true;
    const force = this.forceZip64;
    const cdStart = this.offset;
    const parts: Uint8Array[] = [];
    for (const c of this.central) {
      // ZIP64 extra field: only the values that do not fit, in this order.
      const wide = [c.usize, c.csize, c.offset].filter((x) => force || x >= MAX32);
      const extra = wide.length ? 4 + 8 * wide.length : 0;
      const cen = new Uint8Array(46 + c.name.length + extra);
      const cv = new DataView(cen.buffer);
      const version = extra ? 45 : 20;
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, version, true);
      cv.setUint16(6, version, true);
      cv.setUint16(8, c.flags, true);
      cv.setUint16(10, c.method, true);
      cv.setUint16(12, DOS_TIME, true);
      cv.setUint16(14, DOS_DATE, true);
      cv.setUint32(16, c.crc, true);
      const clamp = (x: number) => (force || x >= MAX32 ? MAX32 : x);
      cv.setUint32(20, clamp(c.csize), true);
      cv.setUint32(24, clamp(c.usize), true);
      cv.setUint16(28, c.name.length, true);
      cv.setUint16(30, extra, true);
      cv.setUint32(42, clamp(c.offset), true);
      cen.set(c.name, 46);
      if (extra) {
        let p = 46 + c.name.length;
        cv.setUint16(p, 0x0001, true);
        cv.setUint16(p + 2, extra - 4, true);
        p += 4;
        for (const x of wide) {
          cv.setBigUint64(p, BigInt(x), true);
          p += 8;
        }
      }
      parts.push(cen);
    }
    const cd = concat(parts);
    await this.out(cd);
    const n = this.central.length;
    const zip64 = force || n >= 0xffff || cdStart >= MAX32 || cd.length >= MAX32;
    if (zip64) {
      const at = this.offset;
      const rec = new Uint8Array(56 + 20);
      const rv = new DataView(rec.buffer);
      rv.setUint32(0, 0x06064b50, true);
      rv.setBigUint64(4, 44n, true);
      rv.setUint16(12, 45, true);
      rv.setUint16(14, 45, true);
      rv.setBigUint64(24, BigInt(n), true);
      rv.setBigUint64(32, BigInt(n), true);
      rv.setBigUint64(40, BigInt(cd.length), true);
      rv.setBigUint64(48, BigInt(cdStart), true);
      // Locator
      rv.setUint32(56, 0x07064b50, true);
      rv.setBigUint64(64, BigInt(at), true);
      rv.setUint32(72, 1, true);
      await this.out(rec);
    }
    const end = new Uint8Array(22);
    const ev = new DataView(end.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, zip64 ? 0xffff : n, true);
    ev.setUint16(10, zip64 ? 0xffff : n, true);
    ev.setUint32(12, zip64 ? MAX32 : cd.length, true);
    ev.setUint32(16, zip64 ? MAX32 : cdStart, true);
    await this.out(end);
  }
}

export async function writeZip(entries: ZipEntry[]): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  const zip = new ZipWriter({ write: (c) => void chunks.push(c) });
  for (const e of entries) await zip.add(e.name, e.data);
  await zip.finish();
  return concat(chunks);
}

/** Bytes that can be read at any offset: a whole file in memory, a Blob, or a file handle. */
export interface ByteSource {
  readonly size: number;
  read(offset: number, length: number): Promise<Uint8Array>;
}

export function bytesSource(buf: Uint8Array): ByteSource {
  return { size: buf.length, read: async (o, n) => buf.subarray(o, Math.min(o + n, buf.length)) };
}

/** A Blob or File. In Node, `fs.openAsBlob(path)` reads a file this way without loading it. */
export function blobSource(blob: Blob): ByteSource {
  return { size: blob.size, read: async (o, n) => new Uint8Array(await blob.slice(o, o + n).arrayBuffer()) };
}

/** A file in a ZIP archive, from the central directory. */
export interface ZipFileInfo {
  name: string;
  method: number;
  crc: number;
  csize: number;
  usize: number;
  /** Offset of the local header. */
  offset: number;
}

/** The central directory: every entry, without reading their data. */
export async function readCentral(src: ByteSource): Promise<ZipFileInfo[]> {
  // The end record is 22 bytes plus a comment of up to 64 KiB; comments are rare, so look near the end first.
  let tail: Uint8Array = new Uint8Array(0);
  let tv = new DataView(tail.buffer);
  let eocd = -1;
  for (const want of [1024, 22 + 0xffff + 20]) {
    const tailLen = Math.min(src.size, want);
    tail = await src.read(src.size - tailLen, tailLen);
    tv = new DataView(tail.buffer, tail.byteOffset, tail.byteLength);
    // Keep room for the ZIP64 locator before the record unless this is the whole file.
    for (let i = tail.length - 22, stop = tailLen === src.size ? 0 : 20; i >= stop; i--) {
      if (tv.getUint32(i, true) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    if (eocd >= 0 || tailLen === src.size) break;
  }
  if (eocd < 0) throw new Error("not a ZIP file (no end of central directory)");
  let count = tv.getUint16(eocd + 10, true);
  let cdSize = tv.getUint32(eocd + 12, true);
  let p = tv.getUint32(eocd + 16, true);
  if (count === 0xffff || p === MAX32 || cdSize === MAX32) {
    const loc = eocd - 20;
    if (loc < 0 || tv.getUint32(loc, true) !== 0x07064b50) {
      if (p === MAX32) throw new Error("corrupt ZIP64 file (no end of central directory locator)");
    } else {
      const z = Number(tv.getBigUint64(loc + 8, true));
      const rec = z + 56 <= src.size ? await src.read(z, 56) : new Uint8Array(0);
      const rv = new DataView(rec.buffer, rec.byteOffset, rec.byteLength);
      if (rec.length < 56 || rv.getUint32(0, true) !== 0x06064b50) throw new Error("corrupt ZIP64 end of central directory");
      count = Number(rv.getBigUint64(32, true));
      cdSize = Number(rv.getBigUint64(40, true));
      p = Number(rv.getBigUint64(48, true));
    }
  }
  if (p + cdSize > src.size) throw new Error("corrupt ZIP central directory");
  const cd = await src.read(p, cdSize);
  const v = new DataView(cd.buffer, cd.byteOffset, cd.byteLength);
  const dec = new TextDecoder();
  const out: ZipFileInfo[] = [];
  p = 0;
  for (let i = 0; i < count; i++) {
    if (p + 46 > cd.length || v.getUint32(p, true) !== 0x02014b50) throw new Error("corrupt ZIP central directory");
    const method = v.getUint16(p + 10, true);
    const crc = v.getUint32(p + 16, true);
    let csize = v.getUint32(p + 20, true);
    let usize = v.getUint32(p + 24, true);
    const nlen = v.getUint16(p + 28, true);
    const xlen = v.getUint16(p + 30, true);
    const clen = v.getUint16(p + 32, true);
    let offset = v.getUint32(p + 42, true);
    if (p + 46 + nlen + xlen > cd.length) throw new Error("corrupt ZIP central directory");
    const name = dec.decode(cd.subarray(p + 46, p + 46 + nlen));
    if (usize === MAX32 || csize === MAX32 || offset === MAX32) {
      // ZIP64 extra field holds the values that did not fit, in this order.
      let x = p + 46 + nlen;
      const xend = x + xlen;
      let found = false;
      while (x + 4 <= xend) {
        const id = v.getUint16(x, true);
        const len = v.getUint16(x + 2, true);
        if (id === 0x0001) {
          let q = x + 4;
          const next = () => {
            if (q + 8 > x + 4 + len) throw new Error(`corrupt ZIP64 extra field: ${name}`);
            const n = Number(v.getBigUint64(q, true));
            q += 8;
            return n;
          };
          if (usize === MAX32) usize = next();
          if (csize === MAX32) csize = next();
          if (offset === MAX32) offset = next();
          found = true;
          break;
        }
        x += 4 + len;
      }
      if (!found) throw new Error(`ZIP64 sizes missing: ${name}`);
    }
    p += 46 + nlen + xlen + clen;
    out.push({ name, method, crc, csize, usize, offset });
  }
  return out;
}

/** Where an entry's data starts and how long it is. */
async function dataRange(src: ByteSource, e: ZipFileInfo): Promise<[number, number]> {
  const h = await src.read(e.offset, 30);
  const hv = new DataView(h.buffer, h.byteOffset, h.byteLength);
  if (h.length < 30 || hv.getUint32(0, true) !== 0x04034b50) throw new Error(`corrupt ZIP local header: ${e.name}`);
  const start = e.offset + 30 + hv.getUint16(26, true) + hv.getUint16(28, true);
  if (start + e.csize > src.size) throw new Error(`corrupt ZIP entry: ${e.name}`);
  return [start, e.csize];
}

/** An entry's data, whole. Size and CRC are checked. */
export async function readEntry(src: ByteSource, e: ZipFileInfo): Promise<Uint8Array> {
  const [start, len] = await dataRange(src, e);
  const raw = await src.read(start, len);
  let data: Uint8Array;
  if (e.method === 0) data = raw.slice();
  else if (e.method === 8) data = await inflateRaw(raw);
  else throw new Error(`unsupported ZIP compression method ${e.method}: ${e.name}`);
  if (data.length !== e.usize) throw new Error(`ZIP size mismatch: ${e.name}`);
  if (crc32(data) !== e.crc) throw new Error(`ZIP CRC mismatch: ${e.name}`);
  return data;
}

/** Compressed bytes read per step when streaming an entry. */
const READ_CHUNK = 1 << 16;

/**
 * An entry's data in chunks, read and inflated as they are asked for. Size and CRC are checked at
 * the end; a mismatch is thrown from the last read instead of ending the stream.
 */
export async function* entryChunks(src: ByteSource, e: ZipFileInfo): AsyncGenerator<Uint8Array> {
  if (e.method !== 0 && e.method !== 8) throw new Error(`unsupported ZIP compression method ${e.method}: ${e.name}`);
  const [start, len] = await dataRange(src, e);
  let crc = 0;
  let size = 0;
  const check = (c: Uint8Array) => {
    crc = crc32(c, crc);
    size += c.length;
    if (size > e.usize) throw new Error(`ZIP size mismatch: ${e.name}`);
  };
  if (e.method === 0) {
    for (let at = 0; at < len; at += READ_CHUNK) {
      const c = (await src.read(start + at, Math.min(READ_CHUNK, len - at))).slice();
      check(c);
      yield c;
    }
  } else {
    const ds = new DecompressionStream("deflate-raw");
    const w = ds.writable.getWriter();
    const r = ds.readable.getReader();
    // Feed compressed bytes as the inflater takes them; errors come out of the reader below.
    const feed = (async () => {
      for (let at = 0; at < len; at += READ_CHUNK) await w.write((await src.read(start + at, Math.min(READ_CHUNK, len - at))) as unknown as BufferSource);
      await w.close();
    })();
    feed.catch((err) => r.cancel(err).catch(() => {}));
    try {
      for (;;) {
        const { done, value } = await r.read();
        if (done) break;
        check(value);
        yield value;
      }
      await feed;
    } finally {
      // Stopped early (break out of a for await): let the inflater and the feeder go.
      r.cancel().catch(() => {});
      w.abort().catch(() => {});
      feed.catch(() => {});
    }
  }
  if (size !== e.usize) throw new Error(`ZIP size mismatch: ${e.name}`);
  if (crc !== e.crc) throw new Error(`ZIP CRC mismatch: ${e.name}`);
}

export async function readZip(buf: Uint8Array): Promise<Map<string, Uint8Array>> {
  const src = bytesSource(buf);
  const out = new Map<string, Uint8Array>();
  for (const e of await readCentral(src)) {
    const data = await readEntry(src, e);
    if (!e.name.endsWith("/")) out.set(e.name, data);
  }
  return out;
}
