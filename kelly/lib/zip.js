// Minimal, dependency-free ZIP reader/writer for .xlsx packages.
// Uses the platform's native DecompressionStream / CompressionStream (Chrome 103+, Node 18+).

const SIG_EOCD = 0x06054b50;
const SIG_CEN = 0x02014b50;
const SIG_LOC = 0x04034b50;

const textDecoder = new TextDecoder('utf-8');
const textEncoder = new TextEncoder();

export class ZipError extends Error {}

async function streamThrough(u8, transform) {
  const stream = new Blob([u8]).stream().pipeThrough(transform);
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

export const inflateRaw = (u8) => streamThrough(u8, new DecompressionStream('deflate-raw'));
export const deflateRaw = (u8) => streamThrough(u8, new CompressionStream('deflate-raw'));

/**
 * Reads the central directory of a zip archive. Entry data is decompressed lazily,
 * so only the parts that are actually needed are inflated (fast + memory-light).
 */
export function openZip(buffer) {
  const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);

  // End-of-central-directory record: scan backwards (comment may be up to 64 KiB).
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 22 - 0xffff); i--) {
    if (dv.getUint32(i, true) === SIG_EOCD) { eocd = i; break; }
  }
  if (eocd < 0) throw new ZipError('Not a valid .xlsx file (zip directory not found).');

  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  if (p === 0xffffffff) throw new ZipError('ZIP64 archives are not supported.');

  const entries = new Map();
  for (let n = 0; n < count; n++) {
    if (dv.getUint32(p, true) !== SIG_CEN) throw new ZipError('Corrupt zip central directory.');
    const flags = dv.getUint16(p + 8, true);
    const method = dv.getUint16(p + 10, true);
    const time = dv.getUint16(p + 12, true);
    const date = dv.getUint16(p + 14, true);
    const crc = dv.getUint32(p + 16, true);
    const compSize = dv.getUint32(p + 20, true);
    const size = dv.getUint32(p + 24, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    const localOffset = dv.getUint32(p + 42, true);
    const name = textDecoder.decode(u8.subarray(p + 46, p + 46 + nameLen));
    p += 46 + nameLen + extraLen + commentLen;

    if (flags & 0x1) throw new ZipError('Encrypted / password-protected files are not supported.');
    if (dv.getUint32(localOffset, true) !== SIG_LOC) throw new ZipError('Corrupt zip local header.');
    const dataStart = localOffset + 30 + dv.getUint16(localOffset + 26, true) + dv.getUint16(localOffset + 28, true);

    entries.set(name, {
      name, method, crc, size, time, date,
      raw: u8.subarray(dataStart, dataStart + compSize), // compressed bytes (no copy)
    });
  }

  return {
    names: () => [...entries.keys()],
    has: (name) => entries.has(name),
    entry: (name) => entries.get(name),
    async bytes(name) {
      const e = entries.get(name);
      if (!e) return null;
      if (e.method === 0) return e.raw;
      if (e.method === 8) return inflateRaw(e.raw);
      throw new ZipError(`Unsupported compression method ${e.method} in ${name}.`);
    },
    async text(name) {
      const b = await this.bytes(name);
      return b == null ? null : textDecoder.decode(b);
    },
  };
}

// ---------------------------------------------------------------- writer

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

export function crc32(u8) {
  let c = 0xffffffff;
  for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function dosDateTime(d = new Date()) {
  return {
    time: (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1),
    date: ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(),
  };
}

/**
 * Builds a zip archive.
 * files: Array<{ name, data?: Uint8Array|string, passthrough?: entry-from-openZip }>
 * Pass-through entries are copied compressed, as-is (no inflate/deflate round trip).
 */
export async function buildZip(files) {
  const now = dosDateTime();
  const prepared = await Promise.all(files.map(async (f) => {
    const nameBytes = textEncoder.encode(f.name);
    if (f.passthrough) {
      const e = f.passthrough;
      return { nameBytes, method: e.method, crc: e.crc, size: e.size, raw: e.raw, time: e.time, date: e.date };
    }
    const data = typeof f.data === 'string' ? textEncoder.encode(f.data) : f.data;
    const deflated = await deflateRaw(data);
    const useDeflate = deflated.length < data.length;
    return {
      nameBytes,
      method: useDeflate ? 8 : 0,
      crc: crc32(data),
      size: data.length,
      raw: useDeflate ? deflated : data,
      time: now.time,
      date: now.date,
    };
  }));

  let localSize = 0;
  let cenSize = 0;
  for (const f of prepared) {
    localSize += 30 + f.nameBytes.length + f.raw.length;
    cenSize += 46 + f.nameBytes.length;
  }
  const out = new Uint8Array(localSize + cenSize + 22);
  const dv = new DataView(out.buffer);
  let p = 0;
  const offsets = [];

  for (const f of prepared) {
    offsets.push(p);
    dv.setUint32(p, SIG_LOC, true);
    dv.setUint16(p + 4, 20, true);
    dv.setUint16(p + 6, 0x0800, true); // UTF-8 names
    dv.setUint16(p + 8, f.method, true);
    dv.setUint16(p + 10, f.time, true);
    dv.setUint16(p + 12, f.date, true);
    dv.setUint32(p + 14, f.crc, true);
    dv.setUint32(p + 18, f.raw.length, true);
    dv.setUint32(p + 22, f.size, true);
    dv.setUint16(p + 26, f.nameBytes.length, true);
    dv.setUint16(p + 28, 0, true);
    out.set(f.nameBytes, p + 30);
    out.set(f.raw, p + 30 + f.nameBytes.length);
    p += 30 + f.nameBytes.length + f.raw.length;
  }

  const cenStart = p;
  prepared.forEach((f, i) => {
    dv.setUint32(p, SIG_CEN, true);
    dv.setUint16(p + 4, 20, true);
    dv.setUint16(p + 6, 20, true);
    dv.setUint16(p + 8, 0x0800, true);
    dv.setUint16(p + 10, f.method, true);
    dv.setUint16(p + 12, f.time, true);
    dv.setUint16(p + 14, f.date, true);
    dv.setUint32(p + 16, f.crc, true);
    dv.setUint32(p + 20, f.raw.length, true);
    dv.setUint32(p + 24, f.size, true);
    dv.setUint16(p + 28, f.nameBytes.length, true);
    dv.setUint32(p + 42, offsets[i], true);
    out.set(f.nameBytes, p + 46);
    p += 46 + f.nameBytes.length;
  });

  dv.setUint32(p, SIG_EOCD, true);
  dv.setUint16(p + 8, prepared.length, true);
  dv.setUint16(p + 10, prepared.length, true);
  dv.setUint32(p + 12, p - cenStart, true);
  dv.setUint32(p + 16, cenStart, true);
  return out;
}
