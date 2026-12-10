/**
 * Portable synchronous FIPS 180-4 SHA-1, SHA-256, SHA-512, and HMAC helpers.
 *
 * Used by ECMA-376 Agile Encryption (`spinCount = 100,000` key derivation) so
 * password verification runs in ~30 ms without 100,000 async WebCrypto round
 * trips and with zero `node:*` imports.
 */

const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

const SHA512_K_HI = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
  0xca273ece, 0xd186b8c7, 0xeada7dd6, 0xf57d4f7f, 0x06f067aa, 0x0a637dc5, 0x113f9804, 0x1b710b35,
  0x28db77f5, 0x32caab7b, 0x3c9ebe0a, 0x431d67c4, 0x4cc5d4be, 0x597f299c, 0x5fcb6fab, 0x6c44198c,
]);

const SHA512_K_LO = new Uint32Array([
  0xd728ae22, 0x23ef65cd, 0xec4d3b2f, 0x8189dbbc, 0xf348b538, 0xb605d019, 0xaf194f9b, 0xda6d8118,
  0xa3030242, 0x45706fbe, 0x4ee4b28c, 0xd5ffb4e2, 0xf27b896f, 0x3b1696b1, 0x25c71235, 0xcf692694,
  0x9ef14ad2, 0x384f25e3, 0x8b8cd5b5, 0x77ac9c65, 0x592b0275, 0x6ea6e483, 0xbd41fbd4, 0x831153b5,
  0xee66dfab, 0x2db43210, 0x98fb213f, 0xbeef0ee4, 0x3da88fc2, 0x930aa725, 0xe003826f, 0x0a0e6e70,
  0x46d22ffc, 0x5c26c926, 0x5ac42aed, 0x9d95b3df, 0x8baf63de, 0x3c77b2a8, 0x47edaee6, 0x1482353b,
  0x4cf10364, 0xbc423001, 0xd0f89791, 0x0654be30, 0xd6ef5218, 0x5565a910, 0x5771202a, 0x32bbd1b8,
  0xb8d2d0c8, 0x5141ab53, 0xdf8eeb99, 0xe19b48a8, 0xc5c95a63, 0xe3418acb, 0x7763e373, 0xd6b2b8a3,
  0x5defb2fc, 0x43172f60, 0xa1f0ab72, 0x1a6439ec, 0x23631e28, 0xde82bde9, 0xb2c67915, 0xe372532b,
  0xea26619c, 0x21c0c207, 0xcde0eb1e, 0xee6ed178, 0x72176fba, 0xa2c898a6, 0xbef90dae, 0x131c471b,
  0x23047d84, 0x40c72493, 0x15c9bebc, 0x9c100d4c, 0xcb3e42b6, 0xfc657e2a, 0x3ad6faec, 0x4a475817,
]);

function rotl32(x: number, n: number): number {
  return (x << n) | (x >>> (32 - n));
}

function rotr32(x: number, n: number): number {
  return (x >>> n) | (x << (32 - n));
}

/** Computes a 20-byte SHA-1 digest. */
export function sha1(data: Uint8Array): Uint8Array {
  const len = data.length;
  const totalLen = ((len + 9 + 63) >> 6) << 6;
  const buf = new Uint8Array(totalLen);
  buf.set(data, 0);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  const bitLenHi = Math.floor(len / 0x20000000);
  const bitLenLo = (len << 3) >>> 0;
  view.setUint32(totalLen - 8, bitLenHi, false);
  view.setUint32(totalLen - 4, bitLenLo, false);

  let h0 = 0x67452301;
  let h1 = 0xefcdab89;
  let h2 = 0x98badcfe;
  let h3 = 0x10325476;
  let h4 = 0xc3d2e1f0;
  const w = new Uint32Array(80);

  for (let offset = 0; offset < totalLen; offset += 64) {
    for (let i = 0; i < 16; i += 1) w[i] = view.getUint32(offset + i * 4, false);
    for (let i = 16; i < 80; i += 1) w[i] = rotl32(w[i - 3]! ^ w[i - 8]! ^ w[i - 14]! ^ w[i - 16]!, 1);

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;

    for (let i = 0; i < 80; i += 1) {
      let f: number;
      let k: number;
      if (i < 20) {
        f = (b & c) | (~b & d);
        k = 0x5a827999;
      } else if (i < 40) {
        f = b ^ c ^ d;
        k = 0x6ed9eba1;
      } else if (i < 60) {
        f = (b & c) | (b & d) | (c & d);
        k = 0x8f1bbcdc;
      } else {
        f = b ^ c ^ d;
        k = 0xca62c1d6;
      }
      const temp = (rotl32(a, 5) + f + e + k + w[i]!) >>> 0;
      e = d;
      d = c;
      c = rotl32(b, 30) >>> 0;
      b = a;
      a = temp;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
  }

  const out = new Uint8Array(20);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, h0, false);
  outView.setUint32(4, h1, false);
  outView.setUint32(8, h2, false);
  outView.setUint32(12, h3, false);
  outView.setUint32(16, h4, false);
  return out;
}

/** Computes a 32-byte SHA-256 digest. */
export function sha256(data: Uint8Array): Uint8Array {
  const len = data.length;
  const totalLen = ((len + 9 + 63) >> 6) << 6;
  const buf = new Uint8Array(totalLen);
  buf.set(data, 0);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(totalLen - 8, Math.floor(len / 0x20000000), false);
  view.setUint32(totalLen - 4, (len << 3) >>> 0, false);

  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;
  const w = new Uint32Array(64);

  for (let offset = 0; offset < totalLen; offset += 64) {
    for (let i = 0; i < 16; i += 1) w[i] = view.getUint32(offset + i * 4, false);
    for (let i = 16; i < 64; i += 1) {
      const s0 = rotr32(w[i - 15]!, 7) ^ rotr32(w[i - 15]!, 18) ^ (w[i - 15]! >>> 3);
      const s1 = rotr32(w[i - 2]!, 17) ^ rotr32(w[i - 2]!, 19) ^ (w[i - 2]! >>> 10);
      w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) >>> 0;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let i = 0; i < 64; i += 1) {
      const s1 = rotr32(e, 6) ^ rotr32(e, 11) ^ rotr32(e, 25);
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + s1 + ch + SHA256_K[i]! + w[i]!) >>> 0;
      const s0 = rotr32(a, 2) ^ rotr32(a, 13) ^ rotr32(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (s0 + maj) >>> 0;
      h = g;
      g = f;
      f = e;
      e = (d + t1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (t1 + t2) >>> 0;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  }

  const out = new Uint8Array(32);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, h0, false);
  outView.setUint32(4, h1, false);
  outView.setUint32(8, h2, false);
  outView.setUint32(12, h3, false);
  outView.setUint32(16, h4, false);
  outView.setUint32(20, h5, false);
  outView.setUint32(24, h6, false);
  outView.setUint32(28, h7, false);
  return out;
}

const SHA512_W_HI = new Uint32Array(80);
const SHA512_W_LO = new Uint32Array(80);

function sha512Core(data: Uint8Array, is384: boolean): Uint8Array {
  const len = data.length;
  const totalLen = ((len + 17 + 127) >> 7) << 7;
  const buf = new Uint8Array(totalLen);
  buf.set(data, 0);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(totalLen - 8, Math.floor(len / 0x20000000), false);
  view.setUint32(totalLen - 4, (len << 3) >>> 0, false);

  let h0h = is384 ? 0xcbbb9d5d : 0x6a09e667;
  let h0l = is384 ? 0xc1059ed8 : 0xf3bcc908;
  let h1h = is384 ? 0x629a292a : 0xbb67ae85;
  let h1l = is384 ? 0x367cd507 : 0x84caa73b;
  let h2h = is384 ? 0x9159015a : 0x3c6ef372;
  let h2l = is384 ? 0x3070dd17 : 0xfe94f82b;
  let h3h = is384 ? 0x152fecd8 : 0xa54ff53a;
  let h3l = is384 ? 0xf70e5939 : 0x5f1d36f1;
  let h4h = is384 ? 0x67332667 : 0x510e527f;
  let h4l = is384 ? 0xffc00b31 : 0xade682d1;
  let h5h = is384 ? 0x8eb44a87 : 0x9b05688c;
  let h5l = is384 ? 0x68581511 : 0x2b3e6c1f;
  let h6h = is384 ? 0xdb0c2e0d : 0x1f83d9ab;
  let h6l = is384 ? 0x64f98fa7 : 0xfb41bd6b;
  let h7h = is384 ? 0x47b5481d : 0x5be0cd19;
  let h7l = is384 ? 0xbefa4fa4 : 0x137e2179;

  for (let offset = 0; offset < totalLen; offset += 128) {
    for (let i = 0; i < 16; i += 1) {
      SHA512_W_HI[i] = view.getUint32(offset + i * 8, false);
      SHA512_W_LO[i] = view.getUint32(offset + i * 8 + 4, false);
    }
    for (let i = 16; i < 80; i += 1) {
      const xh = SHA512_W_HI[i - 15]!;
      const xl = SHA512_W_LO[i - 15]!;
      // s0 = ROTR(1) ^ ROTR(8) ^ SHR(7)
      const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
      const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));

      const yh = SHA512_W_HI[i - 2]!;
      const yl = SHA512_W_LO[i - 2]!;
      // s1 = ROTR(19) ^ ROTR(61) ^ SHR(6)
      const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6);
      const s1l = ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26));

      const w16l = SHA512_W_LO[i - 16]!;
      const w7l = SHA512_W_LO[i - 7]!;
      const loSum = (w16l >>> 0) + (s0l >>> 0) + (w7l >>> 0) + (s1l >>> 0);
      const carry = Math.floor(loSum / 0x100000000);
      SHA512_W_LO[i] = loSum >>> 0;
      SHA512_W_HI[i] = (SHA512_W_HI[i - 16]! + s0h + SHA512_W_HI[i - 7]! + s1h + carry) >>> 0;
    }

    let ah = h0h;
    let al = h0l;
    let bh = h1h;
    let bl = h1l;
    let ch = h2h;
    let cl = h2l;
    let dh = h3h;
    let dl = h3l;
    let eh = h4h;
    let el = h4l;
    let fh = h5h;
    let fl = h5l;
    let gh = h6h;
    let gl = h6l;
    let hh = h7h;
    let hl = h7l;

    for (let i = 0; i < 80; i += 1) {
      // S1 = ROTR(14) ^ ROTR(18) ^ ROTR(41)
      const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
      const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
      const chh = (eh & fh) ^ (~eh & gh);
      const chl = (el & fl) ^ (~el & gl);
      const t1LoSum = (hl >>> 0) + (S1l >>> 0) + (chl >>> 0) + (SHA512_K_LO[i]! >>> 0) + (SHA512_W_LO[i]! >>> 0);
      const t1Carry = Math.floor(t1LoSum / 0x100000000);
      const t1l = t1LoSum >>> 0;
      const t1h = (hh + S1h + chh + SHA512_K_HI[i]! + SHA512_W_HI[i]! + t1Carry) >>> 0;

      // S0 = ROTR(28) ^ ROTR(34) ^ ROTR(39)
      const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
      const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
      const majh = (ah & bh) ^ (ah & ch) ^ (bh & ch);
      const majl = (al & bl) ^ (al & cl) ^ (bl & cl);
      const t2LoSum = (S0l >>> 0) + (majl >>> 0);
      const t2Carry = Math.floor(t2LoSum / 0x100000000);
      const t2l = t2LoSum >>> 0;
      const t2h = (S0h + majh + t2Carry) >>> 0;

      hh = gh;
      hl = gl;
      gh = fh;
      gl = fl;
      fh = eh;
      fl = el;
      const eLoSum = (dl >>> 0) + (t1l >>> 0);
      el = eLoSum >>> 0;
      eh = (dh + t1h + Math.floor(eLoSum / 0x100000000)) >>> 0;
      dh = ch;
      dl = cl;
      ch = bh;
      cl = bl;
      bh = ah;
      bl = al;
      const aLoSum = (t1l >>> 0) + (t2l >>> 0);
      al = aLoSum >>> 0;
      ah = (t1h + t2h + Math.floor(aLoSum / 0x100000000)) >>> 0;
    }

    const add64 = (xh: number, xl: number, yh: number, yl: number): [number, number] => {
      const lo = (xl >>> 0) + (yl >>> 0);
      return [(xh + yh + Math.floor(lo / 0x100000000)) >>> 0, lo >>> 0];
    };
    [h0h, h0l] = add64(h0h, h0l, ah, al);
    [h1h, h1l] = add64(h1h, h1l, bh, bl);
    [h2h, h2l] = add64(h2h, h2l, ch, cl);
    [h3h, h3l] = add64(h3h, h3l, dh, dl);
    [h4h, h4l] = add64(h4h, h4l, eh, el);
    [h5h, h5l] = add64(h5h, h5l, fh, fl);
    [h6h, h6l] = add64(h6h, h6l, gh, gl);
    [h7h, h7l] = add64(h7h, h7l, hh, hl);
  }

  const outLen = is384 ? 48 : 64;
  const out = new Uint8Array(outLen);
  const outView = new DataView(out.buffer);
  const words = [h0h, h0l, h1h, h1l, h2h, h2l, h3h, h3l, h4h, h4l, h5h, h5l, h6h, h6l, h7h, h7l];
  for (let i = 0; i < outLen / 4; i += 1) {
    outView.setUint32(i * 4, words[i]!, false);
  }
  return out;
}

/** Computes a 64-byte SHA-512 digest. */
export function sha512(data: Uint8Array): Uint8Array {
  return sha512Core(data, false);
}

/** Computes a 48-byte SHA-384 digest. */
export function sha384(data: Uint8Array): Uint8Array {
  return sha512Core(data, true);
}

/** Supported hash algorithms in ECMA-376 Agile/Standard Encryption. */
export type HashAlgorithmName = 'SHA1' | 'SHA256' | 'SHA384' | 'SHA512';

/** Dispatches to the requested FIPS 180-4 digest function. */
export function hashBytes(algorithm: HashAlgorithmName, data: Uint8Array): Uint8Array {
  switch (algorithm) {
    case 'SHA1':
      return sha1(data);
    case 'SHA256':
      return sha256(data);
    case 'SHA384':
      return sha384(data);
    case 'SHA512':
      return sha512(data);
  }
}

/** Computes HMAC using the specified SHA hash algorithm. */
export function hmacBytes(algorithm: HashAlgorithmName, key: Uint8Array, data: Uint8Array): Uint8Array {
  const blockSize = algorithm === 'SHA1' || algorithm === 'SHA256' ? 64 : 128;
  let k = key.length > blockSize ? hashBytes(algorithm, key) : key;
  const ipad = new Uint8Array(blockSize + data.length);
  const opad = new Uint8Array(blockSize);
  ipad.fill(0x36, 0, blockSize);
  opad.fill(0x5c, 0, blockSize);
  for (let i = 0; i < k.length; i += 1) {
    ipad[i] = ipad[i]! ^ k[i]!;
    opad[i] = opad[i]! ^ k[i]!;
  }
  ipad.set(data, blockSize);
  const inner = hashBytes(algorithm, ipad);
  const outer = new Uint8Array(blockSize + inner.length);
  outer.set(opad, 0);
  outer.set(inner, blockSize);
  return hashBytes(algorithm, outer);
}
