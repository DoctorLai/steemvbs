// Independent reference for SteemVBS signing tests, built on @noble/curves and @noble/hashes.
import { secp256k1 } from "@noble/curves/secp256k1.js";
import { hmac } from "@noble/hashes/hmac.js";
import { ripemd160 } from "@noble/hashes/legacy.js";
import { sha256 } from "@noble/hashes/sha2.js";
import { bytesToHex, concatBytes, hexToBytes } from "@noble/hashes/utils.js";

const ORDER = secp256k1.Point.Fn.ORDER;
const ALPHABET = "123456789ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz";

const toBigInt = (bytes) => BigInt(`0x${bytesToHex(bytes) || "0"}`);
const to32Bytes = (value) => hexToBytes(value.toString(16).padStart(64, "0"));
const isCanonical = (bytes) =>
  bytes[0] < 0x80 && !(bytes[0] === 0 && bytes[1] < 0x80);

export function base58(bytes) {
  let value = toBigInt(bytes);
  let text = "";
  while (value > 0n) {
    text = ALPHABET[Number(value % 58n)] + text;
    value /= 58n;
  }
  for (const byte of bytes) {
    if (byte !== 0) break;
    text = `1${text}`;
  }
  return text;
}

export function wifFromPrivateKey(secret) {
  const payload = concatBytes(Uint8Array.of(0x80), secret);
  return base58(concatBytes(payload, sha256(sha256(payload)).slice(0, 4)));
}

export function publicKeyFromPrivateKey(secret) {
  const key = secp256k1.getPublicKey(secret, true);
  return `STM${base58(concatBytes(key, ripemd160(key).slice(0, 4)))}`;
}

export function transactionDigest(chainIdHex, serializedHex) {
  return bytesToHex(sha256(hexToBytes(chainIdHex + serializedHex)));
}

// RFC 6979 nonces with HMAC-SHA-256. A candidate whose signature is not canonical is skipped
// with RFC 6979 step 3.2.h.3, the same rule lib/signing.vbs uses.
export function signDigest(digestHex, secret) {
  const d = toBigInt(secret);
  const e = toBigInt(hexToBytes(digestHex)) % ORDER;
  const x = to32Bytes(d);
  const h1 = to32Bytes(e);
  let v = new Uint8Array(32).fill(1);
  let k = new Uint8Array(32);
  k = hmac(sha256, k, concatBytes(v, Uint8Array.of(0), x, h1));
  v = hmac(sha256, k, v);
  k = hmac(sha256, k, concatBytes(v, Uint8Array.of(1), x, h1));
  v = hmac(sha256, k, v);
  for (let attempt = 1; ; attempt++) {
    v = hmac(sha256, k, v);
    const nonce = toBigInt(v);
    if (nonce > 0n && nonce < ORDER) {
      const point = secp256k1.Point.BASE.multiply(nonce).toAffine();
      const r = point.x % ORDER;
      let recovery = Number(point.y & 1n) + (point.x >= ORDER ? 2 : 0);
      let s = (secp256k1.Point.Fn.inv(nonce) * ((e + r * d) % ORDER)) % ORDER;
      if (r !== 0n && s !== 0n) {
        if (s > ORDER / 2n) {
          s = ORDER - s;
          recovery ^= 1;
        }
        const rBytes = to32Bytes(r);
        const sBytes = to32Bytes(s);
        if (isCanonical(rBytes) && isCanonical(sBytes)) {
          return {
            signature: bytesToHex(
              concatBytes(Uint8Array.of(31 + recovery), rBytes, sBytes),
            ),
            attempts: attempt,
          };
        }
      }
    }
    k = hmac(sha256, k, concatBytes(v, Uint8Array.of(0)));
    v = hmac(sha256, k, v);
  }
}

// Verifies a compact signature with noble and returns the public key it recovers.
export function recoverPublicKey(digestHex, signatureHex) {
  const bytes = hexToBytes(signatureHex);
  const recovered = Uint8Array.of(bytes[0] - 31, ...bytes.slice(1));
  const key = secp256k1.recoverPublicKey(recovered, hexToBytes(digestHex), {
    prehash: false,
  });
  if (
    !secp256k1.verify(bytes.slice(1), hexToBytes(digestHex), key, {
      prehash: false,
    })
  ) {
    throw new Error("Signature does not verify.");
  }
  return `STM${base58(concatBytes(key, ripemd160(key).slice(0, 4)))}`;
}

export { bytesToHex, hexToBytes, secp256k1, sha256 };
