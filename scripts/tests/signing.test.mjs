import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { test } from "node:test";
import { root } from "../project.mjs";
import {
  bytesToHex,
  hexToBytes,
  publicKeyFromPrivateKey,
  recoverPublicKey,
  secp256k1,
  sha256,
  signDigest,
  transactionDigest,
  wifFromPrivateKey,
} from "../steem-reference.mjs";

const fixture = JSON.parse(
  readFileSync(join(root, "tests", "fixtures", "signing.json"), "utf8"),
);
const secret = hexToBytes(fixture.privateKey);

test("the signing fixture uses the published throwaway key", () => {
  assert.equal(
    fixture.privateKey,
    bytesToHex(sha256(new TextEncoder().encode("steemvbs test key"))),
  );
  assert.equal(wifFromPrivateKey(secret), fixture.wif);
  assert.equal(publicKeyFromPrivateKey(secret), fixture.publicKey);
});

test("fixture signatures match the reference signer, verify, and recover the test key", () => {
  const attempts = new Set();
  for (const item of fixture.cases) {
    const digest = transactionDigest(fixture.chainId, item.serialized);
    assert.equal(item.digest, digest, item.name);
    const expected = signDigest(digest, secret);
    assert.equal(item.signature, expected.signature, item.name);
    assert.equal(item.attempts, expected.attempts, item.name);
    assert.equal(
      recoverPublicKey(digest, item.signature),
      fixture.publicKey,
      item.name,
    );
    if (expected.attempts === 1) {
      // noble's own RFC 6979 signer must produce the same first candidate.
      const noble = secp256k1.sign(hexToBytes(digest), secret, {
        prehash: false,
        format: "compact",
      });
      assert.equal(item.signature.slice(2), bytesToHex(noble), item.name);
    }
    attempts.add(expected.attempts);
  }
  assert.ok(attempts.has(1) && [...attempts].some((count) => count > 1));
});
