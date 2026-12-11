// Regenerates tests/fixtures/signing.json for the signing tests. Serialized bytes come from the
// node's condenser_api.get_transaction_hex and signatures from scripts/steem-reference.mjs, so
// neither depends on lib/signing.vbs. Usage: npm run fixtures:signing
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { root } from "./project.mjs";
import {
  bytesToHex,
  publicKeyFromPrivateKey,
  sha256,
  signDigest,
  transactionDigest,
  wifFromPrivateKey,
} from "./steem-reference.mjs";

const node = process.env.STEEM_NODE || "https://api.steemit.com";
const chainId = "0".repeat(64);
// Published test key, sha256("steemvbs test key"). The null account has no keys, so no key can sign for it.
const secret = sha256(new TextEncoder().encode("steemvbs test key"));
const properties = {
  head_block_number: 112090000,
  head_block_id: "06ae5f90aabbccddeeff00112233445566778899",
  time: "2026-12-11T08:00:00",
};
const header = {
  ref_block_num: properties.head_block_number & 0xffff,
  ref_block_prefix: Buffer.from(properties.head_block_id, "hex").readUInt32LE(
    4,
  ),
  expiration: "2026-12-11T08:01:00",
};
const operations = [
  [
    "vote",
    [
      "vote",
      {
        voter: "null",
        author: "steemit",
        permlink: "firstpost",
        weight: 10000,
      },
    ],
  ],
  [
    "downvote",
    [
      "vote",
      {
        voter: "null",
        author: "steemit",
        permlink: "firstpost",
        weight: -2550,
      },
    ],
  ],
  [
    "reply with Unicode",
    [
      "comment",
      {
        parent_author: "steemit",
        parent_permlink: "firstpost",
        author: "null",
        permlink: "re-steemit-firstpost-20261211t080000000z",
        title: "",
        body: 'Unicode: é 中文 😀\nLine "two"',
        json_metadata: '{"app":"steemvbs/0.0.2"}',
      },
    ],
  ],
  [
    "post",
    [
      "comment",
      {
        parent_author: "",
        parent_permlink: "steemvbs",
        author: "null",
        permlink: "steemvbs-test-post",
        title: "Hello from SteemVBS",
        body: "Body",
        json_metadata: '{"tags":["steemvbs"]}',
      },
    ],
  ],
  [
    "long body",
    [
      "comment",
      {
        parent_author: "steemit",
        parent_permlink: "firstpost",
        author: "null",
        permlink: "re-steemit-firstpost-long-body",
        title: "",
        // Over 127 bytes, so its length needs a two-byte varint.
        body: "SteemVBS signs comments in VBScript. ".repeat(10),
        json_metadata: "{}",
      },
    ],
  ],
];

async function serialize(transaction) {
  const response = await fetch(node, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      jsonrpc: "2.0",
      method: "condenser_api.get_transaction_hex",
      params: [{ ...transaction, signatures: [] }],
      id: 1,
    }),
    signal: AbortSignal.timeout(30_000),
  });
  const { result, error } = await response.json();
  if (error || !result?.endsWith("00")) {
    throw new Error(`get_transaction_hex failed: ${JSON.stringify(error)}`);
  }
  return result.slice(0, -2); // drop the empty signature list
}

const cases = [];
for (const [name, operation] of operations) {
  const transaction = { ...header, operations: [operation], extensions: [] };
  const serialized = await serialize(transaction);
  const digest = transactionDigest(chainId, serialized);
  const { signature, attempts } = signDigest(digest, secret);
  cases.push({ name, transaction, serialized, digest, signature, attempts });
}
writeFileSync(
  join(root, "tests", "fixtures", "signing.json"),
  `${JSON.stringify(
    {
      chainId,
      privateKey: bytesToHex(secret),
      wif: wifFromPrivateKey(secret),
      publicKey: publicKeyFromPrivateKey(secret),
      properties,
      cases,
    },
    null,
    2,
  )}\n`,
);
console.log(
  cases
    .map(({ name, attempts }) => `${name}: ${attempts} attempt(s)`)
    .join("\n"),
);
