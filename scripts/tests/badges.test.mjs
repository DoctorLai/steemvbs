import assert from "node:assert/strict";
import { test } from "node:test";
import { javascriptBadge } from "../badges.mjs";

test("calculates the JavaScript share from GitHub language byte totals", () => {
  assert.equal(
    javascriptBadge({ VBScript: 750, JavaScript: 250 }).message,
    "25.0%",
  );
  assert.equal(javascriptBadge({ VBScript: 100 }).message, "0.0%");
  assert.throws(() => javascriptBadge({}), /byte counts/);
  assert.throws(() => javascriptBadge({ JavaScript: -1 }), /byte counts/);
});
