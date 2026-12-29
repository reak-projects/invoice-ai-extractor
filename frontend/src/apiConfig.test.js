import assert from "node:assert/strict";
import test from "node:test";

import { buildApiUrl, normalizeApiBaseUrl } from "./apiConfig.js";

test("normalizes whitespace and repeated trailing slashes in the API base URL", () => {
  assert.equal(
    normalizeApiBaseUrl("  https://api.example.com///  "),
    "https://api.example.com",
  );
});

test("builds the root health-check URL with exactly one slash", () => {
  assert.equal(
    buildApiUrl("https://api.example.com//", "/"),
    "https://api.example.com/",
  );
});

test("builds API endpoint URLs without duplicate slashes", () => {
  assert.equal(
    buildApiUrl("https://api.example.com/", "/upload-invoice"),
    "https://api.example.com/upload-invoice",
  );
});

test("uses the local backend URL when no base URL is configured", () => {
  assert.equal(normalizeApiBaseUrl("   "), "http://127.0.0.1:8000");
});
