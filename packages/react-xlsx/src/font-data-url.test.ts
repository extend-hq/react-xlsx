import assert from "node:assert/strict";
import test from "node:test";
import { decodeBase64FontSource } from "./font-data-url.ts";

test("decodes a base64 data URL font source to its bytes", () => {
  assert.deepEqual([...decodeBase64FontSource('url("data:font/woff2;base64,d09GMg==")')!], [0x77, 0x4f, 0x46, 0x32]);
  assert.deepEqual([...decodeBase64FontSource("url(data:font/woff2;base64,d09GMg==)")!], [0x77, 0x4f, 0x46, 0x32]);
});

test("leaves local and remote font sources alone", () => {
  assert.equal(decodeBase64FontSource('local("Calibri")'), null);
  assert.equal(decodeBase64FontSource('url("https://example.com/carlito.woff2")'), null);
  assert.equal(decodeBase64FontSource('url("data:font/woff2,raw")'), null);
});
