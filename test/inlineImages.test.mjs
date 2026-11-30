// Plain-assert Node tests for src/shared/inlineImages.ts (no test framework).
// The TypeScript module is transpiled on the fly with the repo's typescript
// devDependency, mirroring test/bodyDom.test.mjs. Only the pure rewrite
// machinery is exercised here; the Office attachments API is exercised in
// the field (classic Outlook read mode).

import assert from "node:assert/strict";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

import ts from "typescript";

const here = path.dirname(fileURLToPath(import.meta.url));

// --- transpile src/shared/inlineImages.ts to a temp ESM module and import it ---
const source = readFileSync(path.join(here, "..", "src", "shared", "inlineImages.ts"), "utf8");
const { outputText } = ts.transpileModule(source, {
  compilerOptions: { module: ts.ModuleKind.ES2020, target: ts.ScriptTarget.ES2019 },
});
const outDir = path.join(tmpdir(), "inlineimages-test");
mkdirSync(outDir, { recursive: true });
const modulePath = path.join(outDir, "inlineImages.mjs");
writeFileSync(modulePath, outputText);
const {
  findCidReferences,
  rewriteInlineCidImages,
  resolveInlineImagesInHtml,
} = await import(pathToFileURL(modulePath).href);

let passed = 0;
async function check(name, fn) {
  try {
    await fn();
    passed += 1;
    console.log(`ok - ${name}`);
  } catch (error) {
    console.error(`FAIL - ${name}`);
    throw error;
  }
}

// --- findCidReferences -------------------------------------------------------
await check("findCidReferences: finds quoted, single-quoted and unquoted cids", () => {
  const html =
    '<img src="cid:image001.png@01D1.1">' +
    "<img src='cid:image002.png@01D1.2'>" +
    "<img src=cid:image003.png@01D1.3>" +
    '<a href="https://example.com/">link</a>';
  assert.deepEqual(findCidReferences(html), [
    "image001.png@01D1.1",
    "image002.png@01D1.2",
    "image003.png@01D1.3",
  ]);
});

await check("findCidReferences: dedupes repeated content ids", () => {
  const html =
    '<img src="cid:logo@x"><img src="cid:logo@x"><img src="cid:logo@x">';
  assert.deepEqual(findCidReferences(html), ["logo@x"]);
});

await check("findCidReferences: no cid -> empty; empty input -> empty", () => {
  assert.deepEqual(findCidReferences('<img src="https://x/y.png">'), []);
  assert.deepEqual(findCidReferences(""), []);
  assert.deepEqual(findCidReferences(undefined), []);
});

await check("findCidReferences: uppercase SRC attribute still matches", () => {
  assert.deepEqual(findCidReferences('<IMG SRC="cid:upper@1">'), ["upper@1"]);
});

// --- rewriteInlineCidImages --------------------------------------------------
const IMG1 = "data:image/png;base64,AAAA";
const IMG2 = "data:image/jpeg;base64,BBBB";

await check("rewriteInlineCidImages: replaces every occurrence of resolved cids", async () => {
  const html =
    '<p><img src="cid:a@1"></p><p><img src="cid:b@2"><img src="cid:a@1"></p>';
  const result = await rewriteInlineCidImages(html, async (cid) =>
    cid === "a@1" ? IMG1 : IMG2
  );
  assert.equal(result.references, 3);
  assert.equal(result.resolved, 3);
  assert.equal(result.unresolved, 0);
  assert.ok(result.html.includes(`src="${IMG1}"`));
  const occurrences = result.html.split(IMG1).length - 1;
  assert.equal(occurrences, 2);
  assert.ok(result.html.includes(`src="${IMG2}"`));
  assert.ok(!result.html.includes("cid:"));
});

await check("rewriteInlineCidImages: unknown cid counted as unresolved and left intact", async () => {
  const html = '<img src="cid:missing@1"><img src="cid:known@2">';
  const result = await rewriteInlineCidImages(html, async (cid) =>
    cid === "known@2" ? IMG2 : null
  );
  assert.equal(result.resolved, 1);
  assert.equal(result.unresolved, 1);
  assert.ok(result.html.includes('src="cid:missing@1"'));
  assert.ok(result.html.includes(`src="${IMG2}"`));
});

await check("rewriteInlineCidImages: throwing resolver counts as unresolved", async () => {
  const html = '<img src="cid:x@1">';
  const result = await rewriteInlineCidImages(html, async () => {
    throw new Error("fetch failed");
  });
  assert.equal(result.unresolved, 1);
  assert.equal(result.html, html);
});

await check("rewriteInlineCidImages: per-image cap skips oversize images", async () => {
  const html = '<img src="cid:big@1"><img src="cid:small@2">';
  const big = "data:image/png;base64," + "A".repeat(100);
  const result = await rewriteInlineCidImages(
    html,
    async (cid) => (cid === "big@1" ? big : IMG1),
    { maxImageChars: 50 }
  );
  assert.equal(result.skippedOversize, 1);
  assert.equal(result.resolved, 1);
  assert.ok(result.html.includes('src="cid:big@1"'));
  assert.ok(result.html.includes(`src="${IMG1}"`));
});

await check("rewriteInlineCidImages: total budget stops later rewrites", async () => {
  const html = '<img src="cid:one@1"><img src="cid:two@2">';
  const imageChars = "data:image/png;base64,".length + 40; // 62 chars per image
  const result = await rewriteInlineCidImages(
    html,
    async () => "data:image/png;base64," + "A".repeat(40),
    { totalBudgetChars: 100 } // first image fits, second exceeds what is left
  );
  assert.equal(result.resolved, 1);
  assert.equal(result.skippedOversize, 1);
  assert.equal(imageChars, 62);
});

await check("rewriteInlineCidImages: replacement is literal ($& in data URI survives)", async () => {
  const tricky = "data:image/png;base64,$&$1x";
  const result = await rewriteInlineCidImages(
    '<img src="cid:t@1">',
    async () => tricky
  );
  assert.ok(result.html.includes(`src="${tricky}"`));
});

await check("rewriteInlineCidImages: cid that is a prefix of another is not mis-replaced", async () => {
  const html = '<img src="cid:img@1"><img src="cid:img@12">';
  const result = await rewriteInlineCidImages(html, async (cid) =>
    cid === "img@1" ? IMG1 : null
  );
  assert.ok(result.html.includes(`src="${IMG1}"`));
  assert.ok(result.html.includes('src="cid:img@12"'));
});

await check("rewriteInlineCidImages: html without cids passes through untouched", async () => {
  const html = '<p>no images</p>';
  const result = await rewriteInlineCidImages(html, async () => IMG1);
  assert.equal(result.html, html);
  assert.equal(result.references, 0);
});

// --- resolveInlineImagesInHtml (Office unavailable outside the host) ---------
await check("resolveInlineImagesInHtml: without Office leaves html unchanged with stats", async () => {
  const html = '<img src="cid:a@1"><img src="cid:a@1">';
  const result = await resolveInlineImagesInHtml(html);
  assert.equal(result.html, html);
  assert.equal(result.references, 2);
  assert.equal(result.resolved, 0);
  assert.equal(result.unresolved, 2);
});

await check("resolveInlineImagesInHtml: html without cids short-circuits", async () => {
  const result = await resolveInlineImagesInHtml("<p>plain</p>");
  assert.equal(result.references, 0);
  assert.equal(result.html, "<p>plain</p>");
});

console.log(`${passed}/${passed} checks passed`);
