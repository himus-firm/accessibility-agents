/**
 * End-to-end benchmarks for the tools that take a file path, called through
 * tools/call as an MCP client does: path checks, reading the file, looking for
 * a config file in every parent folder, scanning and formatting the result.
 *
 * Most of their time outside the scanner is file system work, so these are
 * measured in walltime. The scanners alone are in scanners.bench.js.
 *
 * Run:  npm run bench:files
 */

import { test } from "vitest";
import { createServer } from "../server-core.js";
import { writeFileFixtures } from "./fixtures.js";

const server = createServer();
const files = writeFileFixtures();

async function call(name, args) {
  const result = await server._callTool({ name, arguments: args }, {});
  if (result.isError) {
    const text = (result.content || []).map((c) => c.text).join("\n");
    throw new Error(`${name} failed: ${text}`);
  }
  return result;
}

test("file tools", async ({ bench }) => {
  await bench("scan_office_document docx", async () => {
    await call("scan_office_document", { filePath: files.docx });
  }).run();

  await bench("scan_office_document pptx", async () => {
    await call("scan_office_document", { filePath: files.pptx });
  }).run();

  await bench("scan_office_document xlsx", async () => {
    await call("scan_office_document", { filePath: files.xlsx });
  }).run();

  await bench("scan_pdf_document", async () => {
    await call("scan_pdf_document", { filePath: files.pdf });
  }).run();

  await bench("scan_epub_document", async () => {
    await call("scan_epub_document", { filePath: files.epub });
  }).run();

  await bench("scan_markdown_document", async () => {
    await call("scan_markdown_document", { filePath: files.markdown });
  }).run();

  await bench("validate_caption_file", async () => {
    await call("validate_caption_file", { filePath: files.vtt });
  }).run();
});
