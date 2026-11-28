/**
 * CPU benchmarks for the scanners, with every input already in memory.
 *
 * The string-input tools are called through tools/call, as an MCP client
 * does, so input validation and result formatting are measured too. The
 * document scanners are called on a buffer: reading the file and looking for
 * a config file is file system work, measured in file-tools.bench.js.
 *
 * Run:  npm run bench:scanners
 */

import { test } from "vitest";
import { createServer, scanOfficeDocument, scanPdf } from "../server-core.js";
import { scanEpub } from "../tools/epub-tools.js";
import { scanMarkdown } from "../tools/markdown-tools.js";
import {
  buildDocx,
  buildEpub,
  buildHtmlPage,
  buildMarkdown,
  buildPdf,
  buildPptx,
  buildProse,
  buildXlsx,
} from "./fixtures.js";

const server = createServer();
const html = buildHtmlPage();
const prose = buildProse();
const docx = buildDocx();
const pptx = buildPptx();
const xlsx = buildXlsx();
const pdf = buildPdf();
const epub = buildEpub();
const markdown = buildMarkdown();

// The defaults the config loaders return when no config file exists.
const CONFIG = { enabled: true, disabledRules: [], severityFilter: ["error", "warning", "tip"] };

async function call(name, args) {
  const result = await server._callTool({ name, arguments: args }, {});
  if (result.isError) {
    const text = (result.content || []).map((c) => c.text).join("\n");
    throw new Error(`${name} failed: ${text}`);
  }
  return result;
}

const PALETTE = [
  ["#1a1a1a", "#ffffff"], ["#767676", "#ffffff"], ["#0055aa", "#f5f5f5"], ["#ff0000", "#00ff00"],
  ["#fff", "#000"], ["#336699", "#ccddee"], ["#999", "#fff"], ["#2e7d32", "#e8f5e9"],
];

test("color", async ({ bench }) => {
  await bench("check_contrast", async () => {
    for (const [foreground, background] of PALETTE) await call("check_contrast", { foreground, background });
  }).run();

  await bench("check_apca_contrast", async () => {
    for (const [foreground, background] of PALETTE) await call("check_apca_contrast", { foreground, background });
  }).run();

  await bench("check_color_blindness", async () => {
    await call("check_color_blindness", { colors: PALETTE.flat() });
  }).run();
});

test("html", async ({ bench }) => {
  await bench("check_heading_structure", async () => {
    await call("check_heading_structure", { html });
  }).run();

  await bench("check_link_text", async () => {
    await call("check_link_text", { html });
  }).run();

  await bench("check_form_labels", async () => {
    await call("check_form_labels", { html });
  }).run();
});

test("text", async ({ bench }) => {
  await bench("check_reading_level", async () => {
    await call("check_reading_level", { text: prose });
  }).run();

  await bench("scanMarkdown", () => {
    scanMarkdown(markdown, CONFIG);
  }).run();
});

test("documents", async ({ bench }) => {
  await bench("scanOfficeDocument docx", () => {
    scanOfficeDocument(docx, ".docx", CONFIG);
  }).run();

  await bench("scanOfficeDocument pptx", () => {
    scanOfficeDocument(pptx, ".pptx", CONFIG);
  }).run();

  await bench("scanOfficeDocument xlsx", () => {
    scanOfficeDocument(xlsx, ".xlsx", CONFIG);
  }).run();

  await bench("scanPdf", () => {
    scanPdf(pdf, CONFIG);
  }).run();

  await bench("scanEpub", () => {
    scanEpub(epub, CONFIG);
  }).run();
});
