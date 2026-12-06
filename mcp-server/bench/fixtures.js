/**
 * Deterministic inputs for the benchmarks: a long web page, Word, PowerPoint,
 * Excel, PDF and ePub files, a markdown document and a WebVTT caption file.
 *
 * Each one has a realistic mix of passing and failing content, so the scanners
 * walk their reporting paths as well as their parsing paths. Nothing here is
 * random: the same inputs are built on every run, so results stay comparable.
 */

import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { writeZip } from "../lib/zip.js";

// The file tools only read paths under the working directory or the home
// directory, and the benchmarks run from mcp-server/. node_modules/.cache keeps
// the generated files out of git and out of the repository's markdown linters.
export const FIXTURE_DIR = join(dirname(fileURLToPath(import.meta.url)), "..", "node_modules", ".cache", "a11y-bench");

const PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC",
  "base64",
);

const SENTENCES = [
  "Enrollment rose in every term after the new advising program started.",
  "Students who met an advisor twice were more likely to finish the year.",
  "The survey asked about transport, housing, childcare and paid work.",
  "Most respondents said that evening classes made study possible.",
  "Screen reader users reported that the old portal was hard to navigate.",
  "The library extended its hours during the examination period.",
  "Funding for the pilot came from a regional accessibility grant.",
  "Results are preliminary and will be reviewed by the committee.",
];

const sentence = (i) => SENTENCES[i % SENTENCES.length];

/** Build a ZIP from name and content pairs. Every part is deflated. */
function zip(parts) {
  const entries = parts.map(([name, data]) => ({
    name,
    method: name === "mimetype" ? 0 : 8,
    raw: Buffer.from(data),
    crc: 0,
    cSize: 0,
    uSize: 0,
  }));
  // writeZip computes sizes and CRCs only for replaced parts, so replace all.
  return writeZip(entries, new Map(entries.map((e) => [e.name, e.raw])));
}

function coreXml(title) {
  return (
    `<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="cp" xmlns:dc="dc">` +
    `${title ? `<dc:title>${title}</dc:title>` : ""}<dc:creator>Research Office</dc:creator>` +
    `</cp:coreProperties>`
  );
}

/** A web page with landmarks, nested headings, many links and two forms per section. */
export function buildHtmlPage(sections = 120) {
  const out = [
    `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Annual report</title></head><body>`,
    `<header><nav aria-label="Main"><ul>`,
  ];
  for (let i = 0; i < 20; i++) out.push(`<li><a href="/section/${i}">Section ${i} overview</a></li>`);
  out.push(`</ul></nav></header><main><h1>Annual accessibility report</h1>`);
  for (let s = 0; s < sections; s++) {
    // Every 15th section skips a level, and every 40th repeats the h1.
    const top = s % 40 === 39 ? "h1" : "h2";
    out.push(`<section><${top} id="s${s}">Section ${s}: ${sentence(s)}</${top}>`);
    out.push(`<p>${sentence(s + 1)} ${sentence(s + 2)} <a href="/details/${s}">Read the full results for section ${s}</a>.</p>`);
    out.push(s % 15 === 14 ? `<h4>Notes</h4>` : `<h3>Notes for section ${s}</h3>`);
    out.push(`<p>${sentence(s + 3)} <a href="/more/${s}">${s % 3 === 0 ? "click here" : `Method notes ${s}`}</a></p>`);
    out.push(`<p><a href="/download/${s}" aria-label="Download data for section ${s}"><img src="dl.png" alt=""></a>`);
    out.push(`<a href="/x/${s}">${s % 7 === 0 ? "" : `Appendix ${s}`}</a></p>`);
    if (s % 10 === 9) out.push(`<h3></h3>`);
    out.push(`<form action="/feedback/${s}"><label for="name${s}">Name</label><input id="name${s}" name="name" type="text">`);
    out.push(`<input id="email${s}" name="email" type="email" placeholder="Email">`);
    out.push(`<select id="topic${s}" name="topic" aria-label="Topic"><option>General</option></select>`);
    out.push(`<textarea id="msg${s}" name="msg" title="Message"></textarea>`);
    out.push(`<input type="hidden" name="token" value="t${s}"><input type="submit" value="Send"></form></section>`);
  }
  out.push(`</main><footer><p>${sentence(0)}</p></footer></body></html>`);
  return out.join("\n");
}

/** A report-sized Word document: headings, paragraphs, pictures and tables. */
export function buildDocx(sections = 80) {
  const body = [];
  let pic = 0;
  for (let s = 0; s < sections; s++) {
    const level = s % 12 === 11 ? 4 : s % 3 === 0 ? 1 : 2;
    body.push(`<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr><w:r><w:t>Section ${s}</w:t></w:r></w:p>`);
    for (let p = 0; p < 6; p++) {
      body.push(`<w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr><w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>${sentence(s + p)}</w:t></w:r></w:p>`);
    }
    if (s % 2 === 0) {
      pic++;
      const descr = pic % 3 === 0 ? "" : ` descr="Chart of results for section ${s}"`;
      body.push(
        `<w:p><w:r><w:drawing><wp:inline><wp:docPr id="${pic}" name="Picture ${pic}"${descr}/>` +
          `<a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>` +
          `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
      );
    }
    if (s % 4 === 1) {
      const header = s % 8 === 1 ? `<w:trPr><w:tblHeader/></w:trPr>` : "";
      const rows = [];
      for (let r = 0; r < 8; r++) {
        const cells = [];
        for (let c = 0; c < 4; c++) cells.push(`<w:tc><w:p><w:r><w:t>R${r}C${c}</w:t></w:r></w:p></w:tc>`);
        rows.push(`<w:tr>${r === 0 ? header : ""}${cells.join("")}</w:tr>`);
      }
      body.push(`<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/></w:tblPr>${rows.join("")}</w:tbl>`);
    }
  }
  const doc =
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="w" xmlns:wp="wp" xmlns:a="a" xmlns:pic="pic" xmlns:r="r">` +
    `<w:body>${body.join("")}</w:body></w:document>`;
  return zip([
    ["[Content_Types].xml", `<?xml version="1.0"?><Types/>`],
    ["docProps/core.xml", coreXml("Annual accessibility report")],
    ["docProps/app.xml", `<?xml version="1.0"?><Properties/>`],
    ["word/document.xml", doc],
    ["word/styles.xml", `<?xml version="1.0"?><w:styles xmlns:w="w"/>`],
    ["word/_rels/document.xml.rels", `<?xml version="1.0"?><Relationships><Relationship Id="rId9" Target="media/image1.png"/></Relationships>`],
    ["word/media/image1.png", PNG],
  ]);
}

/** A slide deck: each slide has a title, text and one or two pictures. */
export function buildPptx(slides = 40) {
  const parts = [
    ["[Content_Types].xml", `<?xml version="1.0"?><Types/>`],
    ["docProps/core.xml", coreXml("")],
    ["docProps/app.xml", `<?xml version="1.0"?><Properties/>`],
    ["ppt/presentation.xml", `<?xml version="1.0"?><p:presentation xmlns:p="p"/>`],
  ];
  for (let n = 1; n <= slides; n++) {
    const title = n % 5 === 0 ? "" : `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>Slide ${n}</a:t></a:r></a:p></p:txBody></p:sp>`;
    const pics = [];
    for (let k = 0; k < 2; k++) {
      const descr = (n + k) % 3 === 0 ? "" : ` descr="Diagram ${n}.${k}"`;
      pics.push(`<p:pic><p:nvPicPr><p:cNvPr id="${10 + k}" name="Picture ${k}"${descr}/></p:nvPicPr></p:pic>`);
    }
    const slide =
      `<?xml version="1.0"?><p:sld xmlns:p="p" xmlns:a="a"><p:cSld><p:spTree>${title}` +
      `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content 2"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>${sentence(n)} ${sentence(n + 1)}</a:t></a:r></a:p></p:txBody></p:sp>` +
      `${pics.join("")}</p:spTree></p:cSld></p:sld>`;
    parts.push([`ppt/slides/slide${n}.xml`, slide]);
  }
  return zip(parts);
}

/** A workbook with many sheets, a few still carrying default names. */
export function buildXlsx(sheets = 60) {
  const list = [];
  for (let n = 1; n <= sheets; n++) {
    const name = n % 4 === 0 ? `Sheet${n}` : `Results ${n}`;
    list.push(`<sheet name="${name}" sheetId="${n}" r:id="rId${n}"/>`);
  }
  return zip([
    ["[Content_Types].xml", `<?xml version="1.0"?><Types/>`],
    ["docProps/core.xml", coreXml("Survey results")],
    ["docProps/app.xml", `<?xml version="1.0"?><Properties/>`],
    ["xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns:r="r"><sheets>${list.join("")}</sheets></workbook>`],
  ]);
}

/** A tagged multi-page PDF with fonts and text streams. */
export function buildPdf(pages = 150) {
  const objs = [
    `1 0 obj<</Type/Catalog/Pages 2 0 R/MarkInfo<</Marked true>>/StructTreeRoot 3 0 R/Lang(en-US)>>endobj`,
    `2 0 obj<</Type/Pages/Count ${pages}>>endobj`,
    `3 0 obj<</Type/StructTreeRoot/K[]>>endobj`,
    `4 0 obj<</Type/Font/Subtype/Type1/BaseFont/Helvetica/FontFile2 5 0 R>>endobj`,
    `6 0 obj<</Title(Annual accessibility report)/Author(Research Office)>>endobj`,
  ];
  for (let p = 0; p < pages; p++) {
    const id = 10 + p * 2;
    const text = `BT /F1 12 Tf 72 720 Td (${sentence(p)}) Tj 0 -14 Td (${sentence(p + 1)}) Tj ET`;
    objs.push(`${id} 0 obj<</Type/Page/Parent 2 0 R/Resources<</Font<</F1 4 0 R>>>>/Contents ${id + 1} 0 R>>endobj`);
    objs.push(`${id + 1} 0 obj<</Length ${text.length}>>stream\n${text}\nendstream endobj`);
  }
  return Buffer.from(`%PDF-1.7\n${objs.join("\n")}\ntrailer<</Root 1 0 R/Info 6 0 R>>\n%%EOF\n`, "latin1");
}

/** An EPUB 3 book with accessibility metadata, a nav document and chapters. */
export function buildEpub(chapters = 30) {
  const manifest = [`<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>`];
  const spine = [];
  const parts = [
    ["mimetype", "application/epub+zip"],
    ["META-INF/container.xml", `<?xml version="1.0"?><container><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>`],
  ];
  const navItems = [];
  for (let c = 1; c <= chapters; c++) {
    manifest.push(`<item id="c${c}" href="chapter${c}.xhtml" media-type="application/xhtml+xml"/>`);
    manifest.push(`<item id="img${c}" href="images/figure${c}.png" media-type="image/png"/>`);
    spine.push(`<itemref idref="c${c}"/>`);
    navItems.push(`<li><a href="chapter${c}.xhtml">Chapter ${c}</a></li>`);
    const paras = [];
    for (let p = 0; p < 12; p++) paras.push(`<p>${sentence(c + p)} ${sentence(c + p + 3)}</p>`);
    const alt = c % 4 === 0 ? "" : ` alt="Figure ${c}: ${sentence(c)}"`;
    parts.push([
      `OEBPS/chapter${c}.xhtml`,
      `<?xml version="1.0"?><html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"${c % 6 === 0 ? "" : ` xml:lang="en"`}>` +
        `<head><title>Chapter ${c}</title></head><body><section epub:type="chapter"><h1>Chapter ${c}</h1>` +
        `<h2>Background</h2>${paras.slice(0, 6).join("")}<img src="images/figure${c}.png"${alt}/>` +
        `<h2>Findings</h2>${paras.slice(6).join("")}<table><tr><th>Term</th><th>Count</th></tr><tr><td>Fall</td><td>${c * 10}</td></tr></table>` +
        `</section></body></html>`,
    ]);
    parts.push([`OEBPS/images/figure${c}.png`, PNG]);
  }
  const opf =
    `<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid">` +
    `<metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:identifier id="uid">urn:uuid:bench</dc:identifier>` +
    `<dc:title>Annual accessibility report</dc:title><dc:language>en</dc:language><dc:creator>Research Office</dc:creator>` +
    `<meta property="schema:accessMode">textual</meta><meta property="schema:accessMode">visual</meta>` +
    `<meta property="schema:accessibilityFeature">structuralNavigation</meta>` +
    `<meta property="schema:accessibilityFeature">alternativeText</meta>` +
    `<meta property="schema:accessibilityHazard">none</meta>` +
    `<meta property="dcterms:conformsTo">EPUB Accessibility 1.1 - WCAG 2.2 Level AA</meta>` +
    `</metadata><manifest>${manifest.join("")}</manifest><spine>${spine.join("")}</spine></package>`;
  parts.splice(2, 0, ["OEBPS/content.opf", opf]);
  parts.push([
    "OEBPS/nav.xhtml",
    `<?xml version="1.0"?><html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="en">` +
      `<head><title>Contents</title></head><body><nav epub:type="toc"><ol>${navItems.join("")}</ol></nav></body></html>`,
  ]);
  return zip(parts);
}

/** A long markdown document with links, images, tables, code and headings. */
export function buildMarkdown(sections = 200) {
  const out = ["# Accessibility guide", "", sentence(0), ""];
  for (let s = 0; s < sections; s++) {
    out.push(s % 25 === 24 ? `#### Section ${s}` : `## Section ${s}`, "");
    out.push(`${sentence(s)} See [the section ${s} checklist](https://example.com/checklist/${s}).`);
    out.push(`${sentence(s + 1)} [${s % 5 === 0 ? "click here" : `Results for ${s}`}](https://example.com/r/${s}) and [https://example.com/raw/${s}](https://example.com/raw/${s}).`, "");
    out.push(`![${s % 6 === 0 ? "" : s % 6 === 1 ? "screenshot" : `Bar chart of section ${s} results`}](images/s${s}.png)`, "");
    out.push(`### Details ${s}`, "");
    out.push("| Term | Enrolled | Completed |", "| --- | ---: | ---: |");
    for (let r = 0; r < 4; r++) out.push(`| T${r} | ${100 + r * s} | ${80 + r * s} |`);
    out.push("");
    if (s % 4 === 0) out.push("```js", `const section = ${s}; // [not a link](here)`, "```", "");
    if (s % 9 === 0) out.push(`<img src="badge${s}.svg">`, "");
  }
  return out.join("\n");
}

/** A WebVTT file with speaker labels and a few overlapping or fast cues. */
export function buildVtt(cues = 600) {
  const ts = (ms) => {
    const h = String(Math.floor(ms / 3600000)).padStart(2, "0");
    const m = String(Math.floor(ms / 60000) % 60).padStart(2, "0");
    const s = String(Math.floor(ms / 1000) % 60).padStart(2, "0");
    return `${h}:${m}:${s}.${String(ms % 1000).padStart(3, "0")}`;
  };
  const out = ["WEBVTT", ""];
  let t = 0;
  for (let i = 0; i < cues; i++) {
    const start = i % 50 === 49 ? t - 500 : t;
    const length = i % 30 === 29 ? 800 : 3000;
    out.push(String(i + 1), `${ts(start)} --> ${ts(start + length)}`, `<v Speaker ${i % 3}>${sentence(i)}`, "");
    t = start + length + 200;
  }
  return out.join("\n");
}

/** A long passage of plain prose for the reading level tool. */
export function buildProse(paragraphs = 60) {
  const out = [];
  for (let p = 0; p < paragraphs; p++) {
    const ss = [];
    for (let s = 0; s < 6; s++) ss.push(sentence(p + s));
    out.push(ss.join(" "));
  }
  return out.join("\n\n");
}

/** Write every file fixture to disk and return their absolute paths. */
export function writeFileFixtures() {
  mkdirSync(FIXTURE_DIR, { recursive: true });
  const files = {
    docx: ["report.docx", buildDocx()],
    pptx: ["deck.pptx", buildPptx()],
    xlsx: ["survey.xlsx", buildXlsx()],
    pdf: ["report.pdf", buildPdf()],
    epub: ["book.epub", buildEpub()],
    markdown: ["guide.md", buildMarkdown()],
    vtt: ["captions.vtt", buildVtt()],
  };
  const paths = {};
  for (const [key, [name, data]] of Object.entries(files)) {
    const path = join(FIXTURE_DIR, name);
    writeFileSync(path, data);
    paths[key] = path;
  }
  return paths;
}
