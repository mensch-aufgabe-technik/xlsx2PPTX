#!/usr/bin/env node
import fs from "fs";
import path from "path";
import XLSX from "xlsx";
import PizZip from "pizzip";
import Docxtemplater from "docxtemplater";

// SheetJS ESM-Build bindet fs nicht automatisch ein → für readFile registrieren
XLSX.set_fs(fs);

// Verzeichniskonvention
const INPUT_DIR = "input_xlsx";
const TEMPLATE_DIR = "input_pptx";
const OUTPUT_DIR = "output_pptx";
const DEFAULT_TEMPLATE = "template.pptx";

function usage() {
  console.error(
    "Verwendung: node xlsx2PPTX.js <excel-datei.xlsx> [template.pptx]\n" +
      `  <excel-datei.xlsx>  Dateiname (in ${INPUT_DIR}/) oder vollständiger Pfad\n` +
      `  [template.pptx]     optional, Default: ${TEMPLATE_DIR}/${DEFAULT_TEMPLATE}`
  );
}

// Argument zu Pfad auflösen: existiert es als angegebener Pfad, diesen nehmen,
// sonst relativ zum Standardverzeichnis suchen.
function resolveInput(arg, baseDir) {
  if (fs.existsSync(arg)) return arg;
  const inDir = path.join(baseDir, arg);
  if (fs.existsSync(inDir)) return inDir;
  throw new Error(`Datei nicht gefunden: "${arg}" (auch nicht in ${baseDir}/)`);
}

const [excelArg, templateArg] = process.argv.slice(2);

if (!excelArg) {
  usage();
  process.exit(1);
}

let excelPath, templatePath;
try {
  excelPath = resolveInput(excelArg, INPUT_DIR);
  templatePath = resolveInput(templateArg ?? DEFAULT_TEMPLATE, TEMPLATE_DIR);
} catch (err) {
  console.error(`✗ ${err.message}`);
  process.exit(1);
}

const baseName = path.basename(excelPath, path.extname(excelPath));

// Sheetname auf 10 Zeichen kürzen und für Dateinamen unzulässige Zeichen ersetzen
function shortSheetName(name) {
  return name
    .replace(/[\\/:*?"<>|]/g, "_")
    .trim()
    .slice(0, 10);
}

// Output-Dateiname:
//  - 1 Sheet  → "<input>.pptx"
//  - n Sheets → "<input>_<lfd.Nr>_<gekürzter Sheetname>.pptx"
function outputPathFor(sheetName, index, multiSheet) {
  const name = multiSheet
    ? `${baseName}_${index + 1}_${shortSheetName(sheetName)}.pptx`
    : `${baseName}.pptx`;
  return path.join(OUTPUT_DIR, name);
}

// 1. Excel einlesen
const workbook = XLSX.readFile(excelPath);

// 2. Template einlesen
const templateBuffer = fs.readFileSync(templatePath);

// 3. Pro Zeile: Template befüllen → ZIP-Objekt zurückgeben
function renderSlide(data) {
  const zip = new PizZip(templateBuffer);
  const doc = new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters: { start: "{{", end: "}}" },
    // Leere Zellen liefert sheet_to_json gar nicht erst mit; ohne nullGetter
    // schriebe docxtemplater dafür "undefined" auf die Folie.
    nullGetter: () => "",
  });
  doc.render(data);
  return new PizZip(doc.getZip().generate({ type: "nodebuffer" }));
}

// Höchste vorkommende Zahl eines Regex-Treffers (Capture-Gruppe 1) ermitteln
function maxNum(text, regex) {
  let max = 0;
  for (const m of text.matchAll(regex)) {
    const n = parseInt(m[1], 10);
    if (n > max) max = n;
  }
  return max;
}

const SLIDE_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
const SLIDE_REL_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";

// 4. Alle befüllten Zips zu einer PPTX mergen
function mergeSlides(renderedZips) {
  const baseZip = renderedZips[0];

  let presXml = baseZip.file("ppt/presentation.xml").asText();
  let presRels = baseZip.file("ppt/_rels/presentation.xml.rels").asText();
  let contentTypes = baseZip.file("[Content_Types].xml").asText();

  // Vorhandene IDs ermitteln, damit neue garantiert kollisionsfrei sind:
  //  - rId: alle Relationships in presentation.xml.rels (nicht nur Folien!)
  //  - sldId: alle Folien-IDs in der sldIdLst
  let nextRId = maxNum(presRels, /Id="rId(\d+)"/g) + 1;
  let nextSldId = Math.max(256, maxNum(presXml, /<p:sldId[^>]*\bid="(\d+)"/g)) + 1;

  const newSlideRefs = [];
  const newRels = [];
  const newOverrides = [];

  for (let i = 1; i < renderedZips.length; i++) {
    const srcZip = renderedZips[i];
    const slideNum = i + 1; // Basis enthält slide1
    const rId = `rId${nextRId++}`;

    baseZip.file(
      `ppt/slides/slide${slideNum}.xml`,
      srcZip.file("ppt/slides/slide1.xml").asText()
    );
    const slideRelsXml = srcZip.file("ppt/slides/_rels/slide1.xml.rels")?.asText();
    if (slideRelsXml) {
      baseZip.file(`ppt/slides/_rels/slide${slideNum}.xml.rels`, slideRelsXml);
    }

    newSlideRefs.push(`<p:sldId id="${nextSldId++}" r:id="${rId}"/>`);
    newRels.push(
      `<Relationship Id="${rId}" Type="${SLIDE_REL_TYPE}" ` +
        `Target="slides/slide${slideNum}.xml"/>`
    );
    newOverrides.push(
      `<Override PartName="/ppt/slides/slide${slideNum}.xml" ` +
        `ContentType="${SLIDE_CONTENT_TYPE}"/>`
    );
  }

  // Alle neuen Folien gesammelt registrieren
  presXml = presXml.replace(
    "</p:sldIdLst>",
    `${newSlideRefs.join("")}</p:sldIdLst>`
  );
  presRels = presRels.replace(
    "</Relationships>",
    `${newRels.join("")}</Relationships>`
  );
  contentTypes = contentTypes.replace(
    "</Types>",
    `${newOverrides.join("")}</Types>`
  );

  baseZip.file("ppt/presentation.xml", presXml);
  baseZip.file("ppt/_rels/presentation.xml.rels", presRels);
  baseZip.file("[Content_Types].xml", contentTypes);

  return baseZip.generate({ type: "nodebuffer" });
}

// 5. Ausführen: jedes Sheet → eigene PPTX
fs.mkdirSync(OUTPUT_DIR, { recursive: true });

const sheetNames = workbook.SheetNames;
const multiSheet = sheetNames.length > 1;
let written = 0;

sheetNames.forEach((sheetName, index) => {
  const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

  if (rows.length === 0) {
    console.warn(`⚠ Sheet "${sheetName}" übersprungen (keine Datenzeilen)`);
    return;
  }

  const outputPath = outputPathFor(sheetName, index, multiSheet);
  const rendered = rows.map(renderSlide);
  const output = mergeSlides(rendered);
  fs.writeFileSync(outputPath, output);
  written++;
  console.log(`✓ ${outputPath} mit ${rows.length} Folien erstellt`);
});

if (written === 0) {
  console.error(`✗ Keine Datenzeilen in ${excelPath} gefunden`);
  process.exit(1);
}
