import fs from "node:fs/promises";
import path from "node:path";
import { pathToFileURL } from "node:url";

const runtimeModules = process.env.CODEX_PRIMARY_RUNTIME_NODE_MODULES;
if (!runtimeModules) {
  throw new Error("CODEX_PRIMARY_RUNTIME_NODE_MODULES is not set");
}
const artifactToolUrl = pathToFileURL(
  path.join(runtimeModules, "@oai/artifact-tool/dist/artifact_tool.mjs"),
);
const { FileBlob, SpreadsheetFile } = await import(artifactToolUrl.href);

const files = process.argv.slice(2);
if (!files.length) {
  throw new Error("Pass one or more .xlsx files");
}

for (const filename of files) {
  const input = await FileBlob.load(filename);
  const workbook = await SpreadsheetFile.importXlsx(input);
  const inspection = await workbook.inspect({
    kind: "sheet,formula,drawing",
    maxChars: 5000,
    options: { maxResults: 100 },
  });
  process.stdout.write(`FILE ${filename}\n${inspection.ndjson}\n`);

  const sheetInspection = await workbook.inspect({
    kind: "sheet",
    include: "id,name",
    maxChars: 3000,
  });
  const sheetNames = [];
  for (const line of String(sheetInspection.ndjson || "").split("\n")) {
    try {
      const value = JSON.parse(line);
      if (value?.name) sheetNames.push(value.name);
    } catch {
      // Non-JSON summary lines are intentionally ignored.
    }
  }
  const outputDir = path.join(
    path.dirname(filename),
    `${path.basename(filename, ".xlsx")}_sheets`,
  );
  await fs.mkdir(outputDir, { recursive: true });
  for (const sheetName of [...new Set(sheetNames)]) {
    const preview = await workbook.render({
      sheetName,
      autoCrop: "all",
      scale: 1,
      format: "png",
    });
    const bytes = new Uint8Array(await preview.arrayBuffer());
    const safeName = sheetName.replaceAll(/[\\/:*?"<>|]/g, "_");
    await fs.writeFile(path.join(outputDir, `${safeName}.png`), bytes);
  }
}
