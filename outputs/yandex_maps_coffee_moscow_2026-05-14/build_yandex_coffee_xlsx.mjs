import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const rows = [
  ["Ссылка", "Название", "Количество отзывов"],
  ["https://yandex.com/maps/org/siyai_coffee/69151398816/", "Siyai Coffee", 723],
  ["https://yandex.com/maps/org/bollo/71543470941/", "Bollo", 703],
];

function csvEscape(value) {
  const text = String(value);
  return `"${text.replaceAll('"', '""')}"`;
}

const csv = rows.map((row) => row.map(csvEscape).join(",")).join("\n");
const workbook = await Workbook.fromCSV(csv, { sheetName: "Кофейни" });

const inspection = await workbook.inspect({
  kind: "table",
  range: "Кофейни!A1:C3",
  include: "values,formulas",
  tableMaxRows: 10,
  tableMaxCols: 5,
});
console.log(inspection.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "final formula error scan",
});
console.log(errors.ndjson);

await workbook.render({ sheetName: "Кофейни", range: "A1:C3", scale: 2 });

const outputDir = new URL("./", import.meta.url);
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(new URL("yandex_maps_coffee_moscow_no_site.xlsx", outputDir));
