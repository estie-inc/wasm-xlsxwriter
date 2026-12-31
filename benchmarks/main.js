import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createRequire } from "node:module";
import * as groups from "./writers.js";

const RUNS = 10;
const TABLES = [
  { group: "inMemory", data: "mixed", counts: [1_000, 10_000, 100_000] },
  { group: "inMemory", data: "numbers", counts: [100_000] },
  { group: "inMemory", data: "text", counts: [100_000] },
  { group: "streaming", data: "mixed", counts: [1_000, 10_000, 100_000] },
];
const HEADER = Array.from({ length: 10 }, (_, column) => `column ${column}`);
const COLUMNS = {
  mixed: (i) => [
    `id-${i}`,
    `name ${i % 5_000}`,
    `city ${i % 50}`,
    `category ${i % 10}`,
    `note for row ${i}`,
    i * 1.25,
    i % 100,
    Math.sqrt(i),
    i * 125,
  ],
  numbers: (i) => Array.from({ length: 9 }, (_, column) => i * 1.25 + column),
  text: (i) => Array.from({ length: 9 }, (_, column) => `text ${i} in column ${column}`),
};

// xlsx reads and writes dates in the local time zone, and the others in UTC.
process.env.TZ = "UTC";

function createRows(data, count) {
  return Array.from({ length: count }, (_, i) => [...COLUMNS[data](i), new Date(Date.UTC(2026, 0, 1 + (i % 365)))]);
}

/** Checks that every library writes the same rows and the same date format. */
async function check() {
  const XLSX = createRequire(import.meta.url)("xlsx");
  for (const { group, data } of TABLES) {
    const rows = createRows(data, 1_000);
    for (const [library, load] of Object.entries(groups[group])) {
      const file = await (await load())(HEADER, rows);
      const { Sheets, SheetNames } = XLSX.read(file, { cellDates: true, cellNF: true });
      const sheet = Sheets[SheetNames[0]];
      assert.deepEqual(XLSX.utils.sheet_to_json(sheet, { header: 1, range: 1 }), rows, `${group} ${data} ${library}`);
      assert.equal(sheet.J2.z, "yyyy-mm-dd", `${group} ${data} ${library}`);
    }
  }
}

async function measure(group, data, library, count) {
  const write = await groups[group][library]();
  const rows = createRows(data, count);
  const before = process.memoryUsage.rss();
  const start = performance.now();
  const file = await write(HEADER, rows);
  const time = performance.now() - start;
  const memory = process.resourceUsage().maxRSS * 1024 - before;
  return { time, memory, size: file.length };
}

/** Runs each library once per round, so that a change in the load of the machine affects all of them. */
function measureAll(group, data, count) {
  const libraries = Object.keys(groups[group]);
  const results = Object.fromEntries(libraries.map((library) => [library, []]));
  for (let run = 0; run < RUNS; run++) {
    for (let i = 0; i < libraries.length; i++) {
      const library = libraries[(run + i) % libraries.length];
      // The peak memory is that of the whole process, so each run needs its own.
      const args = [import.meta.filename, group, data, library, count];
      results[library].push(JSON.parse(execFileSync(process.execPath, args, { encoding: "utf8" })));
    }
  }
  return results;
}

function median(values) {
  const sorted = values.toSorted((a, b) => a - b);
  return (sorted[Math.floor((sorted.length - 1) / 2)] + sorted[Math.ceil((sorted.length - 1) / 2)]) / 2;
}

function printTable({ group, data, counts }) {
  console.log(`\n${group}, ${data}\n`);
  console.log("| Rows | Library | Time (ms) | Fastest to slowest run (ms) | Peak memory (MB) | File size (MB) |");
  console.log("| ---: | --- | ---: | ---: | ---: | ---: |");
  for (const count of counts) {
    for (const [library, results] of Object.entries(measureAll(group, data, count))) {
      const times = results.map((result) => result.time);
      const range = `${Math.min(...times).toFixed(0)} to ${Math.max(...times).toFixed(0)}`;
      const memory = median(results.map((result) => result.memory)) / 1e6;
      const size = results[0].size / 1e6;
      const cells = [count.toLocaleString("en-US"), library, median(times).toFixed(0), range, memory.toFixed(0), size.toFixed(1)];
      console.log(`| ${cells.join(" | ")} |`);
    }
  }
}

if (process.argv.length > 2) {
  const [group, data, library, count] = process.argv.slice(2);
  console.log(JSON.stringify(await measure(group, data, library, Number(count))));
} else {
  await check();
  TABLES.forEach(printTable);
}
