import { execFileSync } from "node:child_process";
import { writers } from "./writers.js";

const RUNS = 5;
const ROW_COUNTS = [10_000, 100_000];
const HEADER = ["id", "name", "city", "category", "note", "price", "quantity", "rate", "total", "date"];

function createRows(count) {
  return Array.from({ length: count }, (_, i) => [
    `id-${i}`,
    `name ${i % 5_000}`,
    `city ${i % 50}`,
    `category ${i % 10}`,
    `note for row ${i}`,
    i * 1.25,
    i % 100,
    Math.sqrt(i),
    i * 125,
    new Date(Date.UTC(2026, 0, 1 + (i % 365))),
  ]);
}

async function measure(name, count) {
  const write = await writers[name]();
  const rows = createRows(count);
  const before = process.memoryUsage.rss();
  const start = performance.now();
  const file = await write(HEADER, rows);
  const time = performance.now() - start;
  const memory = process.resourceUsage().maxRSS * 1024 - before;
  return { time, memory, size: file.length };
}

const median = (values) => values.toSorted((a, b) => a - b)[Math.floor(values.length / 2)];
const megabytes = (bytes) => (bytes / 1e6).toFixed(1);

const [name, count] = process.argv.slice(2);
if (name) {
  console.log(JSON.stringify(await measure(name, Number(count))));
} else {
  console.log("| Rows | Library | Time (ms) | Peak memory (MB) | File size (MB) |");
  console.log("| ---: | --- | ---: | ---: | ---: |");
  for (const count of ROW_COUNTS) {
    for (const name of Object.keys(writers)) {
      // The peak memory is that of the whole process, so each run needs its own.
      // xlsx writes dates in the local time zone and the others in UTC.
      const options = { encoding: "utf8", env: { ...process.env, TZ: "UTC" } };
      const results = Array.from({ length: RUNS }, () =>
        JSON.parse(execFileSync(process.execPath, [import.meta.filename, name, count], options)),
      );
      const time = median(results.map((result) => result.time));
      const memory = median(results.map((result) => result.memory));
      console.log(`| ${count.toLocaleString("en-US")} | ${name} | ${time.toFixed(0)} | ${megabytes(memory)} | ${megabytes(results[0].size)} |`);
    }
  }
}
