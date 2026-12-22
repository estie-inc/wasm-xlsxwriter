// Compares a workbook with the Excel file of a rust_xlsxwriter integration
// test, ported from the comparison in the rust_xlsxwriter test helpers.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
// Copyright 2022-2026, John McNamara, jmcnamara@cpan.org

import { createHash } from "crypto";
import fs from "fs";
import path from "path";
import unzipper from "unzipper";
import { expect } from "vitest";
import type { Workbook } from "wasm-xlsxwriter/web";

export interface CompareOptions {
  ignoreFiles?: string[];
  ignoreElements?: Record<string, string>;
  ignoreSpans?: boolean;
}

export function readInput(relativePath: string): Uint8Array {
  return fs.readFileSync(path.join(__dirname, "input", relativePath));
}

export function range(start: number, end: number): number[] {
  return Array.from({ length: end - start }, (_, i) => start + i);
}

export function getAutofilterData(): [string, string, number, string][] {
  return [
    ["East", "Apple", 9000, "July"],
    ["East", "Apple", 5000, "July"],
    ["South", "Orange", 9000, "September"],
    ["North", "Apple", 2000, "November"],
    ["West", "Apple", 9000, "November"],
    ["South", "Pear", 7000, "October"],
    ["North", "Pear", 9000, "August"],
    ["West", "Orange", 1000, "December"],
    ["West", "Grape", 1000, "November"],
    ["South", "Pear", 10000, "April"],
    ["West", "Grape", 6000, "January"],
    ["South", "Orange", 3000, "May"],
    ["North", "Apple", 3000, "December"],
    ["South", "Apple", 7000, "February"],
    ["West", "Grape", 1000, "December"],
    ["East", "Grape", 8000, "February"],
    ["South", "Grape", 10000, "June"],
    ["West", "Pear", 7000, "December"],
    ["South", "Apple", 2000, "October"],
    ["East", "Grape", 7000, "December"],
    ["North", "Grape", 6000, "April"],
    ["East", "Pear", 8000, "February"],
    ["North", "Apple", 7000, "August"],
    ["North", "Orange", 7000, "July"],
    ["North", "Apple", 6000, "June"],
    ["South", "Grape", 8000, "September"],
    ["West", "Apple", 3000, "October"],
    ["South", "Orange", 10000, "November"],
    ["West", "Grape", 4000, "July"],
    ["North", "Orange", 5000, "August"],
    ["East", "Orange", 1000, "November"],
    ["East", "Orange", 4000, "October"],
    ["North", "Grape", 5000, "August"],
    ["East", "Apple", 1000, "December"],
    ["South", "Apple", 10000, "March"],
    ["East", "Grape", 7000, "October"],
    ["West", "Grape", 1000, "September"],
    ["East", "Grape", 10000, "October"],
    ["South", "Orange", 8000, "March"],
    ["North", "Apple", 4000, "July"],
    ["South", "Orange", 5000, "July"],
    ["West", "Apple", 4000, "June"],
    ["East", "Apple", 5000, "April"],
    ["North", "Pear", 3000, "August"],
    ["East", "Grape", 9000, "November"],
    ["North", "Orange", 8000, "October"],
    ["East", "Apple", 10000, "June"],
    ["South", "Pear", 1000, "December"],
    ["North", "Grape", 10000, "July"],
    ["East", "Grape", 6000, "February"],
  ];
}

export async function assertMatchesExcel(
  workbook: Workbook,
  name: string,
  options: CompareOptions = {},
): Promise<void> {
  const expected = await readZip(readInput(`${name}.xlsx`), options);
  const actual = await readZip(workbook.saveToBufferSync(), options);

  expect([...actual.keys()].sort()).toEqual([...expected.keys()].sort());
  for (const [filename, expectedData] of expected) {
    const [exp, got] = normalize(filename, expectedData, actual.get(filename) ?? "", options);
    expect([filename, ...got]).toEqual([filename, ...exp]);
  }
}

const BINARY = [".png", ".jpeg", ".bmp", ".gif", ".bin"];

async function readZip(data: Uint8Array, options: CompareOptions): Promise<Map<string, string>> {
  const files = new Map<string, string>();
  const directory = await unzipper.Open.buffer(Buffer.from(data));
  for (const entry of directory.files) {
    if (options.ignoreFiles?.includes(entry.path)) {
      continue;
    }
    const content = await entry.buffer();
    files.set(
      entry.path,
      BINARY.some((ext) => entry.path.endsWith(ext))
        ? `checksum = ${createHash("sha1").update(content).digest("hex")}`
        : content.toString("utf8"),
    );
  }
  return files;
}

function normalize(filename: string, exp: string, got: string, options: CompareOptions): [string[], string[]] {
  const utcDate = /\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z/g;
  const spans = / spans="\d+:\d+"/g;
  if (filename === "docProps/core.xml") {
    exp = exp.replaceAll("John", "").replace(utcDate, "");
    got = got.replace(utcDate, "");
  }
  if (filename === "xl/workbook.xml") {
    const workbookView = /<workbookView xWindow="\d+" yWindow="\d+" windowWidth="\d+" windowHeight="\d+"/;
    const calcPr = /<calcPr[^>]*>/;
    exp = exp.replace(workbookView, "<workbookView").replace(calcPr, "<calcPr/>");
    got = got.replace(workbookView, "<workbookView").replace(calcPr, "<calcPr/>");
  }
  if (filename.startsWith("xl/charts/chart")) {
    exp = renumberAxisIds(exp.replace(/000000000000\d+/g, ""));
    got = renumberAxisIds(got);
  }
  if (filename.endsWith(".vml")) {
    exp = untitleImages(exp);
    got = untitleImages(got);
  }
  if (options.ignoreSpans && filename.startsWith("xl/worksheets/sheet")) {
    exp = exp.replace(spans, "");
    got = got.replace(spans, "");
  }

  let expElements = filename.endsWith(".vml") ? vmlToVec(exp) : xmlToVec(exp);
  let gotElements = filename.endsWith(".vml") ? vmlToVec(got) : xmlToVec(got);

  if (filename === "[Content_Types].xml" || filename.endsWith(".rels")) {
    expElements = sortElements(expElements);
    gotElements = sortElements(gotElements);
  }

  const ignore = options.ignoreElements?.[filename];
  if (ignore !== undefined) {
    const pattern = new RegExp(ignore);
    expElements = expElements.filter((element) => !pattern.test(element));
    gotElements = gotElements.filter((element) => !pattern.test(element));
  }
  return [expElements, gotElements];
}

// The upstream tests pin chart axis ids to the values in the Excel files with
// a method hidden from the API. Without it the ids come from the chart number,
// so they are compared by order of first appearance, which keeps the links
// between axes.
function renumberAxisIds(xml: string): string {
  const ids = new Map<string, number>();
  return xml.replace(/(<c:(?:axId|crossAx) val=")(\d+)"/g, (_, prefix: string, id: string) => {
    if (!ids.has(id)) {
      ids.set(id, ids.size);
    }
    return `${prefix}${ids.get(id)}"`;
  });
}

// Upstream titles an image in VML after the file it was read from, while an
// image made from a buffer is titled "image".
function untitleImages(vml: string): string {
  return vml.replace(/(<v:imagedata [^>]*o:title=")[^"]*"/g, '$1"');
}

function xmlToVec(xml: string): string[] {
  return xml.split(/>\s*</).map((token) => {
    let element = token.trim().replaceAll("\r", "");
    if (!element.startsWith("<")) {
      element = `<${element}`;
    }
    if (!element.endsWith(">")) {
      element = `${element}>`;
    }
    return element;
  });
}

function vmlToVec(vml: string): string[] {
  const flattened = vml
    .replace(/[\r\n]/g, "")
    .replace(/\s+/g, " ")
    .replaceAll("; ", ";")
    .replaceAll("'", '"')
    .replaceAll("<x:Anchor> ", "<x:Anchor>");
  return xmlToVec(flattened);
}

function sortElements(elements: string[]): string[] {
  const [first = "", second = "", ...rest] = elements;
  const last = rest.pop() ?? "";
  return [first, second, ...rest.sort(), last];
}
