import { execSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, symlinkSync, readFileSync, unlinkSync, writeFileSync } from "node:fs";
import { basename, join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");
const CACHE_DIR = join(ROOT, "node_modules", ".cache");
const BIN_DIR = join(ROOT, "node_modules", ".bin");
const BINARYEN_VERSION = 123;

// SHA-256 of the release archives. The wasm-bindgen version comes from
// rust/Cargo.lock, so its entries have to change together with that file.
const CHECKSUMS = {
  "wasm-bindgen-0.2.130-aarch64-apple-darwin.tar.gz": "b90ddb9357f584b1af897d58ad77e4cce2b48fc17e2a967bc249a87f72809444",
  "wasm-bindgen-0.2.130-x86_64-apple-darwin.tar.gz": "eb209c115b7cb95832423c1aa3f4d06d6c53f63ef74fc4b6fb79ef0b2eea5f10",
  "wasm-bindgen-0.2.130-x86_64-unknown-linux-musl.tar.gz": "9687f3bb551b9f66f37ed32a40d7913a00f7962db653054e56857bc306c3227f",
  "wasm-bindgen-0.2.130-aarch64-unknown-linux-musl.tar.gz": "99ffc93ce80081b91632e2b539b782821a8f3439ab0fddc645287462b2f55d3d",
  "binaryen-version_123-arm64-macos.tar.gz": "74428be348c1a09863e7b642a1fa948cabf8ec9561052233d8288e941951725b",
  "binaryen-version_123-x86_64-macos.tar.gz": "cc18b14d2b673d9c66bf54f31ff2b0ceb23ba5132455b893965ae2792f9e00dd",
  "binaryen-version_123-x86_64-linux.tar.gz": "e959f2170af4c20c552e9de3a0253704d6a9d2766e8fdb88e4d6ac4bae9388fe",
  "binaryen-version_123-aarch64-linux.tar.gz": "4b6bd61ba6cd3b18c993b4657d93426c782f9b91b74be0d38018cd8be1319376",
};

function getPlatform() {
  const key = `${process.platform}-${process.arch}`;
  const wasmBindgen = {
    "darwin-arm64": "aarch64-apple-darwin",
    "darwin-x64": "x86_64-apple-darwin",
    "linux-x64": "x86_64-unknown-linux-musl",
    "linux-arm64": "aarch64-unknown-linux-musl",
  }[key];
  const binaryen = {
    "darwin-arm64": "arm64-macos",
    "darwin-x64": "x86_64-macos",
    "linux-x64": "x86_64-linux",
    "linux-arm64": "aarch64-linux",
  }[key];
  if (!wasmBindgen) throw new Error(`Unsupported platform: ${key}`);
  return { wasmBindgen, binaryen };
}

function getWasmBindgenVersion() {
  const lockfile = readFileSync(join(ROOT, "rust", "Cargo.lock"), "utf-8");
  const match = lockfile.match(/name = "wasm-bindgen"\nversion = "([^"]+)"/);
  if (!match) throw new Error("wasm-bindgen version not found in rust/Cargo.lock");
  return match[1];
}

async function downloadAndExtract(url, destDir) {
  const res = await fetch(url);
  if (!res.ok) throw new Error(`Download failed: ${url} (${res.status})`);
  const buffer = Buffer.from(await res.arrayBuffer());
  const file = basename(url);
  const checksum = createHash("sha256").update(buffer).digest("hex");
  if (checksum !== CHECKSUMS[file]) {
    throw new Error(`Checksum of ${file} is ${checksum}, expected ${CHECKSUMS[file] ?? "an entry in scripts/setup.mjs"}`);
  }
  mkdirSync(destDir, { recursive: true });
  const tmp = join(destDir, "_download.tar.gz");
  writeFileSync(tmp, buffer);
  execSync(`tar xzf "${tmp}" -C "${destDir}"`);
  unlinkSync(tmp);
}

function link(target, name) {
  const linkPath = join(BIN_DIR, name);
  try { unlinkSync(linkPath); } catch {}
  mkdirSync(BIN_DIR, { recursive: true });
  symlinkSync(target, linkPath);
}

async function setupWasmBindgen() {
  const version = getWasmBindgenVersion();
  const platform = getPlatform().wasmBindgen;
  const dirName = `wasm-bindgen-${version}-${platform}`;
  const binPath = join(CACHE_DIR, dirName, "wasm-bindgen");

  if (!existsSync(binPath)) {
    const url = `https://github.com/wasm-bindgen/wasm-bindgen/releases/download/${version}/wasm-bindgen-${version}-${platform}.tar.gz`;
    console.log(`Downloading wasm-bindgen ${version}...`);
    await downloadAndExtract(url, CACHE_DIR);
  }

  link(binPath, "wasm-bindgen");
  console.log(`wasm-bindgen ${version} ok`);
}

async function setupWasmOpt() {
  const platform = getPlatform().binaryen;
  const dirName = `binaryen-version_${BINARYEN_VERSION}`;
  const binPath = join(CACHE_DIR, dirName, "bin", "wasm-opt");

  if (!existsSync(binPath)) {
    const url = `https://github.com/WebAssembly/binaryen/releases/download/version_${BINARYEN_VERSION}/binaryen-version_${BINARYEN_VERSION}-${platform}.tar.gz`;
    console.log(`Downloading binaryen ${BINARYEN_VERSION}...`);
    await downloadAndExtract(url, CACHE_DIR);
  }

  link(binPath, "wasm-opt");
  console.log(`wasm-opt ${BINARYEN_VERSION} ok`);
}

await setupWasmBindgen();
await setupWasmOpt();
