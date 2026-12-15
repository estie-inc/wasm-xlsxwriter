import { execFileSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");

// The commit of the rust_xlsxwriter release locked in rust/Cargo.lock.
const UPSTREAM_COMMIT = "c55145bbda2f22fa1d8218662016c46371202a4c";

const checkout = join(ROOT, "node_modules", ".cache", `rust_xlsxwriter-${UPSTREAM_COMMIT}`);
if (!existsSync(join(checkout, "Cargo.toml"))) {
  execFileSync("git", ["init", "--quiet", checkout]);
  execFileSync("git", ["-C", checkout, "fetch", "--quiet", "--depth", "1", "https://github.com/jmcnamara/rust_xlsxwriter.git", UPSTREAM_COMMIT], { stdio: "inherit" });
  execFileSync("git", ["-C", checkout, "-c", "advice.detachedHead=false", "checkout", "--quiet", "FETCH_HEAD"], { stdio: "inherit" });
}

const [, locked] = readFileSync(join(ROOT, "rust", "Cargo.lock"), "utf-8").match(/name = "rust_xlsxwriter"\nversion = "([^"]+)"/);
const [, checkedOut] = readFileSync(join(checkout, "Cargo.toml"), "utf-8").match(/^version = "([^"]+)"/m);
if (locked !== checkedOut) {
  throw new Error(`rust/Cargo.lock locks rust_xlsxwriter ${locked}, but UPSTREAM_COMMIT is ${checkedOut}. Set UPSTREAM_COMMIT to the commit of v${locked}.`);
}

execFileSync("cargo", ["run", "--quiet", "--release", "--", checkout], {
  cwd: join(ROOT, "rust", "tools", "test_converter"),
  stdio: "inherit",
});
