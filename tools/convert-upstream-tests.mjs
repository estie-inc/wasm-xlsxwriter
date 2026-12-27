import { execFileSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = join(dirname(fileURLToPath(import.meta.url)), "..");

// `cargo publish` records the commit of the release in the crate, and cargo
// checks the crate against the checksum in rust/Cargo.lock.
const { packages } = JSON.parse(
  execFileSync("cargo", ["metadata", "--locked", "--format-version", "1"], { cwd: join(ROOT, "rust"), encoding: "utf-8" }),
);
const { manifest_path } = packages.find(({ name }) => name === "rust_xlsxwriter");
const { git } = JSON.parse(readFileSync(join(dirname(manifest_path), ".cargo_vcs_info.json"), "utf-8"));

const checkout = join(ROOT, "node_modules", ".cache", `rust_xlsxwriter-${git.sha1}`);
if (!existsSync(join(checkout, "Cargo.toml"))) {
  execFileSync("git", ["init", "--quiet", checkout]);
  execFileSync("git", ["-C", checkout, "fetch", "--quiet", "--depth", "1", "https://github.com/jmcnamara/rust_xlsxwriter.git", git.sha1], { stdio: "inherit" });
  execFileSync("git", ["-C", checkout, "-c", "advice.detachedHead=false", "checkout", "--quiet", "FETCH_HEAD"], { stdio: "inherit" });
}

execFileSync("cargo", ["run", "--quiet", "--release", "--", checkout], {
  cwd: join(ROOT, "rust", "tools", "test_converter"),
  stdio: "inherit",
});
