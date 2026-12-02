// Checks that JSZip, bundled with the plugin's build options, works in a host that
// exposes an incomplete window.Buffer (as browser-hosted Obsidian does).
import assert from "node:assert/strict";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";
import esbuild from "esbuild";
import { sharedOptions } from "../esbuild.shared.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

const { outputFiles } = esbuild.buildSync({
  ...sharedOptions,
  absWorkingDir: root,
  stdin: {
    contents: `
      import JSZip from "jszip";
      export async function roundTrip(text) {
        const zip = new JSZip();
        zip.file("word/document.xml", text);
        const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
        const entry = (await JSZip.loadAsync(bytes)).file("word/document.xml");
        return entry ? entry.async("string") : null;
      }`,
    resolveDir: root,
  },
  write: false,
});

const sandbox = { module: { exports: {} }, setTimeout, clearTimeout, TextEncoder, TextDecoder, Blob };
sandbox.exports = sandbox.module.exports;
sandbox.window = sandbox.self = sandbox;
vm.createContext(sandbox);
vm.runInContext(
  `var Buffer = {
    from: (d) => typeof d === "string" ? new TextEncoder().encode(d) : new Uint8Array(d),
    isBuffer: (x) => x instanceof Uint8Array,
    alloc: (n) => new Uint8Array(n),
  };`,
  sandbox
);
vm.runInContext(outputFiles[0].text, sandbox);

const text = "<w:t>café 日本</w:t>";
assert.equal(await sandbox.module.exports.roundTrip(text), text);
console.log("✓ Zip packages round-trip in a host with an incomplete Buffer");
