import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

/** Bundling options shared by the plugin build and the browser-host test. */
export const sharedOptions = {
  bundle: true,
  alias: {
    immediate: path.resolve(__dirname, "src/core/shims/immediate.js"),
    setimmediate: path.resolve(__dirname, "src/core/shims/setimmediate.js"),
    lie: path.resolve(__dirname, "src/core/shims/lie.js"),
    jszip: path.resolve(__dirname, "node_modules/jszip/lib/index.js"),
    "readable-stream": path.resolve(__dirname, "node_modules/jszip/lib/readable-stream-browser.js"),
    stream: path.resolve(__dirname, "src/core/shims/stream.js"),
  },
  // Force dependencies onto their browser (Uint8Array) code paths. Browser-hosted
  // Obsidian defines a partial window.Buffer whose toString("utf-8") is wrong;
  // JSZip would detect it, assume Node, and fail to read any .docx/.xlsx/.pptx.
  define: { Buffer: "undefined" },
  format: "cjs",
  target: "es2020",
};
