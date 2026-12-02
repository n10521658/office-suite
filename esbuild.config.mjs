import esbuild from "esbuild";
import process from "process";
import fs from "node:fs";
import { sharedOptions } from "./esbuild.shared.mjs";

const prod = process.argv[2] === "production";

// Mirror the installable files into dist/ after every build, including watch rebuilds.
const copyToDistPlugin = {
  name: "copy-to-dist",
  setup(build) {
    build.onEnd((result) => {
      if (result.errors.length > 0) return;
      fs.mkdirSync("dist", { recursive: true });
      for (const file of ["main.js", "manifest.json", "styles.css"]) {
        fs.copyFileSync(file, `dist/${file}`);
      }
    });
  },
};

const context = await esbuild.context({
  ...sharedOptions,
  banner: {
    js: "/* Office Suite for Obsidian - github.com/vishalrashmika/office-suite */",
  },
  entryPoints: ["src/main.ts"],
  external: [
    "obsidian",
    "electron",
    "@codemirror/autocomplete",
    "@codemirror/collab",
    "@codemirror/commands",
    "@codemirror/language",
    "@codemirror/lint",
    "@codemirror/search",
    "@codemirror/state",
    "@codemirror/view",
    "@lezer/common",
    "@lezer/highlight",
    "@lezer/lr",
  ],
  logLevel: "info",
  sourcemap: prod ? false : "inline",
  treeShaking: true,
  outfile: "main.js",
  minify: prod,
  plugins: [copyToDistPlugin],
});

if (prod) {
  await context.rebuild();
  process.exit(0);
} else {
  await context.watch();
}
