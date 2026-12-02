import { App, Notice, TFile } from "obsidian";

/** Copy a wikilink to a place inside a file. `subpath` starts with "#". */
export async function copyDeepLink(app: App, file: TFile, subpath: string): Promise<void> {
  const link = `[[${app.metadataCache.fileToLinktext(file, "")}${subpath}]]`;
  try {
    await navigator.clipboard.writeText(link);
    new Notice(`Copied link: ${link}`);
  } catch {
    new Notice(`Could not access the clipboard. Link: ${link}`);
  }
}
