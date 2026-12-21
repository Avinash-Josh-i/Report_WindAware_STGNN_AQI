import { FileBlob, PresentationFile } from "@oai/artifact-tool";

const pptxPath = "D:/proposal presentation latex/-latex-presentation-beamer-template-tcioe-main/major project part a midstyle.pptx";
const deck = await PresentationFile.importPptx(await FileBlob.load(pptxPath));
const info = await deck.inspect({ kind: "slide,notes", maxChars: 4000 });
const lines = info.ndjson.split("\n").filter(Boolean);
console.log(`slides=${lines.filter((line) => line.includes('"kind":"slide"')).length}`);
console.log(`notes=${lines.filter((line) => line.includes('"kind":"notes"')).length}`);
