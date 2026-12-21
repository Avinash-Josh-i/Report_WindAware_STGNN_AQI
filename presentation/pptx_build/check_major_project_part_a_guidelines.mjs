import { FileBlob, PresentationFile } from "@oai/artifact-tool";

const pptxPath = "D:/proposal presentation latex/-latex-presentation-beamer-template-tcioe-main/major project part a guidelines.pptx";
const deck = await PresentationFile.importPptx(await FileBlob.load(pptxPath));
const info = await deck.inspect({ kind: "slide,notes", maxChars: 8000 });
const lines = info.ndjson.split("\n").filter(Boolean);
const slideCount = lines.filter((line) => line.includes('"kind":"slide"')).length;
const notesCount = lines.filter((line) => line.includes('"kind":"notes"')).length;
console.log(`slides=${slideCount}`);
console.log(`notes=${notesCount}`);
