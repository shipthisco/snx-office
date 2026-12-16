/** DOCX package I/O: read, write, blank documents, HTML/plain-text conversion. */
export { readDocx, readPackage, REL } from './read-docx';
export { writeDocx, writePackage, type WriteOptions } from './write-docx';
export { createEmptyDocument } from './empty';
export { docToHtml, blocksToHtml, blocksToText, htmlToBlocks, textToBlocks, cssColor, type HtmlExportOptions } from './html';
export { scanXml, type XEl } from './xml-scan';
