/** DOCX editing layer: DocxEditor (selection, input, commands, toolbar, tables, clipboard, find & replace). */
export { DocxEditor, injectEditorCss, type Motion, type ApplyOpts } from './editor';
export * from './commands';
export * from './nav';
export { fragment, serialize, parseClipboard, cloneBlocks, INTERNAL_MIME } from './clipboard';
export { splitCell, resizeColumn } from './table-ui';
export * as actions from './actions';
export { countRevisions, resolveAllRevisions, commentRanges, type CommentRange } from './revisions';
export { applySetup, readSetup, caretSection, combine, PAPER, type PageSetup } from './page-setup';
export { outline, countStats, type Heading, type Counts } from './nav-pane';
