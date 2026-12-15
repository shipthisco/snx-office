import type { DocKind, EditorOptions, OfficeEditor } from '../core/types';
import { detectKind } from './detect';
import themeCss from '../core/theme.css?inline';

let themeInjected = false;
function injectTheme(): void {
  if (themeInjected) return;
  themeInjected = true;
  const s = document.createElement('style');
  s.dataset['snxOffice'] = 'theme';
  s.textContent = themeCss;
  document.head.append(s);
}

/**
 * Each editor is a separate chunk, loaded only when a file of that kind is opened.
 * Every module's index exports `create<Kind>Editor(host, options)`.
 */
const loaders: Record<DocKind, () => Promise<(host: HTMLElement, o: EditorOptions) => OfficeEditor>> = {
  docx: () => import('../docx/index').then((m) => m.createDocxEditor),
  xlsx: () => import('../xlsx/index').then((m) => m.createXlsxEditor),
  pdf: () => import('../pdf/index').then((m) => m.createPdfEditor),
};

export async function openDocument(
  host: HTMLElement,
  data: ArrayBuffer | Uint8Array,
  options: EditorOptions & { kind?: DocKind } = {}
): Promise<OfficeEditor> {
  injectTheme();
  const u8 = data instanceof Uint8Array ? data : new Uint8Array(data);
  const kind = options.kind ?? detectKind(u8, options.fileName);
  if (!kind) throw new Error('Unsupported file type');
  const create = await loaders[kind]();
  host.classList.add('snx-office');
  host.dataset['mode'] = options.mode ?? 'edit';
  const editor = create(host, options);
  await editor.load(u8);
  return editor;
}
