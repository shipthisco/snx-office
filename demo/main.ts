import { defineSnxOffice, MIME, type SnxOfficeElement } from '../src/index';
import { download } from '../src/core/dom';

defineSnxOffice();
const host = document.getElementById('host') as SnxOfficeElement;
const status = document.getElementById('status')!;
const fixtures = import.meta.glob('../fixtures/*.{docx,xlsx,pdf}', { query: '?url', import: 'default', eager: true }) as Record<string, string>;
const sel = document.getElementById('fixture') as HTMLSelectElement;
for (const [path, url] of Object.entries(fixtures)) {
  const o = document.createElement('option');
  o.value = url;
  o.textContent = path.split('/').pop()!;
  sel.append(o);
}

function open(name: string, data: ArrayBuffer): void {
  const t0 = performance.now();
  host.setAttribute('file-name', name);
  host.addEventListener('snx-ready', () => (status.textContent = `${name} opened in ${Math.round(performance.now() - t0)} ms`), { once: true });
  host.data = data;
}

sel.onchange = async () => {
  if (!sel.value) return;
  open(sel.selectedOptions[0].textContent!, await (await fetch(sel.value)).arrayBuffer());
};
(document.getElementById('file') as HTMLInputElement).onchange = async (e) => {
  const f = (e.target as HTMLInputElement).files?.[0];
  if (f) open(f.name, await f.arrayBuffer());
};
(document.getElementById('mode') as HTMLSelectElement).onchange = (e) => host.setAttribute('mode', (e.target as HTMLSelectElement).value);
document.getElementById('save')!.onclick = async () => {
  const bytes = await host.save();
  const kind = host.editor?.kind;
  if (bytes && kind) download(bytes, host.getAttribute('file-name') ?? `document.${kind}`, MIME[kind]);
};
host.addEventListener('snx-change', (e) => (status.textContent = (e as CustomEvent).detail.dirty ? 'Unsaved changes' : 'Saved'));
host.addEventListener('snx-error', (e) => (status.textContent = 'Error: ' + (e as CustomEvent).detail.message));
(window as unknown as { snxHost: SnxOfficeElement }).snxHost = host;
