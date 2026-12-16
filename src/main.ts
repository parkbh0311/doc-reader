import { registerSW } from 'virtual:pwa-register';
import { addRecent, clearRecent, listRecent, loadRecent, removeRecent, type RecentItem } from './recent';
import { Search } from './search';
import { escapeHtml, kindOf, type EditRequest, type Kind, type Viewer, type ViewerContext } from './viewers/types';

const $ = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;

const home = $('home');
const viewerEl = $('viewer');
const stage = $('stage');
const docEl = $('doc');
const tabs = $('tabs');
const loading = $('loading');
const loadingText = $('loading-text');
const title = $('doc-title');
const fileInput = $<HTMLInputElement>('file-input');
const searchBar = $('search-bar');
const searchInput = $<HTMLInputElement>('search-input');
const searchCount = $('search-count');

const KIND_LABEL: Record<Kind, string> = { docx: 'DOCX', xlsx: 'XLSX', pptx: 'PPTX', hwp: 'HWP' };

let viewer: Viewer | null = null;
let currentName = '';
let openToken = 0;
let fit = 1;
let userZoom = 1;
const search = new Search(docEl);

// ── 알림 ─────────────────────────────────────────────
let toastTimer = 0;
function toast(message: string): void {
  const el = $('toast');
  el.textContent = message;
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => (el.hidden = true), 3500);
}

// ── 확대/축소 ────────────────────────────────────────
function applyZoom(): void {
  (docEl.style as any).zoom = String(fit * userZoom);
}

function setFit(): void {
  const natural = viewer?.naturalWidth;
  if (natural) {
    docEl.style.width = `${natural}px`;
    fit = Math.min(1, stage.clientWidth / natural);
  } else {
    docEl.style.width = '';
    fit = 1;
  }
  applyZoom();
}

function zoomBy(factor: number): void {
  userZoom = Math.min(5, Math.max(0.4, userZoom * factor));
  applyZoom();
}

// ── 문서 열기/닫기 ───────────────────────────────────
async function render(kind: Kind, data: ArrayBuffer, ctx: ViewerContext): Promise<Viewer> {
  switch (kind) {
    case 'docx':
      return (await import('./viewers/docx')).openDocx(data, ctx);
    case 'xlsx':
      return (await import('./viewers/xlsx')).openXlsx(data, ctx);
    case 'pptx':
      return (await import('./viewers/pptx')).openPptx(data, ctx);
    case 'hwp':
      return (await import('./viewers/hwp')).openHwp(data, ctx);
  }
}

function resetViewer(): void {
  closeSearch();
  closeEdit();
  $('save-sheet').hidden = true;
  $('save-btn').hidden = true;
  viewer?.destroy();
  viewer = null;
  docEl.replaceChildren();
  docEl.style.width = '';
  tabs.hidden = true;
  tabs.replaceChildren();
  fit = 1;
  userZoom = 1;
  applyZoom();
}

async function openFile(file: File, remember = true): Promise<void> {
  const kind = kindOf(file.name);
  if (!kind) {
    toast('지원하지 않는 형식입니다. (hwpx · hwp · docx · xlsx · pptx)');
    return;
  }
  const token = ++openToken;
  resetViewer();
  title.textContent = file.name;
  currentName = file.name;
  loadingText.textContent = '여는 중…';
  loading.hidden = false;
  if (viewerEl.hidden) {
    home.hidden = true;
    viewerEl.hidden = false;
    history.pushState({ viewer: true }, '');
  }
  stage.scrollTo(0, 0);
  try {
    const data = await file.arrayBuffer();
    const opened = await render(kind, data, {
      doc: docEl,
      stage,
      tabs,
      status: (text) => {
        if (token === openToken) loadingText.textContent = text;
      },
      notify: toast,
      edit: openEdit,
      changed: () => {
        $('save-btn').hidden = !viewer?.dirty?.();
      },
    });
    if (token !== openToken) {
      opened.destroy();
      return;
    }
    viewer = opened;
    setFit();
    if (remember) void addRecent(file).then(renderRecent);
  } catch (err) {
    console.error(err);
    if (token !== openToken) return;
    toast(`문서를 열지 못했습니다. ${err instanceof Error ? err.message : ''}`.trim());
    if (!viewerEl.hidden) history.back();
  } finally {
    if (token === openToken) loading.hidden = true;
  }
}

function closeViewer(): void {
  openToken++;
  resetViewer();
  loading.hidden = true;
  viewerEl.hidden = true;
  home.hidden = false;
}

// ── 수정 막대 ────────────────────────────────────────
const editBar = $<HTMLFormElement>('edit-bar');
const editInput = $<HTMLInputElement>('edit-input');
let editing: EditRequest | null = null;

function openEdit(request: EditRequest): void {
  closeEdit();
  closeSearch();
  editing = request;
  $('edit-label').textContent = request.label;
  editInput.value = request.value;
  editBar.hidden = false;
  editInput.focus();
  editInput.select();
}

function closeEdit(): void {
  const request = editing;
  editing = null;
  editBar.hidden = true;
  editInput.blur();
  request?.onClose?.();
}

editBar.addEventListener('submit', (e) => {
  e.preventDefault();
  const request = editing;
  const text = editInput.value;
  closeEdit();
  try {
    request?.onCommit(text);
  } catch (err) {
    console.error(err);
    toast('수정하지 못했습니다.');
  }
});
$('edit-cancel').addEventListener('click', closeEdit);

// ── 수정본 저장 ──────────────────────────────────────
let pending: File | null = null;

function editedName(name: string): string {
  const dot = name.lastIndexOf('.');
  const base = dot > 0 ? name.slice(0, dot) : name;
  const ext = dot > 0 ? name.slice(dot) : '';
  return /\(수정\)$/.test(base) ? name : `${base} (수정)${ext}`;
}

async function prepareSave(): Promise<void> {
  if (!viewer?.save) return;
  closeEdit();
  try {
    const blob = await viewer.save();
    pending = new File([blob], editedName(currentName), { type: blob.type });
    $('save-name').textContent = pending.name;
    $('save-share').hidden = !navigator.canShare?.({ files: [pending] });
    $('save-sheet').hidden = false;
  } catch (err) {
    console.error(err);
    toast(`수정본을 만들지 못했습니다. ${err instanceof Error ? err.message : ''}`.trim());
  }
}

function finishSave(message: string): void {
  const file = pending;
  pending = null;
  $('save-sheet').hidden = true;
  viewer?.saved?.();
  toast(message);
  if (file) void addRecent(file).then(renderRecent);
}

$('save-btn').addEventListener('click', () => void prepareSave());
$('save-cancel').addEventListener('click', () => ($('save-sheet').hidden = true));
$('save-sheet').addEventListener('click', (e) => {
  if (e.target === e.currentTarget) $('save-sheet').hidden = true;
});
$('save-download').addEventListener('click', () => {
  if (!pending) return;
  const url = URL.createObjectURL(pending);
  const a = document.createElement('a');
  a.href = url;
  a.download = pending.name;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
  finishSave('수정본을 내려받기 폴더에 저장했습니다.');
});
$('save-share').addEventListener('click', async () => {
  if (!pending) return;
  try {
    await navigator.share({ files: [pending], title: pending.name });
    finishSave('수정본을 보냈습니다.');
  } catch (err) {
    if ((err as Error)?.name !== 'AbortError') toast('보내지 못했습니다. "기기에 저장"을 이용해 주세요.');
  }
});

// ── 찾기 ─────────────────────────────────────────────
let searchTimer = 0;
function updateSearchCount(): void {
  searchCount.textContent = searchInput.value.trim() ? `${search.position}/${search.count}` : '';
}

async function runSearch(): Promise<void> {
  if (searchInput.value.trim()) await viewer?.renderAll?.();
  search.run(searchInput.value);
  updateSearchCount();
}

function closeSearch(): void {
  search.clear();
  searchBar.hidden = true;
  searchInput.value = '';
  searchCount.textContent = '';
}

// ── 최근 문서 ────────────────────────────────────────
function formatSize(bytes: number): string {
  return bytes >= 1048576 ? `${(bytes / 1048576).toFixed(1)}MB` : `${Math.max(1, Math.round(bytes / 1024))}KB`;
}

async function renderRecent(): Promise<void> {
  const list = await listRecent();
  $('recent-box').hidden = list.length === 0;
  $('recent-list').innerHTML = list
    .map((it) => {
      const kind = kindOf(it.name);
      const date = new Date(it.time).toLocaleDateString('ko-KR', { month: 'short', day: 'numeric' });
      return `<li data-id="${it.id}">
        <button class="recent-open" type="button">
          <span class="badge ${kind ?? ''}">${kind ? KIND_LABEL[kind] : '?'}</span>
          <span class="recent-text"><b>${escapeHtml(it.name)}</b><small>${formatSize(it.size)} · ${date}</small></span>
        </button>
        <button class="icon recent-del" type="button" aria-label="목록에서 지우기">
          <svg viewBox="0 0 24 24"><path d="M6 6l12 12M18 6L6 18" /></svg>
        </button>
      </li>`;
    })
    .join('');
}

$('recent-list').addEventListener('click', async (e) => {
  const target = e.target as HTMLElement;
  const li = target.closest('li');
  if (!li) return;
  const item = (await listRecent()).find((it: RecentItem) => it.id === li.dataset.id);
  if (!item) return;
  if (target.closest('.recent-del')) {
    await removeRecent(item.id);
    await renderRecent();
    return;
  }
  const file = await loadRecent(item);
  if (file) await openFile(file);
  else {
    toast('보관된 파일을 찾을 수 없습니다.');
    await removeRecent(item.id);
    await renderRecent();
  }
});

$('recent-clear').addEventListener('click', async () => {
  await clearRecent();
  await renderRecent();
});

// ── 화면 조작 연결 ───────────────────────────────────
$('open-btn').addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', () => {
  const file = fileInput.files?.[0];
  fileInput.value = '';
  if (file) void openFile(file);
});

$('back-btn').addEventListener('click', () => history.back());
window.addEventListener('popstate', () => {
  if (viewerEl.hidden) return;
  // 저장하지 않은 수정이 있으면 닫기 전에 한 번 묻는다.
  if (viewer?.dirty?.() && !confirm('저장하지 않은 수정이 있습니다. 그래도 닫을까요?')) {
    history.pushState({ viewer: true }, '');
    return;
  }
  closeViewer();
});
window.addEventListener('beforeunload', (e) => {
  if (viewer?.dirty?.()) e.preventDefault();
});

$('zoom-in').addEventListener('click', () => zoomBy(1.25));
$('zoom-out').addEventListener('click', () => zoomBy(0.8));
window.addEventListener('resize', () => {
  if (viewer) setFit();
});

$('search-btn').addEventListener('click', () => {
  if (!search.available) {
    toast('이 브라우저에서는 찾기를 쓸 수 없습니다.');
    return;
  }
  closeEdit();
  searchBar.hidden = !searchBar.hidden;
  if (searchBar.hidden) closeSearch();
  else searchInput.focus();
});
searchInput.addEventListener('input', () => {
  clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => void runSearch(), 300);
});
searchInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    search.step(e.shiftKey ? -1 : 1);
    updateSearchCount();
  }
});
$('search-next').addEventListener('click', () => {
  search.step(1);
  updateSearchCount();
});
$('search-prev').addEventListener('click', () => {
  search.step(-1);
  updateSearchCount();
});
$('search-close').addEventListener('click', closeSearch);

// 문서 안의 링크를 눌러도 앱 화면이 다른 곳으로 넘어가지 않게 한다(수정 중인 내용 보호).
// 바깥 주소는 물어본 뒤 새 창으로 연다.
docEl.addEventListener('click', (e) => {
  const link = (e.target as Element).closest?.('a');
  if (!link) return;
  e.preventDefault();
  const href = link.getAttribute('href') ?? link.getAttribute('xlink:href') ?? '';
  setTimeout(() => {
    if (editing || !/^https?:\/\//i.test(href)) return;
    if (confirm(`링크를 새 창으로 열까요?\n${href}`)) window.open(href, '_blank', 'noopener');
  });
});

// PC에서는 파일을 끌어다 놓아도 열린다.
window.addEventListener('dragover', (e) => e.preventDefault());
window.addEventListener('drop', (e) => {
  e.preventDefault();
  const file = e.dataTransfer?.files?.[0];
  if (file) void openFile(file);
});

// ── 바깥에서 들어오는 파일 ───────────────────────────
// 안드로이드 "공유"로 받은 파일(서비스워커가 잠시 보관해 둠)
async function takeShared(): Promise<void> {
  const params = new URLSearchParams(location.search);
  if (!params.has('shared')) return;
  history.replaceState(null, '', location.pathname);
  try {
    const cache = await caches.open('shared-files');
    const keys = await cache.keys();
    if (!keys.length) {
      toast('공유된 파일을 받지 못했습니다.');
      return;
    }
    const res = await cache.match(keys[0]);
    for (const key of keys) await cache.delete(key);
    if (!res) return;
    const name = decodeURIComponent(res.headers.get('x-file-name') ?? '문서');
    const blob = await res.blob();
    await openFile(new File([blob], name, { type: blob.type }));
  } catch (err) {
    console.error(err);
    toast('공유된 파일을 열지 못했습니다.');
  }
}

// PC 크롬/엣지에서 "이 앱으로 열기"
const launchQueue = (window as any).launchQueue;
if (launchQueue?.setConsumer) {
  launchQueue.setConsumer(async (params: { files?: Array<{ getFile(): Promise<File> }> }) => {
    const handle = params.files?.[0];
    if (handle) void openFile(await handle.getFile());
  });
}

registerSW({ immediate: true });
history.replaceState(null, '', location.href);
void renderRecent();
void takeShared();
