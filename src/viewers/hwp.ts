import wasmUrl from '@rhwp/core/rhwp_bg.wasm?url';
import { HwpxEditor, loose, type PathStep } from '../edit/hwpx-edit';
import type { Viewer, ViewerContext } from './types';

const HWPX_MIME = 'application/hwp+zip';
/** 누른 곳에서 이만큼(쪽 좌표 px) 안에 있는 글자까지 고른다. */
const TAP_REACH = 10;

/** 엔진이 알려 주는, 쪽 위의 글자 조각 하나 */
interface Run {
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
  secIdx: number;
  paraIdx: number;
  charStart: number;
  parentParaIdx?: number;
  cellPath?: PathStep[];
}

interface Change {
  start: number;
  count: number;
  insert: string;
}

/** 탭·줄바꿈처럼 글자 한 자리를 차지하지만 입력칸에서 새로 만들 수 없는 것들 */
const FIXED = /[\t↵\u00a0\u3000]/g;

/** 앞뒤로 같은 부분을 빼고 실제로 바뀐 가운데만 고른다(나머지 글자의 서식을 지키려고). */
function middle(from: string, to: string, offset: number): Change | null {
  if (from === to) return null;
  let start = 0;
  const limit = Math.min(from.length, to.length);
  while (start < limit && from[start] === to[start]) start++;
  let tail = 0;
  while (tail < limit - start && from[from.length - 1 - tail] === to[to.length - 1 - tail]) tail++;
  return { start: offset + start, count: from.length - start - tail, insert: to.slice(start, to.length - tail) };
}

/** 탭·줄바꿈이 그대로면 그 사이 조각별로 따로 비교해 탭·줄바꿈을 건드리지 않는다. */
function diff(from: string, to: string): Change[] {
  const same = (from.match(FIXED) ?? []).join('') === (to.match(FIXED) ?? []).join('');
  if (!same) {
    const one = middle(from, to, 0);
    return one ? [{ ...one, insert: one.insert.replace(/↵/g, ' ') }] : [];
  }
  const before = from.split(FIXED);
  const after = to.split(FIXED);
  const out: Change[] = [];
  let offset = 0;
  before.forEach((part, i) => {
    const change = middle(part, after[i], offset);
    if (change) out.push(change);
    offset += part.length + 1;
  });
  return out;
}

/** 같은 문단을 가리키는지 비교할 때 쓰는 이름표 */
const paraKey = (r: Run) => `${r.secIdx}/${r.parentParaIdx ?? r.paraIdx}/${r.cellPath ? JSON.stringify(r.cellPath) : ''}`;

type Rhwp = typeof import('@rhwp/core');
let engine: Promise<Rhwp> | null = null;

function loadEngine(): Promise<Rhwp> {
  if (!engine) {
    engine = (async () => {
      // 엔진이 줄바꿈을 계산할 때 브라우저의 글자 폭 측정을 빌려 쓴다(초기화 전에 등록해야 함).
      let ctx: CanvasRenderingContext2D | null = null;
      let lastFont = '';
      (globalThis as any).measureTextWidth = (font: string, text: string) => {
        if (!ctx) ctx = document.createElement('canvas').getContext('2d')!;
        if (font !== lastFont) {
          ctx.font = font;
          lastFont = font;
        }
        return ctx.measureText(text).width;
      };
      const mod = await import('@rhwp/core');
      await mod.default({ module_or_path: wasmUrl });
      return mod;
    })();
    engine.catch(() => (engine = null));
  }
  return engine;
}

export async function openHwp(data: ArrayBuffer, ctx: ViewerContext): Promise<Viewer> {
  ctx.status('한글 문서 엔진 준비 중… (처음 한 번은 조금 걸립니다)');
  const rhwp = await loadEngine();
  ctx.status('여는 중…');
  const doc = new rhwp.HwpDocument(new Uint8Array(data));
  const total = doc.pageCount();
  const pages: HTMLElement[] = [];

  const paint = (el: HTMLElement) => {
    if (el.dataset.done) return;
    el.dataset.done = '1';
    try {
      el.innerHTML = doc.renderPageSvg(Number(el.dataset.page));
      const svg = el.querySelector('svg');
      if (svg) {
        const w = parseFloat(svg.getAttribute('width') ?? '0');
        const h = parseFloat(svg.getAttribute('height') ?? '0');
        if (!svg.getAttribute('viewBox') && w && h) svg.setAttribute('viewBox', `0 0 ${w} ${h}`);
        svg.removeAttribute('width');
        svg.removeAttribute('height');
        if (w && h) el.style.aspectRatio = `${w} / ${h}`;
      }
    } catch (err) {
      el.textContent = `${Number(el.dataset.page) + 1}쪽을 표시하지 못했습니다.`;
      console.error(err);
    }
  };

  // 보이는 쪽만 그때그때 그려 긴 문서도 가볍게 연다.
  const observer = new IntersectionObserver(
    (entries) => {
      for (const e of entries) if (e.isIntersecting) paint(e.target as HTMLElement);
    },
    { root: ctx.stage, rootMargin: '1200px 0px' },
  );

  const addPage = (i: number) => {
    const el = document.createElement('div');
    el.className = 'hwp-page';
    el.dataset.page = String(i);
    ctx.doc.append(el);
    pages.push(el);
    return el;
  };
  for (let i = 0; i < total; i++) addPage(i);
  if (pages[0]) {
    paint(pages[0]);
    const ratio = pages[0].style.aspectRatio;
    for (const el of pages) {
      if (ratio && !el.style.aspectRatio) el.style.aspectRatio = ratio;
      observer.observe(el);
    }
  }

  // ── 수정 (hwpx만. 옛 hwp 형식은 읽기 전용) ──
  const isHwpx = new Uint8Array(data, 0, 2).join() === '80,75';
  let editor: HwpxEditor | null = null;
  let unsaved = false;
  if (isHwpx) {
    try {
      editor = await HwpxEditor.open(data);
    } catch (err) {
      console.warn('수정 기능 없이 보기만 합니다.', err);
    }
  }

  const layouts = new Map<number, Run[]>();
  const runsOf = (page: number): Run[] => {
    let runs = layouts.get(page);
    if (!runs) {
      try {
        runs = (JSON.parse(doc.getPageTextLayout(page)).runs ?? []) as Run[];
      } catch {
        runs = [];
      }
      layouts.set(page, runs);
    }
    return runs;
  };

  /** 글자가 바뀐 뒤 쪽 수를 맞추고 다시 그린다. */
  const refresh = () => {
    layouts.clear();
    const count = doc.pageCount();
    while (pages.length > count) {
      const el = pages.pop()!;
      observer.unobserve(el);
      el.remove();
    }
    while (pages.length < count) addPage(pages.length).style.aspectRatio = pages[0]?.style.aspectRatio ?? '';
    for (const el of pages) {
      delete el.dataset.done;
      observer.unobserve(el);
      observer.observe(el);
    }
  };

  const ok = (json: string) => {
    try {
      return JSON.parse(json).ok !== false;
    } catch {
      return false;
    }
  };

  const onClick = (e: MouseEvent) => {
    const el = (e.target as HTMLElement).closest<HTMLElement>('.hwp-page');
    const svg = el?.querySelector('svg');
    if (!el || !svg) return;
    const box = svg.getBoundingClientRect();
    const view = svg.viewBox.baseVal;
    if (!box.width || !view.width) return;
    const x = ((e.clientX - box.left) / box.width) * view.width;
    const y = ((e.clientY - box.top) / box.height) * view.height;
    const page = Number(el.dataset.page);

    let run: Run | null = null;
    let nearest = TAP_REACH;
    for (const r of runsOf(page)) {
      const d = Math.hypot(Math.max(r.x - x, 0, x - (r.x + r.w)), Math.max(r.y - y, 0, y - (r.y + r.h)));
      if (d < nearest || (d === nearest && !run)) {
        nearest = d;
        run = r;
      }
    }
    if (!run) return;
    if (!editor) {
      ctx.notify(isHwpx ? '이 문서는 수정할 수 없습니다.' : 'hwp 형식은 읽기만 됩니다. 수정은 hwpx 문서에서 할 수 있습니다.');
      return;
    }

    // 엔진이 가리킨 문단을 파일에서 찾아, 글자가 똑같을 때만 수정을 연다.
    const sec = run.secIdx;
    const para = run.parentParaIdx ?? run.paraIdx;
    const path = run.cellPath?.length ? run.cellPath : undefined;
    const pathJson = path ? JSON.stringify(path) : '';
    let source: Element | null = null;
    try {
      if (sec < doc.getSectionCount() && para < doc.getParagraphCount(sec)) {
        const length = path ? doc.getCellParagraphLengthByPath(sec, para, pathJson) : doc.getParagraphLength(sec, para);
        const shown = path ? doc.getTextInCellByPath(sec, para, pathJson, 0, length) : doc.getTextRange(sec, para, 0, length);
        const sameRun = loose(shown.substr(run.charStart, run.text.length)) === loose(run.text);
        if (shown.length === length && sameRun) source = editor.find(sec, para, path, shown);
      }
    } catch (err) {
      console.warn(err);
    }
    if (!source) {
      ctx.notify('이 부분은 수정할 수 없습니다.');
      return;
    }

    // 문단 안의 줄바꿈은 한 줄 입력칸에서 ↵로 보여 준다.
    const original = editor.text(source).replace(/\n/g, '↵');
    const key = paraKey(run);
    const marks = runsOf(page)
      .filter((r) => paraKey(r) === key)
      .map((r) => {
        const mark = document.createElement('i');
        mark.className = 'hwp-sel';
        mark.style.left = `${(r.x / view.width) * 100}%`;
        mark.style.top = `${(r.y / view.height) * 100}%`;
        mark.style.width = `${(Math.max(r.w, 6) / view.width) * 100}%`;
        mark.style.height = `${(r.h / view.height) * 100}%`;
        el.append(mark);
        return mark;
      });

    ctx.edit({
      label: path ? '칸' : '문단',
      value: original,
      onClose: () => marks.forEach((m) => m.remove()),
      onCommit: (input) => {
        if (input === original) return;
        const changes = diff(original, input);
        try {
          // 뒤쪽부터 고쳐야 앞쪽 자리 번호가 그대로 남는다.
          for (const { start, count, insert } of changes.reverse()) {
            if (path) {
              if (count && !ok(doc.deleteTextInCellByPath(sec, para, pathJson, start, count))) throw new Error('delete');
              if (insert && !ok(doc.insertTextInCellByPath(sec, para, pathJson, start, insert))) throw new Error('insert');
            } else {
              if (count && !ok(doc.deleteText(sec, para, start, count))) throw new Error('delete');
              if (insert && !ok(doc.insertText(sec, para, start, insert))) throw new Error('insert');
            }
            editor!.replace(sec, source!, start, count, insert);
          }
          unsaved = true;
          refresh();
          ctx.changed();
        } catch (err) {
          console.error(err);
          refresh();
          ctx.notify('수정하지 못했습니다.');
        }
      },
    });
  };
  ctx.doc.addEventListener('click', onClick);

  return {
    naturalWidth: ctx.stage.clientWidth,
    renderAll() {
      pages.forEach(paint);
    },
    dirty: () => unsaved,
    save: async () => new Blob([await editor!.bytes()], { type: HWPX_MIME }),
    saved() {
      unsaved = false;
      ctx.changed();
    },
    destroy() {
      ctx.doc.removeEventListener('click', onClick);
      observer.disconnect();
      ctx.doc.replaceChildren();
      try {
        doc.free();
      } catch {
        /* 이미 정리됨 */
      }
    },
  };
}
