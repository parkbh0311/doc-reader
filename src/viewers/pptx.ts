import { init } from 'pptx-preview';
import { PptxEditor } from '../edit/pptx-edit';
import { strip } from '../edit/segments';
import { tappedOffset } from './caret';
import type { Viewer, ViewerContext } from './types';

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
/** 화면에서 문단 하나에 해당하는 요소 */
const PARAGRAPHS = ':scope > .slide-wrapper .text-wrapper > div';

export async function openPptx(data: ArrayBuffer, ctx: ViewerContext): Promise<Viewer> {
  const width = Math.max(280, ctx.stage.clientWidth - 16);
  const host = document.createElement('div');
  host.className = 'pptx-host';
  ctx.doc.append(host);
  const previewer = init(host, { width, height: Math.round((width * 9) / 16), mode: 'list' });

  let bytes = data;
  let unsaved = false;
  let editor: PptxEditor | null = null;
  // 화면의 문단 → 파일 안의 문단
  const map = new Map<HTMLElement, Element>();
  const edited = new Set<Element>();

  // 슬라이드마다 화면의 문단을 파일 안의 문단과 글자 내용으로 짝짓는다.
  // 화면 라이브러리는 도형 종류별로 순서를 바꿔 그리므로 순서 대신 내용으로 찾고,
  // 같은 글자의 문단이 여럿이면 나오는 순서대로 짝짓되 개수가 다르면 수정에서 뺀다.
  const remap = () => {
    map.clear();
    if (!editor) return;
    const shownSlides = Array.from(host.querySelectorAll<HTMLElement>('.pptx-preview-slide-wrapper'));
    if (shownSlides.length !== editor.slideCount) return;
    shownSlides.forEach((slide, i) => {
      const byText = new Map<string, Element[]>();
      for (const p of editor!.paragraphs(i)) {
        const key = strip(editor!.paragraphText(p));
        if (key) byText.set(key, [...(byText.get(key) ?? []), p]);
      }
      const shown = Array.from(slide.querySelectorAll<HTMLElement>(PARAGRAPHS));
      const shownCount = new Map<string, number>();
      for (const el of shown) {
        const key = strip(el.textContent ?? '');
        if (key) shownCount.set(key, (shownCount.get(key) ?? 0) + 1);
      }
      const used = new Map<string, number>();
      for (const el of shown) {
        const key = strip(el.textContent ?? '');
        const list = byText.get(key);
        if (!key || !list || list.length !== shownCount.get(key)) continue;
        const k = used.get(key) ?? 0;
        used.set(key, k + 1);
        map.set(el, list[k]);
        if (edited.has(list[k])) el.classList.add('edited');
      }
    });
  };

  const paint = async () => {
    await previewer.preview(bytes);
    // 라이브러리가 차트 제목이 없을 때 넣는 기본 문구를 지운다.
    const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
    for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.nodeValue?.trim() === '图表标题') n.nodeValue = '';
    remap();
  };

  try {
    editor = await PptxEditor.open(data);
  } catch (err) {
    console.warn('수정 기능 없이 보기만 합니다.', err);
  }
  await paint();
  if (!previewer.slideCount) {
    previewer.destroy();
    ctx.doc.replaceChildren();
    throw new Error('이 프레젠테이션은 구조를 해석하지 못해 표시할 수 없습니다.');
  }

  const onClick = (e: MouseEvent) => {
    const el = (e.target as HTMLElement).closest<HTMLElement>('.text-wrapper > div');
    if (!el || !editor || !host.contains(el) || !strip(el.textContent ?? '')) return;
    const source = map.get(el);
    const found = source ? editor.segmentAt(source, tappedOffset(el, e.clientX, e.clientY)) : null;
    if (!source || !found) {
      ctx.notify('이 부분은 수정할 수 없습니다.');
      return;
    }
    const { segment, partial } = found;
    const original = segment.text;
    el.classList.add('sel');
    ctx.edit({
      label: partial ? '일부' : '문단',
      value: original,
      onClose: () => el.classList.remove('sel'),
      onCommit: (input) => {
        if (input === original) return;
        // 화면의 글자 조각(span)이 파일의 조각과 하나씩 짝이 맞으면 화면만 바로 고친다.
        const pieces = editor!.pieces(source);
        const spans = Array.from(el.querySelectorAll<HTMLElement>(':scope > p > *'));
        const at = segment.runs.map((r) => pieces.indexOf(r));
        const direct = spans.length === pieces.length && at.every((i) => i >= 0);
        try {
          editor!.replace(source, segment, input);
        } catch (err) {
          console.error(err);
          ctx.notify('수정하지 못했습니다.');
          return;
        }
        edited.add(source);
        unsaved = true;
        ctx.changed();
        if (direct) {
          spans[at[0]].textContent = input;
          for (const i of at.slice(1)) spans[i].remove();
          el.classList.add('edited');
          return;
        }
        void (async () => {
          try {
            bytes = await editor!.bytes();
            const top = ctx.stage.scrollTop;
            await paint();
            ctx.stage.scrollTop = top;
          } catch (err) {
            console.error(err);
            ctx.notify('화면을 다시 그리지 못했습니다. 저장은 할 수 있습니다.');
          }
        })();
      },
    });
  };
  ctx.doc.addEventListener('click', onClick);

  return {
    naturalWidth: width + 16,
    dirty: () => unsaved,
    save: async () => new Blob([await editor!.bytes()], { type: PPTX_MIME }),
    saved() {
      unsaved = false;
      ctx.changed();
    },
    destroy() {
      ctx.doc.removeEventListener('click', onClick);
      try {
        previewer.destroy();
      } catch {
        /* 이미 정리됨 */
      }
      ctx.doc.replaceChildren();
    },
  };
}
