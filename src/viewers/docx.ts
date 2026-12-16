import { renderAsync } from 'docx-preview';
import { DocxEditor, strip } from '../edit/docx-edit';
import type { Viewer, ViewerContext } from './types';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const OPTIONS = {
  className: 'docx',
  inWrapper: true,
  breakPages: true,
  ignoreLastRenderedPageBreak: true,
  experimental: true,
  renderHeaders: true,
  renderFooters: true,
  renderFootnotes: true,
  renderEndnotes: true,
  useBase64URL: true,
};

/** 누른 지점이 문단 안에서 몇 번째 글자인지(공백 제외). */
function tappedOffset(p: HTMLElement, x: number, y: number): number {
  let node: Node | null = null;
  let offset = 0;
  const pos = (document as any).caretPositionFromPoint?.(x, y);
  if (pos) {
    node = pos.offsetNode;
    offset = pos.offset;
  } else {
    const range = (document as any).caretRangeFromPoint?.(x, y) as Range | undefined;
    if (range) {
      node = range.startContainer;
      offset = range.startOffset;
    }
  }
  if (!node || !p.contains(node)) return 0;
  const before = document.createRange();
  before.setStart(p, 0);
  before.setEnd(node, offset);
  return strip(before.toString()).length;
}

export async function openDocx(data: ArrayBuffer, ctx: ViewerContext): Promise<Viewer> {
  let bytes = data;
  let unsaved = false;
  let editor: DocxEditor | null = null;
  // 화면의 문단 → 파일 안의 문단
  const map = new Map<HTMLElement, Element>();
  const edited = new Set<Element>();

  // 화면에 그려진 문단을 파일 안의 문단과 글자 내용으로 순서대로 짝짓는다.
  // 짝을 찾지 못한 문단(머리말, 자동 필드 등)은 수정 대상에서 빠진다.
  const remap = () => {
    map.clear();
    if (!editor) return;
    const source = editor.paragraphs();
    const texts = source.map((p) => strip(editor!.paragraphText(p)));
    let next = 0;
    for (const p of Array.from(ctx.doc.querySelectorAll<HTMLElement>('article p'))) {
      const shown = strip(p.textContent ?? '');
      if (!shown) continue;
      for (let k = next; k < Math.min(next + 30, texts.length); k++) {
        if (texts[k] === shown) {
          map.set(p, source[k]);
          if (edited.has(source[k])) p.classList.add('edited');
          next = k + 1;
          break;
        }
      }
    }
  };

  const paint = async () => {
    ctx.doc.replaceChildren();
    await renderAsync(bytes, ctx.doc, undefined, OPTIONS);
    remap();
  };

  try {
    editor = await DocxEditor.open(data);
  } catch (err) {
    console.warn('수정 기능 없이 보기만 합니다.', err);
  }
  await paint();

  const onClick = (e: MouseEvent) => {
    const p = (e.target as HTMLElement).closest<HTMLElement>('article p');
    if (!p || !editor || !strip(p.textContent ?? '')) return;
    const source = map.get(p);
    const found = source ? editor.segmentAt(source, tappedOffset(p, e.clientX, e.clientY)) : null;
    if (!source || !found) {
      ctx.notify('이 부분은 수정할 수 없습니다.');
      return;
    }
    const { segment, partial } = found;
    const original = segment.text;
    p.classList.add('sel');
    ctx.edit({
      label: partial ? '일부' : '문단',
      value: original,
      onClose: () => p.classList.remove('sel'),
      onCommit: (input) => {
        if (input === original) return;
        void (async () => {
          try {
            editor!.replace(segment, input);
            edited.add(source);
            bytes = await editor!.bytes();
            const top = ctx.stage.scrollTop;
            await paint();
            ctx.stage.scrollTop = top;
            unsaved = true;
            ctx.changed();
          } catch (err) {
            console.error(err);
            ctx.notify('수정하지 못했습니다.');
          }
        })();
      },
    });
  };
  ctx.doc.addEventListener('click', onClick);

  let width = 0;
  ctx.doc.querySelectorAll<HTMLElement>('section.docx').forEach((s) => {
    width = Math.max(width, s.offsetWidth);
  });
  return {
    naturalWidth: width ? width + 16 : undefined,
    dirty: () => unsaved,
    save: async () => new Blob([bytes], { type: DOCX_MIME }),
    saved() {
      unsaved = false;
      ctx.changed();
    },
    destroy() {
      ctx.doc.removeEventListener('click', onClick);
      ctx.doc.replaceChildren();
    },
  };
}
