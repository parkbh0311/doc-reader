import { renderAsync } from 'docx-preview';
import type { Viewer, ViewerContext } from './types';

export async function openDocx(data: ArrayBuffer, ctx: ViewerContext): Promise<Viewer> {
  await renderAsync(data, ctx.doc, undefined, {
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
  });
  let width = 0;
  ctx.doc.querySelectorAll<HTMLElement>('section.docx').forEach((s) => {
    width = Math.max(width, s.offsetWidth);
  });
  return {
    naturalWidth: width ? width + 16 : undefined,
    destroy() {
      ctx.doc.replaceChildren();
    },
  };
}
