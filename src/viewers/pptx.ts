import { init } from 'pptx-preview';
import type { Viewer, ViewerContext } from './types';

export async function openPptx(data: ArrayBuffer, ctx: ViewerContext): Promise<Viewer> {
  const width = Math.max(280, ctx.stage.clientWidth - 16);
  const host = document.createElement('div');
  host.className = 'pptx-host';
  ctx.doc.append(host);
  const previewer = init(host, { width, height: Math.round((width * 9) / 16), mode: 'list' });
  await previewer.preview(data);
  if (!previewer.slideCount) {
    previewer.destroy();
    ctx.doc.replaceChildren();
    throw new Error("이 프레젠테이션은 구조를 해석하지 못해 표시할 수 없습니다.");
  }
  // 라이브러리가 차트 제목이 없을 때 넣는 기본 문구를 지운다.
  const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.nodeValue?.trim() === "图表标题") n.nodeValue = "";
  return {
    naturalWidth: width + 16,
    destroy() {
      try {
        previewer.destroy();
      } catch {
        /* 이미 정리됨 */
      }
      ctx.doc.replaceChildren();
    },
  };
}
