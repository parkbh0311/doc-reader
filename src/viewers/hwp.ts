import wasmUrl from '@rhwp/core/rhwp_bg.wasm?url';
import type { Viewer, ViewerContext } from './types';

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

  for (let i = 0; i < total; i++) {
    const el = document.createElement('div');
    el.className = 'hwp-page';
    el.dataset.page = String(i);
    ctx.doc.append(el);
    pages.push(el);
  }
  if (pages[0]) {
    paint(pages[0]);
    const ratio = pages[0].style.aspectRatio;
    for (const el of pages) {
      if (ratio && !el.style.aspectRatio) el.style.aspectRatio = ratio;
      observer.observe(el);
    }
  }

  return {
    naturalWidth: ctx.stage.clientWidth,
    renderAll() {
      pages.forEach(paint);
    },
    destroy() {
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
