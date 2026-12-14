export type Kind = 'docx' | 'xlsx' | 'pptx' | 'hwp';

export interface ViewerContext {
  /** 문서를 그려 넣을 곳 */
  doc: HTMLElement;
  /** 화면에 보이는 영역(스크롤 컨테이너) */
  stage: HTMLElement;
  /** 시트 탭 등을 넣는 아래쪽 막대 */
  tabs: HTMLElement;
  /** 진행 상황 문구 */
  status(text: string): void;
}

export interface Viewer {
  /** 확대 1배일 때의 문서 폭(px). 있으면 화면 폭에 맞춰 줄인다. */
  naturalWidth?: number;
  /** 찾기 전에 아직 그리지 않은 쪽까지 모두 그린다. */
  renderAll?(): Promise<void> | void;
  destroy(): void;
}

export function kindOf(name: string): Kind | null {
  const ext = name.toLowerCase().split('.').pop() ?? '';
  if (ext === 'docx') return 'docx';
  if (ext === 'xlsx' || ext === 'xlsm') return 'xlsx';
  if (ext === 'pptx') return 'pptx';
  if (ext === 'hwpx' || ext === 'hwp') return 'hwp';
  return null;
}

export function escapeHtml(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);
}
