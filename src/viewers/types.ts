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
  /** 짧은 안내 문구를 띄운다. */
  notify(text: string): void;
  /** 위쪽 수정 막대를 연다. */
  edit(request: EditRequest): void;
  /** 수정 내용이 생기거나 저장됐음을 알린다(저장 버튼 표시용). */
  changed(): void;
}

export interface EditRequest {
  /** 무엇을 고치는지(예: 셀 주소) */
  label: string;
  value: string;
  /** 확인을 누르면 호출된다. */
  onCommit(text: string): void;
  /** 막대가 닫힐 때(확인·취소 모두) 호출된다. */
  onClose?(): void;
}

export interface Viewer {
  /** 확대 1배일 때의 문서 폭(px). 있으면 화면 폭에 맞춰 줄인다. */
  naturalWidth?: number;
  /** 찾기 전에 아직 그리지 않은 쪽까지 모두 그린다. */
  renderAll?(): Promise<void> | void;
  /** 저장하지 않은 수정이 있는지 */
  dirty?(): boolean;
  /** 수정 내용을 반영한 새 파일을 만든다(원본은 그대로). */
  save?(): Promise<Blob>;
  /** 저장을 마쳤음을 알린다. */
  saved?(): void;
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
