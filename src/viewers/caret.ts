import { strip } from '../edit/segments';

/** 누른 지점이 문단 안에서 몇 번째 글자인지(공백 제외). */
export function tappedOffset(p: HTMLElement, x: number, y: number): number {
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
