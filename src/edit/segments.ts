// docx·pptx에서 함께 쓰는 "서식이 같은 글자 조각 묶음" 고르기.

/** 서식이 같은, 이어진 글자 조각 묶음. 수정은 이 단위로 한다. */
export interface Segment {
  runs: Element[];
  text: string;
}

export interface RunInfo {
  run: Element;
  text: string;
  /** 글자만 든 조각이라 안전하게 고칠 수 있는지 */
  editable: boolean;
  /** 서식 비교용 */
  key: string;
}

export const strip = (s: string) => s.replace(/\s+/g, '');

/**
 * 공백을 뺀 글자 수 기준 위치(offset)가 속한 조각을 찾고, 앞뒤로 서식이 같고 바로 이어진 조각을 묶는다.
 * 고칠 수 없는 조각이면 null.
 */
export function pickSegment(
  runs: RunInfo[],
  offset: number,
  adjacent: (a: Element, b: Element) => boolean,
): { segment: Segment; partial: boolean } | null {
  if (!runs.length) return null;
  let index = runs.length - 1;
  let seen = 0;
  for (let i = 0; i < runs.length; i++) {
    seen += strip(runs[i].text).length;
    if (offset < seen) {
      index = i;
      break;
    }
  }
  if (!runs[index].editable) return null;
  const joins = (a: RunInfo, b: RunInfo) => a.editable && b.editable && a.key === b.key && adjacent(a.run, b.run);
  let start = index;
  let end = index;
  while (start > 0 && joins(runs[start - 1], runs[start])) start--;
  while (end < runs.length - 1 && joins(runs[end], runs[end + 1])) end++;
  const group = runs.slice(start, end + 1);
  return {
    segment: { runs: group.map((r) => r.run), text: group.map((r) => r.text).join('') },
    partial: group.length < runs.length,
  };
}

/** a 바로 다음 형제가 b인지(사이의 무시해도 되는 표식은 건너뛴다). */
export function adjacentSiblings(a: Element, b: Element, skip: Set<string>): boolean {
  if (a.parentNode !== b.parentNode) return false;
  let next = a.nextElementSibling;
  while (next && next !== b && skip.has(next.localName)) next = next.nextElementSibling;
  return next === b;
}
