// docx 본문에서 글자만 바꾼다. 문단·글자 서식과 표, 그림 등 나머지는 손대지 않는다.
import JSZip from 'jszip';
import { XML_NS, children, mainPartPath, parse, serialize, text } from './ooxml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
/** 글자 사이에 끼어 있어도 무시해도 되는 표식들 */
const MARKERS = new Set(['proofErr', 'bookmarkStart', 'bookmarkEnd']);

/** 서식이 같은, 이어진 글자 조각 묶음. 수정은 이 단위로 한다. */
export interface Segment {
  runs: Element[];
  text: string;
}

interface RunInfo {
  run: Element;
  text: string;
  /** 글자만 든 조각이라 안전하게 고칠 수 있는지 */
  editable: boolean;
  key: string;
}

const strip = (s: string) => s.replace(/\s+/g, '');

function ownerParagraph(el: Element): Element | null {
  for (let cur = el.parentElement; cur; cur = cur.parentElement) {
    if (cur.namespaceURI === W && cur.localName === 'p') return cur;
  }
  return null;
}

export class DocxEditor {
  private serializer = new XMLSerializer();

  private constructor(
    private zip: JSZip,
    private path: string,
    private doc: Document,
  ) {}

  static async open(data: ArrayBuffer): Promise<DocxEditor> {
    const zip = await JSZip.loadAsync(data);
    const path = await mainPartPath(zip, 'word/document.xml');
    return new DocxEditor(zip, path, parse(await text(zip, path), '문서 본문'));
  }

  /** 본문의 모든 문단(표 안 포함), 문서에 나오는 순서대로. */
  paragraphs(): Element[] {
    const body = this.doc.getElementsByTagNameNS(W, 'body')[0];
    return body ? Array.from(body.getElementsByTagNameNS(W, 'p')) : [];
  }

  private runs(p: Element): RunInfo[] {
    const out: RunInfo[] = [];
    let fieldDepth = 0;
    for (const run of Array.from(p.getElementsByTagNameNS(W, 'r'))) {
      if (ownerParagraph(run) !== p) continue;
      // 목차·쪽 번호 같은 자동 필드는 워드가 다시 만들어 내므로 고치지 않는다.
      for (const mark of children(run, 'fldChar')) {
        const type = mark.getAttributeNS(W, 'fldCharType') ?? mark.getAttribute('w:fldCharType');
        if (type === 'begin') fieldDepth++;
        else if (type === 'end') fieldDepth = Math.max(0, fieldDepth - 1);
      }
      const texts = children(run, 't');
      if (!texts.length) continue;
      const pure = Array.from(run.children).every((c) => c.localName === 'rPr' || c.localName === 't');
      const inSimpleField = !!run.closest('fldSimple');
      const rPr = children(run, 'rPr')[0];
      out.push({
        run,
        text: texts.map((t) => t.textContent ?? '').join(''),
        editable: pure && fieldDepth === 0 && !inSimpleField,
        key: rPr ? this.serializer.serializeToString(rPr) : '',
      });
    }
    return out;
  }

  /** 문단에 보이는 글자 전체. */
  paragraphText(p: Element): string {
    return this.runs(p)
      .map((r) => r.text)
      .join('');
  }

  private static adjacent(a: Element, b: Element): boolean {
    if (a.parentNode !== b.parentNode) return false;
    let next = a.nextElementSibling;
    while (next && next !== b && MARKERS.has(next.localName)) next = next.nextElementSibling;
    return next === b;
  }

  /** 공백을 뺀 글자 수 기준 위치(offset)가 속한 수정 단위를 찾는다. 고칠 수 없는 곳이면 null. */
  segmentAt(p: Element, offset: number): { segment: Segment; partial: boolean } | null {
    const runs = this.runs(p);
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
    // 앞뒤로 서식이 같고 바로 이어진 조각들을 하나로 묶는다.
    const joins = (a: RunInfo, b: RunInfo) => a.editable && b.editable && a.key === b.key && DocxEditor.adjacent(a.run, b.run);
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

  /** 수정 단위의 글자를 바꾼다. 서식은 첫 조각의 것을 그대로 쓴다. */
  replace(segment: Segment, value: string): void {
    const [first, ...rest] = segment.runs;
    const [keep, ...extra] = children(first, 't');
    keep.textContent = value;
    keep.setAttributeNS(XML_NS, 'xml:space', 'preserve');
    for (const t of extra) t.remove();
    for (const run of rest) run.remove();
    segment.runs = [first];
    segment.text = value;
  }

  /** 수정 내용을 반영한 docx 파일 내용. */
  async bytes(): Promise<ArrayBuffer> {
    this.zip.file(this.path, serialize(this.doc), { createFolders: false });
    return this.zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  }
}

export { strip };
