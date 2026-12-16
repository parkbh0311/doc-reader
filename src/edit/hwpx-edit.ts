// hwpx(zip 안의 XML)에서 문단 글자만 고친다. 고친 구역 파일 외에는 원본 그대로 둔다.
import JSZip from 'jszip';
import { children, parse, serialize } from './ooxml';

/** 표 칸·글상자 안으로 들어가는 한 단계 */
export interface PathStep {
  controlIndex: number;
  cellIndex: number;
  cellParaIndex: number;
}

/** hp:t 안에서 글자 한 자리를 차지하는 요소 */
const ATOMS: Record<string, string> = { tab: '\t', lineBreak: '\n', nbSpace: ' ', fwSpace: '　', hyphen: '-' };

type Unit = { node: Text; at: number } | { el: Element };

/** 공백 종류가 달라도 같은 글자로 보고 비교한다. */
export const loose = (s: string) => s.replace(/\s/g, ' ');

function units(p: Element): { text: string; list: Unit[] } {
  const list: Unit[] = [];
  let text = '';
  for (const run of children(p, 'run')) {
    for (const t of children(run, 't')) {
      for (const node of Array.from(t.childNodes)) {
        if (node.nodeType === Node.TEXT_NODE) {
          const data = (node as Text).data;
          for (let i = 0; i < data.length; i++) list.push({ node: node as Text, at: i });
          text += data;
        } else if (node.nodeType === Node.ELEMENT_NODE) {
          const ch = ATOMS[(node as Element).localName];
          if (ch) {
            list.push({ el: node as Element });
            text += ch;
          }
        }
      }
    }
  }
  return { text, list };
}

/** 문단에 딸린 표·글상자 각각의 칸 목록(안쪽 표의 것은 빼고). */
function containers(p: Element): Element[][] {
  const out: Element[][] = [];
  const walk = (el: Element) => {
    for (const c of Array.from(el.children)) {
      if (c.localName === 'tbl') out.push(children(c, 'tr').flatMap((tr) => children(tr, 'tc')));
      else if (c.localName === 'drawText') out.push([c]);
      else if (c.localName !== 'subList') walk(c);
    }
  };
  walk(p);
  return out;
}

const cellParagraphs = (cell: Element) => children(cell, 'subList').flatMap((s) => children(s, 'p'));

export class HwpxEditor {
  private touched = new Set<string>();

  private constructor(
    private zip: JSZip,
    private sections: { path: string; doc: Document }[],
  ) {}

  static async open(data: ArrayBuffer): Promise<HwpxEditor> {
    const zip = await JSZip.loadAsync(data);
    const sections: { path: string; doc: Document }[] = [];
    for (let i = 0; ; i++) {
      const path = `Contents/section${i}.xml`;
      const entry = zip.file(path);
      if (!entry) break;
      sections.push({ path, doc: parse(await entry.async('text'), '문서 구역') });
    }
    if (!sections.length) throw new Error('문서 구역을 찾지 못했습니다.');
    return new HwpxEditor(zip, sections);
  }

  /**
   * 화면 엔진이 알려 준 위치의 문단을 파일에서 찾는다.
   * 글자 내용까지 같아야 하고, 후보가 하나로 정해지지 않으면 null(수정 불가)이다.
   */
  find(section: number, para: number, path: PathStep[] | undefined, expected: string): Element | null {
    const root = this.sections[section]?.doc.documentElement;
    const top = root ? children(root, 'p')[para] : undefined;
    if (!top) return null;
    let candidates = [top];
    for (const step of path ?? []) {
      const next: Element[] = [];
      for (const p of candidates) {
        for (const cells of containers(p)) {
          const cell = cells[step.cellIndex];
          const inner = cell ? cellParagraphs(cell)[step.cellParaIndex] : undefined;
          if (inner) next.push(inner);
        }
      }
      candidates = next;
    }
    const want = loose(expected);
    const hits = candidates.filter((p) => loose(units(p).text) === want);
    return hits.length === 1 ? hits[0] : null;
  }

  text(p: Element): string {
    return units(p).text;
  }

  /** start 자리부터 count 글자를 지우고 그 자리에 글자를 넣는다. */
  replace(section: number, p: Element, start: number, count: number, insert: string): void {
    const { list } = units(p);
    const at = list[start];
    const before = list[start - 1];
    const removed = list.slice(start, start + count);

    // 넣을 자리: 바꾸는 글자의 서식을 잇고, 없으면 앞 글자, 그다음 뒤 글자의 서식을 잇는다.
    const doc = p.ownerDocument;
    let node: Text;
    let offset = 0;
    if (count > 0 && at && 'node' in at) [node, offset] = [at.node, at.at];
    else if (before && 'node' in before) [node, offset] = [before.node, before.at + 1];
    else if (at && 'node' in at) [node, offset] = [at.node, at.at];
    else {
      node = doc.createTextNode('');
      if (before) before.el.after(node);
      else if (at) at.el.before(node);
      else {
        const runs = children(p, 'run');
        let t = runs.flatMap((r) => children(r, 't'))[0];
        if (!t) {
          const run = runs[runs.length - 1];
          if (!run) throw new Error('글자를 넣을 자리가 없습니다.');
          t = doc.createElementNS(run.namespaceURI, run.prefix ? `${run.prefix}:t` : 't');
          run.append(t);
        }
        t.append(node);
      }
    }

    // 뒤에서부터 지워야 앞쪽 자리 번호가 그대로 남는다.
    for (let i = removed.length - 1; i >= 0; i--) {
      const u = removed[i];
      if ('node' in u) u.node.deleteData(u.at, 1);
      else u.el.remove();
    }
    if (insert) node.insertData(offset, insert);

    // 줄 배치 기록을 지워 한글이 열 때 다시 계산하게 한다.
    for (const seg of children(p, 'linesegarray')) seg.remove();
    this.touched.add(this.sections[section].path);
  }

  async bytes(): Promise<ArrayBuffer> {
    for (const s of this.sections) {
      if (this.touched.has(s.path)) this.zip.file(s.path, serialize(s.doc), { createFolders: false });
    }
    // 형식 표시 파일은 압축하지 않은 채로 두어야 한다.
    const mime = this.zip.file('mimetype');
    if (mime) this.zip.file('mimetype', await mime.async('uint8array'), { compression: 'STORE', createFolders: false });
    return this.zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  }
}
