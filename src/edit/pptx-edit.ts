// pptx 슬라이드에서 글자만 바꾼다. 도형·표·그림·서식 등 나머지는 손대지 않는다.
import JSZip from 'jszip';
import { children, parse, serialize, text } from './ooxml';
import { adjacentSiblings, pickSegment, type RunInfo, type Segment } from './segments';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const SLIDE_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
/** 맞춤법·언어 표시처럼 글자 모양과 상관없는 속성(서식 비교에서 뺀다) */
const NOISE = ['lang', 'altLang', 'dirty', 'err', 'noProof', 'smtClean', 'smtId', 'bmk'];

/** 화면 라이브러리와 같은 방법(파일 이름의 첫 숫자)으로 슬라이드 순서를 정한다. */
const slideNumber = (path: string) => {
  const m = path.match(/(\d+)/);
  return m ? parseInt(m[0], 10) : 1;
};

interface Slide {
  path: string;
  doc: Document;
}

export class PptxEditor {
  private serializer = new XMLSerializer();
  private touched = new Set<Slide>();
  private owner = new Map<Element, Slide>();

  private constructor(
    private zip: JSZip,
    private slides: Slide[],
  ) {}

  static async open(data: ArrayBuffer): Promise<PptxEditor> {
    const zip = await JSZip.loadAsync(data);
    const types = parse(await text(zip, '[Content_Types].xml'), '파일 목록');
    const paths = Array.from(types.getElementsByTagName('Override'))
      .filter((o) => o.getAttribute('ContentType') === SLIDE_TYPE)
      .map((o) => (o.getAttribute('PartName') ?? '').replace(/^\//, ''))
      .filter((p) => zip.file(p))
      .sort((a, b) => slideNumber(a) - slideNumber(b));
    const slides: Slide[] = [];
    for (const path of paths) slides.push({ path, doc: parse(await text(zip, path), '슬라이드') });
    return new PptxEditor(zip, slides);
  }

  get slideCount(): number {
    return this.slides.length;
  }

  /** 슬라이드 안의 모든 문단(도형·표 안 포함), 파일에 나오는 순서대로. */
  paragraphs(index: number): Element[] {
    const slide = this.slides[index];
    if (!slide) return [];
    const list = Array.from(slide.doc.getElementsByTagNameNS(A, 'p'));
    for (const p of list) this.owner.set(p, slide);
    return list;
  }

  /** 화면에 보이는 글자 조각들. 쪽 번호·날짜 같은 자동 필드는 화면에 나오지 않아 뺀다. */
  private runs(p: Element): RunInfo[] {
    return children(p, 'r').map((run) => {
      const rPr = children(run, 'rPr')[0]?.cloneNode(true) as Element | undefined;
      for (const name of NOISE) rPr?.removeAttribute(name);
      return {
        run,
        text: children(run, 't')
          .map((t) => t.textContent ?? '')
          .join(''),
        editable: children(run, 't').length === 1,
        key: rPr ? this.serializer.serializeToString(rPr) : '',
      };
    });
  }

  paragraphText(p: Element): string {
    return this.runs(p)
      .map((r) => r.text)
      .join('');
  }

  /** 화면에 그려지는 순서의 조각(글자 조각과 줄바꿈). 화면의 span과 하나씩 짝이 된다. */
  pieces(p: Element): Element[] {
    return Array.from(p.children).filter((c) => c.namespaceURI === A && (c.localName === 'r' || c.localName === 'br'));
  }

  segmentAt(p: Element, offset: number): { segment: Segment; partial: boolean } | null {
    return pickSegment(this.runs(p), offset, (a, b) => adjacentSiblings(a, b, new Set()));
  }

  /** 수정 단위의 글자를 바꾼다. 서식은 첫 조각의 것을 그대로 쓴다. */
  replace(p: Element, segment: Segment, value: string): void {
    const [first, ...rest] = segment.runs;
    children(first, 't')[0].textContent = value;
    for (const run of rest) run.remove();
    segment.runs = [first];
    segment.text = value;
    const slide = this.owner.get(p);
    if (slide) this.touched.add(slide);
  }

  async bytes(): Promise<ArrayBuffer> {
    for (const slide of this.touched) this.zip.file(slide.path, serialize(slide.doc), { createFolders: false });
    return this.zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  }
}
