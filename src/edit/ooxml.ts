// docx·xlsx·pptx(모두 zip 안의 XML)를 고쳐 쓸 때 함께 쓰는 함수들.
import type JSZip from 'jszip';

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
export const XML_NS = 'http://www.w3.org/XML/1998/namespace';

export function parse(xml: string, what: string): Document {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error(`${what}을(를) 읽지 못했습니다.`);
  return doc;
}

export const serialize = (doc: Document) => XML_HEAD + new XMLSerializer().serializeToString(doc.documentElement);

/** 기준 파일에서 본 상대 경로를 zip 안의 전체 경로로 바꾼다. */
export function resolve(baseFile: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = baseFile.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

export const relsPath = (file: string) => {
  const i = file.lastIndexOf('/');
  return `${file.slice(0, i + 1)}_rels/${file.slice(i + 1)}.rels`;
};

export async function text(zip: JSZip, path: string): Promise<string> {
  const entry = zip.file(path);
  if (!entry) throw new Error(`파일 구조가 예상과 다릅니다 (${path} 없음).`);
  return entry.async('text');
}

/** 문서의 본체 파일 경로(예: word/document.xml, xl/workbook.xml). */
export async function mainPartPath(zip: JSZip, fallback: string): Promise<string> {
  const rels = parse(await text(zip, '_rels/.rels'), '파일 목록');
  const rel = Array.from(rels.getElementsByTagName('Relationship')).find((r) => (r.getAttribute('Type') ?? '').endsWith('/officeDocument'));
  return resolve('', rel?.getAttribute('Target') ?? fallback);
}

export const children = (el: Element, name: string) => Array.from(el.children).filter((c) => c.localName === name);
