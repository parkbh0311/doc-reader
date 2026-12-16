// 원본 xlsx 안에서 바뀐 셀만 고쳐 쓴다. 서식·수식·차트 등 나머지는 손대지 않는다.
import JSZip from 'jszip';
import { XML_NS, children, mainPartPath, parse, relsPath, resolve, serialize, text } from './ooxml';

export type CellEdit = { kind: 'n'; value: number } | { kind: 's'; value: string } | { kind: 'empty' };
/** 시트 이름 → (셀 주소 → 바꿀 값) */
export type SheetEdits = Map<string, Map<string, CellEdit>>;

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function colNum(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function splitAddr(addr: string): { col: number; row: number } {
  const m = /^([A-Z]+)(\d+)$/.exec(addr);
  if (!m) throw new Error(`셀 주소가 올바르지 않습니다: ${addr}`);
  return { col: colNum(m[1]), row: Number(m[2]) };
}

function applyToSheet(doc: Document, edits: Map<string, CellEdit>): void {
  const ns = doc.documentElement.namespaceURI;
  const sheetData = children(doc.documentElement, 'sheetData')[0];
  if (!sheetData) throw new Error('시트 내용을 찾지 못했습니다.');
  const rows = new Map<number, Element>();
  for (const row of children(sheetData, 'row')) rows.set(Number(row.getAttribute('r')), row);

  for (const [addr, edit] of edits) {
    const { col, row } = splitAddr(addr);
    let rowEl = rows.get(row);
    if (!rowEl) {
      if (edit.kind === 'empty') continue;
      rowEl = doc.createElementNS(ns, 'row');
      rowEl.setAttribute('r', String(row));
      const after = children(sheetData, 'row').find((r) => Number(r.getAttribute('r')) > row) ?? null;
      sheetData.insertBefore(rowEl, after);
      rows.set(row, rowEl);
    }
    const cells = children(rowEl, 'c');
    let cell = cells.find((c) => c.getAttribute('r') === addr);
    if (!cell) {
      if (edit.kind === 'empty') continue;
      cell = doc.createElementNS(ns, 'c');
      cell.setAttribute('r', addr);
      const after = cells.find((c) => splitAddr(c.getAttribute('r') ?? 'A1').col > col) ?? null;
      rowEl.insertBefore(cell, after);
    }
    // 값과 관련된 내용만 비우고, 서식 번호(s)는 그대로 둔다.
    for (const child of Array.from(cell.children)) {
      if (['v', 'is', 'f'].includes(child.localName)) child.remove();
    }
    cell.removeAttribute('t');
    if (edit.kind === 'n') {
      const v = doc.createElementNS(ns, 'v');
      v.textContent = String(edit.value);
      cell.append(v);
    } else if (edit.kind === 's') {
      cell.setAttribute('t', 'inlineStr');
      const is = doc.createElementNS(ns, 'is');
      const t = doc.createElementNS(ns, 't');
      t.setAttributeNS(XML_NS, 'xml:space', 'preserve');
      t.textContent = edit.value;
      is.append(t);
      cell.append(is);
    }
  }
}

/** 엑셀이 파일을 열 때 수식을 다시 계산하게 표시한다(우리는 수식 결과를 고쳐 쓰지 않으므로). */
function requestRecalc(wb: Document): void {
  const root = wb.documentElement;
  let calc = children(root, 'calcPr')[0];
  if (!calc) {
    calc = wb.createElementNS(root.namespaceURI, 'calcPr');
    const order = ['definedNames', 'externalReferences', 'functionGroups', 'sheets'];
    const anchor = order.map((n) => children(root, n)[0]).find(Boolean);
    root.insertBefore(calc, anchor ? anchor.nextSibling : null);
  }
  calc.setAttribute('fullCalcOnLoad', '1');
}

export async function patchXlsx(data: ArrayBuffer, edits: SheetEdits, mimeType: string): Promise<Blob> {
  const zip = await JSZip.loadAsync(data);

  const wbPath = await mainPartPath(zip, 'xl/workbook.xml');
  const wb = parse(await text(zip, wbPath), '통합 문서');
  const wbRels = parse(await text(zip, relsPath(wbPath)), '시트 목록');
  const targets = new Map<string, string>();
  for (const r of Array.from(wbRels.getElementsByTagName('Relationship'))) {
    targets.set(r.getAttribute('Id') ?? '', resolve(wbPath, r.getAttribute('Target') ?? ''));
  }

  for (const sheet of Array.from(wb.getElementsByTagNameNS('*', 'sheet'))) {
    const cellEdits = edits.get(sheet.getAttribute('name') ?? '');
    if (!cellEdits?.size) continue;
    const rid = sheet.getAttributeNS(REL_NS, 'id') ?? sheet.getAttribute('r:id') ?? '';
    const path = targets.get(rid);
    if (!path) throw new Error('수정한 시트의 위치를 찾지 못했습니다.');
    const doc = parse(await text(zip, path), '시트');
    applyToSheet(doc, cellEdits);
    zip.file(path, serialize(doc), { createFolders: false });
  }

  requestRecalc(wb);
  zip.file(wbPath, serialize(wb), { createFolders: false });
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType });
}
