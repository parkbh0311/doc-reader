import ExcelJS from 'exceljs/dist/exceljs.min.js';
import * as SSF from 'ssf';
import type { Cell, Color, Worksheet } from 'exceljs';
import { patchXlsx, type CellEdit, type SheetEdits } from '../edit/xlsx-patch';
import { escapeHtml, type Viewer, type ViewerContext } from './types';

const ROW_CHUNK = 300;
const MAX_COLS = 200;
// 기본 오피스 테마 색(테마를 따로 읽지 않으므로 기본값으로 근사한다).
const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];

function colName(n: number): string {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

function colNum(s: string): number {
  let n = 0;
  for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function css(color?: Partial<Color> & { tint?: number }): string | null {
  if (!color) return null;
  let hex: string | undefined;
  if (color.argb && color.argb.length >= 6) hex = color.argb.slice(-6);
  else if (typeof color.theme === 'number') hex = THEME[color.theme];
  if (!hex) return null;
  const tint = color.tint ?? 0;
  if (!tint) return `#${hex}`;
  const ch = [0, 2, 4].map((i) => {
    const c = parseInt(hex!.slice(i, i + 2), 16);
    return Math.round(tint > 0 ? c + (255 - c) * tint : c * (1 + tint));
  });
  return `rgb(${ch.join(',')})`;
}

function format(fmt: string | undefined, value: number): string {
  try {
    return SSF.format(fmt && fmt !== 'General' ? fmt : 'General', value);
  } catch {
    return String(value);
  }
}

function cellText(cell: Cell): { text: string; numeric: boolean } {
  let v: any = cell.value;
  if (v == null) return { text: '', numeric: false };
  if (typeof v === 'object' && !(v instanceof Date)) {
    if (Array.isArray(v.richText)) return { text: v.richText.map((t: any) => t.text ?? '').join(''), numeric: false };
    if ('formula' in v || 'sharedFormula' in v) v = v.result;
    else if ('hyperlink' in v) v = v.text;
    if (v == null) return { text: '', numeric: false };
    if (typeof v === 'object' && !(v instanceof Date)) {
      if (Array.isArray(v.richText)) return { text: v.richText.map((t: any) => t.text ?? '').join(''), numeric: false };
      if ('error' in v) return { text: String(v.error), numeric: false };
      return { text: String(v.text ?? ''), numeric: false };
    }
  }
  if (v instanceof Date) {
    const serial = v.getTime() / 86400000 + 25569;
    return { text: format(cell.numFmt || 'yyyy-mm-dd', serial), numeric: true };
  }
  if (typeof v === 'number') return { text: format(cell.numFmt, v), numeric: true };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE', numeric: false };
  return { text: String(v), numeric: false };
}

function cellStyle(cell: Cell, numeric: boolean): string {
  const out: string[] = [];
  const { font, fill, alignment, border } = cell;
  if (font) {
    if (font.bold) out.push('font-weight:700');
    if (font.italic) out.push('font-style:italic');
    if (font.underline) out.push('text-decoration:underline');
    if (font.size && font.size !== 11) out.push(`font-size:${Math.round((font.size * 13) / 11)}px`);
    const c = css(font.color);
    if (c) out.push(`color:${c}`);
  }
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid') {
    const c = css(fill.fgColor);
    if (c) out.push(`background:${c}`);
  }
  const h = alignment?.horizontal;
  if (h === 'center' || h === 'right' || h === 'left') out.push(`text-align:${h}`);
  else if (numeric) out.push('text-align:right');
  const v = alignment?.vertical;
  if (v === 'top' || v === 'middle') out.push(`vertical-align:${v}`);
  if (alignment?.wrapText) out.push('white-space:pre-wrap;word-break:break-word');
  if (border) {
    for (const side of ['top', 'left', 'bottom', 'right'] as const) {
      const b = border[side];
      if (b?.style) {
        const w = b.style === 'medium' || b.style === 'thick' || b.style === 'double' ? 2 : 1;
        out.push(`border-${side}:${w}px solid ${css(b.color) ?? '#444'}`);
      }
    }
  }
  return out.join(';');
}

const isFormula = (v: unknown) => !!v && typeof v === 'object' && ('formula' in (v as object) || 'sharedFormula' in (v as object));
const isPercent = (cell: Cell | undefined) => !!cell?.numFmt && cell.numFmt.includes('%');
const pad = (n: number) => String(n).padStart(2, '0');

/** 수정 막대에 처음 보여 줄 글자(서식이 아니라 실제 값에 가깝게). */
function editableText(cell: Cell | undefined): string {
  const v: any = cell?.value;
  if (v == null) return '';
  if (v instanceof Date) {
    const date = `${v.getUTCFullYear()}-${pad(v.getUTCMonth() + 1)}-${pad(v.getUTCDate())}`;
    return v.getUTCHours() || v.getUTCMinutes() ? `${date} ${pad(v.getUTCHours())}:${pad(v.getUTCMinutes())}` : date;
  }
  if (typeof v === 'number') return isPercent(cell) ? `${+(v * 100).toPrecision(12)}%` : String(+v.toPrecision(15));
  return cellText(cell!).text;
}

/** 입력한 글자를 엑셀처럼 해석한다: 날짜·백분율·숫자·글자. */
function parseInput(input: string, cell: Cell | undefined): { edit: CellEdit; value: any } {
  const text = input.trim();
  if (!text) return { edit: { kind: 'empty' }, value: null };
  if (cell?.value instanceof Date) {
    const m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[ T](\d{1,2}):(\d{2}))?$/.exec(text);
    if (m) {
      const date = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0)));
      return { edit: { kind: 'n', value: date.getTime() / 86400000 + 25569 }, value: date };
    }
  }
  const numeric = /^-?(\d[\d,]*)?(\.\d+)?%?$/.test(text) && /\d/.test(text) && !/^-?0\d/.test(text);
  if (numeric) {
    let n = Number(text.replace(/[,%]/g, ''));
    if (text.endsWith('%') || isPercent(cell)) n = +(n / 100).toPrecision(15);
    if (Number.isFinite(n)) return { edit: { kind: 'n', value: n }, value: n };
  }
  return { edit: { kind: 's', value: input }, value: input };
}

interface Built {
  cleanup(): void;
  renderAll(): void;
}

function buildSheet(ws: Worksheet, ctx: ViewerContext): Built {
  // 병합 셀: 대표 셀에는 범위를, 나머지 칸은 건너뛰도록 표시한다.
  const span = new Map<string, { rs: number; cs: number }>();
  const skip = new Set<string>();
  let maxRow = ws.rowCount;
  let maxCol = ws.columnCount;
  for (const ref of ((ws.model as any).merges ?? []) as string[]) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ref.replace(/\$/g, ''));
    if (!m) continue;
    const [c1, r1, c2, r2] = [colNum(m[1]), +m[2], colNum(m[3]), +m[4]];
    span.set(`${r1},${c1}`, { rs: r2 - r1 + 1, cs: c2 - c1 + 1 });
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) skip.add(`${r},${c}`);
    maxRow = Math.max(maxRow, r2);
    maxCol = Math.max(maxCol, c2);
  }
  const truncatedCols = maxCol > MAX_COLS;
  maxCol = Math.min(Math.max(maxCol, 1), MAX_COLS);

  if (maxRow === 0) {
    ctx.doc.innerHTML = '<p class="empty">빈 시트입니다.</p>';
    return { cleanup() {}, renderAll() {} };
  }

  let cols = '<col style="width:44px">';
  let head = '<th class="corner"></th>';
  let total = 44;
  for (let c = 1; c <= maxCol; c++) {
    const col = ws.getColumn(c);
    const w = col.hidden ? 0 : Math.round((col.width ?? 8.43) * 7 + 5);
    total += w;
    cols += `<col style="width:${w}px">`;
    head += `<th>${colName(c)}</th>`;
  }
  const table = document.createElement('table');
  table.className = 'sheet';
  table.style.width = `${total}px`;
  table.innerHTML = `<colgroup>${cols}</colgroup><thead><tr>${head}</tr></thead><tbody></tbody>`;
  const tbody = table.tBodies[0];
  ctx.doc.replaceChildren(table);
  if (truncatedCols) {
    const note = document.createElement('p');
    note.className = 'empty';
    note.textContent = `열이 많아 앞의 ${MAX_COLS}개 열만 표시합니다.`;
    ctx.doc.append(note);
  }

  let next = 1;
  const more = () => {
    if (next > maxRow) return;
    const end = Math.min(maxRow, next + ROW_CHUNK - 1);
    let html = '';
    for (let r = next; r <= end; r++) {
      const row = ws.findRow(r);
      if (row?.hidden) continue;
      const h = row?.height ? ` style="height:${Math.round((row.height * 4) / 3)}px"` : '';
      html += `<tr${h}><th>${r}</th>`;
      for (let c = 1; c <= maxCol; c++) {
        const key = `${r},${c}`;
        if (skip.has(key)) continue;
        const cell = row?.findCell(c);
        const s = span.get(key);
        const attrs = s ? ` rowspan="${s.rs}" colspan="${Math.min(s.cs, maxCol - c + 1)}"` : '';
        if (!cell) {
          html += `<td data-a="${colName(c)}${r}"${attrs}></td>`;
          continue;
        }
        const { text, numeric } = cellText(cell);
        const style = cellStyle(cell, numeric);
        html += `<td data-a="${colName(c)}${r}"${attrs}${style ? ` style="${style}"` : ''}>${escapeHtml(text)}</td>`;
      }
      html += '</tr>';
    }
    tbody.insertAdjacentHTML('beforeend', html);
    next = end + 1;
  };
  more();

  // 아래로 내려가면 다음 묶음을 이어 그린다.
  const sentinel = document.createElement('div');
  sentinel.className = 'sentinel';
  ctx.doc.append(sentinel);
  const observer = new IntersectionObserver(
    (entries) => {
      if (entries.some((e) => e.isIntersecting)) {
        more();
        if (next > maxRow) observer.disconnect();
      }
    },
    { root: ctx.stage, rootMargin: '1500px 0px' },
  );
  observer.observe(sentinel);

  const renderAll = () => {
    while (next <= maxRow) more();
    observer.disconnect();
  };
  return { cleanup: () => observer.disconnect(), renderAll };
}

export async function openXlsx(data: ArrayBuffer, ctx: ViewerContext): Promise<Viewer> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(data);
  const sheets = wb.worksheets.filter((ws) => ws.state !== 'hidden' && ws.state !== 'veryHidden');
  if (!sheets.length) throw new Error('표시할 시트가 없습니다.');

  let built: Built | null = null;
  let current = sheets[0];
  let unsaved = false;
  const edits: SheetEdits = new Map();

  // 셀을 누르면 위쪽 막대에서 값을 고친다.
  const onClick = (e: MouseEvent) => {
    const td = (e.target as HTMLElement).closest<HTMLTableCellElement>('td[data-a]');
    if (!td) return;
    const addr = td.dataset.a!;
    const ws = current;
    const existing = ws.getCell(addr);
    if (isFormula(existing?.value)) {
      ctx.notify('수식이 들어 있는 셀은 수정할 수 없습니다.');
      return;
    }
    td.classList.add('sel');
    ctx.edit({
      label: addr,
      value: editableText(existing),
      onClose: () => td.classList.remove('sel'),
      onCommit: (input) => {
        if (input === editableText(existing)) return;
        const { edit, value } = parseInput(input, existing);
        const cell = ws.getCell(addr);
        cell.value = value;
        const shown = cellText(cell);
        td.textContent = shown.text;
        td.setAttribute('style', cellStyle(cell, shown.numeric));
        td.classList.add('edited');
        if (!edits.has(ws.name)) edits.set(ws.name, new Map());
        edits.get(ws.name)!.set(addr, edit);
        unsaved = true;
        ctx.changed();
      },
    });
  };
  ctx.doc.addEventListener('click', onClick);

  const show = (index: number) => {
    built?.cleanup();
    ctx.stage.scrollTo(0, 0);
    current = sheets[index];
    built = buildSheet(current, ctx);
    for (const addr of edits.get(current.name)?.keys() ?? []) ctx.doc.querySelector(`td[data-a="${addr}"]`)?.classList.add('edited');
    ctx.tabs.querySelectorAll('button').forEach((b, i) => b.classList.toggle('on', i === index));
  };

  ctx.tabs.replaceChildren(
    ...sheets.map((ws, i) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.textContent = ws.name;
      b.addEventListener('click', () => show(i));
      return b;
    }),
  );
  ctx.tabs.hidden = false;
  show(0);

  return {
    renderAll() {
      built?.renderAll();
    },
    dirty: () => unsaved,
    save: () =>
      patchXlsx(data, edits, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
    saved() {
      unsaved = false;
      ctx.changed();
    },
    destroy() {
      ctx.doc.removeEventListener('click', onClick);
      built?.cleanup();
      ctx.tabs.hidden = true;
      ctx.tabs.replaceChildren();
      ctx.doc.replaceChildren();
    },
  };
}
