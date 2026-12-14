// 문서 안 글자 찾기. 화면을 건드리지 않고 표시만 얹는 CSS Highlight API를 쓴다.
const supported = typeof CSS !== 'undefined' && 'highlights' in CSS && typeof Highlight !== 'undefined';

export class Search {
  private ranges: Range[] = [];
  private index = -1;

  constructor(private root: HTMLElement) {}

  get available(): boolean {
    return supported;
  }

  get count(): number {
    return this.ranges.length;
  }

  get position(): number {
    return this.index + 1;
  }

  run(query: string): void {
    this.clear();
    const q = query.trim().toLowerCase();
    if (!supported || !q) return;
    const walker = document.createTreeWalker(this.root, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const text = (node.nodeValue ?? '').toLowerCase();
      for (let at = text.indexOf(q); at !== -1; at = text.indexOf(q, at + q.length)) {
        const range = document.createRange();
        range.setStart(node, at);
        range.setEnd(node, at + q.length);
        this.ranges.push(range);
        if (this.ranges.length >= 2000) break;
      }
      if (this.ranges.length >= 2000) break;
    }
    CSS.highlights.set('search-all', new Highlight(...this.ranges));
    if (this.ranges.length) this.go(0);
  }

  step(delta: number): void {
    if (!this.ranges.length) return;
    this.go((this.index + delta + this.ranges.length) % this.ranges.length);
  }

  private go(i: number): void {
    this.index = i;
    const range = this.ranges[i];
    CSS.highlights.set('search-current', new Highlight(range));
    const el = range.startContainer.parentElement;
    el?.scrollIntoView({ block: 'center', inline: 'center' });
  }

  clear(): void {
    this.ranges = [];
    this.index = -1;
    if (supported) {
      CSS.highlights.delete('search-all');
      CSS.highlights.delete('search-current');
    }
  }
}
