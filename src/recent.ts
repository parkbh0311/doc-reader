import { del, get, set } from 'idb-keyval';

export interface RecentItem {
  id: string;
  name: string;
  size: number;
  time: number;
}

const LIST_KEY = 'recent';
const MAX_ITEMS = 12;
const MAX_SIZE = 40 * 1024 * 1024; // 이보다 큰 파일은 보관하지 않는다.

export async function listRecent(): Promise<RecentItem[]> {
  try {
    return (await get<RecentItem[]>(LIST_KEY)) ?? [];
  } catch {
    return [];
  }
}

/** 연 문서를 기기 안(브라우저 저장소)에 보관해 다음에 바로 열 수 있게 한다. */
export async function addRecent(file: File): Promise<void> {
  if (file.size > MAX_SIZE) return;
  try {
    const list = await listRecent();
    const same = list.filter((it) => it.name === file.name && it.size === file.size);
    for (const it of same) await del(`file:${it.id}`);
    const rest = list.filter((it) => !same.includes(it));
    const item: RecentItem = { id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`, name: file.name, size: file.size, time: Date.now() };
    await set(`file:${item.id}`, new Blob([await file.arrayBuffer()], { type: file.type }));
    const next = [item, ...rest];
    for (const old of next.splice(MAX_ITEMS)) await del(`file:${old.id}`);
    await set(LIST_KEY, next);
  } catch (err) {
    console.warn('최근 문서를 저장하지 못했습니다.', err);
  }
}

export async function loadRecent(item: RecentItem): Promise<File | null> {
  try {
    const blob = await get<Blob>(`file:${item.id}`);
    return blob ? new File([blob], item.name, { type: blob.type }) : null;
  } catch {
    return null;
  }
}

export async function removeRecent(id: string): Promise<void> {
  const list = await listRecent();
  await del(`file:${id}`);
  await set(LIST_KEY, list.filter((it) => it.id !== id));
}

export async function clearRecent(): Promise<void> {
  for (const it of await listRecent()) await del(`file:${it.id}`);
  await set(LIST_KEY, []);
}
