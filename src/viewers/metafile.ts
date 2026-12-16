// 브라우저가 그리지 못하는 윈도 그림 형식(EMF·WMF)을 PNG로 바꿔 보여 준다.
// 엑셀 표·차트를 붙여 넣었거나 한글에서 변환한 문서에 흔하다.

function isMetafile(b: Uint8Array): boolean {
  // EMF: 첫 기록 종류 1, 40바이트 자리에 " EMF"
  if (b.length > 44 && b[0] === 1 && b[1] === 0 && b[2] === 0 && b[3] === 0 &&
      b[40] === 0x20 && b[41] === 0x45 && b[42] === 0x4d && b[43] === 0x46) return true;
  // WMF: 위치 정보가 붙은 형식, 또는 기본 머리
  if (b.length > 4 && b[0] === 0xd7 && b[1] === 0xcd && b[2] === 0xc6 && b[3] === 0x9a) return true;
  return b.length > 4 && (b[0] === 1 || b[0] === 2) && b[1] === 0 && b[2] === 9 && b[3] === 0;
}

/** root 안의 그림 중 EMF·WMF를 찾아 PNG로 바꾼다. */
export async function fixMetafiles(root: HTMLElement): Promise<void> {
  for (const img of Array.from(root.querySelectorAll('img'))) {
    if (!img.src || img.src.startsWith('data:image/png') || img.src.startsWith('data:image/jpeg')) continue;
    let bytes: Uint8Array;
    try {
      bytes = new Uint8Array(await (await fetch(img.src)).arrayBuffer());
    } catch {
      continue;
    }
    if (!isMetafile(bytes)) continue;
    try {
      const { convertMetafileToDataUrl } = await import('emf-converter/lite');
      // 문서가 정한 크기를 그대로 두고, 그림은 화면에 보일 크기의 3배까지만 만든다(휴대폰 메모리).
      const w = img.width;
      const h = img.height;
      const png = await convertMetafileToDataUrl(bytes, {
        ansiCodePage: 949, // 한국어 윈도에서 만든 그림의 글자
        dpiScale: 2,
        gdiAntialias: true,
        timeoutMs: 15000,
        maxWidth: Math.min(Math.ceil((w || 600) * 3), 2400),
        maxHeight: Math.min(Math.ceil((h || 600) * 3), 2400),
      });
      if (!png) continue;
      if (w && h) {
        img.style.width = `${w}px`;
        img.style.height = `${h}px`;
      }
      img.src = png;
    } catch (err) {
      console.warn('EMF·WMF 그림을 그리지 못했습니다.', err);
    }
  }
}
