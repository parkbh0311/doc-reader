import { defineConfig } from 'vite';
import { VitePWA } from 'vite-plugin-pwa';

const OFFICE_TYPES: Record<string, string[]> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'],
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
  'application/vnd.ms-excel.sheet.macroenabled.12': ['.xlsm'],
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'],
  'application/hwp+zip': ['.hwpx'],
  'application/haansofthwpx': ['.hwpx'],
  'application/vnd.hancom.hwpx': ['.hwpx'],
  'application/x-hwp': ['.hwp'],
  'application/haansofthwp': ['.hwp'],
  'application/vnd.hancom.hwp': ['.hwp'],
};

export default defineConfig({
  // 상대 경로로 빌드해 어떤 하위 주소(예: GitHub Pages)에 올려도 동작하게 한다.
  base: './',
  build: { target: 'es2022', chunkSizeWarningLimit: 4000 },
  plugins: [
    VitePWA({
      strategies: 'injectManifest',
      srcDir: 'src',
      filename: 'sw.ts',
      registerType: 'autoUpdate',
      injectManifest: {
        globPatterns: ['**/*.{js,css,html,svg,png}'],
        maximumFileSizeToCacheInBytes: 8 * 1024 * 1024,
      },
      devOptions: { enabled: true, type: 'module' },
      manifest: {
        name: '문서보기',
        short_name: '문서보기',
        description: 'hwpx · docx · xlsx · pptx 문서를 기기 안에서 바로 여는 뷰어',
        lang: 'ko',
        display: 'standalone',
        orientation: 'any',
        start_url: './',
        scope: './',
        theme_color: '#1f4fd8',
        background_color: '#f4f5f7',
        icons: [
          { src: 'icons/icon-192.png', sizes: '192x192', type: 'image/png' },
          { src: 'icons/icon-512.png', sizes: '512x512', type: 'image/png' },
          { src: 'icons/icon-maskable-512.png', sizes: '512x512', type: 'image/png', purpose: 'maskable' },
        ],
        // 안드로이드: 다른 앱의 "공유" 메뉴에서 이 앱으로 파일을 보낸다.
        share_target: {
          action: './share-target',
          method: 'POST',
          enctype: 'multipart/form-data',
          params: {
            files: [
              {
                name: 'files',
                // hwpx는 기기마다 종류를 모르는 파일(octet-stream)로 넘어오는 경우가 있어 함께 받는다.
                accept: [...Object.keys(OFFICE_TYPES), ...new Set(Object.values(OFFICE_TYPES).flat()), 'application/octet-stream'],
              },
            ],
          },
        },
        // PC 크롬/엣지: 파일을 이 앱으로 바로 연다.
        file_handlers: [{ action: './', accept: OFFICE_TYPES }],
      } as any,
    }),
  ],
});
