/* =====================================================================
 * 잉뷰어 (ING Viewer) — Electron preload
 *  - 렌더러(웹 코드)에는 최소한의 안전한 브릿지(window.ingDesktop)만 노출
 *    · ready()            : 렌더러 준비 완료 신호 → 대기 중이던 파일을 받기 시작
 *    · onOpenFile(cb)     : 연결된 파일({ name, path, buffer(Uint8Array), mime }) 수신
 *    · platform / isDesktop
 * ===================================================================== */
'use strict';

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('ingDesktop', {
  isDesktop: true,
  platform: process.platform,
  ready: () => {
    ipcRenderer.send('ing-ready');
  },
  onOpenFile: (callback) => {
    if (typeof callback !== 'function') return () => {};
    const listener = (_event, payload) => {
      try {
        callback(payload);
      } catch (err) {
        console.error('[ING Viewer] onOpenFile 처리 오류:', err);
      }
    };
    ipcRenderer.on('ing-open-file', listener);
    return () => ipcRenderer.removeListener('ing-open-file', listener);
  }
});
