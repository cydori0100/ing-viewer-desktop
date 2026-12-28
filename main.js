/* =====================================================================
 * 잉뷰어 (ING Viewer) — Electron 메인 프로세스
 *  - 오프라인 100% 동작: renderer/ 폴더의 정적 웹앱을 커스텀 프로토콜(ing://)로 서빙
 *  - 단일 인스턴스(창이 이미 열려 있으면 새 파일을 기존 창의 새 탭으로 염)
 *  - 탐색기/파인더에서 문서를 더블클릭하면 연결된 파일을 읽어 렌더러로 전달
 * ===================================================================== */
'use strict';

const { app, BrowserWindow, ipcMain, protocol, net, shell } = require('electron');
const path = require('node:path');
const fs = require('node:fs');
const { pathToFileURL } = require('node:url');

const IS_MAC = process.platform === 'darwin';
const APP_SCHEME = 'ing';
const APP_HOST = 'app';

// 파일 연결(fileAssociations)과 동일한 지원 확장자
const SUPPORTED_EXTS = [
  'xlsx', 'xls', 'csv', 'docx', 'pptx', 'pdf', 'hwpx',
  'png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'
];

const MIME_TYPES = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  csv: 'text/csv',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf: 'application/pdf',
  hwpx: 'application/hwp+zip',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  webp: 'image/webp',
  gif: 'image/gif',
  bmp: 'image/bmp'
};

const RENDERER_DIR = path.join(__dirname, 'renderer');

/** @type {BrowserWindow | null} */
let mainWindow = null;
let rendererReady = false;
/** 렌더러가 준비되기 전에(또는 창이 없을 때) 들어온 파일 경로들 — macOS open-file 은 whenReady 전에도 옴 */
const pendingPaths = [];

/* ---------- 커스텀 프로토콜 등록 (whenReady 전에 선언) ---------- */
protocol.registerSchemesAsPrivileged([
  {
    scheme: APP_SCHEME,
    privileges: {
      standard: true,
      secure: true,
      supportFetchAPI: true,
      stream: true,
      corsEnabled: true
    }
  }
]);

/* ---------- 파일 경로 도우미 ---------- */
function extOf(filePath) {
  const ext = path.extname(String(filePath || ''));
  return ext ? ext.slice(1).toLowerCase() : '';
}

function mimeOf(filePath) {
  const ext = extOf(filePath);
  return MIME_TYPES[ext] || 'application/octet-stream';
}

function isSupportedFile(filePath) {
  if (!filePath || typeof filePath !== 'string') return false;
  if (filePath.startsWith('-')) return false;
  if (SUPPORTED_EXTS.indexOf(extOf(filePath)) < 0) return false;
  try {
    return fs.statSync(filePath).isFile();
  } catch (err) {
    return false;
  }
}

/** argv 에서 존재하는 지원 확장자 파일 경로만 추출 */
function extractFilesFromArgv(argv, cwd) {
  const result = [];
  if (!Array.isArray(argv)) return result;
  for (const arg of argv) {
    if (typeof arg !== 'string' || !arg) continue;
    if (arg.startsWith('-')) continue;
    if (/^ing:\/\//i.test(arg)) continue;
    const candidate = path.isAbsolute(arg) ? arg : path.resolve(cwd || process.cwd(), arg);
    if (isSupportedFile(candidate)) result.push(candidate);
  }
  return result;
}

/* ---------- 렌더러로 파일 전달 ---------- */
function sendFileToRenderer(filePath) {
  if (!mainWindow || mainWindow.isDestroyed() || !rendererReady) return;
  let buffer;
  try {
    buffer = fs.readFileSync(filePath);
  } catch (err) {
    console.error('[ING Viewer] 파일을 읽지 못했습니다:', filePath, err && err.message);
    return;
  }
  const payload = {
    name: path.basename(filePath),
    path: filePath,
    buffer,                       // 렌더러에서는 Uint8Array 로 도착
    mime: mimeOf(filePath)
  };
  mainWindow.webContents.send('ing-open-file', payload);
}

function flushPendingFiles() {
  if (!rendererReady || !mainWindow || mainWindow.isDestroyed()) return;
  while (pendingPaths.length) {
    const p = pendingPaths.shift();
    sendFileToRenderer(p);
  }
}

/** 새 창(첫 인스턴스)이거나 이미 열려 있는 창(second-instance) 쪽에서 files:[...] 전달 */
function queueOpenFiles(files) {
  if (!files || !files.length) return;
  for (const f of files) {
    const abs = path.resolve(f);
    if (!isSupportedFile(abs)) continue;
    if (rendererReady && mainWindow && !mainWindow.isDestroyed()) {
      sendFileToRenderer(abs);
    } else {
      pendingPaths.push(abs);
    }
  }
}

/* ---------- 창 생성 ---------- */
function createWindow() {
  const iconPath = path.join(__dirname, 'build', process.platform === 'win32' ? 'icon.ico' : 'icon.png');

  mainWindow = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 900,
    minHeight: 640,
    autoHideMenuBar: true,
    backgroundColor: '#ffffff',
    title: '잉뷰어 (ING Viewer)',
    icon: iconPath,
    show: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      spellcheck: false
    }
  });

  mainWindow.once('ready-to-show', () => {
    if (mainWindow && !mainWindow.isDestroyed()) mainWindow.show();
  });

  // 외부 링크(http/https)는 기본 브라우저로, 앱 내부(ing://) 밖의 탐색은 막음
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) shell.openExternal(url);
    return { action: 'deny' };
  });
  mainWindow.webContents.on('will-navigate', (event, url) => {
    if (!url.startsWith(APP_SCHEME + '://')) {
      event.preventDefault();
      if (/^https?:\/\//i.test(url)) shell.openExternal(url);
    }
  });

  mainWindow.webContents.on('did-finish-load', () => {
    rendererReady = false; // 렌더러의 ready 신호를 기다림
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
    rendererReady = false;
  });

  mainWindow.loadURL(APP_SCHEME + '://' + APP_HOST + '/index.html');
}

/* ---------- 단일 인스턴스 ---------- */
const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', (event, argv, workingDirectory) => {
    const files = extractFilesFromArgv(argv, workingDirectory);
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      if (!mainWindow.isVisible()) mainWindow.show();
      mainWindow.focus();
      queueOpenFiles(files);
    } else {
      // 창이 없으면 파일을 보류해 두고 새 창을 만든다
      for (const f of files) if (pendingPaths.indexOf(f) < 0) pendingPaths.push(f);
      if (app.isReady()) createWindow();
    }
  });

  // macOS: 파인더에서 파일을 더블클릭하면 발생 (whenReady 이전/이후 모두 처리)
  app.on('open-file', (event, filePath) => {
    event.preventDefault();
    if (!isSupportedFile(filePath)) return;
    const abs = path.resolve(filePath);
    if (mainWindow && rendererReady) {
      sendFileToRenderer(abs);
    } else {
      if (pendingPaths.indexOf(abs) < 0) pendingPaths.push(abs);
      if (app.isReady() && !mainWindow) createWindow();
    }
  });

  app.whenReady().then(() => {
    // ing://app/<상대경로> → renderer/<상대경로>
    protocol.handle(APP_SCHEME, (request) => {
      try {
        const url = new URL(request.url);
        let rel = decodeURIComponent(url.pathname || '/');
        rel = rel.replace(/^\/+/, '');
        if (!rel) rel = 'index.html';
        const filePath = path.normalize(path.join(RENDERER_DIR, rel));
        if (filePath !== RENDERER_DIR && !filePath.startsWith(RENDERER_DIR + path.sep)) {
          return new Response('Forbidden', { status: 403 });
        }
        return net.fetch(pathToFileURL(filePath).toString());
      } catch (err) {
        return new Response('Not Found', { status: 404 });
      }
    });

    // 첫 인스턴스 실행 시 argv 로 넘어온 파일 경로 (Windows 탐색기 더블클릭 등)
    if (!IS_MAC) {
      for (const p of extractFilesFromArgv(process.argv, process.cwd())) {
        if (pendingPaths.indexOf(p) < 0) pendingPaths.push(p);
      }
    }

    createWindow();
  });

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
}

app.on('window-all-closed', () => {
  if (!IS_MAC) app.quit();
});

/* ---------- IPC ---------- */
ipcMain.on('ing-ready', (event) => {
  const sender = event.sender;
  if (mainWindow && !mainWindow.isDestroyed() && sender === mainWindow.webContents) {
    rendererReady = true;
    flushPendingFiles();
  }
});
