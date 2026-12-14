const { app, BrowserWindow, ipcMain, dialog, Menu, shell, clipboard } = require('electron');
const { spawn } = require('child_process');
const path = require('path');
const fs = require('fs');

const isDev = process.env.NODE_ENV === 'development';
const projectRoot = path.join(__dirname, '..');

let mainWindow = null;
let bridge = null;
let bridgeBuffer = '';
let nextRpcId = 1;
const pending = new Map();

function log(...args) {
  console.log('[MyWorkBench]', ...args);
}

function serializeBridgeMessage(message) {
  // Keep the stdio channel ASCII-only; the frozen Python bridge may run with
  // a cp936 console code page and would misread raw UTF-8 Chinese characters.
  return JSON.stringify(message).replace(/[\u007f-\uffff]/g, (char) =>
    '\\u' + char.charCodeAt(0).toString(16).padStart(4, '0'),
  );
}

function startBridge() {
  let command;
  let args;
  if (app.isPackaged) {
    command = path.join(process.resourcesPath, 'bridge-bin', 'com_bridge.exe');
    args = [];
  } else {
    command = process.env.PYTHON || 'python';
    args = [path.join(projectRoot, 'bridge', 'com_bridge.py')];
  }
  log('启动 Excel 桥接:', command, args.join(' '));
  bridge = spawn(command, args, {
    cwd: app.isPackaged ? path.dirname(process.execPath) : projectRoot,
    stdio: ['pipe', 'pipe', 'pipe'],
    env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
  });

  bridge.stdout.setEncoding('utf8');
  bridge.stdout.on('data', (chunk) => {
    bridgeBuffer += chunk;
    const lines = bridgeBuffer.split('\n');
    bridgeBuffer = lines.pop() || '';
    for (const line of lines) {
      if (!line.trim()) continue;
      let msg;
      try {
        msg = JSON.parse(line);
      } catch (err) {
        log('bridge 输出无法解析:', line);
        continue;
      }
      if (msg.event) {
        if (msg.event === 'bridgeError') {
          log('bridge error:', msg.message);
          continue;
        }
        if (mainWindow && !mainWindow.isDestroyed()) {
          mainWindow.webContents.send('workbook:changed', msg);
        }
        continue;
      }
      const resolver = pending.get(msg.id);
      if (resolver) {
        pending.delete(msg.id);
        clearTimeout(resolver.timer);
        if (msg.ok) resolver.resolve(msg.result);
        else resolver.reject(new Error(msg.error || 'bridge error'));
      }
    }
  });

  bridge.stderr.setEncoding('utf8');
  bridge.stderr.on('data', (chunk) => log('bridge stderr:', chunk.trim()));
  bridge.on('exit', (code) => {
    log('bridge 退出，code =', code);
    for (const resolver of pending.values()) {
      clearTimeout(resolver.timer);
      resolver.reject(new Error('Excel bridge 已退出'));
    }
    pending.clear();
    bridge = null;
  });
}

function rpc(method, params = {}) {
  if (!bridge || !bridge.stdin.writable) {
    return Promise.reject(new Error('Excel bridge 不可用'));
  }
  const id = nextRpcId++;
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      pending.delete(id);
      reject(new Error(`调用 ${method} 超时`));
    }, 30000);
    pending.set(id, { resolve, reject, timer });
    bridge.stdin.write(serializeBridgeMessage({ id, method, params }) + '\n');
  });
}

function sidecarPath(filePath) {
  const ext = path.extname(filePath);
  const base = path.basename(filePath, ext);
  return path.join(path.dirname(filePath), `${base}.workbench.json`);
}

function readConfig(filePath) {
  const target = sidecarPath(filePath);
  if (!fs.existsSync(target)) return { views: [], activeViewId: null };
  try {
    return JSON.parse(fs.readFileSync(target, 'utf8'));
  } catch (err) {
    log('读取配置失败:', err.message);
    return { views: [], activeViewId: null };
  }
}

function writeConfig(filePath, config) {
  const target = sidecarPath(filePath);
  fs.writeFileSync(target, JSON.stringify(config, null, 2), 'utf8');
  return target;
}

function sessionPath() {
  const dir = app.getPath('userData');
  fs.mkdirSync(dir, { recursive: true });
  return path.join(dir, 'session.json');
}

function readSession() {
  try {
    const data = JSON.parse(fs.readFileSync(sessionPath(), 'utf8'));
    const files = Array.isArray(data.files) ? data.files : [];
    const available = files.filter((filePath) => {
      try {
        return fs.existsSync(filePath) && fs.statSync(filePath).isFile();
      } catch (err) {
        return false;
      }
    });
    return { files: available, missing: files.length - available.length };
  } catch (err) {
    return { files: [], missing: 0 };
  }
}

function writeSession(files) {
  try {
    fs.writeFileSync(sessionPath(), JSON.stringify({ files }, null, 2), 'utf8');
    return true;
  } catch (err) {
    log('保存会话失败:', err.message);
    return false;
  }
}

function registerIpc() {
  ipcMain.handle('dialog:openWorkbook', async () => {
    const result = await dialog.showOpenDialog(mainWindow, {
      title: '选择 Excel 文件',
      properties: ['openFile', 'multiSelections'],
      filters: [
        { name: 'Excel 工作簿', extensions: ['xlsx', 'xlsm', 'xls'] },
        { name: '所有文件', extensions: ['*'] },
      ],
    });
    return result.canceled ? [] : result.filePaths;
  });

  ipcMain.handle('workbook:open', (_event, params) => rpc('open', params));
  ipcMain.handle('workbook:close', (_event, params) => rpc('close', params));
  ipcMain.handle('workbook:read', (_event, params) => rpc('read', params));
  ipcMain.handle('workbook:listOptionColumns', (_event, params) => rpc('listOptionColumns', params));
  ipcMain.handle('workbook:setCell', (_event, params) => rpc('setCell', params));
  ipcMain.handle('workbook:save', (_event, params) => rpc('save', params));
  ipcMain.handle('workbook:setVisible', (_event, params) => rpc('setVisible', params));
  ipcMain.handle('config:load', (_event, filePath) => readConfig(filePath));
  ipcMain.handle('config:save', (_event, { filePath, config }) => writeConfig(filePath, config));
  ipcMain.handle('session:load', () => readSession());
  ipcMain.handle('session:save', (_event, files) => writeSession(files));

  ipcMain.handle('window:minimize', () => {
    mainWindow?.minimize();
    return true;
  });
  ipcMain.handle('window:toggleMaximize', () => {
    if (!mainWindow) return false;
    if (mainWindow.isMaximized()) mainWindow.unmaximize();
    else mainWindow.maximize();
    return true;
  });
  ipcMain.handle('window:close', () => {
    mainWindow?.close();
    return true;
  });
  // 用系统默认浏览器打开外部链接。只放行 http/https，
  // 防止通过 file:// 或自定义协议触发本地程序。
  ipcMain.handle('shell:openExternal', async (_event, url) => {
    if (typeof url !== 'string' || !isSafeWebUrl(url)) {
      return { opened: false, reason: 'blocked' };
    }
    try {
      await shell.openExternal(url);
      return { opened: true };
    } catch (error) {
      log('openExternal failed', error);
      return { opened: false, reason: String(error && error.message ? error.message : error) };
    }
  });
  // 写入系统剪贴板。渲染进程是 file:// 环境，navigator.clipboard 不一定可用，
  // 统一由主进程写入更可靠。
  ipcMain.handle('clipboard:writeText', (_event, text) => {
    if (typeof text !== 'string') return { ok: false, reason: 'invalid-text' };
    clipboard.writeText(text);
    return { ok: true };
  });
}

function isSafeWebUrl(url) {
  try {
    const parsed = new URL(url);
    return parsed.protocol === 'http:' || parsed.protocol === 'https:';
  } catch {
    return false;
  }
}

function createWindow() {
  mainWindow = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 900,
    minHeight: 600,
    title: 'MyWorkBench',
    frame: false,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });

  if (isDev) {
    mainWindow.loadURL('http://localhost:5173');
  } else {
    mainWindow.loadFile(path.join(projectRoot, 'dist', 'index.html'));
  }

  // 兜底：应用内任何 window.open / target="_blank" 都不新开 Electron 窗口，
  // 统一交给系统浏览器；非 http/https 协议直接拒绝。
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    if (isSafeWebUrl(url)) shell.openExternal(url);
    return { action: 'deny' };
  });

  // 兜底：阻止页面自身被导航到外部网址（例如误点未拦截的链接）。
  // 只放行应用自身来源，其余一律交给系统浏览器。
  const internalPrefix = isDev ? 'http://localhost:5173' : 'file://';
  mainWindow.webContents.on('will-navigate', (event, url) => {
    if (url.startsWith(internalPrefix)) return;
    event.preventDefault();
    if (isSafeWebUrl(url)) shell.openExternal(url);
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

app.whenReady().then(() => {
  Menu.setApplicationMenu(null);
  startBridge();
  registerIpc();
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('before-quit', () => {
  if (bridge && bridge.stdin.writable) {
    bridge.stdin.write(serializeBridgeMessage({ id: 0, method: '__shutdown', params: {} }) + '\n');
  }
});
