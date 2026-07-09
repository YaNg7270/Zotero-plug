const { app, BrowserWindow, dialog } = require("electron");
const net = require("net");
const path = require("path");

// Suppress non-actionable Electron/Node deprecation warnings (e.g. fs.Stats in ASAR wrapper)
process.noDeprecation = true;

const { startServer, stopServer } = require("../scripts/word-com-server.cjs");

let mainWindow = null;
let httpServer = null;
let isQuitting = false;

function setupSingleInstance() {
  const gotLock = app.requestSingleInstanceLock();
  if (!gotLock) {
    app.quit();
    process.exit(0);
    return false;
  }

  app.on("second-instance", () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) {
        mainWindow.restore();
      }
      mainWindow.focus();
    }
  });

  return true;
}

function findFreePort() {
  return new Promise((resolve) => {
    const srv = net.createServer();
    srv.listen(0, "127.0.0.1", () => {
      const port = srv.address().port;
      srv.close(() => resolve(port));
    });
    srv.on("error", () => resolve(0));
  });
}

function createWindow(port) {
  const window = new BrowserWindow({
    width: 1200,
    height: 800,
    minWidth: 900,
    minHeight: 600,
    title: "引用地图",
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      preload: path.join(__dirname, "preload.cjs")
    }
  });

  window.loadURL(`http://127.0.0.1:${port}`);
  window.on("closed", () => {
    mainWindow = null;
  });

  return window;
}

function showFatalError(title, message) {
  try {
    return dialog.showMessageBox({
      type: "error",
      title,
      message,
      buttons: ["确定"]
    });
  } catch {
    return Promise.resolve();
  }
}

async function main() {
  if (!setupSingleInstance()) {
    return;
  }

  const port = await findFreePort();
  if (!port) {
    await showFatalError("端口分配失败", "无法找到可用的本地端口。请检查是否有其他程序占用了过多端口。");
    app.quit();
    return;
  }

  try {
    httpServer = await startServer(port);
  } catch (error) {
    await showFatalError("启动失败", `本地服务启动失败：${error.message}`);
    app.quit();
    return;
  }

  mainWindow = createWindow(port);
}

app.on("before-quit", () => {
  isQuitting = true;
  if (httpServer) {
    stopServer(httpServer);
    httpServer = null;
  }
});

app.on("window-all-closed", () => {
  app.quit();
});

app.whenReady().then(() => {
  main().catch((error) => {
    console.error("[electron] 启动异常:", error);
    app.quit();
  });
});
