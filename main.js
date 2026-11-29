// Electron 主进程：把 Excel 列提取工具包装为 Windows 桌面软件
const { app, BrowserWindow, Menu, dialog } = require("electron");
const path = require("path");

function createWindow() {
  const win = new BrowserWindow({
    width: 1120,
    height: 820,
    minWidth: 780,
    minHeight: 640,
    backgroundColor: "#F1F2EE",
    icon: path.join(__dirname, "icon.ico"),
    title: "Excel 列提取工具",
    autoHideMenuBar: true,
    show: false,
    titleBarStyle: "hidden",
    titleBarOverlay: {
      color: "#F1F2EE",
      symbolColor: "#4E534B",
      height: 54
    },
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true
    }
  });
  win.loadFile("index.html");
  win.once("ready-to-show", () => win.show());
}

function buildMenu() {
  const template = [
    {
      label: "文件",
      submenu: [
        { label: "退出", accelerator: "Ctrl+Q", click: () => app.quit() }
      ]
    },
    {
      label: "帮助",
      submenu: [
        {
          label: "关于",
          click: () => {
            dialog.showMessageBox({
              type: "info",
              title: "关于",
              message: "Excel 列提取工具",
              detail: "把多张表格里的同一列，按顺序合并到一个新 Excel 文件。\n\n版本 1.0.0\n所有处理均在本地完成，文件不会上传。",
              buttons: ["知道了"]
            });
          }
        }
      ]
    }
  ];
  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

app.whenReady().then(() => {
  buildMenu();
  createWindow();
  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
