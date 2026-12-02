// что странице можно делать через Electron
const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("desktop", {
  platform: process.platform,
  setTheme: (theme) => ipcRenderer.send("set-theme", theme),
  onFileSaved: (callback) => ipcRenderer.on("file-saved", (event, info) => callback(info)),
  openFile: (filePath) => ipcRenderer.invoke("open-file", filePath),
  showFile: (filePath) => ipcRenderer.invoke("show-file", filePath),
});
