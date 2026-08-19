const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("csvXlsxApp", {
  openCsvFiles: () => ipcRenderer.invoke("dialog:openCsvFiles"),
  saveXlsxFile: (options) => ipcRenderer.invoke("dialog:saveXlsxFile", options),
  runConversion: (payload) => ipcRenderer.invoke("convert:run", payload)
});
