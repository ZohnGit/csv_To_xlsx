const path = require("node:path");
const { app, BrowserWindow, dialog, ipcMain } = require("electron");
const { convertCsvFilesToXlsx } = require("./converter");

function createWindow() {
  const win = new BrowserWindow({
    width: 1080,
    height: 760,
    minWidth: 920,
    minHeight: 680,
    backgroundColor: "#f6f3ee",
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  win.loadFile(path.join(__dirname, "index.html"));
}

app.whenReady().then(() => {
  createWindow();

  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") {
    app.quit();
  }
});

ipcMain.handle("dialog:openCsvFiles", async () => {
  const { canceled, filePaths } = await dialog.showOpenDialog({
    title: "Select CSV files",
    properties: ["openFile", "multiSelections"],
    filters: [{ name: "CSV Files", extensions: ["csv", "txt"] }]
  });

  return canceled ? [] : filePaths;
});

ipcMain.handle("dialog:saveXlsxFile", async (_event, options = {}) => {
  const defaultName = options.defaultName || "output.xlsx";
  const { canceled, filePath } = await dialog.showSaveDialog({
    title: "Save XLSX file",
    defaultPath: defaultName,
    filters: [{ name: "Excel Workbook", extensions: ["xlsx"] }]
  });

  return canceled ? null : filePath;
});

ipcMain.handle("convert:run", async (_event, payload) => {
  const { inputPaths = [], outputPath = "" } = payload || {};

  if (!Array.isArray(inputPaths) || inputPaths.length === 0) {
    throw new Error("Please select at least one CSV file.");
  }

  if (!outputPath) {
    throw new Error("Please choose an XLSX output path.");
  }

  return convertCsvFilesToXlsx({
    inputPaths,
    outputPath
  });
});
