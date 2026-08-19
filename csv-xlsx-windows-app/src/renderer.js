const state = {
  inputPaths: []
};

const elements = {
  pickFilesButton: document.querySelector("#pick-files"),
  pickOutputButton: document.querySelector("#pick-output"),
  runButton: document.querySelector("#run-convert"),
  inputList: document.querySelector("#input-list"),
  outputPath: document.querySelector("#output-path"),
  modeHint: document.querySelector("#mode-hint"),
  status: document.querySelector("#status"),
  activity: document.querySelector("#activity")
};

function basename(filePath) {
  return filePath.replace(/\\/g, "/").split("/").pop();
}

function defaultOutputName() {
  if (state.inputPaths.length === 1) {
    return basename(state.inputPaths[0]).replace(/\.[^.]+$/, ".xlsx");
  }
  return "merged-output.xlsx";
}

function setStatus(message, tone = "neutral") {
  elements.status.textContent = message;
  elements.status.dataset.tone = tone;
}

function renderFileList() {
  elements.inputList.innerHTML = "";

  if (state.inputPaths.length === 0) {
    const empty = document.createElement("li");
    empty.className = "empty";
    empty.textContent = "No CSV files selected yet.";
    elements.inputList.appendChild(empty);
    elements.modeHint.textContent = "Choose one or more CSV files to begin.";
    return;
  }

  for (const filePath of state.inputPaths) {
    const item = document.createElement("li");
    item.innerHTML = `
      <strong>${basename(filePath)}</strong>
      <span>${filePath}</span>
    `;
    elements.inputList.appendChild(item);
  }

  if (state.inputPaths.length === 1) {
    elements.modeHint.textContent = "Single-file mode: one CSV will become one XLSX.";
  } else {
    elements.modeHint.textContent =
      "Merge mode: all selected CSV files will be combined into one XLSX workbook with multiple sheets.";
  }
}

function renderActivity(result) {
  elements.activity.innerHTML = "";

  if (!result || !Array.isArray(result.details)) {
    return;
  }

  for (const detail of result.details) {
    const item = document.createElement("li");
    item.innerHTML = `
      <strong>${detail.fileName}</strong>
      <span>Sheet: ${detail.sheetName}</span>
      <span>Encoding: ${detail.encoding}</span>
      <span>Delimiter: ${detail.delimiter}</span>
      <span>${detail.rowCount} rows x ${detail.colCount} columns</span>
    `;
    elements.activity.appendChild(item);
  }
}

elements.pickFilesButton.addEventListener("click", async () => {
  const filePaths = await window.csvXlsxApp.openCsvFiles();
  if (!filePaths || filePaths.length === 0) {
    return;
  }

  state.inputPaths = filePaths;
  renderFileList();

  if (!elements.outputPath.value) {
    elements.outputPath.value = defaultOutputName();
  }

  setStatus(`Selected ${filePaths.length} file(s).`, "neutral");
});

elements.pickOutputButton.addEventListener("click", async () => {
  const saved = await window.csvXlsxApp.saveXlsxFile({
    defaultName: defaultOutputName()
  });

  if (saved) {
    elements.outputPath.value = saved;
    setStatus("Output path selected.", "neutral");
  }
});

elements.runButton.addEventListener("click", async () => {
  try {
    elements.runButton.disabled = true;
    setStatus("Converting files...", "neutral");

    const result = await window.csvXlsxApp.runConversion({
      inputPaths: state.inputPaths,
      outputPath: elements.outputPath.value.trim()
    });

    renderActivity(result);
    setStatus(`Done. Output saved to ${result.outputPath}`, "success");
  } catch (error) {
    setStatus(error.message || "Conversion failed.", "error");
  } finally {
    elements.runButton.disabled = false;
  }
});

renderFileList();
