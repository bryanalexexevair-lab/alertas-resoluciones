/* global Office, Excel */
(function () {
  "use strict";

  const STORAGE_KEY = "resolucion-alertas-enabled-v1";
  const MONTHS = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"];
  let enabled = false;
  let activeSheetId = null;
  let activationHandlerReady = false;
  let changeHandlerReady = false;
  let currentDuplicateNotice = null;
  let duplicateDialog = null;
  let duplicateDialogReady = false;
  let selectionCheckToken = 0;
  let selectionPollTimer = null;
  let selectionPollInFlight = false;
  let selectionPollFailures = 0;
  let selectionPollNotBefore = 0;
  let lastPolledSelectionKey = "";
  let storageKey = STORAGE_KEY;

  const toggleButton = () => document.getElementById("toggleButton");
  const setSheetStatus = (message, state) => {
    const el = document.getElementById("sheetStatus");
    el.textContent = message;
    el.className = "sheet-status" + (state ? " " + state : "");
  };
  const setSelectionStatus = (message, state) => {
    const el = document.getElementById("selectionStatus");
    el.textContent = message;
    el.className = "sheet-status selection-status" + (state ? " " + state : "");
  };

  function setEnabled(value) {
    enabled = value;
    try { window.localStorage.setItem(storageKey, value ? "1" : "0"); } catch (_) { /* Storage can be restricted. */ }
    const button = toggleButton();
    button.setAttribute("aria-pressed", value ? "true" : "false");
    document.getElementById("toggleTitle").textContent = value ? "Alertas activadas" : "Alertas desactivadas";
    document.getElementById("toggleHint").textContent = value ? "Se vigila este libro aunque cierres el panel." : "Actívalas una vez en este libro; luego podrás cerrar el panel.";
    document.getElementById("toggleLabel").textContent = value ? "Desactivar" : "Activar";
    button.classList.toggle("on", value);
    if (!value) {
      activeSheetId = null;
      stopSelectionPolling();
      clearDuplicateNotice(++selectionCheckToken);
      setSheetStatus("Alertas pausadas.");
    } else {
      setSheetStatus("Conectando el detector de cambios de este libro…");
    }
  }

  function normalized(value) {
    return String(value == null ? "" : value).trim().toUpperCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  }

  function normalizedId(value) {
    return normalized(value).replace(/[^0-9A-Z]/g, "");
  }

  function isMonthlyName(name) {
    const match = normalized(name).match(/^([A-Z]+)\s+(\d{4})$/);
    return !!match && MONTHS.indexOf(match[1]) >= 0;
  }

  function isExpectedHeaders(values) {
    const nameHeader = normalized(values[0]);
    return (nameHeader === "NOMBRE" || nameHeader === "NOMBRES") && normalized(values[1]) === "CEDULA" && normalized(values[2]) === "ESTATUS" && normalized(values[3]).startsWith("MOTIVO");
  }

  async function registerActivationHandler() {
    if (activationHandlerReady) return;
    setSheetStatus("v1.11: conectando los detectores de cambios…");
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
      throw new Error("Esta sesión de Excel no informa compatibilidad con ExcelApi 1.9.");
    }
    setSheetStatus("v1.11: esperando respuesta de Excel para conectar los detectores…");
    await Excel.run(async (context) => {
      context.workbook.worksheets.onActivated.add(onWorksheetActivated);
      context.workbook.worksheets.onChanged.add(onWorksheetChanged);
      await context.sync();
    });
    activationHandlerReady = true;
    changeHandlerReady = true;
    setSheetStatus("v1.11: Excel respondió y los detectores quedaron conectados; identificando la hoja…", "ready");
  }

  async function onWorksheetActivated() {
    if (enabled) await bindActiveMonthlySheet();
  }

  async function bindActiveMonthlySheet() {
    if (!enabled) return;
    let monthlySheet = null;
    try {
      await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        sheet.load("id,name");
        await context.sync();
        if (!isMonthlyName(sheet.name)) {
          activeSheetId = null;
          setSheetStatus("Abre la hoja del mes, por ejemplo NOVIEMBRE 2026.");
          setSelectionStatus("El aviso de cédulas se activa en hojas mensuales.");
          return;
        }
        const headerRanges = ["B1", "E1", "F1", "G1"].map((address) => sheet.getRange(address));
        headerRanges.forEach((range) => range.load("text"));
        await context.sync();
        const headerValues = headerRanges.map((range) => range.text[0][0]);
        if (!isExpectedHeaders(headerValues)) {
          activeSheetId = null;
          setSheetStatus("La hoja tiene nombre mensual, pero sus encabezados no coinciden con B, E, F y G.", "error");
          setSelectionStatus("No se pudo preparar el aviso de cédulas: revisa los encabezados.", "error");
          return;
        }
        activeSheetId = sheet.id;
        monthlySheet = { id: sheet.id, name: sheet.name };
        setSheetStatus("Lista en " + sheet.name + ". Cambia una resolución en F para revisar antecedentes.", "ready");
      });
      if (monthlySheet) {
        lastPolledSelectionKey = "";
        if (activeSheetId === monthlySheet.id) {
          await checkCurrentSelection(monthlySheet.id);
          startSelectionPolling();
          setSelectionStatus("Revisión de E activa: comprobando selección y cambios confirmados.", "ready");
        }
      } else {
        stopSelectionPolling();
        await clearDuplicateNotice(++selectionCheckToken);
      }
    } catch (error) {
      setSheetStatus("No pude conectarme a la hoja activa: " + safeError(error), "error");
    }
  }

  function startSelectionPolling() {
    if (selectionPollTimer !== null) return;
    selectionPollTimer = window.setInterval(pollSelectedCell, 500);
    pollSelectedCell();
  }

  function stopSelectionPolling() {
    if (selectionPollTimer !== null) window.clearInterval(selectionPollTimer);
    selectionPollTimer = null;
    lastPolledSelectionKey = "";
  }

  async function pollSelectedCell() {
    if (!enabled || !changeHandlerReady || !activeSheetId || selectionPollInFlight || Date.now() < selectionPollNotBefore) return;
    selectionPollInFlight = true;
    try {
      const selection = await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const range = context.workbook.getSelectedRange();
        sheet.load("id");
        range.load("address");
        await context.sync();
        return { worksheetId: sheet.id, address: range.address };
      });
      if (selection.worksheetId !== activeSheetId) return;
      const hadPollFailures = selectionPollFailures > 0;
      selectionPollFailures = 0;
      selectionPollNotBefore = 0;
      if (hadPollFailures) setSelectionStatus("Revisión de E activa: comprobando selección y cambios confirmados.", "ready");
      const key = makeSelectionKey(selection.worksheetId, selection.address);
      if (key === lastPolledSelectionKey) return;
      lastPolledSelectionKey = key;
      await onWorksheetSelectionChanged(selection);
    } catch (error) {
      selectionPollFailures += 1;
      if (isTemporaryExcelEditingError(error)) {
        selectionPollNotBefore = Date.now() + 900;
        setSelectionStatus("Excel está editando; revisaré E al confirmar la celda.", "ready");
      } else if (selectionPollFailures >= 4) {
        setSelectionStatus("Excel está ocupado; E se revisará en cuanto responda.");
      }
    } finally {
      selectionPollInFlight = false;
    }
  }

  async function checkCurrentSelection(sheetId) {
    const selection = await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const range = context.workbook.getSelectedRange();
      sheet.load("id");
      range.load("address");
      await context.sync();
      return { worksheetId: sheet.id, address: range.address };
    });
    if (selection.worksheetId !== sheetId || activeSheetId !== sheetId) return;
    lastPolledSelectionKey = makeSelectionKey(selection.worksheetId, selection.address);
    await onWorksheetSelectionChanged(selection);
  }

  function parseStatusRows(address) {
    return parseColumnRows(address, "F");
  }

  function parseSelectedCellRow(address, targetColumn) {
    const cellAddress = String(address || "").split("!").pop().replace(/'/g, "").replace(/\$/g, "");
    const match = cellAddress.match(/^([A-Z]+)(\d+)$/i);
    if (!match || match[1].toUpperCase() !== targetColumn.toUpperCase()) return 0;
    const row = Number(match[2]);
    return row >= 2 ? row : 0;
  }

  function makeSelectionKey(worksheetId, address) {
    const cedulaRow = parseSelectedCellRow(address, "E");
    return worksheetId + "|" + (cedulaRow ? "E" + cedulaRow : String(address || "").replace(/\$/g, "").toUpperCase());
  }

  function parseColumnRows(address, targetColumn) {
    const cellAddress = String(address || "").split("!").pop().replace(/'/g, "").replace(/\$/g, "");
    const match = cellAddress.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
    if (!match) return [];
    const columnNumber = (letters) => letters.toUpperCase().split("").reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0);
    const firstColumn = columnNumber(match[1]);
    const lastColumn = columnNumber(match[3] || match[1]);
    const wantedColumn = columnNumber(targetColumn);
    if (wantedColumn < firstColumn || wantedColumn > lastColumn) return [];
    const first = Number(match[2]);
    const last = Number(match[4] || match[2]);
    if (first < 2 || last < first || last - first > 500) return [];
    const rows = [];
    for (let row = first; row <= last; row += 1) rows.push(row);
    return rows;
  }

  async function onWorksheetChanged(event) {
    if (!enabled || !changeHandlerReady || event.source !== "Local") return;
    const cedulaRows = parseColumnRows(event.address, "E");
    const statusRows = parseStatusRows(event.address);
    if (!statusRows.length && !cedulaRows.length) return;
    setSheetStatus("Cambio local en " + event.address + "; revisando la fila…");
    let sheetName = "";
    try {
      sheetName = await retryWhileExcelEditing(() => getMonthlySheetName(event.worksheetId));
    } catch (error) {
      const retryEvent = { source: event.source, address: event.address, worksheetId: event.worksheetId };
      queueRetry(() => onWorksheetChanged(retryEvent), "la fila " + event.address, 0);
      return;
    }
    if (!sheetName) {
      setSheetStatus("Detecté el cambio, pero esa hoja no tiene nombre mensual o encabezados compatibles.");
      return;
    }
    for (const rowNumber of cedulaRows.slice(0, 1)) {
      const token = ++selectionCheckToken;
      processCedulaRow(event.worksheetId, sheetName, rowNumber, token).catch(() => {
        queueRetry(() => processCedulaRow(event.worksheetId, sheetName, rowNumber, token), "la cédula E" + rowNumber, 0);
      });
    }
    for (const rowNumber of statusRows) {
      processResolutionRow(event.worksheetId, sheetName, rowNumber).catch(() => {
        queueRetry(() => processResolutionRow(event.worksheetId, sheetName, rowNumber), "la resolución F" + rowNumber, 0);
      });
    }
  }

  async function processCedulaRow(sheetId, sheetName, rowNumber, token) {
    if (token !== selectionCheckToken) return;
    const history = await retryWhileExcelEditing(() => findCedulaHistory(sheetId, sheetName, rowNumber));
    if (token !== selectionCheckToken) return;
    selectionPollFailures = 0;
    selectionPollNotBefore = 0;
    if (history) {
      setSelectionStatus("Cédula confirmada en E" + rowNumber + "; mostrando antecedentes.", "ready");
      lastPolledSelectionKey = makeSelectionKey(sheetId, "E" + rowNumber);
      await showDuplicateNotice(history, token);
    } else {
      setSelectionStatus("Cédula confirmada en E" + rowNumber + "; sin antecedentes.", "ready");
      await clearDuplicateNotice(token);
    }
  }

  async function processResolutionRow(sheetId, sheetName, rowNumber) {
    const alertData = await retryWhileExcelEditing(() => findConflicts(sheetId, sheetName, rowNumber));
    if (alertData) {
      setSheetStatus("Encontré resoluciones opuestas para " + alertData.id + ". Mostrando alerta.", "ready");
      openAlert(alertData).catch(() => showInlineAlert(alertData));
    } else {
      setSheetStatus("Revisé " + sheetName + " · F" + rowNumber + ": no hay resolución opuesta de otro usuario.", "ready");
    }
  }

  function queueRetry(task, label, attempt) {
    if (!enabled) return;
    const delay = Math.min(500 * Math.pow(2, Math.min(attempt, 5)), 10000);
    if (label.indexOf("resolución F") >= 0 || label.indexOf("fila F") >= 0) {
      setSheetStatus("Excel está ocupado; la edición sigue libre y reintentaré " + label + ".", "ready");
    } else {
      setSelectionStatus("Excel está ocupado; la edición sigue libre y reintentaré " + label + ".", "ready");
    }
    window.setTimeout(async () => {
      if (!enabled) return;
      try {
        await task();
      } catch (_) {
        queueRetry(task, label, attempt + 1);
      }
    }, delay);
  }

  async function onWorksheetSelectionChanged(event) {
    if (!enabled || !changeHandlerReady) return;
    const token = ++selectionCheckToken;
    const rowNumber = parseSelectedCellRow(event.address, "E");
    if (!rowNumber) {
      await clearDuplicateNotice(token);
      return;
    }
    try {
      const sheetName = await retryWhileExcelEditing(() => getMonthlySheetName(event.worksheetId));
      if (token !== selectionCheckToken) return;
      if (!sheetName) {
        await clearDuplicateNotice(token);
        return;
      }
      const history = await retryWhileExcelEditing(() => findCedulaHistory(event.worksheetId, sheetName, rowNumber));
      if (token !== selectionCheckToken) return;
      if (history) await showDuplicateNotice(history, token);
      else await clearDuplicateNotice(token);
    } catch (error) {
      if (token === selectionCheckToken) {
        if (isTemporaryExcelEditingError(error)) {
          setSelectionStatus("Excel está editando; revisaré E al confirmar la celda.", "ready");
        } else {
          setSelectionStatus("E se revisará en cuanto Excel responda.");
        }
      }
    }
  }

  async function findCedulaHistory(sheetId, sheetName, rowNumber) {
    return Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(sheetId);
      sheet.load("name");
      const headerRanges = ["B1", "E1", "F1", "G1"].map((address) => sheet.getRange(address));
      headerRanges.forEach((range) => range.load("text"));
      const currentNameRange = sheet.getRange("B" + rowNumber);
      const currentIdRange = sheet.getRange("E" + rowNumber);
      currentNameRange.load("text");
      currentIdRange.load("text");
      const used = sheet.getUsedRange(true);
      used.load("rowIndex,rowCount");
      await context.sync();
      if (!isMonthlyName(sheet.name) || sheet.name !== sheetName) return null;
      if (!isExpectedHeaders(headerRanges.map((range) => range.text[0][0]))) return null;
      const currentId = currentIdRange.text[0][0] || "";
      const idKey = normalizedId(currentId);
      if (!idKey) return null;

      const lastRow = used.rowIndex + used.rowCount;
      if (lastRow < 2) return null;
      const names = sheet.getRange("B2:B" + lastRow);
      const ids = sheet.getRange("E2:E" + lastRow);
      const statuses = sheet.getRange("F2:F" + lastRow);
      names.load("text");
      ids.load("text");
      statuses.load("text");
      await context.sync();

      const currentUserKey = normalized(currentNameRange.text[0][0]);
      const ownHistory = [];
      const otherUsers = new Set();
      let duplicateCount = 0;
      for (let i = 0; i < ids.text.length; i += 1) {
        const matchedRow = i + 2;
        if (matchedRow === rowNumber || normalizedId(ids.text[i][0]) !== idKey) continue;
        duplicateCount += 1;
        const priorName = String(names.text[i][0] || "").trim();
        if (currentUserKey && normalized(priorName) === currentUserKey) {
          ownHistory.push(normalizeResolution(statuses.text[i][0]));
        } else if (priorName) {
          otherUsers.add(priorName);
        }
      }
      if (!duplicateCount) return null;

      const historyMessage = otherUsers.size
        ? "Esta cédula tiene antecedentes con otros usuarios y contigo."
        : "Esta cédula solo tiene antecedentes contigo.";
      const applyCount = ownHistory.filter((status) => status === "APLICA").length;
      const noApplyCount = ownHistory.filter((status) => status === "NO APLICA").length;
      const ownCountText = "Tus antecedentes: " + applyCount + " APLICA · " + noApplyCount + " NO APLICA.";

      return {
        sheet: sheetName,
        row: rowNumber,
        id: String(currentId).trim(),
        message: historyMessage,
        detail: otherUsers.size ? "" : ownCountText
      };
    });
  }

  function renderDuplicateNotice(data) {
    const box = document.getElementById("inlineDuplicateNotice");
    box.replaceChildren();
    const message = document.createElement("p");
    message.textContent = data.message + (data.detail ? " " + data.detail : "");
    box.append(message);
    box.hidden = false;
  }

  async function showDuplicateNotice(data, token) {
    currentDuplicateNotice = data;
    if (duplicateDialog) {
      if (duplicateDialogReady) {
        try {
          duplicateDialog.messageChild(JSON.stringify(data), { targetOrigin: window.location.origin });
          return;
        } catch (_) {
          duplicateDialog = null;
          duplicateDialogReady = false;
        }
      } else {
        return;
      }
    }

    const url = new URL("duplicate.html", window.location.href).href;
    Office.context.ui.displayDialogAsync(url, { height: 25, width: 28, displayInIframe: true }, (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        if (token === selectionCheckToken && currentDuplicateNotice) {
          renderDuplicateNotice(data);
          setSelectionStatus("No pude abrir la ventanita flotante: " + safeError(result.error), "error");
        }
        return;
      }
      const openedDialog = result.value;
      duplicateDialog = openedDialog;
      duplicateDialogReady = false;
      openedDialog.addEventHandler(Office.EventType.DialogMessageReceived, (event) => {
        if (event.message === "READY") {
          duplicateDialogReady = true;
          if (token !== selectionCheckToken || !currentDuplicateNotice) {
            openedDialog.close();
            return;
          }
          openedDialog.messageChild(JSON.stringify(currentDuplicateNotice), { targetOrigin: window.location.origin });
        }
      });
      openedDialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
        if (duplicateDialog === openedDialog) {
          duplicateDialog = null;
          duplicateDialogReady = false;
        }
      });
      if (token !== selectionCheckToken || !currentDuplicateNotice) openedDialog.close();
    });
  }

  async function clearDuplicateNotice(token) {
    if (token !== selectionCheckToken) return;
    currentDuplicateNotice = null;
    const box = document.getElementById("inlineDuplicateNotice");
    box.hidden = true;
    box.replaceChildren();
    if (duplicateDialog) {
      const closingDialog = duplicateDialog;
      duplicateDialog = null;
      duplicateDialogReady = false;
      try {
        closingDialog.close();
      } catch (_) { /* The notice is already cleared if Excel closed the dialog. */ }
    }
  }

  async function getMonthlySheetName(sheetId) {
    return Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(sheetId);
      sheet.load("name");
      const headerRanges = ["B1", "E1", "F1", "G1"].map((address) => sheet.getRange(address));
      headerRanges.forEach((range) => range.load("text"));
      await context.sync();
      if (!isMonthlyName(sheet.name)) return "";
      return isExpectedHeaders(headerRanges.map((range) => range.text[0][0])) ? sheet.name : "";
    });
  }

  async function findConflicts(sheetId, sheetName, rowNumber) {
    return Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(sheetId);
      sheet.load("name");
      const headerRanges = ["B1", "E1", "F1", "G1"].map((address) => sheet.getRange(address));
      headerRanges.forEach((range) => range.load("text"));
      const currentRanges = ["B", "E", "F", "G"].map((column) => sheet.getRange(column + rowNumber));
      currentRanges.forEach((range) => range.load("text"));
      const used = sheet.getUsedRange(true);
      used.load("rowIndex,rowCount");
      await context.sync();
      if (!isMonthlyName(sheet.name) || sheet.name !== sheetName) return null;
      if (!isExpectedHeaders(headerRanges.map((range) => range.text[0][0]))) return null;

      const currentCells = currentRanges.map((range) => range.text[0][0] || "");
      const currentName = currentCells[0];
      const currentId = currentCells[1];
      const currentStatus = normalizeResolution(currentCells[2]);
      const currentMotive = currentCells[3];
      const idKey = normalizedId(currentId);
      const currentUserKey = normalized(currentName);
      if (!idKey || !currentStatus || currentStatus === "OTHER") return null;

      const lastRow = used.rowIndex + used.rowCount;
      if (lastRow < 2) return null;
      const endDataRow = lastRow;

      const names = sheet.getRange("B2:B" + endDataRow);
      const ids = sheet.getRange("E2:E" + endDataRow);
      const statuses = sheet.getRange("F2:F" + endDataRow);
      const motives = sheet.getRange("G2:G" + endDataRow);
      names.load("text"); ids.load("text"); statuses.load("text"); motives.load("text");
      await context.sync();

      const conflicts = [];
      for (let i = 0; i < ids.text.length; i += 1) {
        if (i + 2 === rowNumber) continue;
        if (normalizedId(ids.text[i][0]) !== idKey) continue;
        const priorName = (names.text[i][0] || "").trim();
        if (currentUserKey && normalized(priorName) === currentUserKey) continue;
        const priorStatus = normalizeResolution(statuses.text[i][0]);
        if (!priorStatus || priorStatus === "OTHER" || priorStatus === currentStatus) continue;
        conflicts.push({
          row: i + 2,
          name: priorName || "Usuario no indicado",
          status: priorStatus,
          motive: (motives.text[i][0] || "").trim() || "Sin motivo registrado"
        });
      }
      if (!conflicts.length) return null;
      return {
        sheet: sheetName,
        row: rowNumber,
        id: currentId,
        name: currentName.trim() || "",
        status: currentStatus,
        motive: currentMotive.trim(),
        conflicts: conflicts
      };
    });
  }

  function normalizeResolution(value) {
    const status = normalized(value).replace(/\s+/g, " ");
    if (status === "APLICA") return "APLICA";
    if (status === "NO APLICA") return "NO APLICA";
    return status ? "OTHER" : "";
  }

  function openAlert(data) {
    return new Promise((resolve) => {
      const url = new URL("alert.html", window.location.href).href;
      let dialog = null;
      Office.context.ui.displayDialogAsync(url, { height: 60, width: 48, displayInIframe: true }, (result) => {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          showInlineAlert(data);
          resolve();
          return;
        }
        dialog = result.value;
        dialog.addEventHandler(Office.EventType.DialogMessageReceived, (message) => {
          if (message.message === "READY") {
            dialog.messageChild(JSON.stringify(data), { targetOrigin: window.location.origin });
          } else if (message.message === "ACCEPT") {
            dialog.close();
            resolve();
          }
        });
        dialog.addEventHandler(Office.EventType.DialogEventReceived, () => resolve());
      });
    });
  }

  function showInlineAlert(data) {
    const box = document.getElementById("inlineAlert");
    const other = data.conflicts.map((item) => item.status + " · " + item.name + " · " + item.motive).join(" | ");
    box.replaceChildren();
    const message = document.createElement("p");
    message.textContent = "Revisa la cédula " + data.id + ": tu resolución es " + data.status + ", pero hay antecedentes distintos. " + other;
    const accept = document.createElement("button");
    accept.type = "button";
    accept.className = "inline-accept";
    accept.textContent = "Aceptar";
    accept.addEventListener("click", () => { box.hidden = true; });
    box.append(message, accept);
    box.hidden = false;
  }

  function safeError(error) {
    return error && error.message ? error.message : "error desconocido";
  }

  function isTemporaryExcelEditingError(error) {
    const message = safeError(error).toLowerCase();
    return /edit mode|editing|selection changed|cell is being edited|modo de edici[oó]n|celda est[aá] en edici[oó]n/.test(message);
  }

  async function retryWhileExcelEditing(operation) {
    const delays = [100, 220, 400];
    for (let attempt = 0; ; attempt += 1) {
      try {
        return await operation();
      } catch (error) {
        if (!isTemporaryExcelEditingError(error) || attempt >= delays.length) throw error;
        await new Promise((resolve) => window.setTimeout(resolve, delays[attempt]));
      }
    }
  }

  function workbookStorageKey() {
    const source = String(Office.context.document.url || "current-workbook");
    let hash = 2166136261;
    for (let i = 0; i < source.length; i += 1) {
      hash ^= source.charCodeAt(i);
      hash = Math.imul(hash, 16777619);
    }
    return STORAGE_KEY + "-" + (hash >>> 0).toString(16);
  }

  async function connectDetector() {
    try {
      await registerActivationHandler();
      await bindActiveMonthlySheet();
      return true;
    } catch (error) {
      setSheetStatus("No se pudo completar la conexión con Excel: " + safeError(error), "error");
      return false;
    }
  }

  function configureBackground() {
    Office.addin.setStartupBehavior(Office.StartupBehavior.load).then(() => {
      setSheetStatus("Detector conectado en " + activeSheetLabel() + ". Segundo plano activado.", "ready");
    }).catch((error) => {
      setSheetStatus("Detector conectado en " + activeSheetLabel() + ", pero Excel no activó el segundo plano. Deja abierto el panel. " + safeError(error), "error");
    });
  }

  Office.onReady(async (info) => {
    if (info.host !== Office.HostType.Excel) {
      setSheetStatus("Este complemento funciona dentro de Excel Online.", "error");
      return;
    }
    storageKey = workbookStorageKey();
    let savedEnabled = false;
    try { savedEnabled = window.localStorage.getItem(storageKey) === "1"; } catch (_) { savedEnabled = false; }
    enabled = savedEnabled;
    setEnabled(enabled);
    document.getElementById("toggleButton").addEventListener("click", async () => {
      if (!enabled) {
        setEnabled(true);
        if (await connectDetector()) configureBackground();
      } else {
        setEnabled(false);
        try {
          await Office.addin.setStartupBehavior(Office.StartupBehavior.none);
        } catch (error) {
          setSheetStatus("Alertas pausadas en esta sesión; no pude cambiar el inicio automático. " + safeError(error), "error");
        }
      }
    });
    if (enabled) {
      if (await connectDetector()) configureBackground();
    } else {
      setSheetStatus("Activa las alertas en este libro; después podrás cerrar el panel.");
    }
  });

  function activeSheetLabel() {
    const status = document.getElementById("sheetStatus").textContent;
    const match = status.match(/Lista en (.+?)\./);
    return match ? match[1] : "la hoja activa";
  }
})();

