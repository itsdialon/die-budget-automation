const BUILD = "Die-Budget Automation 1.8.0";
const LEDGER_SHEET_NAME = "_DieBudgetAutomation";
const POLL_INTERVAL_MS = 650;

let initialized = false;
let pollTimer = null;
let pollRunning = false;
let eventQueue = Promise.resolve();
let lastCheckboxStates = Array(15).fill(false);

function setStatus(message) {
  const el = document.getElementById("status");
  if (el) el.textContent = message;
}

function describeError(error) {
  const code = error && error.code ? " [" + error.code + "]" : "";
  const message = error && error.message ? error.message : String(error);
  return message + code;
}

function parseAddress(address) {
  const localAddress = String(address || "")
    .toUpperCase()
    .split("!")
    .pop()
    .replace(/\$/g, "")
    .replace(/'/g, "")
    .trim();

  const match = localAddress.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
  if (!match) return null;

  const columnNumber = (letters) => {
    let number = 0;
    for (const character of letters) {
      number = number * 26 + character.charCodeAt(0) - 64;
    }
    return number;
  };

  return {
    startColumn: columnNumber(match[1]),
    startRow: Number(match[2]),
    endColumn: match[3] ? columnNumber(match[3]) : columnNumber(match[1]),
    endRow: match[4] ? Number(match[4]) : Number(match[2])
  };
}

function rowsFromCheckboxAddress(address) {
  const range = parseAddress(address);
  if (!range) return [];

  // The checkbox column is H (column 8), rows 3 through 17.
  if (range.startColumn > 8 || range.endColumn < 8) return [];

  const start = Math.max(3, range.startRow);
  const end = Math.min(17, range.endRow);
  if (start > end) return [];

  const rows = [];
  for (let row = start; row <= end; row++) rows.push(row - 3);
  return rows;
}

function isResetAddress(address) {
  const range = parseAddress(address);
  if (!range) return false;

  return range.startRow <= 18 &&
    range.endRow >= 18 &&
    range.startColumn <= 8 &&
    range.endColumn >= 6;
}

Office.onReady(async (info) => {
  setStatus(BUILD + ": Office.js ready. Connecting to workbook...");

  if (info.host !== Office.HostType.Excel) {
    setStatus(BUILD + ": Open this add-in from Excel.");
    return;
  }

  try {
    await initializeAutomation();

    let startupMessage = "H3:H17 and F18 monitoring connected.";
    try {
      if (Office.addin && typeof Office.addin.setStartupBehavior === "function") {
        await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
        startupMessage += " Automatic startup ENABLED for this workbook. After this one-time setup, the add-in will load whenever this workbook opens; you can close the panel.";
      } else {
        startupMessage += " This client cannot set automatic startup; keep the panel open.";
      }
    } catch (startupError) {
      startupMessage += " Automatic startup could not be enabled: " + describeError(startupError);
      console.warn(BUILD + " startup behavior error", startupError);
    }

    setStatus(
      BUILD + ": Active. Native worksheet events plus " +
      POLL_INTERVAL_MS + " ms backup monitoring. " + startupMessage
    );

    const hideButton = document.getElementById("hide-panel");
    if (hideButton) {
      hideButton.addEventListener("click", async () => {
        try {
          // Unlike closing the pane with its X, hide() only changes visibility.
          // Microsoft documents that registered event listeners continue running.
          await Office.addin.hide();
        } catch (hideError) {
          setStatus("Could not hide the panel: " + describeError(hideError));
          console.error(BUILD + " hide panel failed", hideError);
        }
      });
    }
  } catch (error) {
    setStatus("Initialization failed: " + describeError(error));
    console.error(BUILD + " initialization failed", error);
  }
});

async function initializeAutomation() {
  if (initialized) {
    startPolling();
    return;
  }

  await Excel.run(async (context) => {
    const worksheets = context.workbook.worksheets;
    worksheets.load("items/name");
    await context.sync();

    let ledger = worksheets.items.find(
      sheet => sheet.name === LEDGER_SHEET_NAME
    );

    if (!ledger) {
      ledger = worksheets.add(LEDGER_SHEET_NAME);
      ledger.getRange("A1").values = [["Processed this month"]];
      ledger.getRange("A2:A16").values =
        Array.from({ length: 15 }, () => [false]);
    } else {
      const ledgerRange = ledger.getRange("A1:A16");
      ledgerRange.load("values");
      await context.sync();

      const values = ledgerRange.values;
      if (values[0][0] === null || values[0][0] === "") {
        values[0][0] = "Processed this month";
      }
      // Preserve prior TRUE values: they are the monthly duplicate guard.
      for (let i = 1; i < 16; i++) {
        if (values[i][0] !== true) values[i][0] = false;
      }
      ledgerRange.values = values;
    }

    ledger.visibility = Excel.SheetVisibility.veryHidden;

    const ws = context.workbook.worksheets.getItem("Die-Budget");
    const statusRange = ws.getRange("H3:H17");
    statusRange.load("values");
    ws.onChanged.add(handleWorksheetChanged);
    await context.sync();

    // Snapshot the initial checkbox state. A box already checked before
    // activation is not interpreted as a new user action.
    lastCheckboxStates = statusRange.values.map(row => row[0] === true);
  });

  initialized = true;
  startPolling();
}

function startPolling() {
  if (pollTimer !== null) clearInterval(pollTimer);
  pollBudgetChanges();
  pollTimer = setInterval(pollBudgetChanges, POLL_INTERVAL_MS);
}

function enqueueBudgetWork(rowIndexes, source) {
  eventQueue = eventQueue
    .then(() => processBudgetChanges(rowIndexes, source))
    .catch((error) => {
      setStatus("Automation error: " + describeError(error));
      console.error(BUILD + " budget processing failed", error);
    });
}

function handleWorksheetChanged(event) {
  // Ignore only changes written by this add-in; the polling fallback independently
  // reads the workbook state and uses the same durable ledger.
  if (event.triggerSource === "ThisLocalAddin") return;

  const rows = rowsFromCheckboxAddress(event.address);
  if (rows.length > 0) {
    for (const index of rows) lastCheckboxStates[index] = true;
    enqueueBudgetWork(rows, "worksheet event " + String(event.address));
    return;
  }

  if (isResetAddress(event.address)) {
    enqueueBudgetWork([], "reset event " + String(event.address));
  }
}

async function pollBudgetChanges() {
  if (!initialized || pollRunning) return;
  pollRunning = true;

  try {
    await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getItem("Die-Budget");
      const resetCell = ws.getRange("F18");
      const statusRange = ws.getRange("H3:H17");

      resetCell.load("values");
      statusRange.load("values");
      await context.sync();

      const resetRequested = resetCell.values[0][0] === true;
      const currentStatuses = statusRange.values.map(row => row[0] === true);

      if (resetRequested) {
        lastCheckboxStates = currentStatuses.slice();
        enqueueBudgetWork([], "polling reset detection");
        return;
      }

      const newRows = [];
      for (let i = 0; i < 15; i++) {
        if (currentStatuses[i] && !lastCheckboxStates[i]) {
          newRows.push(i);
        }
      }
      lastCheckboxStates = currentStatuses.slice();

      if (newRows.length > 0) {
        enqueueBudgetWork(newRows, "polling fallback");
      }
    });
  } catch (error) {
    setStatus("Monitoring error: " + describeError(error));
    console.error(BUILD + " monitoring error", error);
  } finally {
    pollRunning = false;
  }
}

async function processBudgetChanges(requestedRows, source) {
  await Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getItem("Die-Budget");
    const ledger = context.workbook.worksheets.getItem(LEDGER_SHEET_NAME);

    const resetCell = ws.getRange("F18");
    const statusRange = ws.getRange("H3:H17");
    const amountRange = ws.getRange("G3:G17");
    const balanceRange = ws.getRange("C3:C17");
    const processedRange = ledger.getRange("A2:A16");

    resetCell.load("values");
    statusRange.load("values");
    amountRange.load("values");
    balanceRange.load("values");
    processedRange.load("values");
    await context.sync();

    if (resetCell.values[0][0] === true) {
      statusRange.values = Array.from({ length: 15 }, () => [false]);
      processedRange.values = Array.from({ length: 15 }, () => [false]);
      resetCell.values = [[false]];
      await context.sync();

      lastCheckboxStates = Array(15).fill(false);
      setStatus("Monthly reset completed. Balances were preserved.");
      return;
    }

    const statuses = statusRange.values;
    const amounts = amountRange.values;
    const balances = balanceRange.values;
    const processed = processedRange.values;

    const rowsToProcess = Array.from(new Set(requestedRows || []));
    let itemsProcessed = 0;
    let totalAdded = 0;
    const processedRows = [];
    const invalidRows = [];

    for (const i of rowsToProcess) {
      if (i < 0 || i >= 15) continue;
      if (statuses[i][0] !== true || processed[i][0] === true) continue;

      const amount = amounts[i][0];
      if (typeof amount !== "number" || !Number.isFinite(amount)) {
        invalidRows.push(i + 3);
        continue;
      }

      const currentBalance =
        typeof balances[i][0] === "number" ? balances[i][0] : 0;

      balances[i][0] = currentBalance + amount;
      processed[i][0] = true;
      itemsProcessed++;
      totalAdded += amount;
      processedRows.push(i + 3);
    }

    if (itemsProcessed > 0) {
      balanceRange.values = balances;
      processedRange.values = processed;
      await context.sync();

      setStatus(
        "Processed row(s) " + processedRows.join(", ") +
        ". Added " + totalAdded + ". Source: " + source + "."
      );
    } else if (invalidRows.length > 0) {
      setStatus(
        "Checkbox detected in row(s) " + invalidRows.join(", ") +
        ", but the matching amount in G is not numeric."
      );
    } else {
      setStatus("No unprocessed checked boxes. Source: " + source + ".");
    }
  });
}
