const BUILD = "Die-Budget Automation 1.0.8";
const LEDGER_SHEET_NAME = "_DieBudgetAutomation";
const MULTIPLIER = 1000;

let eventQueue = Promise.resolve();
let listenerRegistered = false;

function setStatus(message) {
  const el = document.getElementById("status");
  if (el) el.textContent = message;
}

function describeError(error) {
  const code = error && error.code ? " [" + error.code + "]" : "";
  const message = error && error.message ? error.message : String(error);
  return message + code;
}

function columnNumber(columnLetters) {
  let number = 0;
  for (const character of columnLetters) {
    number = number * 26 + character.charCodeAt(0) - 64;
  }
  return number;
}

function columnLetters(number) {
  let letters = "";
  while (number > 0) {
    const remainder = (number - 1) % 26;
    letters = String.fromCharCode(65 + remainder) + letters;
    number = Math.floor((number - 1) / 26);
  }
  return letters;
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

  const startColumn = columnNumber(match[1]);
  const startRow = Number(match[2]);
  const endColumn = match[3] ? columnNumber(match[3]) : startColumn;
  const endRow = match[4] ? Number(match[4]) : startRow;

  return { startColumn, startRow, endColumn, endRow };
}

function currencyEntryAnchor(address) {
  const range = parseAddress(address);
  if (!range) return null;

  // Process one edited cell at a time. A C:D row may be a merged input cell.
  if (range.startRow !== range.endRow) return null;
  if (range.startRow < 3 || range.startRow > 23) return null;

  const isSingleInputColumn =
    range.startColumn === range.endColumn &&
    (range.startColumn === 3 || range.startColumn === 4);

  const isMergedInputRow =
    range.startColumn === 3 && range.endColumn === 4;

  if (!isSingleInputColumn && !isMergedInputRow) return null;

  return columnLetters(range.startColumn) + range.startRow;
}

function isRelevantBudgetAddress(address) {
  const range = parseAddress(address);
  if (!range) return false;

  const checkboxChanged =
    range.startColumn === 8 &&
    range.endColumn === 8 &&
    range.startRow <= 17 &&
    range.endRow >= 3;

  const resetChanged =
    (range.startColumn === 6 && range.startRow === 18) ||
    (range.endColumn === 6 && range.endRow === 18) ||
    (range.startColumn === 6 &&
      range.endColumn === 8 &&
      range.startRow <= 18 &&
      range.endRow >= 18);

  return checkboxChanged || resetChanged;
}

Office.onReady(async (info) => {
  setStatus(BUILD + ": Office.js ready. Connecting to workbook...");

  if (info.host !== Office.HostType.Excel) {
    setStatus(BUILD + ": Open this add-in from Excel.");
    return;
  }

  try {
    await initializeAutomation();
    setStatus(
      BUILD +
      ": Active. H3:H17/F18 automation enabled. C3:D23 entries are multiplied by 1,000."
    );
  } catch (error) {
    setStatus("Initialization failed: " + describeError(error));
    console.error(BUILD + " initialization failed", error);
  }

  // Optional convenience only; it must not block event registration.
  try {
    if (Office.addin && typeof Office.addin.setStartupBehavior === "function") {
      await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
    }
  } catch (startupError) {
    console.warn("Automatic startup could not be configured:", startupError);
  }
});

async function initializeAutomation() {
  if (listenerRegistered) return;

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
      for (let i = 1; i < 16; i++) {
        if (values[i][0] !== true) values[i][0] = false;
      }
      ledgerRange.values = values;
    }

    ledger.visibility = Excel.SheetVisibility.veryHidden;

    const ws = context.workbook.worksheets.getItem("Die-Budget");
    ws.onChanged.add(handleWorksheetChanged);
    await context.sync();
  });

  listenerRegistered = true;
}

function handleWorksheetChanged(event) {
  // Ignore edits made by this add-in itself. This prevents the scaling write
  // and the existing balance updates from being processed a second time.
  if (event.triggerSource === "ThisLocalAddin") return;

  const entryCell = currencyEntryAnchor(event.address);
  if (entryCell) {
    eventQueue = eventQueue
      .then(() => normalizeEnteredAmount(entryCell, event.details))
      .catch((error) => {
        setStatus("Currency conversion error: " + describeError(error));
        console.error("Currency conversion failed", error);
      });
    return;
  }

  if (!isRelevantBudgetAddress(event.address)) return;

  eventQueue = eventQueue
    .then(processBudgetChanges)
    .catch((error) => {
      setStatus("Automation error: " + describeError(error));
      console.error("Budget processing failed", error);
    });
}

async function normalizeEnteredAmount(cellAddress, details) {
  // ChangedEventDetail is available for a single-cell edit (ExcelApi 1.9+).
  // Without it, the event may represent a multi-cell paste or a format-only
  // edit; skip rather than risk multiplying values that were not just entered.
  if (!details) return;

  const isNumeric =
    details.valueTypeAfter === "Integer" ||
    details.valueTypeAfter === "Double";

  if (!isNumeric || typeof details.valueAfter !== "number") return;
  if (details.valueBefore === details.valueAfter) return;

  const scaledValue = details.valueAfter * MULTIPLIER;
  if (!Number.isFinite(scaledValue)) return;

  await Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getItem("Die-Budget");
    const cell = ws.getRange(cellAddress);

    cell.load("values, formulas");
    await context.sync();

    const currentValue = cell.values[0][0];
    const currentFormula = cell.formulas[0][0];

    // Do not replace a formula, or act on a stale event if the user has
    // already changed the cell again.
    if (typeof currentFormula === "string" && currentFormula.trim().startsWith("=")) {
      return;
    }
    if (typeof currentValue !== "number" || currentValue !== details.valueAfter) {
      return;
    }

    // Preserve the cell's existing CRC number format; only scale its value.
    cell.values = [[scaledValue]];
    await context.sync();
  });

  setStatus(
    "Converted " + cellAddress + ": " + details.valueAfter +
    " × 1,000 = " + scaledValue + "."
  );
}

async function processBudgetChanges() {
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

      setStatus("Monthly reset completed. Existing balances were preserved.");
      return;
    }

    const statuses = statusRange.values;
    const amounts = amountRange.values;
    const balances = balanceRange.values;
    const processed = processedRange.values;

    let itemsProcessed = 0;
    let totalAdded = 0;

    for (let i = 0; i < 15; i++) {
      if (statuses[i][0] !== true || processed[i][0] === true) continue;

      const amount = amounts[i][0];
      if (typeof amount !== "number" || !Number.isFinite(amount)) continue;

      const currentBalance =
        typeof balances[i][0] === "number" ? balances[i][0] : 0;

      balances[i][0] = currentBalance + amount;
      processed[i][0] = true;
      itemsProcessed++;
      totalAdded += amount;
    }

    if (itemsProcessed > 0) {
      balanceRange.values = balances;
      processedRange.values = processed;
      await context.sync();

      setStatus(
        "Processed " + itemsProcessed +
        " item(s). Total added: " + totalAdded + "."
      );
    } else {
      setStatus("No new checked items to process.");
    }
  });
}
