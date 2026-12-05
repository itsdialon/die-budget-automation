const BUILD = "Die-Budget Automation 1.0.6";
const LEDGER_SHEET_NAME = "_DieBudgetAutomation";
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

function isRelevantAddress(address) {
  const normalized = String(address || "").toUpperCase().replace(/\$/g, "");
  const match = normalized.match(/(?:^|!)([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
  if (!match) return false;

  const col1 = match[1];
  const row1 = Number(match[2]);
  const col2 = match[3] || col1;
  const row2 = match[4] ? Number(match[4]) : row1;

  const checkboxChanged =
    col1 === "H" && col2 === "H" &&
    row1 <= 17 && row2 >= 3;

  const resetChanged =
    (col1 === "F" && row1 === 18) ||
    (col2 === "F" && row2 === 18) ||
    (col1 === "F" && col2 === "H" && row1 <= 18 && row2 >= 18);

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
    setStatus(BUILD + ": Active. Listening for H3:H17 and F18. Your other columns are untouched.");
  } catch (error) {
    setStatus("Initialization failed: " + describeError(error));
    console.error(BUILD + " initialization failed", error);
  }

  // Optional convenience only; it must not block listener registration.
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
  if (!isRelevantAddress(event.address)) return;

  eventQueue = eventQueue
    .then(processBudgetChanges)
    .catch((error) => {
      setStatus("Automation error: " + describeError(error));
      console.error("Budget processing failed", error);
    });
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

      setStatus("Processed " + itemsProcessed + " item(s). Total added: " + totalAdded + ".");
    } else {
      setStatus("No new checked items to process.");
    }
  });
}
