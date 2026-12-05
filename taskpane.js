let eventQueue = Promise.resolve();
let worksheetListenerRegistered = false;
let initializationStage = "Loading Office.js";

function setStatus(message) {
  const element = document.getElementById("status");
  if (element) element.textContent = message;
}

function errorDetails(error) {
  const code = error && error.code ? " [" + error.code + "]" : "";
  const message = error && error.message ? error.message : String(error);
  return message + code;
}

function isRelevantAddress(address) {
  const normalized = String(address || "").toUpperCase().replace(/\$/g, "");
  const match = normalized.match(/(?:^|!)([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
  if (!match) return false;

  const firstColumn = match[1];
  const firstRow = Number(match[2]);
  const secondColumn = match[3] || firstColumn;
  const secondRow = match[4] ? Number(match[4]) : firstRow;

  const touchesStatusCells =
    firstColumn === "H" && secondColumn === "H" &&
    firstRow <= 17 && secondRow >= 3;

  const touchesResetCell =
    (firstColumn === "F" && firstRow === 18) ||
    (secondColumn === "F" && secondRow === 18) ||
    (firstColumn === "F" && secondColumn === "H" &&
      firstRow <= 18 && secondRow >= 18);

  return touchesStatusCells || touchesResetCell;
}

Office.onReady(async (info) => {
  if (info.host !== Office.HostType.Excel) {
    setStatus("Please open this add-in in Excel.");
    return;
  }

  // Startup behavior is helpful, but it must not prevent event registration.
  // Some clients may reject this call even when the task pane itself can run.
  initializationStage = "Configuring automatic startup";
  if (Office.addin && typeof Office.addin.setStartupBehavior === "function") {
    try {
      await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
    } catch (startupError) {
      console.warn("Could not configure automatic startup:", startupError);
    }
  }

  try {
    await registerWorksheetListener();
  } catch (error) {
    setStatus("Initialization error at " + initializationStage + ": " + errorDetails(error));
    console.error("Die-Budget initialization failed at " + initializationStage, error);
  }
});

async function registerWorksheetListener() {
  if (worksheetListenerRegistered) return;

  await Excel.run(async (context) => {
    initializationStage = "Opening the Die-Budget worksheet";
    const ws = context.workbook.worksheets.getItem("Die-Budget");

    initializationStage = "Checking the hidden processing ledger";
    const legacyRange = ws.getRange("X2:X17");
    let helper = context.workbook.worksheets.getItemOrNullObject("_DieBudgetAutomation");

    legacyRange.load("values");
    helper.load("name");
    await context.sync();

    const legacyValues = legacyRange.values;

    if (helper.isNullObject) {
      initializationStage = "Creating the hidden processing ledger";
      helper = context.workbook.worksheets.add("_DieBudgetAutomation");

      const initialLedger = legacyValues.map(row => [row[0]]);
      if (!initialLedger[0][0]) initialLedger[0][0] = "Processed this month";
      helper.getRange("A1:A16").values = initialLedger;
    } else {
      initializationStage = "Reading the hidden processing ledger";
      const ledgerRange = helper.getRange("A1:A16");
      ledgerRange.load("values");
      await context.sync();

      const ledgerValues = ledgerRange.values;
      if (!ledgerValues[0][0]) ledgerValues[0][0] = "Processed this month";

      // Preserve every legacy TRUE flag so an already-counted amount is
      // never added to the balance a second time.
      for (let i = 1; i < 16; i++) {
        if (legacyValues[i][0] === true) ledgerValues[i][0] = true;
      }
      ledgerRange.values = ledgerValues;
    }

    initializationStage = "Cleaning the visible helper cells";
    legacyRange.clear(Excel.ClearApplyTo.contents);
    ws.getRange("X:X").format.columnHidden = true;

    initializationStage = "Hiding the internal ledger";
    helper.visibility = Excel.SheetVisibility.veryHidden;

    initializationStage = "Registering checkbox change events";
    ws.onChanged.add(handleWorksheetChanged);

    await context.sync();
  });

  worksheetListenerRegistered = true;
  initializationStage = "Ready";
  setStatus("Die-Budget Automation is active. Listening for H3:H17 and F18.");
}

function handleWorksheetChanged(event) {
  if (!isRelevantAddress(event.address)) return;

  eventQueue = eventQueue
    .then(() => processBudgetChanges())
    .catch((error) => {
      setStatus("Automation error: " + errorDetails(error));
      console.error("Die-Budget event processing failed", error);
    });
}

async function processBudgetChanges() {
  await Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getItem("Die-Budget");
    const helper = context.workbook.worksheets.getItem("_DieBudgetAutomation");

    const resetCell = ws.getRange("F18");
    const statusesRange = ws.getRange("H3:H17");
    const amountsRange = ws.getRange("G3:G17");
    const balancesRange = ws.getRange("C3:C17");
    const processedRange = helper.getRange("A2:A16");

    resetCell.load("values");
    statusesRange.load("values");
    amountsRange.load("values");
    balancesRange.load("values");
    processedRange.load("values");
    await context.sync();

    // Reset the checkboxes and ledger while retaining the balances.
    if (resetCell.values[0][0] === true) {
      statusesRange.values = Array.from({ length: 15 }, () => [false]);
      processedRange.clear(Excel.ClearApplyTo.contents);
      resetCell.values = [[false]];
      await context.sync();

      setStatus("Monthly reset completed. Existing balances were preserved.");
      return;
    }

    const statuses = statusesRange.values;
    const amounts = amountsRange.values;
    const balances = balancesRange.values;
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
      balancesRange.values = balances;
      processedRange.values = processed;
      await context.sync();

      setStatus("Processed " + itemsProcessed + " item(s). Total added: " + totalAdded + ".");
    } else {
      setStatus("No new checked items to process.");
    }
  });
}
