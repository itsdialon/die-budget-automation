const BUILD = "Die-Budget Automation 1.0.4";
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
  setStatus(BUILD + ": Office.js ready. Checking Excel connection...");

  if (info.host !== Office.HostType.Excel) {
    setStatus(BUILD + ": Open this add-in from Excel.");
    return;
  }

  // Register the worksheet event first. Startup behavior is independent;
  // failure to configure it must not stop the worksheet listener.
  try {
    await registerWorksheetListener();
  } catch (error) {
    setStatus("Initialization failed during Excel event registration: " + describeError(error));
    console.error("Excel event registration failed", error);
    return;
  }

  // Hide the existing duplicate-prevention ledger in column X.
  // Do not create or rename any worksheet, and do not overwrite existing flags.
  try {
    await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getItem("Die-Budget");
      const header = ws.getRange("X2");
      header.load("values");
      await context.sync();

      if (header.values[0][0] === "" || header.values[0][0] === null) {
        header.values = [["Processed this month"]];
      }

      ws.getRange("X:X").format.columnHidden = true;
      await context.sync();
    });
    setStatus(BUILD + ": Active. Listening for H3:H17 and F18. Tracking column X is hidden.");
  } catch (formatError) {
    console.warn("Listener is active, but column X could not be hidden:", formatError);
    setStatus(BUILD + ": Active. Listening for H3:H17 and F18. (Column X could not be hidden.)");
  }

  // This is only a convenience for clients that support startup behavior.
  // Keep the event listener active even if this optional call fails.
  try {
    if (Office.addin && typeof Office.addin.setStartupBehavior === "function") {
      await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
    }
  } catch (startupError) {
    console.warn("Automatic startup could not be configured:", startupError);
  }
});

async function registerWorksheetListener() {
  if (listenerRegistered) return;

  await Excel.run(async (context) => {
    const ws = context.workbook.worksheets.getItem("Die-Budget");
    ws.load("name");
    await context.sync();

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

    // X2 is the header; X3:X17 stores one TRUE flag per processed row.
    const resetCell = ws.getRange("F18");
    const statusRange = ws.getRange("H3:H17");
    const amountRange = ws.getRange("G3:G17");
    const balanceRange = ws.getRange("C3:C17");
    const processedRange = ws.getRange("X3:X17");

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
