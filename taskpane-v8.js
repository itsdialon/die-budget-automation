const BUILD = "Die-Budget Automation 1.3.0";
const LEDGER_SHEET_NAME = "_DieBudgetAutomation";
const POLL_INTERVAL_MS = 750;

let initialized = false;
let pollRunning = false;
let pollTimer = null;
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
      ": Active. Monitoring H3:H17 and F18. Keep this panel open."
    );
    startPolling();

    try {
      if (Office.addin && typeof Office.addin.setStartupBehavior === "function") {
        await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
        setStatus(
          BUILD +
          ": Active. Monitoring H3:H17 and F18 in the background. You may close this panel."
        );
      } else {
        setStatus(
          BUILD +
          ": Active, but this Excel client did not expose automatic startup. Keep the panel open."
        );
      }
    } catch (startupError) {
      setStatus(
        BUILD +
        ": Active, but automatic startup could not be enabled: " +
        describeError(startupError)
      );
      console.error(BUILD + " startup behavior error", startupError);
    }
  } catch (error) {
    setStatus("Initialization failed: " + describeError(error));
    console.error(BUILD + " initialization failed", error);
  }
});

async function initializeAutomation() {
  if (initialized) return;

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
    const statusRange = ws.getRange("H3:H17");
    statusRange.load("values");
    await context.sync();

    // Capture initial values. A box already checked when the add-in starts
    // will not execute until the user makes a new FALSE -> TRUE transition.
    lastCheckboxStates = statusRange.values.map(row => row[0] === true);
  });

  initialized = true;
}

function startPolling() {
  if (pollTimer !== null) clearInterval(pollTimer);
  pollBudgetChanges();
  pollTimer = setInterval(pollBudgetChanges, POLL_INTERVAL_MS);
}

async function pollBudgetChanges() {
  if (pollRunning || !initialized) return;
  pollRunning = true;

  try {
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
      processedRange.load("values");
      await context.sync();

      const resetRequested = resetCell.values[0][0] === true;
      const currentStatuses = statusRange.values.map(row => row[0] === true);

      if (resetRequested) {
        statusRange.values = Array.from({ length: 15 }, () => [false]);
        processedRange.values = Array.from({ length: 15 }, () => [false]);
        resetCell.values = [[false]];
        await context.sync();

        lastCheckboxStates = Array(15).fill(false);
        setStatus("Monthly reset completed. Balances were preserved.");
        return;
      }

      const processed = processedRange.values;
      const newRows = [];

      for (let i = 0; i < 15; i++) {
        const changedToTrue =
          currentStatuses[i] === true && lastCheckboxStates[i] !== true;
        if (changedToTrue && processed[i][0] !== true) {
          newRows.push(i);
        }
      }

      lastCheckboxStates = currentStatuses.slice();

      if (newRows.length === 0) return;

      amountRange.load("values");
      balanceRange.load("values");
      await context.sync();

      const amounts = amountRange.values;
      const balances = balanceRange.values;
      let itemsProcessed = 0;
      let totalAdded = 0;
      const processedRows = [];

      for (const i of newRows) {
        const amount = amounts[i][0];
        if (typeof amount !== "number" || !Number.isFinite(amount)) continue;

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
          ". Added " + totalAdded + " to the corresponding balances."
        );
      } else {
        setStatus("A checkbox changed, but its amount in G3:G17 is not numeric.");
      }
    });
  } catch (error) {
    setStatus("Automation polling error: " + describeError(error));
    console.error(BUILD + " polling error", error);
  } finally {
    pollRunning = false;
  }
}
