/* global Office, Excel, document */

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("goOverview").onclick = () => showView("overview");
    document.getElementById("goSheet").onclick = () => showView("sheet");
    document.getElementById("backFromOverview").onclick = () => showView("home");
    document.getElementById("backFromSheet").onclick = hideCurrentSheetAndGoToOverview;
    document.getElementById("addOverview").onclick = addToOverview;
    document.getElementById("createSheet").onclick = createOrOpenSheet;
    document.getElementById("toggleSheets").onclick = toggleHiddenSheets;
    setupEnterNavigation();
    setStatus("Excel add-in loaded.");
  }
});

function setupEnterNavigation() {
  const fields = document.querySelectorAll("input[data-next], select[data-next]");
  fields.forEach((field) => {
    field.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        const nextId = field.getAttribute("data-next");
        if (!nextId) return;
        const nextEl = document.getElementById(nextId);
        if (nextEl) {
          if (nextEl.tagName === "BUTTON") {
            nextEl.click();
          } else {
            nextEl.focus();
            if (nextEl.select) nextEl.select();
          }
        }
      }
    });
  });
}

function showView(view) {
  document.getElementById("homeView").classList.add("hidden");
  document.getElementById("overviewView").classList.add("hidden");
  document.getElementById("sheetView").classList.add("hidden");

  if (view === "home") document.getElementById("homeView").classList.remove("hidden");
  if (view === "overview") document.getElementById("overviewView").classList.remove("hidden");
  if (view === "sheet") document.getElementById("sheetView").classList.remove("hidden");
}

function setStatus(message) {
  document.getElementById("status").innerText = message;
}

function clearOverviewForm() {
  document.getElementById("ship").value = "";
  document.getElementById("functionName").value = "";
  document.getElementById("crewId").value = "";
  document.getElementById("firstName").value = "";
  document.getElementById("lastName").value = "";
  document.getElementById("course").value = "";
  document.getElementById("validFrom").value = "";
  document.getElementById("dateJoined").value = "";
  document.getElementById("disembark").value = "";
  document.getElementById("ship").focus();
}

function normalizeId(value) {
  return String(value).trim();
}

function getOverviewInputRange(row) {
  return `A${row}:L${row}`;
}

async function toggleHiddenSheets() {
  const menu = document.getElementById("sheetMenu");
  const btn = document.getElementById("toggleSheets");

  if (menu.classList.contains("hidden")) {
    await loadHiddenSheets();
    menu.classList.remove("hidden");
    btn.innerText = "Hide Sheets";
  } else {
    menu.classList.add("hidden");
    btn.innerText = "Show Sheets";
  }
}

async function loadHiddenSheets() {
  const list = document.getElementById("sheetMenuList");
  list.innerHTML = "<div>Loading...</div>";

  const excludeNames = ["Overview", "Rating skillset", "Able seafarer skillset"];

  try {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name,items/visibility");
      await context.sync();

      const hiddenSheets = sheets.items.filter(sheet =>
        sheet.visibility !== Excel.SheetVisibility.visible &&
        !excludeNames.includes(sheet.name)
      );

      list.innerHTML = "";

      if (hiddenSheets.length === 0) {
        list.innerHTML = "<div>No hidden sheets found.</div>";
        return;
      }

      hiddenSheets.forEach((sheet) => {
        const item = document.createElement("button");
        item.type = "button";
        item.className = "sheet-item";
        item.textContent = sheet.name;
        item.onclick = () => openHiddenSheet(sheet.name);
        list.appendChild(item);
      });
    });
  } catch (error) {
    console.error(error);
    list.innerHTML = "<div>Could not load sheets.</div>";
    setStatus("Error: " + error.message);
  }
}

async function openHiddenSheet(sheetName) {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(sheetName);
      sheet.visibility = Excel.SheetVisibility.visible;
      sheet.activate();
      await context.sync();
    });

    const idNumber = extractIdFromSheetName(sheetName);
    if (idNumber) {
      await syncPercentToOverviewById(idNumber);
    }

    setStatus(`Opened: ${sheetName}`);
    document.getElementById("sheetMenu").classList.add("hidden");
    document.getElementById("toggleSheets").innerText = "Show Sheets";
  } catch (error) {
    console.error(error);
    setStatus("Error: " + error.message);
  }
}

function extractIdFromSheetName(sheetName) {
  const match = String(sheetName).match(/^(\d+)/);
  return match ? match[1] : null;
}

async function addToOverview() {
  const ship = document.getElementById("ship").value.trim();
  const functionName = document.getElementById("functionName").value.trim();
  const crewId = normalizeId(document.getElementById("crewId").value);
  const firstName = document.getElementById("firstName").value.trim();
  const lastName = document.getElementById("lastName").value.trim();
  const course = document.getElementById("course").value.trim();
  const validFrom = document.getElementById("validFrom").value.trim();
  const dateJoined = document.getElementById("dateJoined").value.trim();
  const disembark = document.getElementById("disembark").value.trim();

  if (!ship || !functionName || !crewId || !firstName || !lastName) {
    setStatus("Fill in all required fields.");
    return;
  }

  try {
    await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getItem("Overview");
      const used = ws.getUsedRangeOrNullObject();
      used.load(["rowIndex", "rowCount", "values"]);
      await context.sync();

      let targetRow = 2;
      if (!used.isNullObject) {
        const values = used.values || [];
        const idColIndex = 2;
        const foundIndex = values.findIndex((row, i) => i > 0 && normalizeId(row[idColIndex]) === crewId);
        targetRow = foundIndex >= 0 ? used.rowIndex + foundIndex + 1 : used.rowIndex + used.rowCount + 1;
      }

      const newRow = ws.getRange(getOverviewInputRange(targetRow));
      const sourceRow = targetRow > 2 ? ws.getRange(getOverviewInputRange(targetRow - 1)) : null;

      if (sourceRow) {
        newRow.copyFrom(sourceRow, Excel.RangeCopyType.all);
      }

      newRow.getCell(0, 2).numberFormat = [["@"]];
      newRow.values = [[
        ship,
        functionName,
        crewId,
        firstName,
        lastName,
        course,
        validFrom,
        dateJoined,
        disembark,
        "",
        "",
        ""
      ]];

      await context.sync();

      const printArea = ws.getRange(`A1:L${targetRow}`);
      printArea.format.autofitColumns();

      setStatus(`Added to Overview on row ${targetRow}.`);
      clearOverviewForm();
    });
  } catch (error) {
    console.error(error);
    setStatus("Error: " + error.message);
  }
}

async function updateCompletionById(idNumber, statusValue) {
  try {
    await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getItem("Overview");
      const used = ws.getUsedRangeOrNullObject();
      used.load(["rowIndex", "rowCount", "values"]);
      await context.sync();

      if (used.isNullObject) {
        setStatus("Overview is empty.");
        return;
      }

      const values = used.values || [];
      const idColIndex = 2;
      const idText = normalizeId(idNumber);
      const foundIndex = values.findIndex((row, i) => i > 0 && normalizeId(row[idColIndex]) === idText);

      if (foundIndex === -1) {
        setStatus(`ID ${idNumber} not found in Overview.`);
        return;
      }

      const targetRow = used.rowIndex + foundIndex + 1;
      ws.getRange(`J${targetRow}`).values = [[statusValue ? "Yes" : "No"]];

      await context.sync();
      setStatus(`Overview updated for ID ${idNumber}.`);
    });
  } catch (error) {
    console.error(error);
    setStatus("Error: " + error.message);
  }
}

async function syncPercentToOverviewById(idNumber) {
  try {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();

      const idText = normalizeId(idNumber);
      const matchingSheet = sheets.items.find(sheet => sheet.name.includes(idText));

      if (!matchingSheet) {
        setStatus(`No sheet found for ID ${idNumber}.`);
        return;
      }

      const sourceSheet = context.workbook.worksheets.getItem(matchingSheet.name);
      const percentCell = sourceSheet.getRange("E10");
      percentCell.load("values");
      await context.sync();

      const percentValue = percentCell.values[0][0];

      const overview = context.workbook.worksheets.getItem("Overview");
      const used = overview.getUsedRangeOrNullObject();
      used.load(["rowIndex", "rowCount", "values"]);
      await context.sync();

      if (used.isNullObject) {
        setStatus("Overview is empty.");
        return;
      }

      const values = used.values || [];
      const idColIndex = 2;
      const foundIndex = values.findIndex((row, i) => i > 0 && normalizeId(row[idColIndex]) === idText);

      if (foundIndex === -1) {
        setStatus(`ID ${idNumber} not found in Overview.`);
        return;
      }

      const targetRow = used.rowIndex + foundIndex + 1;
      overview.getRange(`J${targetRow}`).values = [[percentValue]];

      await context.sync();
      setStatus(`Updated Overview J${targetRow} with ${percentValue}.`);
    });
  } catch (error) {
    console.error(error);
    setStatus("Error: " + error.message);
  }
}

async function updateSkillsetCompletion(sheetName, idNumber, statusValue) {
  try {
    await Excel.run(async (context) => {
      const ws = context.workbook.worksheets.getItem(sheetName);
      const used = ws.getUsedRangeOrNullObject();
      used.load(["rowIndex", "rowCount", "values"]);
      await context.sync();

      if (used.isNullObject) {
        setStatus(`${sheetName} is empty.`);
        return;
      }

      const values = used.values || [];
      const idColIndex = 1;
      const idText = normalizeId(idNumber);
      const foundIndex = values.findIndex((row, i) => i > 0 && normalizeId(row[idColIndex]) === idText);

      if (foundIndex === -1) {
        setStatus(`ID ${idNumber} not found in ${sheetName}.`);
        return;
      }

      const targetRow = used.rowIndex + foundIndex + 1;
      const targetCol = sheetName === "Rating skillset" ? "Q" : "N";
      ws.getRange(`${targetCol}${targetRow}`).values = [[statusValue ? "Yes" : "No"]];

      await context.sync();
      setStatus(`${sheetName} updated for ID ${idNumber}.`);
    });
  } catch (error) {
    console.error(error);
    setStatus("Error: " + error.message);
  }
}

async function createOrOpenSheet() {
  const crewId = normalizeId(document.getElementById("sheetCrewId").value);
  const templateChoice = document.getElementById("templateChoice").value;

  if (!crewId) {
    setStatus("Fill in the ID number.");
    return;
  }

  let templateName = "";
  if (templateChoice === "rating") templateName = "Rating skillset";
  if (templateChoice === "able") templateName = "Able seafarer skillset";
  if (templateChoice === "current") templateName = "Current skillset";

  const targetName = `${crewId} ${templateName}`;

  try {
    await Excel.run(async (context) => {
      const sheets = context.workbook.worksheets;
      sheets.load("items/name");
      await context.sync();

      const match = sheets.items.find(sheet => sheet.name.includes(crewId));

      if (match) {
        match.visibility = Excel.SheetVisibility.visible;
        match.activate();
        await context.sync();
        setStatus(`Found and opened: ${match.name}`);
        await syncPercentToOverviewById(crewId);
        return;
      }

      const templateSheet = sheets.getItem(templateName);
      const newSheet = templateSheet.copy("After", templateSheet);
      newSheet.name = targetName;
      newSheet.activate();

      await context.sync();
      setStatus(`Created and opened: ${targetName}`);
      await syncPercentToOverviewById(crewId);
    });
  } catch (error) {
    console.error(error);
    setStatus("Error: " + error.message);
  }
}

async function hideCurrentSheetAndGoToOverview() {
  const protectedSheets = [
    "Overview",
    "Rating skillset",
    "Able seafarer skillset",
    "Current skillset"
  ];

  try {
    await Excel.run(async (context) => {
      const currentSheet = context.workbook.worksheets.getActiveWorksheet();
      const overviewSheet = context.workbook.worksheets.getItem("Overview");

      currentSheet.load("name");
      await context.sync();

      if (protectedSheets.includes(currentSheet.name)) {
        overviewSheet.activate();
        await context.sync();
        showView("home");
        setStatus(`${currentSheet.name} blijft zichtbaar.`);
        return;
      }

      overviewSheet.activate();
      currentSheet.visibility = Excel.SheetVisibility.hidden;

      await context.sync();
    });

    showView("home");
    setStatus("Returned to Overview.");
  } catch (error) {
    console.error(error);
    setStatus("Error: " + error.message);
  }
}
