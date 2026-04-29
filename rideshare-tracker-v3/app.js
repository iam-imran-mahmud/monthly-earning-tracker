const DAILY_SHEET = "April 2026 Daily Log";
const SUMMARY_SHEET = "April Monthly Summary";
const STORAGE_KEY = "rideshare-tracker-v3-april-2026-live";

const fields = {
  entryDate: document.querySelector("#entryDate"),
  selectedDay: document.querySelector("#selectedDay"),
  status: document.querySelector("#status"),
  dailyForm: document.querySelector("#dailyForm"),
  monthlyForm: document.querySelector("#monthlyForm"),
  workbookFile: document.querySelector("#workbookFile"),
  downloadBtn: document.querySelector("#downloadBtn"),
  clearDayBtn: document.querySelector("#clearDayBtn"),
  resetBtn: document.querySelector("#resetBtn"),
  entriesTable: document.querySelector("#entriesTable"),
  grossTotal: document.querySelector("#grossTotal"),
  expenseTotal: document.querySelector("#expenseTotal"),
  netTotal: document.querySelector("#netTotal"),
  hoursTotal: document.querySelector("#hoursTotal")
};

const days = Array.from({ length: 30 }, (_, index) => {
  const day = index + 1;
  const date = new Date(Date.UTC(2026, 3, day));
  return {
    day,
    key: String(day).padStart(2, "0"),
    row: index + 5,
    label: date.toLocaleDateString("en-US", {
      month: "short",
      day: "numeric",
      weekday: "long",
      timeZone: "UTC"
    })
  };
});

let templateBytes = null;
let state = loadState();

function defaultState() {
  return {
    entries: {},
    monthly: {
      phone: 0,
      insurance: 0,
      finance: 0
    }
  };
}

function loadState() {
  try {
    return { ...defaultState(), ...JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}") };
  } catch {
    return defaultState();
  }
}

function saveState() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
}

function money(value) {
  return new Intl.NumberFormat("en-US", {
    style: "currency",
    currency: "USD"
  }).format(value || 0);
}

function numberValue(formData, key) {
  const value = Number(formData.get(key));
  return Number.isFinite(value) ? value : 0;
}

function setStatus(message, type = "") {
  fields.status.textContent = message;
  fields.status.className = `status ${type}`.trim();
}

function populateDays() {
  fields.entryDate.innerHTML = days
    .map((day) => `<option value="${day.key}">${day.label}</option>`)
    .join("");
}

function entryForSelectedDay() {
  return state.entries[fields.entryDate.value] || emptyEntry();
}

function emptyEntry() {
  return {
    uber: 0,
    lyft: 0,
    startOdo: 0,
    endOdo: 0,
    gas: 0,
    carWash: 0,
    maintenance: 0,
    other: 0,
    hours: 0
  };
}

function fillDailyForm() {
  const entry = entryForSelectedDay();
  Object.entries(entry).forEach(([key, value]) => {
    const input = fields.dailyForm.elements[key];
    if (input) input.value = value;
  });
  const day = days.find((item) => item.key === fields.entryDate.value);
  fields.selectedDay.textContent = day ? day.label : "";
}

function fillMonthlyForm() {
  Object.entries(state.monthly).forEach(([key, value]) => {
    const input = fields.monthlyForm.elements[key];
    if (input) input.value = value;
  });
}

function calculateEntry(entry) {
  const gross = entry.uber + entry.lyft;
  const distance = Math.max(0, entry.endOdo - entry.startOdo);
  const expenses = entry.gas + entry.carWash + entry.maintenance + entry.other;
  const net = gross - expenses;
  return { gross, distance, expenses, net };
}

function calculateTotals() {
  return Object.values(state.entries).reduce(
    (totals, entry) => {
      const calc = calculateEntry(entry);
      totals.gross += calc.gross;
      totals.expenses += calc.expenses;
      totals.net += calc.net;
      totals.hours += entry.hours;
      return totals;
    },
    {
      gross: 0,
      expenses: state.monthly.phone + state.monthly.insurance + state.monthly.finance,
      net: -(state.monthly.phone + state.monthly.insurance + state.monthly.finance),
      hours: 0
    }
  );
}

function render() {
  fillDailyForm();
  fillMonthlyForm();

  const rows = days
    .filter((day) => state.entries[day.key])
    .map((day) => {
      const entry = state.entries[day.key];
      const calc = calculateEntry(entry);
      return `
        <tr>
          <td>${day.label}</td>
          <td>${money(entry.uber)}</td>
          <td>${money(entry.lyft)}</td>
          <td>${calc.distance.toFixed(0)} km</td>
          <td>${money(calc.expenses)}</td>
          <td>${entry.hours.toFixed(2)}</td>
          <td>${money(calc.net)}</td>
        </tr>
      `;
    })
    .join("");

  fields.entriesTable.innerHTML = rows || '<tr><td colspan="7">No days saved yet.</td></tr>';

  const totals = calculateTotals();
  fields.grossTotal.textContent = money(totals.gross);
  fields.expenseTotal.textContent = money(totals.expenses);
  fields.netTotal.textContent = money(totals.net);
  fields.hoursTotal.textContent = totals.hours.toFixed(2);
}

async function loadTemplate() {
  if (!window.XLSX) {
    setStatus("SheetJS could not load. Check your internet connection, then refresh.", "error");
    return;
  }

  try {
    const response = await fetch("a2026.xlsx");
    if (!response.ok) throw new Error("Template fetch failed");
    templateBytes = await response.arrayBuffer();
    setStatus("Workbook template loaded. Save entries, then download your updated XLSX.", "ok");
  } catch {
    setStatus("Upload your a2026.xlsx file with Load XLSX before downloading.", "error");
  }
}

function readUploadedWorkbook(file) {
  const reader = new FileReader();
  reader.onload = () => {
    templateBytes = reader.result;
    setStatus(`Loaded ${file.name}.`, "ok");
  };
  reader.onerror = () => setStatus("The workbook could not be loaded.", "error");
  reader.readAsArrayBuffer(file);
}

function setCell(sheet, address, value) {
  sheet[address] = {
    t: "n",
    v: Number.isFinite(value) ? value : 0
  };
}

function writeWorkbook() {
  if (!templateBytes) {
    setStatus("Load the workbook template before downloading.", "error");
    return;
  }

  const workbook = XLSX.read(templateBytes, { type: "array", cellDates: false });
  const dailySheet = workbook.Sheets[DAILY_SHEET];
  const summarySheet = workbook.Sheets[SUMMARY_SHEET];

  if (!dailySheet || !summarySheet) {
    setStatus("This XLSX does not match the April 2026 tracker layout.", "error");
    return;
  }

  days.forEach((day) => {
    const entry = state.entries[day.key] || emptyEntry();
    const row = day.row;
    setCell(dailySheet, `C${row}`, entry.uber);
    setCell(dailySheet, `D${row}`, entry.lyft);
    setCell(dailySheet, `F${row}`, entry.startOdo);
    setCell(dailySheet, `G${row}`, entry.endOdo);
    setCell(dailySheet, `I${row}`, entry.gas);
    setCell(dailySheet, `J${row}`, entry.carWash);
    setCell(dailySheet, `K${row}`, entry.maintenance);
    setCell(dailySheet, `L${row}`, entry.other);
    setCell(dailySheet, `O${row}`, entry.hours);
  });

  setCell(summarySheet, "B7", state.monthly.phone);
  setCell(summarySheet, "B12", state.monthly.insurance);
  setCell(summarySheet, "B13", state.monthly.finance);

  workbook.Workbook = workbook.Workbook || {};
  workbook.Workbook.CalcPr = { fullCalcOnLoad: "1", forceFullCalc: "1" };

  XLSX.writeFile(workbook, "april-2026-rideshare-tracker-v3-updated.xlsx", {
    bookType: "xlsx",
    compression: true
  });

  setStatus("Updated XLSX downloaded. Open it in Excel or Google Sheets to view the formulas and dashboard.", "ok");
}

fields.dailyForm.addEventListener("submit", (event) => {
  event.preventDefault();
  const data = new FormData(fields.dailyForm);
  state.entries[fields.entryDate.value] = {
    uber: numberValue(data, "uber"),
    lyft: numberValue(data, "lyft"),
    startOdo: numberValue(data, "startOdo"),
    endOdo: numberValue(data, "endOdo"),
    gas: numberValue(data, "gas"),
    carWash: numberValue(data, "carWash"),
    maintenance: numberValue(data, "maintenance"),
    other: numberValue(data, "other"),
    hours: numberValue(data, "hours")
  };
  saveState();
  render();
  setStatus("Day saved in the app. Download the XLSX when you are ready.", "ok");
});

fields.monthlyForm.addEventListener("submit", (event) => {
  event.preventDefault();
  const data = new FormData(fields.monthlyForm);
  state.monthly = {
    phone: numberValue(data, "phone"),
    insurance: numberValue(data, "insurance"),
    finance: numberValue(data, "finance")
  };
  saveState();
  render();
  setStatus("Monthly costs saved in the app.", "ok");
});

fields.entryDate.addEventListener("change", render);
fields.downloadBtn.addEventListener("click", writeWorkbook);
fields.workbookFile.addEventListener("change", (event) => {
  const [file] = event.target.files;
  if (file) readUploadedWorkbook(file);
});

fields.clearDayBtn.addEventListener("click", () => {
  delete state.entries[fields.entryDate.value];
  saveState();
  render();
  setStatus("Selected day cleared.", "ok");
});

fields.resetBtn.addEventListener("click", () => {
  if (!confirm("Clear all saved app data?")) return;
  state = defaultState();
  saveState();
  render();
  setStatus("App data reset.", "ok");
});

populateDays();
render();
loadTemplate();
