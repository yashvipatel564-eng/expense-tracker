// 1. Find the HTML elements we need
const titleInput = document.getElementById("title");
const amountInput = document.getElementById("amount");
const categoryInput = document.getElementById("category");
const dateInput = document.getElementById("date");
const addBtn = document.getElementById("addBtn");
const list = document.getElementById("list");
const totalEl = document.getElementById("total");
const excelStatusEl = document.getElementById("excelStatus");
const refreshBtn = document.getElementById("refreshBtn");
const importBtn = document.getElementById("importBtn");
const exportBtn = document.getElementById("exportBtn");
const importFileInput = document.getElementById("importFile");

const STORAGE_KEY = "expense_tracker_fallback";

// 2. This array holds all our expenses (synced with expenses.xlsx)
let expenses = [];
let backendAvailable = false;

function setStatus(text, mode) {
  excelStatusEl.textContent = text;
  excelStatusEl.className = `excel-status ${mode || ""}`.trim();
}

function saveFallback() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(expenses));
}

function loadFallback() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch {
    return [];
  }
}

async function fetchExpenses() {
  try {
    const res = await fetch("/api/expenses", { cache: "no-store" });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    backendAvailable = true;
    expenses = Array.isArray(data.expenses) ? data.expenses : [];
    setStatus(`Excel DB: ${data.file || "expenses.xlsx"}`, "synced");
    render();
  } catch {
    backendAvailable = false;
    expenses = loadFallback();
    setStatus("Offline mode (run python server.py for expenses.xlsx sync)", "offline");
    render();
  }
}

// 3. Add an expense when the button is clicked
addBtn.addEventListener("click", addExpense);
refreshBtn.addEventListener("click", fetchExpenses);
exportBtn.addEventListener("click", exportExcel);
importBtn.addEventListener("click", () => importFileInput.click());
importFileInput.addEventListener("change", importExcel);

async function addExpense() {
  const title = titleInput.value.trim();
  const amount = Number(amountInput.value);
  const category = categoryInput.value;
  const date = dateInput.value;

  // Basic check: don't allow empty or invalid input
  if (title === "" || Number.isNaN(amount) || amount <= 0 || date === "") {
    alert("Please fill in the title, a valid amount, and the date.");
    return;
  }

  const expense = {
    id: Date.now(),
    title: title,
    amount: amount,
    category: category,
    date: date
  };

  if (backendAvailable) {
    try {
      const res = await fetch("/api/expenses", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(expense)
      });
      const data = await res.json();
      if (!res.ok) {
        alert(data.error || "Could not save expense to expenses.xlsx.");
        return;
      }
      expenses = data.expenses;
      setStatus("Saved to expenses.xlsx", "synced");
    } catch {
      alert("Lost connection to server.py. Could not save to expenses.xlsx.");
      return;
    }
  } else {
    expenses.push(expense);
    saveFallback();
  }

  render();

  // Clear the form
  titleInput.value = "";
  amountInput.value = "";
  dateInput.value = "";
}

async function deleteExpense(id) {
  if (backendAvailable) {
    try {
      const res = await fetch(`/api/expenses/${encodeURIComponent(id)}`, {
        method: "DELETE"
      });
      const data = await res.json();
      if (!res.ok) {
        alert(data.error || "Could not delete expense from expenses.xlsx.");
        return;
      }
      expenses = data.expenses;
      setStatus("Updated expenses.xlsx", "synced");
    } catch {
      alert("Lost connection to server.py. Could not delete from expenses.xlsx.");
      return;
    }
  } else {
    expenses = expenses.filter((exp) => exp.id !== id);
    saveFallback();
  }
  render();
}

function exportExcel() {
  if (backendAvailable) {
    window.location.href = "/api/export";
    return;
  }
  // Fallback CSV export when server.py is not running
  const rows = [["ID", "Title", "Category", "Date", "Amount"]];
  expenses.forEach((exp) => {
    rows.push([exp.id, exp.title, exp.category, exp.date, exp.amount]);
  });
  const csv = rows
    .map((r) => r.map((v) => `"${String(v).replace(/"/g, '""')}"`).join(","))
    .join("\r\n");
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "expenses.csv";
  a.click();
  URL.revokeObjectURL(url);
}

async function importExcel(event) {
  const file = event.target.files[0];
  importFileInput.value = "";
  if (!file) return;

  if (!backendAvailable) {
    alert("Start the server (python server.py) to import .xlsx files directly.");
    return;
  }

  try {
    const buffer = await file.arrayBuffer();
    const res = await fetch("/api/import", {
      method: "POST",
      headers: { "Content-Type": "application/octet-stream" },
      body: buffer
    });
    const data = await res.json();
    if (!res.ok) {
      alert(data.error || "Failed to import Excel file.");
      return;
    }
    expenses = data.expenses;
    setStatus(`Imported ${data.count} rows into expenses.xlsx`, "synced");
    render();
  } catch {
    alert("Could not upload the Excel file.");
  }
}

// 4. Draw everything on the screen
function render() {
  list.innerHTML = "";
  let total = 0;

  expenses.forEach(function (expense) {
    total += Number(expense.amount) || 0;

    const li = document.createElement("li");
    li.classList.add(expense.category);

    const infoDiv = document.createElement("div");
    const strong = document.createElement("strong");
    strong.textContent = expense.title;

    const br = document.createElement("br");
    const badge = document.createElement("span");
    badge.className = `badge ${expense.category}`;
    badge.textContent = expense.category;

    const dateSmall = document.createElement("small");
    dateSmall.textContent = ` • ${expense.date}`;

    infoDiv.append(strong, br, badge, dateSmall);

    const rightDiv = document.createElement("div");
    rightDiv.className = "item-right";

    const amountSpan = document.createElement("span");
    amountSpan.className = "item-amount";
    amountSpan.textContent = `₹${expense.amount}`;

    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "delete-btn";
    delBtn.textContent = "✕";
    delBtn.title = "Delete expense";
    delBtn.addEventListener("click", () => deleteExpense(expense.id));

    rightDiv.append(amountSpan, delBtn);
    li.append(infoDiv, rightDiv);

    list.appendChild(li);
  });

  totalEl.textContent = Number.isInteger(total) ? total : total.toFixed(2);
}

// Initial load from expenses.xlsx
fetchExpenses();
