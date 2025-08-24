// Helpers
function updateStatusClass(cell, value) {
  cell.classList.remove("present", "absent");
  if (value === "Present") cell.classList.add("present");
  if (value === "Absent") cell.classList.add("absent");
}

function updateDay() {
  const date = new Date(document.getElementById("dateInput").value);
  const dayDisplay = document.getElementById("dayDisplay");
  if (!isNaN(date)) {
    const dayName = date.toLocaleDateString("en-US", { weekday: "long" });
    dayDisplay.textContent = `(${dayName})`;
  }
  saveToLocal(); // persist selected date
}

// Add Row
function addRow(data=null) {
  const tableBody = document.getElementById("tableBody");
  const row = document.createElement("tr");

  // columns before Attendance (5 default)
  for (let i = 0; i < document.getElementById("tableHeader").children.length - 1; i++) {
    const td = document.createElement("td");
    if (i === 4) {
      // Mobile Number column
      const number = data && data[i] ? data[i] : "";
      td.innerHTML = `
        <span class="phone-display">${number ? `<a href="tel:${number}">${number}</a>` : "Not Set"}</span>
        <button onclick="modifyNumber(this)" style="margin-left:6px">Modify</button>
      `;
    } else {
      td.contentEditable = true;
      td.textContent = data && data[i] ? data[i] : "";
    }
    row.appendChild(td);
  }

  // Attendance cell (dropdown)
  const attendanceTd = document.createElement("td");
  const select = document.createElement("select");
  select.innerHTML = `
    <option value="Present">Present</option>
    <option value="Absent">Absent</option>
  `;
  select.value = data && data.atd ? data.atd : "Present";
  select.addEventListener("change", () => {
    updateStatusClass(attendanceTd, select.value);
    saveToLocal();
  });
  attendanceTd.appendChild(select);
  updateStatusClass(attendanceTd, select.value);
  row.appendChild(attendanceTd);

  tableBody.appendChild(row);
  saveToLocal();
}

// Modify Number
function modifyNumber(button) {
  const td = button.parentElement;
  const currentSpan = td.querySelector(".phone-display");
  const current = currentSpan.textContent === "Not Set" ? "" : currentSpan.textContent;
  const newNumber = prompt("Enter Mobile Number:", current);
  if (newNumber !== null) {
    if (newNumber.trim() === "") {
      currentSpan.textContent = "Not Set";
    } else {
      currentSpan.innerHTML = `<a href="tel:${newNumber}">${newNumber}</a>`;
    }
    saveToLocal();
  }
}

// Remove Row (last)
function removeRow() {
  const tableBody = document.getElementById("tableBody");
  if (tableBody.rows.length > 0) {
    tableBody.deleteRow(tableBody.rows.length - 1);
    saveToLocal();
  }
}

// Column management
const defaultColumnCount = 5; // before the Attendance column
function addColumn() {
  const header = document.getElementById("tableHeader");
  const newTh = document.createElement("th");
  newTh.contentEditable = true;
  newTh.textContent = "New Column";
  header.insertBefore(newTh, header.lastElementChild);
  document.querySelectorAll("#tableBody tr").forEach(row => {
    const newTd = document.createElement("td");
    newTd.contentEditable = true;
    row.insertBefore(newTd, row.lastElementChild);
  });
  saveToLocal();
}
function removeColumn() {
  const header = document.getElementById("tableHeader");
  const total = header.children.length;
  if (total <= defaultColumnCount + 1) {
    alert("Cannot remove default columns.");
    return;
  }
  const index = total - 2; // remove last user-added before attendance
  header.removeChild(header.children[index]);
  document.querySelectorAll("#tableBody tr").forEach(row => {
    row.removeChild(row.children[index]);
  });
  saveToLocal();
}

// Local persistence
function saveToLocal() {
  const headerCells = Array.from(document.querySelectorAll("#tableHeader th")).map(th => th.innerText.trim());
  const rows = [];
  document.querySelectorAll("#tableBody tr").forEach(row => {
    const cells = Array.from(row.children);
    const obj = {};
    cells.slice(0, cells.length - 1).forEach((cell, i) => {
      if (i === 4) {
        const phone = cell.querySelector("a");
        obj[i] = phone ? phone.textContent : "";
      } else {
        obj[i] = cell.textContent.trim();
      }
    });
    const select = row.lastElementChild.querySelector("select");
    obj.atd = select ? select.value : "Present";
    rows.push(obj);
  });
  const data = {
    headers: headerCells,
    rows,
    date: document.getElementById("dateInput").value || ""
  };
  localStorage.setItem("attendo-data", JSON.stringify(data));
}

function loadFromLocal() {
  const str = localStorage.getItem("attendo-data");
  if (!str) return;
  try {
    const data = JSON.parse(str);
    // restore header (except Attendance which is locked)
    const header = document.getElementById("tableHeader");
    // keep last (Attendance), rebuild before it
    const attendanceTh = header.lastElementChild;
    while (header.children.length > 1) {
      header.removeChild(header.firstElementChild);
    }
    // Add back headers except the last one in saved headers (which is "Attendance")
    const savedHeaders = data.headers;
    for (let i = 0; i < savedHeaders.length - 1; i++) {
      const th = document.createElement("th");
      th.contentEditable = true;
      th.textContent = savedHeaders[i];
      header.insertBefore(th, attendanceTh);
    }
    document.getElementById("tableBody").innerHTML = "";
    (data.rows || []).forEach(r => addRow(r));
    if (data.date) {
      document.getElementById("dateInput").value = data.date;
      updateDay();
    }
  } catch(e){ console.error(e); }
}

// Export Excel (All)
function exportToExcel() {
  const headers = Array.from(document.querySelectorAll("#tableHeader th")).map(th => th.innerText.trim());
  const rows = [];
  document.querySelectorAll("#tableBody tr").forEach(row => {
    const rowData = [];
    Array.from(row.children).forEach((cell, i) => {
      if (i === 4) {
        const phone = cell.querySelector("a");
        rowData.push(phone ? phone.textContent : "Not Set");
      } else if (cell.querySelector("select")) {
        rowData.push(cell.querySelector("select").value);
      } else {
        rowData.push(cell.textContent.trim());
      }
    });
    rows.push(rowData);
  });
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  XLSX.utils.book_append_sheet(wb, ws, "Attendance");
  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  const blob = new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "attendance.xlsx";
  document.body.appendChild(a);
  a.click();
  a.remove();
}

// Export PDF (mode: all/present/absent)
function exportToPDF(mode="all") {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: "landscape" });
  const headers = Array.from(document.querySelectorAll("#tableHeader th")).map(th => th.innerText.trim());

  const body = [];
  document.querySelectorAll("#tableBody tr").forEach(row => {
    const status = row.lastElementChild.querySelector("select").value;
    if (mode === "present" && status !== "Present") return;
    if (mode === "absent" && status !== "Absent") return;
    const rowData = [];
    Array.from(row.children).forEach((cell, i) => {
      if (i === 4) {
        const phone = cell.querySelector("a");
        rowData.push(phone ? phone.textContent : "Not Set");
      } else if (cell.querySelector("select")) {
        rowData.push(status);
      } else {
        rowData.push(cell.textContent.trim());
      }
    });
    body.push(rowData);
  });

  const title = mode==="all" ? "Attendance (All)" : `Attendance (${mode[0].toUpperCase()+mode.slice(1)})`;
  doc.text(title, 14, 12);
  doc.autoTable({
    head:[headers],
    body,
    startY: 16,
    styles: { fontSize: 9 }
  });
  doc.save(title.replace(/\s+/g,"_").toLowerCase()+".pdf");
}

// Initialize
document.addEventListener("DOMContentLoaded", () => {
  // Load saved data or add one empty row
  loadFromLocal();
  if (document.getElementById("tableBody").children.length === 0) addRow();
});
