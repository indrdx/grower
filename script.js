document.getElementById("excelFile").addEventListener("change", handleFile);

let tableData = [];

// Read Excel File
function handleFile(event) {
  const file = event.target.files[0];
  const reader = new FileReader();

  reader.onload = function(e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    tableData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    renderTable(tableData);
  };
  reader.readAsArrayBuffer(file);
}

// Render Table
function renderTable(data) {
  const tableHead = document.querySelector("#dataTable thead");
  const tableBody = document.querySelector("#dataTable tbody");
  tableHead.innerHTML = "";
  tableBody.innerHTML = "";

  // Header Row
  if (data.length > 0) {
    const headerRow = document.createElement("tr");
    data[0].forEach(cell => {
      const th = document.createElement("th");
      th.textContent = cell;
      headerRow.appendChild(th);
    });
    tableHead.appendChild(headerRow);
  }

  // Data Rows
  data.slice(1).forEach(row => {
    const tr = document.createElement("tr");
    row.forEach(cell => {
      const td = document.createElement("td");
      td.textContent = cell ?? "";
      tr.appendChild(td);
    });
    tableBody.appendChild(tr);
  });
}

// Strict V Code + G Code Filter
function applyFilters() {
  const vCode = document.getElementById("searchV").value.trim().toLowerCase();
  const gCode = document.getElementById("searchG").value.trim().toLowerCase();

  if (vCode && gCode) {
    const filtered = tableData.slice(1).filter(row => {
      return (
        String(row[4]).trim().toLowerCase() === vCode &&  // V Code (index 4)
        String(row[5]).trim().toLowerCase() === gCode    // G Code (index 5)
      );
    });

    renderTable([tableData[0], ...filtered]);
  } else {
    // अगर दोनों नहीं दिए गए तो खाली header दिखाओ
    renderTable([tableData[0]]);
  }
}

// Reset / Show All Button
function resetTable() {
  document.getElementById("searchV").value = "";
  document.getElementById("searchG").value = "";
  renderTable(tableData);
}

// Attach filter events
document.getElementById("searchV").addEventListener("input", applyFilters);
document.getElementById("searchG").addEventListener("input", applyFilters);
