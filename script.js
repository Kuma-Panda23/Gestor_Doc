document.addEventListener("DOMContentLoaded", () => {
  const fileInput = document.getElementById("excelFiles");
  const bookSelect = document.getElementById("bookSelect");
  const sheetSelect = document.getElementById("sheetSelect");
  const dataTable = document.getElementById("dataTable");
  const searchInput = document.getElementById("searchInput");
  const exportBtn = document.getElementById("exportPDF");

  let workbooks = [];
  let currentWorkbook = null;
  let currentSheetData = [];

  fileInput.addEventListener("change", (e) => {
    const files = Array.from(e.target.files);
    workbooks = [];
    bookSelect.innerHTML = "<option value=''>Seleccionar libro</option>";

    files.forEach((file, index) => {
      const reader = new FileReader();
      reader.onload = (event) => {
        const data = new Uint8Array(event.target.result);
        const wb = XLSX.read(data, { type: "array" });
        wb.name = file.name;
        workbooks.push(wb);

        const option = document.createElement("option");
        option.value = index;
        option.textContent = file.name;
        bookSelect.appendChild(option);

        if (index === 0) selectWorkbook(0);
      };
      reader.readAsArrayBuffer(file);
    });
  });

  bookSelect.addEventListener("change", (e) => selectWorkbook(parseInt(e.target.value)));

  function selectWorkbook(index) {
    if (!workbooks[index]) return;
    currentWorkbook = workbooks[index];

    sheetSelect.innerHTML = "<option value=''>Seleccionar hoja</option>";
    currentWorkbook.SheetNames.forEach((name, i) => {
      const option = document.createElement("option");
      option.value = i;
      option.textContent = name;
      sheetSelect.appendChild(option);
    });

    loadSheet(0);
  }

  sheetSelect.addEventListener("change", (e) => loadSheet(parseInt(e.target.value)));

  function loadSheet(index) {
    if (!currentWorkbook) return;
    const sheet = currentWorkbook.Sheets[currentWorkbook.SheetNames[index]];
    const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    currentSheetData = jsonData;
    renderTable(jsonData);
  }

  function renderTable(data) {
    if (data.length === 0) return;
    let html = "<thead><tr>";
    data[0].forEach(header => html += `<th>${header}</th>`);
    html += "</tr></thead><tbody>";

    for (let i = 1; i < data.length; i++) {
      html += "<tr>";
      data[i].forEach(cell => html += `<td>${cell ?? ""}</td>`);
      html += "</tr>";
    }
    html += "</tbody>";
    dataTable.innerHTML = html;
    sorttable.makeSortable(dataTable);
  }

  searchInput.addEventListener("input", (e) => {
    const query = e.target.value.toLowerCase();
    const filtered = currentSheetData.filter((row, index) => {
      if (index === 0) return true;
      return row.some(cell => cell?.toString().toLowerCase().includes(query));
    });
    renderTable(filtered);
  });

  exportBtn.addEventListener("click", () => {
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF();
    let rows = [];
    currentSheetData.forEach(row => rows.push(row.map(cell => cell ?? "")));
    doc.autoTable({ head: [rows[0]], body: rows.slice(1) });
    doc.save("archivo_documentos.pdf");
  });
});
