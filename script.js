const pdfFileInput = document.getElementById("pdfFile");
const processBtn = document.getElementById("processBtn");
const exportBtn = document.getElementById("exportBtn");
const addRowBtn = document.getElementById("addRowBtn");
const clearBtn = document.getElementById("clearBtn");
const statusText = document.getElementById("status");
const tableBody = document.getElementById("tableBody");

pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

pdfFileInput.addEventListener("change", () => {
  if (pdfFileInput.files.length > 0) {
    statusText.textContent = `Selected file: ${pdfFileInput.files[0].name}`;
  } else {
    statusText.textContent = "No file selected.";
  }
});

processBtn.addEventListener("click", async () => {
  const file = pdfFileInput.files[0];

  if (!file) {
    alert("Please select a PDF file first.");
    return;
  }

  try {
    clearTable();
    statusText.textContent = "Reading PDF and extracting ESAB table...";

    const arrayBuffer = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

    let allExtractedRows = [];

    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
      const page = await pdf.getPage(pageNum);
      const textContent = await page.getTextContent();

      const pageItems = textContent.items.map((item) => ({
        text: item.str.trim(),
        x: item.transform[4],
        y: item.transform[5],
        width: item.width || 0,
        height: item.height || 0
      })).filter(i => i.text);

      const pageRows = extractESABRowsFromPage(pageItems);
      allExtractedRows = allExtractedRows.concat(pageRows);
    }

    if (allExtractedRows.length === 0) {
      statusText.textContent = "No item rows found. Check if the PDF matches the ESAB format.";
      return;
    }

    allExtractedRows.forEach(row => {
      addTableRow(
        row.itemNo,
        row.material,
        row.description,
        row.quantity,
        row.unit,
        row.unitPrice,
        row.totalPrice
      );
    });

    statusText.textContent = `Done. Extracted ${allExtractedRows.length} item row(s).`;
  } catch (error) {
    console.error(error);
    statusText.textContent = "Error processing PDF.";
    alert("There was an error reading the PDF.");
  }
});

exportBtn.addEventListener("click", () => {
  const rows = tableBody.querySelectorAll("tr");

  if (rows.length === 0) {
    alert("No data to export.");
    return;
  }

  const data = [];

  rows.forEach((row) => {
    const inputs = row.querySelectorAll("input");

    data.push({
      "Item No": inputs[0].value.trim(),
      "Material": inputs[1].value.trim(),
      "Description": inputs[2].value.trim(),
      "Quantity": parseFloat(inputs[3].value) || 0,
      "Unit": inputs[4].value.trim(),
      "Unit Price": parseFloat(inputs[5].value) || 0,
      "Total Price": parseFloat(inputs[6].value) || 0
    });
  });

  const worksheet = XLSX.utils.json_to_sheet(data);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "ESAB Items");
  XLSX.writeFile(workbook, "esab_order_confirmation.xlsx");
});

addRowBtn.addEventListener("click", () => {
  addTableRow("", "", "", "", "", "", "");
});

clearBtn.addEventListener("click", () => {
  clearTable();
  statusText.textContent = "Table cleared.";
});

function clearTable() {
  tableBody.innerHTML = "";
}

function addTableRow(
  itemNo = "",
  material = "",
  description = "",
  quantity = "",
  unit = "",
  unitPrice = "",
  totalPrice = ""
) {
  const row = document.createElement("tr");

  row.innerHTML = `
    <td><input type="text" value="${escapeHtml(String(itemNo))}" /></td>
    <td><input type="text" value="${escapeHtml(String(material))}" /></td>
    <td><input type="text" value="${escapeHtml(String(description))}" /></td>
    <td><input type="number" step="any" value="${quantity}" /></td>
    <td><input type="text" value="${escapeHtml(String(unit))}" /></td>
    <td><input type="number" step="any" value="${unitPrice}" /></td>
    <td><input type="number" step="any" value="${totalPrice}" /></td>
    <td><button class="delete-btn">Delete</button></td>
  `;

  const inputs = row.querySelectorAll("input");
  const deleteBtn = row.querySelector(".delete-btn");

  inputs[3].addEventListener("input", () => autoCalculateTotal(inputs));
  inputs[5].addEventListener("input", () => autoCalculateTotal(inputs));

  deleteBtn.addEventListener("click", () => row.remove());

  tableBody.appendChild(row);
}

function autoCalculateTotal(inputs) {
  const quantity = parseFloat(inputs[3].value) || 0;
  const unitPrice = parseFloat(inputs[5].value) || 0;
  inputs[6].value = (quantity * unitPrice).toFixed(2);
}

function extractESABRowsFromPage(items) {
  const lines = groupItemsIntoLines(items, 2.5);

  const headerLineIndex = findHeaderLineIndex(lines);
  if (headerLineIndex === -1) return [];

  const headerLine = lines[headerLineIndex];
  const columns = detectColumnPositions(headerLine);

  if (!columns) return [];

  const extractedRows = [];

  for (let i = headerLineIndex + 1; i < lines.length; i++) {
    const line = lines[i];

    const row = parseDataLine(line, columns);
    if (row) {
      extractedRows.push(row);
    }
  }

  return extractedRows;
}

function groupItemsIntoLines(items, tolerance = 2.5) {
  const sorted = [...items].sort((a, b) => {
    if (Math.abs(b.y - a.y) > tolerance) {
      return b.y - a.y;
    }
    return a.x - b.x;
  });

  const lines = [];

  for (const item of sorted) {
    let matchedLine = null;

    for (const line of lines) {
      if (Math.abs(line.y - item.y) <= tolerance) {
        matchedLine = line;
        break;
      }
    }

    if (!matchedLine) {
      matchedLine = { y: item.y, items: [] };
      lines.push(matchedLine);
    }

    matchedLine.items.push(item);
  }

  lines.forEach(line => {
    line.items.sort((a, b) => a.x - b.x);
  });

  lines.sort((a, b) => b.y - a.y);

  return lines;
}

function findHeaderLineIndex(lines) {
  for (let i = 0; i < lines.length; i++) {
    const text = lineText(lines[i]).toLowerCase();

    const isHeader =
      text.includes("item") &&
      text.includes("material") &&
      text.includes("description") &&
      text.includes("quantity") &&
      text.includes("amount");

    if (isHeader) return i;
  }

  return -1;
}

function lineText(line) {
  return line.items.map(i => i.text).join(" ").replace(/\s+/g, " ").trim();
}

function detectColumnPositions(headerLine) {
  const headers = headerLine.items.map(i => ({
    text: i.text.toLowerCase(),
    x: i.x
  }));

  const itemX = findHeaderX(headers, "item");
  const materialX = findHeaderX(headers, "material");
  const descriptionX = findHeaderX(headers, "description");
  const quantityX = findHeaderX(headers, "quantity");
  const amountX = findHeaderX(headers, "amount");

  let unitPriceX = findHeaderX(headers, "esab");
  if (unitPriceX === null) {
    unitPriceX = findHeaderX(headers, "unit");
  }

  if (
    itemX === null ||
    materialX === null ||
    descriptionX === null ||
    quantityX === null ||
    unitPriceX === null ||
    amountX === null
  ) {
    return null;
  }

  return {
    itemX,
    materialX,
    descriptionX,
    quantityX,
    unitPriceX,
    amountX
  };
}

function findHeaderX(headers, keyword) {
  const found = headers.find(h => h.text === keyword || h.text.includes(keyword));
  return found ? found.x : null;
}

function parseDataLine(line, columns) {
  const cells = {
    itemNo: "",
    material: "",
    description: "",
    quantityText: "",
    unitPriceText: "",
    totalPriceText: ""
  };

  for (const item of line.items) {
    const x = item.x;

    if (x >= columns.itemX - 10 && x < columns.materialX - 10) {
      cells.itemNo += item.text + " ";
    } else if (x >= columns.materialX - 10 && x < columns.descriptionX - 10) {
      cells.material += item.text + " ";
    } else if (x >= columns.descriptionX - 10 && x < columns.quantityX - 10) {
      cells.description += item.text + " ";
    } else if (x >= columns.quantityX - 10 && x < columns.unitPriceX - 20) {
      cells.quantityText += item.text + " ";
    } else if (x >= columns.unitPriceX - 20 && x < columns.amountX - 15) {
      cells.unitPriceText += item.text + " ";
    } else if (x >= columns.amountX - 15) {
      cells.totalPriceText += item.text + " ";
    }
  }

  cells.itemNo = cells.itemNo.trim();
  cells.material = cells.material.trim();
  cells.description = cells.description.trim();
  cells.quantityText = cells.quantityText.trim();
  cells.unitPriceText = cells.unitPriceText.trim();
  cells.totalPriceText = cells.totalPriceText.trim();

  if (!/^\d+$/.test(cells.itemNo)) return null;
  if (!cells.material || !cells.description) return null;

  const quantityMatch = cells.quantityText.match(/(\d+(?:\.\d+)?)\s*([A-Za-z]+)?/);
  const unitPriceMatch = cells.unitPriceText.match(/(\d+(?:\.\d+)?)/);
  const totalPriceMatch = cells.totalPriceText.match(/(\d+(?:,\d{3})*(?:\.\d+)?)/);

  if (!quantityMatch || !unitPriceMatch || !totalPriceMatch) return null;

  const quantity = parseFloat(quantityMatch[1].replace(/,/g, ""));
  const unit = quantityMatch[2] || "";
  const unitPrice = parseFloat(unitPriceMatch[1].replace(/,/g, ""));
  const totalPrice = parseFloat(totalPriceMatch[1].replace(/,/g, ""));

  if ([quantity, unitPrice, totalPrice].some(v => isNaN(v))) return null;

  return {
    itemNo: cells.itemNo,
    material: cells.material,
    description: cells.description,
    quantity,
    unit,
    unitPrice,
    totalPrice
  };
}

function escapeHtml(str) {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}