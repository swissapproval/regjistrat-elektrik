const form = document.querySelector("#registry-form");
const equipmentList = document.querySelector("#equipment-list");
const rowTemplate = document.querySelector("#equipment-row-template");
const addRowButton = document.querySelector("#add-row");
const generateButton = document.querySelector("#generate-button");
const statusText = document.querySelector("#template-status-text");

const sheetName = "Elektriket";
const equipmentFields = [
  "itemName",
  "location",
  "installedPower",
  "voltageLevel",
  "lineLength",
  "installationMethod",
  "earthingType",
  "lightningProtection",
  "indoorAreaOrDifferential",
];

let nextRowId = 0;

function readFormData() {
  return {
    subjectName: form.elements.subjectName.value.trim(),
    equipment: [...equipmentList.querySelectorAll("[data-equipment-row]")].map((row) => {
      const item = {};
      equipmentFields.forEach((field) => {
        item[field] = row.querySelector(`[data-field="${field}"]`).value.trim();
      });
      return item;
    }),
  };
}

function refreshFormState() {
  const hasExcelLibrary = Boolean(window.ExcelJS?.Workbook);
  const isValid = form.checkValidity();
  generateButton.disabled = !hasExcelLibrary || !isValid;

  if (!hasExcelLibrary) {
    statusText.textContent = "Lidhja me bibliotekën Excel nuk u ngarkua. Kontrolloni lidhjen me internetin dhe rifreskoni faqen.";
  } else if (isValid) {
    statusText.textContent = "Të dhënat janë gati. Mund të krijoni regjistrin Excel.";
  } else {
    statusText.textContent = "Plotësoni emërtimin e subjektit, pajisjes/impiantit dhe vendndodhjen për çdo rresht.";
  }
}

function refreshRows() {
  const rows = [...equipmentList.querySelectorAll("[data-equipment-row]")];

  rows.forEach((row, index) => {
    row.querySelector(".row-number").textContent = String(index + 1).padStart(2, "0");
    row.querySelector("[data-remove-row]").disabled = rows.length === 1;
  });

  refreshFormState();
}

function addEquipmentRow() {
  const id = nextRowId++;
  const fragment = rowTemplate.content.cloneNode(true);
  const row = fragment.querySelector("[data-equipment-row]");

  row.dataset.rowId = String(id);
  row.querySelectorAll("[data-field]").forEach((input) => {
    const fieldName = input.dataset.field;
    const inputId = `equipment-${id}-${fieldName}`;
    input.id = inputId;
    input.previousElementSibling.htmlFor = inputId;
  });

  equipmentList.append(fragment);
  refreshRows();
  return equipmentList.querySelector(`[data-row-id="${id}"]`);
}

function borderAllSides() {
  const side = () => ({ style: "thin", color: { argb: "FF202020" } });
  return { top: side(), right: side(), bottom: side(), left: side() };
}

function buildWorkbook(data) {
  const workbook = new window.ExcelJS.Workbook();
  workbook.creator = "Swiss Approval Albania";
  workbook.subject = "Regjistri i pajisjeve, impianteve dhe instalimeve elektrike";
  workbook.title = "Regjistri i instalimeve elektrike";

  const worksheet = workbook.addWorksheet(sheetName, {
    pageSetup: {
      orientation: "landscape",
      paperSize: 8,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.2, right: 0.2, top: 0.35, bottom: 0.35, header: 0.15, footer: 0.15 },
    },
    views: [{ state: "normal", showGridLines: true, zoomScale: 70 }],
  });

  const widths = [4, 21, 11, 43, 24, 13, 6, 6, 9, 10, 8, 34];
  widths.forEach((width, index) => { worksheet.getColumn(index + 1).width = width; });

  worksheet.getRow(1).height = 8;
  worksheet.getRow(2).height = 8;
  worksheet.getRow(3).height = 22;
  worksheet.getRow(4).height = 77;
  worksheet.getRow(5).height = 18;
  worksheet.mergeCells("A3:L3");
  worksheet.getCell("A3").value = "DATABASE E RREGJISTRIMIT TE PAJISJEVE, IMPIANTEVE, INSTALIMEVE ELEKTRIKE";
  worksheet.getCell("A3").font = { name: "Arial", size: 11, bold: true, color: { argb: "FF161616" } };
  worksheet.getCell("A3").alignment = { horizontal: "center", vertical: "middle" };

  ["A4:A5", "B4:B5", "C4:C5", "D4:D5", "E4:E5", "I4:I5", "J4:J5"].forEach((range) => worksheet.mergeCells(range));

  const headers = {
    A4: "Nr.",
    B4: "Emërtimi i subjektit",
    C4: "Nr. protokolli dhe data e kërkesës për regjistrim",
    D4: "Emërtimi i impiantit, pajisjes, instalimit",
    E4: "Vendndodhja e pajisjes, impiantit, instalimit elektrik",
    F4: "Fuqia e plotë e instaluar",
    F5: "(kVA)",
    G4: "Niveli i tensionit",
    G5: "(kV)",
    H4: "Gjatësia e linjës",
    H5: "(km)",
    I4: "Lloji i shtyllëzimit dhe vendosjes",
    J4: "Lloji i tokëzimit",
    K4: "Sipërfaqja dhe lartësia e mbrojtjes nga rrufeja",
    K5: "(m²)",
    L4: "Sipërfaqja e ambientit të instalimit të brendshëm / dispozitivi diferencial",
    L5: "(m²)",
  };

  Object.entries(headers).forEach(([address, value]) => {
    worksheet.getCell(address).value = value;
  });

  const headerFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFB6DDE6" } };
  for (let rowNumber = 4; rowNumber <= 5; rowNumber += 1) {
    for (let columnNumber = 1; columnNumber <= 12; columnNumber += 1) {
      const cell = worksheet.getRow(rowNumber).getCell(columnNumber);
      cell.fill = headerFill;
      cell.font = { name: "Arial", size: 9, bold: false, color: { argb: "FF111111" } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = borderAllSides();
    }
  }

  const records = data.equipment.map((item, index) => [
    index + 1,
    data.subjectName,
    "",
    item.itemName,
    item.location,
    item.installedPower,
    item.voltageLevel,
    item.lineLength,
    item.installationMethod,
    item.earthingType,
    item.lightningProtection,
    item.indoorAreaOrDifferential,
  ]);

  records.forEach((record, index) => {
    const row = worksheet.addRow(record);
    const longestText = Math.max(...record.slice(1).map((value) => String(value || "").length));
    row.height = Math.max(30, Math.min(60, 22 + Math.ceil(longestText / 45) * 12));
    row.eachCell({ includeEmpty: true }, (cell) => {
      cell.font = { name: "Arial", size: 9, color: { argb: "FF111111" } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = borderAllSides();
    });
    row.getCell(1).value = index + 1;
  });

  worksheet.pageSetup.printArea = `A3:L${records.length + 5}`;
  return workbook;
}

async function generateWorkbook() {
  if (!form.reportValidity()) return;
  if (!window.ExcelJS?.Workbook) {
    refreshFormState();
    return;
  }

  const data = readFormData();
  generateButton.disabled = true;
  statusText.textContent = "Duke përgatitur regjistrin Excel…";
  let resultMessage = "";

  try {
    const workbook = buildWorkbook(data);
    const buffer = await workbook.xlsx.writeBuffer({ useStyles: true, useSharedStrings: true });
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const downloadUrl = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    const safeSubject = data.subjectName.replace(/[\\/:*?\"<>|]+/g, "-").replace(/\s+/g, "-");
    anchor.href = downloadUrl;
    anchor.download = `Regjistri-Elektrik-${safeSubject}.xlsx`;
    document.body.append(anchor);
    anchor.click();
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 30000);
    resultMessage = "Regjistri Excel u krijua dhe u shkarkua.";
  } catch {
    resultMessage = "Skedari nuk u krijua. Kontrolloni të dhënat dhe provoni përsëri.";
  } finally {
    refreshFormState();
    statusText.textContent = resultMessage;
  }
}

addRowButton.addEventListener("click", () => {
  const row = addEquipmentRow();
  row.querySelector('[data-field="itemName"]').focus();
});

equipmentList.addEventListener("click", (event) => {
  const removeButton = event.target.closest("[data-remove-row]");
  if (!removeButton || equipmentList.querySelectorAll("[data-equipment-row]").length === 1) return;

  removeButton.closest("[data-equipment-row]").remove();
  refreshRows();
});

form.addEventListener("input", refreshFormState);
form.addEventListener("change", refreshFormState);
form.addEventListener("submit", (event) => event.preventDefault());
generateButton.addEventListener("click", generateWorkbook);

addEquipmentRow();

const machineryForm = document.querySelector("#machinery-form");
const machineryList = document.querySelector("#machinery-list");
const machineryRowTemplate = document.querySelector("#machinery-row-template");
const addMachineryRowButton = document.querySelector("#add-machinery-row");
const generateMachineryButton = document.querySelector("#generate-machinery-button");
const machineryStatusText = document.querySelector("#machinery-status-text");

const machineryFields = [
  "machineType",
  "location",
  "workCapacity",
  "uniqueId",
  "factorySerial",
  "productionYear",
  "conformityIssuer",
  "conformityPlace",
];

let nextMachineryRowId = 0;

function readMachineryFormData() {
  return {
    subjectName: machineryForm.elements.subjectName.value.trim(),
    machinery: [...machineryList.querySelectorAll("[data-machinery-row]")].map((row) => {
      const item = {};
      machineryFields.forEach((field) => {
        item[field] = row.querySelector(`[data-field="${field}"]`).value.trim();
      });
      return item;
    }),
  };
}

function refreshMachineryFormState() {
  const hasExcelLibrary = Boolean(window.ExcelJS?.Workbook);
  const isValid = machineryForm.checkValidity();
  generateMachineryButton.disabled = !hasExcelLibrary || !isValid;

  if (!hasExcelLibrary) {
    machineryStatusText.textContent = "Lidhja me bibliotekën Excel nuk u ngarkua. Kontrolloni lidhjen me internetin dhe rifreskoni faqen.";
  } else if (isValid) {
    machineryStatusText.textContent = "Qelizat pa të dhëna do të mbeten bosh në skedarin Excel.";
  } else {
    machineryStatusText.textContent = "Kontrolloni formatin numerik të vitit të prodhimit dhe numrit serial.";
  }
}

function refreshMachineryRows() {
  const rows = [...machineryList.querySelectorAll("[data-machinery-row]")];
  rows.forEach((row, index) => {
    row.querySelector(".row-number").textContent = String(index + 1).padStart(2, "0");
    row.querySelector("[data-remove-machinery-row]").disabled = rows.length === 1;
  });
  refreshMachineryFormState();
}

function addMachineryRow() {
  const id = nextMachineryRowId++;
  const fragment = machineryRowTemplate.content.cloneNode(true);
  const row = fragment.querySelector("[data-machinery-row]");
  row.dataset.machineryRowId = String(id);

  row.querySelectorAll("[data-field]").forEach((input) => {
    const fieldName = input.dataset.field;
    const inputId = `machinery-${id}-${fieldName}`;
    input.id = inputId;
    input.previousElementSibling.htmlFor = inputId;
  });

  machineryList.append(fragment);
  refreshMachineryRows();
  return machineryList.querySelector(`[data-machinery-row-id="${id}"]`);
}

function serialNumberValue(value) {
  const digits = value.replace(/\s+/g, "");
  return digits ? Number(digits) : null;
}

function buildMachineryWorkbook(data) {
  const workbook = new window.ExcelJS.Workbook();
  workbook.creator = "Swiss Approval Albania";
  workbook.subject = "Regjistri i makinerive";
  workbook.title = "Regjistri i makinerive";

  const worksheet = workbook.addWorksheet("Makinerite", {
    pageSetup: {
      orientation: "landscape",
      paperSize: 8,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.2, right: 0.2, top: 0.35, bottom: 0.35, header: 0.15, footer: 0.15 },
    },
    views: [{ state: "normal", showGridLines: true, zoomScale: 70 }],
  });

  const longestCountryName = data.machinery.reduce(
    (longest, item) => Math.max(longest, item.conformityPlace.length),
    0,
  );
  const countryColumnWidth = Math.max(16, longestCountryName + 3);
  const widths = [8.43, 25.71, 32.86, 21, 27.43, 13.71, 17.14, 34.14, 14.86, 31.57, 9, countryColumnWidth];
  widths.forEach((width, index) => { worksheet.getColumn(index + 1).width = width; });

  worksheet.getRow(1).height = 18;
  worksheet.getRow(2).height = 13.5;
  worksheet.getRow(3).height = 15.75;
  worksheet.getRow(4).height = 47.25;
  worksheet.mergeCells("A1:J1");
  worksheet.getCell("A1").value = "REGJISTRI I MAKINERIVE (Ngritese etj...)";
  worksheet.getCell("A1").font = { name: "Arial", size: 14, bold: true, color: { argb: "FF161616" } };
  worksheet.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };

  ["A3:A4", "B3:B4", "C3:L3", "J4:L4"].forEach((range) => worksheet.mergeCells(range));
  const headers = {
    A3: "Nr.",
    B3: "Emërtimi i Subjektit",
    C3: "Të dhëna mbi makineritë",
    C4: "Emërtimi / tipi i makinerisë (përshkrimi)",
    D4: "Nr. / data e regjistrimit të pajisjes pranë ISHTI-së",
    E4: "Vendndodhja e instalimit / pajisjes",
    F4: "Kapaciteti i punës [kW]",
    G4: "Nr. identifikues unik i pajisjes",
    H4: "Nr. serial i fabrikës prodhuese",
    I4: "Viti i prodhimit të pajisjes",
    J4: "Deklarata e konformitetit, lëshuesi, data dhe vendi i lëshimit",
  };
  Object.entries(headers).forEach(([address, value]) => { worksheet.getCell(address).value = value; });

  const outerHeaderFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFCCCCFF" } };
  const machineryHeaderFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF99CC" } };
  ["A3:A4", "B3:B4"].forEach((range) => {
    worksheet.getCell(range.split(":")[0]).fill = outerHeaderFill;
  });

  for (let columnNumber = 3; columnNumber <= 12; columnNumber += 1) {
    worksheet.getRow(3).getCell(columnNumber).fill = machineryHeaderFill;
  }
  for (let columnNumber = 3; columnNumber <= 12; columnNumber += 1) {
    worksheet.getRow(4).getCell(columnNumber).fill = machineryHeaderFill;
  }
  for (let rowNumber = 3; rowNumber <= 4; rowNumber += 1) {
    for (let columnNumber = 1; columnNumber <= 12; columnNumber += 1) {
      const cell = worksheet.getRow(rowNumber).getCell(columnNumber);
      cell.font = { name: "Times New Roman", size: 12, color: { argb: "FF111111" } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = borderAllSides();
    }
  }

  const records = data.machinery
    .filter((item) => machineryFields.some((field) => item[field] !== ""))
    .map((item, index) => [
    index + 1,
    data.subjectName || null,
    item.machineType || null,
    null,
    item.location || null,
    item.workCapacity || null,
    item.uniqueId || null,
    serialNumberValue(item.factorySerial),
    item.productionYear === "" ? null : Number(item.productionYear),
    item.conformityIssuer || null,
    null,
    item.conformityPlace || null,
  ]);

  records.forEach((record) => {
    const row = worksheet.addRow(record);
    const longestText = Math.max(...record.map((value) => String(value ?? "").length));
    row.height = Math.max(56.25, Math.min(96, 34 + Math.ceil(longestText / 30) * 12));
    row.eachCell({ includeEmpty: true }, (cell) => {
      cell.font = { name: "Times New Roman", size: 14, color: { argb: "FF111111" } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = borderAllSides();
    });
    row.getCell(8).numFmt = "0";
    row.getCell(9).numFmt = "0";
    row.getCell(12).alignment = { horizontal: "center", vertical: "middle", wrapText: false };
  });

  worksheet.pageSetup.printArea = `A1:L${Math.max(4, records.length + 4)}`;
  return workbook;
}

async function generateMachineryWorkbook() {
  if (!machineryForm.reportValidity()) return;
  if (!window.ExcelJS?.Workbook) {
    refreshMachineryFormState();
    return;
  }

  const data = readMachineryFormData();
  generateMachineryButton.disabled = true;
  machineryStatusText.textContent = "Duke përgatitur regjistrin e makinerive…";
  let resultMessage = "";

  try {
    const workbook = buildMachineryWorkbook(data);
    const buffer = await workbook.xlsx.writeBuffer({ useStyles: true, useSharedStrings: true });
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const downloadUrl = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    const safeSubject = data.subjectName
      ? data.subjectName.replace(/[\\/:*?\"<>|]+/g, "-").replace(/\s+/g, "-")
      : "Pa-Emertim";
    anchor.href = downloadUrl;
    anchor.download = `Regjistri-Makinerive-${safeSubject}.xlsx`;
    document.body.append(anchor);
    anchor.click();
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 30000);
    resultMessage = "Regjistri i makinerive u krijua dhe u shkarkua.";
  } catch {
    resultMessage = "Skedari i regjistrit të makinerive nuk u krijua. Kontrolloni të dhënat dhe provoni përsëri.";
  } finally {
    refreshMachineryFormState();
    machineryStatusText.textContent = resultMessage;
  }
}

addMachineryRowButton.addEventListener("click", () => {
  const row = addMachineryRow();
  row.querySelector('[data-field="machineType"]').focus();
});

machineryList.addEventListener("click", (event) => {
  const removeButton = event.target.closest("[data-remove-machinery-row]");
  if (!removeButton || machineryList.querySelectorAll("[data-machinery-row]").length === 1) return;
  removeButton.closest("[data-machinery-row]").remove();
  refreshMachineryRows();
});

machineryForm.addEventListener("input", refreshMachineryFormState);
machineryForm.addEventListener("change", refreshMachineryFormState);
machineryForm.addEventListener("submit", (event) => event.preventDefault());
generateMachineryButton.addEventListener("click", generateMachineryWorkbook);

addMachineryRow();

const maintenanceForm = document.querySelector("#maintenance-form");
const maintenanceYearInput = document.querySelector("#maintenance-year");
const maintenanceMonthSelect = document.querySelector("#maintenance-month");
const generateMaintenanceButton = document.querySelector("#generate-maintenance-button");
const maintenanceStatusText = document.querySelector("#maintenance-status-text");

maintenanceYearInput.value = String(new Date().getFullYear());

const maintenanceTemplatePath = "./maintenance-template.xlsx";
const maintenanceMonthColumnStart = 5;
const maintenanceGreen = "FF00B050";
const maintenanceBlue = "FF00B0F0";
const maintenanceWhite = "FFFFFFFF";

function readMaintenanceFormData() {
  const machineryData = readMachineryFormData();
  const machinery = machineryData.machinery.filter((item) =>
    machineryFields.some((field) => item[field] !== ""),
  );

  return {
    subjectName: machineryData.subjectName,
    addresses: [...new Set(machinery.map((item) => item.location).filter(Boolean))],
    machinery,
    year: maintenanceYearInput.value.trim(),
    monthIndex: Number(maintenanceMonthSelect.value),
  };
}

function refreshMaintenanceFormState() {
  const hasExcelLibrary = Boolean(window.ExcelJS?.Workbook);
  const isValid = maintenanceForm.checkValidity();
  generateMaintenanceButton.disabled = !hasExcelLibrary || !isValid;

  if (!hasExcelLibrary) {
    maintenanceStatusText.textContent = "Lidhja me bibliotekën Excel nuk u ngarkua. Kontrolloni lidhjen me internetin dhe rifreskoni faqen.";
  } else if (isValid) {
    maintenanceStatusText.textContent = "Të dhënat e subjektit dhe makinerive do të merren nga formulari i regjistrit të makinerive.";
  } else {
    maintenanceStatusText.textContent = "Plotësoni vitin dhe zgjidhni muajin e kontrollit.";
  }
}

function copyMaintenanceRowStyle(worksheet, sourceRowNumber, targetRowNumber) {
  const sourceRow = worksheet.getRow(sourceRowNumber);
  const targetRow = worksheet.getRow(targetRowNumber);
  targetRow.height = sourceRow.height;

  for (let columnNumber = 1; columnNumber <= 16; columnNumber += 1) {
    targetRow.getCell(columnNumber).style = JSON.parse(JSON.stringify(sourceRow.getCell(columnNumber).style || {}));
  }
}

function setMaintenanceCellFill(worksheet, rowNumber, columnNumber, color) {
  const cell = worksheet.getCell(rowNumber, columnNumber);
  cell.style = JSON.parse(JSON.stringify(cell.style || {}));
  cell.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: color },
  };
}

function populateMaintenanceSheet(worksheet, data, blueMonthIndex = null) {
  const firstDataRow = 4;
  const dataRowCount = Math.max(1, data.machinery.length);
  const lastDataRow = firstDataRow + dataRowCount - 1;
  const lastPrintRow = Math.max(11, lastDataRow);

  worksheet.getCell("A1").value = String(worksheet.getCell("A1").value || "").replace(/<Viti>/gi, data.year);
  worksheet.getCell("R9").value = String(worksheet.getCell("R9").value || "").replace(/<Subjekti>/gi, data.subjectName);
  worksheet.getCell("R10").value = String(worksheet.getCell("R10").value || "").replace(/<Adresa>/gi, data.addresses.join("; "));

  for (let offset = 0; offset < dataRowCount; offset += 1) {
    const rowNumber = firstDataRow + offset;
    if (rowNumber > firstDataRow) copyMaintenanceRowStyle(worksheet, firstDataRow, rowNumber);

    const machine = data.machinery[offset];
    worksheet.getCell(rowNumber, 1).value = machine ? offset + 1 : null;
    worksheet.getCell(rowNumber, 2).value = machine?.machineType || null;

    if (machine && rowNumber > firstDataRow) {
      worksheet.getCell(rowNumber, 3).value = worksheet.getCell(firstDataRow, 3).value;
      worksheet.getCell(rowNumber, 4).value = worksheet.getCell(firstDataRow, 4).value;
    } else if (!machine) {
      worksheet.getCell(rowNumber, 3).value = null;
      worksheet.getCell(rowNumber, 4).value = null;
    }

    for (let columnNumber = maintenanceMonthColumnStart; columnNumber <= maintenanceMonthColumnStart + 11; columnNumber += 1) {
      setMaintenanceCellFill(worksheet, rowNumber, columnNumber, maintenanceWhite);
    }
  }

  const greenColumn = maintenanceMonthColumnStart + data.monthIndex;
  const blueColumn = blueMonthIndex === null ? null : maintenanceMonthColumnStart + blueMonthIndex;
  const lastMachineRow = firstDataRow + data.machinery.length - 1;
  for (let rowNumber = firstDataRow; rowNumber <= lastMachineRow; rowNumber += 1) {
    setMaintenanceCellFill(worksheet, rowNumber, greenColumn, maintenanceGreen);
    if (blueColumn !== null) {
      setMaintenanceCellFill(worksheet, rowNumber, blueColumn, maintenanceBlue);
    }
  }

  worksheet.pageSetup.printArea = `A1:U${lastPrintRow}`;
}

async function generateMaintenanceWorkbook() {
  if (!maintenanceForm.reportValidity()) return;
  if (!window.ExcelJS?.Workbook) {
    refreshMaintenanceFormState();
    return;
  }

  const data = readMaintenanceFormData();
  generateMaintenanceButton.disabled = true;
  maintenanceStatusText.textContent = "Duke përgatitur planin e mirëmbajtjes dhe kontrolleve…";
  let resultMessage = "";

  try {
    const response = await fetch(maintenanceTemplatePath);
    if (!response.ok) throw new Error("Template unavailable");

    const workbook = new window.ExcelJS.Workbook();
    await workbook.xlsx.load(await response.arrayBuffer());

    const maintenanceSheet = workbook.getWorksheet("Mirembajtja");
    const controlsSheet = workbook.getWorksheet("Kontrolleve") || workbook.getWorksheet("Kontrolli");
    if (!maintenanceSheet || !controlsSheet) throw new Error("Required sheets are missing");

    const sixMonthsLater = (data.monthIndex + 6) % 12;
    populateMaintenanceSheet(maintenanceSheet, data, sixMonthsLater);
    populateMaintenanceSheet(controlsSheet, data);

    const buffer = await workbook.xlsx.writeBuffer({ useStyles: true, useSharedStrings: true });
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const downloadUrl = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    const safeSubject = data.subjectName
      ? data.subjectName.replace(/[\\/:*?\"<>|]+/g, "-").replace(/\s+/g, "-")
      : "Pa-Emertim";
    anchor.href = downloadUrl;
    anchor.download = `Plani-Mirembajtjes-${safeSubject}-${data.year}.xlsx`;
    document.body.append(anchor);
    anchor.click();
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 30000);
    resultMessage = "Plani i mirëmbajtjes dhe kontrolleve u krijua dhe u shkarkua.";
  } catch {
    resultMessage = "Plani nuk u krijua. Kontrolloni modelin Excel dhe provoni përsëri.";
  } finally {
    refreshMaintenanceFormState();
    maintenanceStatusText.textContent = resultMessage;
  }
}

maintenanceForm.addEventListener("input", refreshMaintenanceFormState);
maintenanceForm.addEventListener("change", refreshMaintenanceFormState);
maintenanceForm.addEventListener("submit", (event) => event.preventDefault());
generateMaintenanceButton.addEventListener("click", generateMaintenanceWorkbook);

refreshMaintenanceFormState();
