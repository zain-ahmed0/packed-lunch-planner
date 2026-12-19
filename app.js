const table = document.querySelector("pie-data-table");
const className = document.querySelector("pie-text-input");

let pendingItem = null;
let pendingAction = null;

table.columns = [
  { id: "student name", heading: "Student Name", accessor: "studentname" },
  { id: "sandwich name", heading: "Sandwich Name", accessor: "sandwichname" },
  { id: "amount", heading: "Amount", accessor: "amount" },
];

table.data = [
];

function addToBasket(item, name) {
  table.data = [...table.data, { studentname: name || "Unknown", sandwichname: item, amount: "1" }];
}

function removeFromBasket(item, name) {
  const index = table.data.findIndex(row => row.sandwichname === item && row.studentname.trim().toLowerCase() === name.trim().toLowerCase());
  if (index !== -1) {
    const newData = [...table.data];
    newData.splice(index, 1);
    table.data = newData;
  } else {
    console.log("Error: Item not found in basket");
  }
}

function showAddStudentModal(itemName, action) {
  pendingItem = itemName;
  pendingAction = action
  const modal = document.querySelector("pie-modal");
  modal.heading = "Add Student Name";
  modal.querySelector("pie-text-input").value = "";
  modal.isOpen = true;
}

function showRemoveStudentModal(itemName, action) {
  pendingItem = itemName;
  pendingAction = action
  const modal = document.querySelector("pie-modal");
  modal.heading = "Remove Student Name?";
  modal.querySelector("pie-text-input").value = "";
  modal.isOpen = true;
}

function handleModalSubmit() {
  const studentName = document.querySelector('pie-modal pie-text-input').value;
  if (pendingAction === 'add') {
    addToBasket(pendingItem, studentName);
  } else {
    removeFromBasket(pendingItem, studentName);
  }
  document.querySelector('pie-modal').isOpen = false;
}

function downloadTableData() {
  const sheetName = className.value || "Trip Sandwiches";

  const ws = XLSX.utils.json_to_sheet(table.data, { origin: "A5", skipHeader: true });

  XLSX.utils.sheet_add_aoa(ws, [["Class Name"]], { origin: "A1" });
  XLSX.utils.sheet_add_aoa(ws, [[sheetName]], { origin: "A2" });
  XLSX.utils.sheet_add_aoa(ws, [["Student Name", "Sandwich Name", "Amount"]], { origin: "A4" });

  ws["!cols"] = [{ wch: 20 }, { wch: 20 }, { wch: 10 }];

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.writeFile(wb, "class-trip-sandwiches.xlsx");
}

document.getElementById("download-table-data").addEventListener("click", downloadTableData);