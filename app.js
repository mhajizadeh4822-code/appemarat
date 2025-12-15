// ---------- Storage ----------
function getData() {
  return JSON.parse(localStorage.getItem('inventory') || '[]');
}
function setData(data) {
  localStorage.setItem('inventory', JSON.stringify(data));
  renderList();
}

function getMasterItems() {
  return JSON.parse(localStorage.getItem('masterItems') || '[]');
}
function setMasterItems(data) {
  localStorage.setItem('masterItems', JSON.stringify(data));
}

// ---------- QR ----------
const qr = new Html5Qrcode("reader");
qr.start(
  { facingMode: "environment" },
  { fps: 10, qrbox: 250 },
  text => {
    const parts = text.split('|');
    const code = parts[0];
    const master = getMasterItems().find(x => x.code === code);

    itemCode.value = code;
    itemName.value = parts[1] || (master?.name || '');
    itemGroup.value = parts[2] || (master?.group || '');
  }
);

// ---------- Save ----------
function saveItem() {
  if (!itemCode.value || !itemQty.value) {
    alert('اطلاعات کامل نیست');
    return;
  }

  const data = getData();
  const existing = data.find(x => x.code === itemCode.value);

  if (existing) {
    existing.qty += Number(itemQty.value);
  } else {
    data.push({
      code: itemCode.value,
      name: itemName.value,
      group: itemGroup.value,
      qty: Number(itemQty.value)
    });
  }

  setData(data);

  itemCode.value = '';
  itemName.value = '';
  itemGroup.value = '';
  itemQty.value = '';

  alert('ذخیره شد، کالای بعدی را اسکن کنید');
}

// ---------- Render ----------
function renderList() {
  const list = document.getElementById('list');
  list.innerHTML = '';
  getData().forEach(i => {
    list.innerHTML += `<div>${i.name} (${i.code}) → <b>${i.qty}</b></div>`;
  });
}

// ---------- Search ----------
function searchItem() {
  const q = searchInput.value.trim();
  if (!q) return;

  const item = getMasterItems().find(x =>
    x.code === q || x.name.includes(q)
  );

  if (item) {
    itemCode.value = item.code;
    itemName.value = item.name;
    itemGroup.value = item.group;
  }
}

// ---------- Excel Items ----------
function loadItemsExcel(e) {
  const file = e.target.files[0];
  const reader = new FileReader();

  reader.onload = evt => {
    const wb = XLSX.read(evt.target.result, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(ws);

    const items = json.map(r => ({
      code: String(r.ItemCode || '').trim(),
      name: String(r.ItemName || '').trim(),
      group: String(r.ItemGroup || '').trim()
    })).filter(x => x.code);

    setMasterItems(items);
    alert('لیست کالاها ذخیره شد');
  };

  reader.readAsArrayBuffer(file);
}

// ---------- Export ----------
function exportExcel() {
  const ws = XLSX.utils.json_to_sheet(getData());
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Inventory');
  XLSX.writeFile(wb, 'inventory.xlsx');
}

function clearData() {
  if (confirm('پاک شود؟')) {
    localStorage.clear();
    renderList();
  }
}

// ---------- PWA ----------
if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('sw.js');
}
