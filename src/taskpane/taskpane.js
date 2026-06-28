/* global Office, window, document */

Office.onReady(() => {
  if (!window.db) {
    document.getElementById('main-content').innerHTML =
      '<p class="ms-font-xl">Waiting for database...</p>';
    setTimeout(init, 500);
  } else {
    init();
  }
});

// ---------- Confirm Dialog ----------
function showConfirm(message) {
  return new Promise((resolve) => {
    const overlay = document.getElementById('confirm-overlay');
    const msgEl = document.getElementById('confirm-message');
    const yesBtn = document.getElementById('confirm-yes');
    const noBtn = document.getElementById('confirm-no');

    msgEl.textContent = message;
    overlay.style.display = 'flex';

    const cleanup = () => {
      overlay.style.display = 'none';
      yesBtn.removeEventListener('click', onYes);
      noBtn.removeEventListener('click', onNo);
    };
    const onYes = () => { cleanup(); resolve(true); };
    const onNo = () => { cleanup(); resolve(false); };

    yesBtn.addEventListener('click', onYes);
    noBtn.addEventListener('click', onNo);
  });
}

// ---------- State ----------
let currentTable = null;
let tableData = [];
let originalData = [];
let rowIdMap = [];
let columns = [];
let changes = [];
let isDirty = false;

function init() {
  loadTableList();
  document.getElementById('refresh-btn').onclick = loadTableList;
  document.getElementById('new-table-btn').onclick = showCreateTableModal;
  document.getElementById('add-row-btn').onclick = addRow;
  document.getElementById('delete-row-btn').onclick = deleteSelectedRows;
  document.getElementById('save-changes-btn').onclick = saveChanges;
  document.getElementById('edit-schema-btn').onclick = showEditSchemaModal;
  document.getElementById('sql-run-btn').onclick = runSQL;

  // Toggle chevron icon for SQL console
  document.querySelector('#sql-console summary').addEventListener('click', function (e) {
    const icon = this.querySelector('.ms-Icon');
    if (this.parentElement.open) {
      icon.className = 'ms-Icon ms-Icon--ChevronDown';
    } else {
      icon.className = 'ms-Icon ms-Icon--ChevronRight';
    }
  });
}

// ---------- Notification ----------
function notify(message, isError = false) {
  const el = document.getElementById('notification');
  el.textContent = message;
  el.style.display = 'block';
  el.style.backgroundColor = isError ? '#fde7e9' : '#dff6dd';
  el.style.color = isError ? '#a4262c' : '#107c10';
  el.style.padding = '8px 16px';
  el.style.borderBottom = '1px solid #ccc';
  setTimeout(() => { el.style.display = 'none'; }, 5000);
}

// ---------- Table List ----------
function loadTableList() {
  const list = document.getElementById('table-list');
  list.innerHTML = '';
  try {
    const result = window.db.exec("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name");
    const tables = result[0]?.values.flat() || [];
    if (tables.length === 0) {
      list.innerHTML = '<li class="ms-ListItem" style="color:#666;">No tables yet</li>';
      return;
    }
    tables.forEach(name => {
      const li = document.createElement('li');
      li.className = 'ms-ListItem';
      li.textContent = name;
      li.onclick = () => loadTable(name);
      list.appendChild(li);
    });
  } catch (e) {
    list.innerHTML = `<li class="ms-ListItem">Error: ${e.message}</li>`;
  }
}

// ---------- Load Table Data ----------
function loadTable(tableName) {
  currentTable = tableName;
  document.getElementById('current-table-name').textContent = `Table: ${tableName}`;
  changes = [];
  isDirty = false;
  document.getElementById('save-changes-btn').disabled = true;

  try {
    const pragma = window.db.exec(`PRAGMA table_info("${tableName}")`);
    columns = pragma[0].values.map(row => row[1]); // column name at index 1

    const query = `SELECT rowid, * FROM "${tableName}"`;
    const result = window.db.exec(query);
    if (!result || result.length === 0) {
      tableData = [];
      originalData = [];
      rowIdMap = [];
      renderGrid();
      return;
    }
    const rows = result[0].values;
    const colNames = result[0].columns; // includes 'rowid'
    tableData = rows.map(row => {
      const obj = {};
      colNames.forEach((col, idx) => { obj[col] = row[idx]; });
      return obj;
    });
    originalData = tableData.map(row => ({ ...row }));
    rowIdMap = rows.map(row => row[0]);
    renderGrid();
  } catch (e) {
    notify(`Error loading table: ${e.message}`, true);
  }
}

// ---------- Render Grid ----------
function renderGrid() {
  const thead = document.querySelector('#data-grid thead');
  const tbody = document.querySelector('#data-grid tbody');
  thead.innerHTML = '';
  tbody.innerHTML = '';

  if (tableData.length === 0) {
    tbody.innerHTML = '<tr><td colspan="10" class="ms-font-m" style="padding:20px;">No data</td></tr>';
    return;
  }

  // Header
  const headerRow = document.createElement('tr');
  const thSel = document.createElement('th');
  thSel.textContent = 'Select';
  headerRow.appendChild(thSel);
  columns.forEach(col => {
    const th = document.createElement('th');
    th.textContent = col;
    headerRow.appendChild(th);
  });
  thead.appendChild(headerRow);

  // Body rows
  tableData.forEach((row, idx) => {
    const tr = document.createElement('tr');
    const tdSel = document.createElement('td');
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.className = 'row-selector';
    tdSel.appendChild(cb);
    tr.appendChild(tdSel);

    columns.forEach(col => {
      const td = document.createElement('td');
      const input = document.createElement('input');
      input.type = 'text';
      input.value = row[col] ?? '';
      input.dataset.column = col;
      input.dataset.rowIndex = idx;
      input.addEventListener('input', (e) => {
        const newVal = e.target.value;
        const oldVal = originalData[idx]?.[col] ?? '';
        if (newVal !== oldVal) {
          const existing = changes.find(c => c.rowId === rowIdMap[idx] && c.column === col);
          if (existing) {
            existing.newValue = newVal;
          } else {
            changes.push({ rowId: rowIdMap[idx], column: col, oldValue: oldVal, newValue: newVal });
          }
          isDirty = true;
          document.getElementById('save-changes-btn').disabled = false;
        } else {
          const idxChange = changes.findIndex(c => c.rowId === rowIdMap[idx] && c.column === col);
          if (idxChange !== -1) {
            changes.splice(idxChange, 1);
            if (changes.length === 0) {
              isDirty = false;
              document.getElementById('save-changes-btn').disabled = true;
            }
          }
        }
      });
      td.appendChild(input);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
}

// ---------- Add Row ----------
function addRow() {
  if (!currentTable) return;
  try {
    window.db.exec(`INSERT INTO "${currentTable}" DEFAULT VALUES`);
    loadTable(currentTable);
    notify('Row added successfully.');
  } catch (e) {
    notify(`Failed to add row: ${e.message}`, true);
  }
}

// ---------- Delete Selected Rows (using confirm modal) ----------
async function deleteSelectedRows() {
  if (!currentTable) return;
  const checkboxes = document.querySelectorAll('.row-selector:checked');
  if (checkboxes.length === 0) {
    notify('Select at least one row to delete.', true);
    return;
  }
  const confirmed = await showConfirm(`Delete ${checkboxes.length} row(s)?`);
  if (!confirmed) return;

  const rowIds = [];
  checkboxes.forEach(cb => {
    const tr = cb.closest('tr');
    const idx = Array.from(tr.parentNode.children).indexOf(tr);
    rowIds.push(rowIdMap[idx]);
  });

  try {
    window.db.exec(`BEGIN TRANSACTION`);
    rowIds.forEach(id => {
      window.db.exec(`DELETE FROM "${currentTable}" WHERE rowid = ${id}`);
    });
    window.db.exec(`COMMIT`);
    loadTable(currentTable);
    notify(`${rowIds.length} row(s) deleted.`);
  } catch (e) {
    window.db.exec(`ROLLBACK`);
    notify(`Delete failed: ${e.message}`, true);
  }
}

// ---------- Save Changes ----------
function saveChanges() {
  if (!currentTable || changes.length === 0) return;
  try {
    window.db.exec(`BEGIN TRANSACTION`);
    for (const change of changes) {
      const { rowId, column, newValue } = change;
      const safeValue = (typeof newValue === 'string') ? `'${newValue.replace(/'/g, "''")}'` : newValue;
      window.db.exec(`UPDATE "${currentTable}" SET "${column}" = ${safeValue} WHERE rowid = ${rowId}`);
    }
    window.db.exec(`COMMIT`);
    changes = [];
    isDirty = false;
    document.getElementById('save-changes-btn').disabled = true;
    loadTable(currentTable);
    notify('Changes saved successfully.');
  } catch (e) {
    window.db.exec(`ROLLBACK`);
    notify(`Save failed: ${e.message}`, true);
  }
}

// ---------- Create Table Modal ----------
function showCreateTableModal() {
  const overlay = document.getElementById('modal-overlay');
  const content = document.getElementById('modal-content');
  content.innerHTML = `
        <h3 class="ms-font-xl">Create New Table</h3>
        <div style="margin:12px 0;">
            <label class="ms-font-m">Table Name</label>
            <input id="new-table-name" type="text" class="ms-TextField" style="width:100%;" />
        </div>
        <div>
            <label class="ms-font-m">Columns (one per line: name TYPE)</label>
            <textarea id="new-table-columns" rows="4" style="width:100%;" placeholder="id INTEGER PRIMARY KEY&#10;name TEXT&#10;age INTEGER"></textarea>
            <div style="margin-top:8px;">
                <button id="modal-create-btn" class="ms-Button ms-Button--primary">Create</button>
                <button id="modal-close-btn" class="ms-Button">Cancel</button>
            </div>
        </div>
    `;
  overlay.style.display = 'flex';
  document.getElementById('modal-close-btn').onclick = () => { overlay.style.display = 'none'; };
  document.getElementById('modal-create-btn').onclick = () => {
    const name = document.getElementById('new-table-name').value.trim();
    const cols = document.getElementById('new-table-columns').value.trim();
    if (!name || !cols) {
      notify('Table name and columns are required.', true);
      return;
    }
    try {
      const colDefs = cols.split('\n').filter(line => line.trim() !== '');
      const sql = `CREATE TABLE "${name}" (${colDefs.join(',')})`;
      window.db.exec(sql);
      overlay.style.display = 'none';
      loadTableList();
      loadTable(name);
      notify(`Table "${name}" created.`);
    } catch (e) {
      notify(`Create failed: ${e.message}`, true);
    }
  };
}

// ---------- Edit Schema Modal (with confirm for delete) ----------
async function showEditSchemaModal() {
  if (!currentTable) {
    notify('No table selected.', true);
    return;
  }
  const overlay = document.getElementById('modal-overlay');
  const content = document.getElementById('modal-content');
  let html = `<h3 class="ms-font-xl">Edit Schema: ${currentTable}</h3>
                <div style="margin:12px 0;">
                    <button id="schema-add-col" class="ms-Button ms-Button--primary"><i class="ms-Icon ms-Icon--Add"></i> Add Column</button>
                </div>
                <ul style="list-style:none; padding:0;">`;
  columns.forEach(col => {
    html += `<li style="display:flex; align-items:center; margin-bottom:8px;">
                    <input type="text" value="${col}" class="schema-col-name" style="flex:1; margin-right:8px;" data-original="${col}" />
                    <button class="schema-rename-btn ms-Button ms-Button--primary" style="margin-right:4px;">Rename</button>
                    <button class="schema-delete-btn ms-Button">Delete</button>
                 </li>`;
  });
  html += `</ul>
             <button id="schema-close-btn" class="ms-Button">Close</button>`;
  content.innerHTML = html;
  overlay.style.display = 'flex';

  // Rename
  content.querySelectorAll('.schema-rename-btn').forEach(btn => {
    btn.onclick = function () {
      const input = this.parentElement.querySelector('.schema-col-name');
      const newName = input.value.trim();
      const oldName = input.dataset.original;
      if (!newName || newName === oldName) return;
      try {
        window.db.exec(`ALTER TABLE "${currentTable}" RENAME COLUMN "${oldName}" TO "${newName}"`);
        input.dataset.original = newName;
        notify(`Column renamed to "${newName}".`);
        loadTable(currentTable); // refresh grid
      } catch (e) {
        notify(`Rename failed: ${e.message}`, true);
      }
    };
  });

  // Delete (with custom confirm)
  for (const btn of content.querySelectorAll('.schema-delete-btn')) {
    btn.onclick = async function () {
      const input = this.parentElement.querySelector('.schema-col-name');
      const colName = input.dataset.original;
      const confirmed = await showConfirm(`Delete column "${colName}"? This cannot be undone.`);
      if (!confirmed) return;
      try {
        window.db.exec(`ALTER TABLE "${currentTable}" DROP COLUMN "${colName}"`);
        notify(`Column "${colName}" deleted.`);
        loadTable(currentTable);
        showEditSchemaModal(); // refresh modal
      } catch (e) {
        notify(`Delete failed: ${e.message}`, true);
      }
    };
  }

  // Add column
  document.getElementById('schema-add-col').onclick = () => {
    const newCol = prompt('Enter new column name (type will be TEXT):');
    if (newCol && newCol.trim()) {
      try {
        window.db.exec(`ALTER TABLE "${currentTable}" ADD COLUMN "${newCol.trim()}" TEXT`);
        notify(`Column "${newCol.trim()}" added.`);
        loadTable(currentTable);
        showEditSchemaModal(); // refresh modal
      } catch (e) {
        notify(`Add column failed: ${e.message}`, true);
      }
    }
  };

  document.getElementById('schema-close-btn').onclick = () => {
    overlay.style.display = 'none';
    loadTable(currentTable); // reload to reflect any changes
  };
}

// ---------- SQL Console ----------
function runSQL() {
  const input = document.getElementById('sql-input');
  const output = document.getElementById('sql-output');
  const sql = input.value.trim();
  if (!sql) return;

  try {
    const results = window.db.exec(sql);
    if (!results || results.length === 0) {
      output.innerHTML = '<span class="ms-font-m">Query executed (no result).</span>';
      return;
    }
    let html = '<table class="ms-Table"><thead><tr>';
    results[0].columns.forEach(col => html += `<th>${col}</th>`);
    html += '</tr></thead><tbody>';
    results[0].values.forEach(row => {
      html += '<tr>';
      row.forEach(cell => html += `<td>${cell ?? ''}</td>`);
      html += '</tr>';
    });
    html += '</tbody></table>';
    output.innerHTML = html;
  } catch (e) {
    output.innerHTML = `<span style="color:red;">Error: ${e.message}</span>`;
  }
}