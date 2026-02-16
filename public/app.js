var state = {
  currentId: null,
  headers: [],
  rows: [],
  sort: {
    col: -1,
    dir: 0
  },
  filters: [],
  colWidths: [],
  dirtyRows: {},
  headersDirty: false
};

var resizeState = null;

var fileInput = document.getElementById('fileInput');
var uploadBtn = document.getElementById('uploadBtn');
var uploadStatus = document.getElementById('uploadStatus');
var fileList = document.getElementById('fileList');
var loadBtn = document.getElementById('loadBtn');
var loadStatus = document.getElementById('loadStatus');
var addRowBtn = document.getElementById('addRowBtn');
var addColBtn = document.getElementById('addColBtn');
var saveBtn = document.getElementById('saveBtn');
var saveStatus = document.getElementById('saveStatus');
var tableWrap = document.getElementById('tableWrap');

function setText(el, text) {
  el.textContent = text;
}

function markRowDirty(rowIndex) {
  state.dirtyRows[String(rowIndex)] = true;
}

function clearDirtyState() {
  state.dirtyRows = {};
  state.headersDirty = false;
}

function readAsArrayBuffer(file) {
  return new Promise(function (resolve, reject) {
    var reader = new FileReader();
    reader.onload = function () {
      resolve(reader.result);
    };
    reader.onerror = function () {
      reject(new Error('파일 읽기 실패'));
    };
    reader.readAsArrayBuffer(file);
  });
}

function parseExcelRows(file, arrayBuffer) {
  if (typeof XLSX === 'undefined') {
    throw new Error('xlsx.min.js 로드 실패');
  }

  var workbook = XLSX.read(arrayBuffer, { type: 'array' });
  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error('엑셀 파일에 시트가 없습니다.');
  }

  var sheetName = workbook.SheetNames[0];
  var sheet = workbook.Sheets[sheetName];
  var rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

  return {
    fileName: file.name,
    sheetName: sheetName,
    rows: rows
  };
}

function columnName(index) {
  var n = index;
  var name = '';
  while (n >= 0) {
    name = String.fromCharCode((n % 26) + 65) + name;
    n = Math.floor(n / 26) - 1;
  }
  return name;
}

function normalizeRows(rows) {
  var safeRows = Array.isArray(rows) ? rows : [];
  var maxCols = 0;

  for (var r = 0; r < safeRows.length; r += 1) {
    var row = Array.isArray(safeRows[r]) ? safeRows[r] : [];
    if (row.length > maxCols) {
      maxCols = row.length;
    }
  }

  var out = [];
  for (var i = 0; i < safeRows.length; i += 1) {
    var source = Array.isArray(safeRows[i]) ? safeRows[i] : [];
    var rowOut = [];
    for (var c = 0; c < maxCols; c += 1) {
      var v = source[c];
      rowOut.push(v === undefined || v === null ? '' : String(v));
    }
    out.push(rowOut);
  }

  return out;
}

function splitHeaderAndRows(allRows) {
  var normalized = normalizeRows(allRows);
  if (normalized.length === 0) {
    return { headers: [], rows: [] };
  }

  var headers = normalized[0].slice();
  var rows = normalized.slice(1);
  return { headers: headers, rows: rows };
}

function getColCount() {
  var headerCols = state.headers.length;
  var rowCols = state.rows.length > 0 ? state.rows[0].length : 0;
  return headerCols > rowCols ? headerCols : rowCols;
}

function syncTableMeta() {
  var cols = getColCount();

  while (state.headers.length < cols) {
    state.headers.push('');
  }
  if (state.headers.length > cols) {
    state.headers = state.headers.slice(0, cols);
  }

  for (var r = 0; r < state.rows.length; r += 1) {
    while (state.rows[r].length < cols) {
      state.rows[r].push('');
    }
    if (state.rows[r].length > cols) {
      state.rows[r] = state.rows[r].slice(0, cols);
    }
  }

  while (state.filters.length < cols) {
    state.filters.push('');
  }
  if (state.filters.length > cols) {
    state.filters = state.filters.slice(0, cols);
  }

  while (state.colWidths.length < cols) {
    state.colWidths.push(140);
  }
  if (state.colWidths.length > cols) {
    state.colWidths = state.colWidths.slice(0, cols);
  }

  if (state.sort.col >= cols) {
    state.sort.col = -1;
    state.sort.dir = 0;
  }
}

function isNumericLike(value) {
  if (typeof value !== 'string') {
    return false;
  }
  var trimmed = value.trim();
  if (trimmed === '') {
    return false;
  }
  return !isNaN(Number(trimmed));
}

function compareValues(a, b) {
  if (isNumericLike(a) && isNumericLike(b)) {
    var na = Number(a);
    var nb = Number(b);
    if (na < nb) return -1;
    if (na > nb) return 1;
    return 0;
  }
  return String(a).localeCompare(String(b), 'ko', { numeric: true, sensitivity: 'base' });
}

function getVisibleRowIndexes() {
  var indexes = [];
  var cols = getColCount();

  for (var r = 0; r < state.rows.length; r += 1) {
    var pass = true;
    for (var c = 0; c < cols; c += 1) {
      var filter = (state.filters[c] || '').trim().toLowerCase();
      if (!filter) {
        continue;
      }
      var cell = String(state.rows[r][c] || '').toLowerCase();
      if (cell.indexOf(filter) === -1) {
        pass = false;
        break;
      }
    }
    if (pass) {
      indexes.push(r);
    }
  }

  if (state.sort.col >= 0 && state.sort.dir !== 0) {
    var col = state.sort.col;
    var dir = state.sort.dir;
    indexes.sort(function (ra, rb) {
      var va = state.rows[ra][col] || '';
      var vb = state.rows[rb][col] || '';
      var compared = compareValues(va, vb);
      return dir === 1 ? compared : -compared;
    });
  }

  return indexes;
}

function getSortLabel(col) {
  if (state.sort.col !== col || state.sort.dir === 0) {
    return '';
  }
  return state.sort.dir === 1 ? ' ▲' : ' ▼';
}

function handleHeaderSortClick(col) {
  if (state.sort.col !== col) {
    state.sort.col = col;
    state.sort.dir = 1;
  } else if (state.sort.dir === 1) {
    state.sort.dir = -1;
  } else if (state.sort.dir === -1) {
    state.sort.dir = 0;
    state.sort.col = -1;
  } else {
    state.sort.dir = 1;
  }

  renderTable();
}

function handleResizeStart(event, col, th) {
  event.preventDefault();
  event.stopPropagation();

  resizeState = {
    col: col,
    startX: event.clientX,
    startWidth: th.offsetWidth
  };

  document.addEventListener('mousemove', handleResizeMove);
  document.addEventListener('mouseup', handleResizeEnd);
}

function handleResizeMove(event) {
  if (!resizeState) {
    return;
  }

  var delta = event.clientX - resizeState.startX;
  var next = resizeState.startWidth + delta;
  if (next < 60) {
    next = 60;
  }

  state.colWidths[resizeState.col] = next;

  var table = tableWrap.querySelector('table');
  if (!table) {
    return;
  }

  var colEl = table.querySelector('col[data-col="' + resizeState.col + '"]');
  if (colEl) {
    colEl.style.width = String(next) + 'px';
  }
}

function handleResizeEnd() {
  resizeState = null;
  document.removeEventListener('mousemove', handleResizeMove);
  document.removeEventListener('mouseup', handleResizeEnd);
}

function renderTable() {
  tableWrap.innerHTML = '';

  state.rows = normalizeRows(state.rows);
  syncTableMeta();

  var cols = getColCount();
  if (cols === 0) {
    return;
  }

  var visibleIndexes = getVisibleRowIndexes();

  var table = document.createElement('table');

  var colgroup = document.createElement('colgroup');
  var indexCol = document.createElement('col');
  indexCol.style.width = '60px';
  colgroup.appendChild(indexCol);

  for (var c = 0; c < cols; c += 1) {
    var col = document.createElement('col');
    col.setAttribute('data-col', String(c));
    col.style.width = String(state.colWidths[c]) + 'px';
    colgroup.appendChild(col);
  }

  table.appendChild(colgroup);

  var thead = document.createElement('thead');
  var headTr = document.createElement('tr');

  var emptyTh = document.createElement('th');
  emptyTh.textContent = '#';
  headTr.appendChild(emptyTh);

  for (var hc = 0; hc < cols; hc += 1) {
    var th = document.createElement('th');
    th.className = 'head-cell';

    var label = document.createElement('button');
    label.type = 'button';
    label.className = 'sort-btn';
    var title = state.headers[hc] ? state.headers[hc] : columnName(hc);
    label.textContent = title + getSortLabel(hc);
    label.addEventListener('click', (function (colIndex) {
      return function () {
        handleHeaderSortClick(colIndex);
      };
    })(hc));

    var handle = document.createElement('div');
    handle.className = 'resize-handle';
    handle.addEventListener('mousedown', (function (colIndex, thRef) {
      return function (event) {
        handleResizeStart(event, colIndex, thRef);
      };
    })(hc, th));

    th.appendChild(label);
    th.appendChild(handle);
    headTr.appendChild(th);
  }

  thead.appendChild(headTr);

  var filterTr = document.createElement('tr');
  var filterIndex = document.createElement('th');
  filterIndex.textContent = '';
  filterTr.appendChild(filterIndex);

  for (var fc = 0; fc < cols; fc += 1) {
    var filterTh = document.createElement('th');
    var filterInput = document.createElement('input');
    filterInput.className = 'filter-input';
    filterInput.value = state.filters[fc] || '';
    filterInput.placeholder = '필터';
    filterInput.addEventListener('input', (function (colIndex) {
      return function (event) {
        state.filters[colIndex] = event.target.value;
        renderTable();
      };
    })(fc));
    filterTh.appendChild(filterInput);
    filterTr.appendChild(filterTh);
  }

  thead.appendChild(filterTr);
  table.appendChild(thead);

  var tbody = document.createElement('tbody');

  for (var i = 0; i < visibleIndexes.length; i += 1) {
    var sourceRowIndex = visibleIndexes[i];
    var tr = document.createElement('tr');

    var indexTd = document.createElement('th');
    indexTd.textContent = String(sourceRowIndex + 2);
    tr.appendChild(indexTd);

    for (var j = 0; j < cols; j += 1) {
      var td = document.createElement('td');
      var input = document.createElement('input');
      input.value = state.rows[sourceRowIndex][j];
      input.setAttribute('data-row', String(sourceRowIndex));
      input.setAttribute('data-col', String(j));
      input.addEventListener('input', function (event) {
        var row = Number(event.target.getAttribute('data-row'));
        var colIndex = Number(event.target.getAttribute('data-col'));
        if (!isNaN(row) && !isNaN(colIndex) && state.rows[row]) {
          state.rows[row][colIndex] = event.target.value;
          markRowDirty(row);
        }
      });
      td.appendChild(input);
      tr.appendChild(td);
    }

    tbody.appendChild(tr);
  }

  table.appendChild(tbody);
  tableWrap.appendChild(table);
}

async function fetchJson(url, options) {
  var res = await fetch(url, options || {});
  var data = await res.json();
  if (!res.ok) {
    throw new Error(data.error || '요청 실패');
  }
  return data;
}

async function loadFileList() {
  var data = await fetchJson('/api/files');
  fileList.innerHTML = '';

  if (data.items.length === 0) {
    var opt = document.createElement('option');
    opt.value = '';
    opt.textContent = '저장된 문서 없음';
    fileList.appendChild(opt);
    return;
  }

  for (var i = 0; i < data.items.length; i += 1) {
    var item = data.items[i];
    var option = document.createElement('option');
    option.value = item.id;
    option.textContent = item.fileName + ' | ' + item.updatedAt;
    fileList.appendChild(option);
  }
}

function resetTableState(allRows) {
  var split = splitHeaderAndRows(allRows);
  state.headers = split.headers;
  state.rows = split.rows;
  state.sort.col = -1;
  state.sort.dir = 0;
  state.filters = [];
  state.colWidths = [];
  clearDirtyState();
}

uploadBtn.addEventListener('click', async function () {
  setText(uploadStatus, '업로드 중...');
  setText(saveStatus, '');

  try {
    if (!fileInput.files || fileInput.files.length === 0) {
      throw new Error('업로드할 엑셀 파일을 선택하세요.');
    }

    var file = fileInput.files[0];
    var arrayBuffer = await readAsArrayBuffer(file);
    var parsed = parseExcelRows(file, arrayBuffer);

    var data = await fetchJson('/api/upload', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(parsed)
    });

    state.currentId = data.item.id;
    resetTableState(data.item.rows);
    renderTable();
    await loadFileList();
    fileList.value = data.item.id;

    setText(uploadStatus, '업로드 완료: ' + data.item.fileName);
  } catch (err) {
    setText(uploadStatus, '오류: ' + err.message);
  }
});

loadBtn.addEventListener('click', async function () {
  setText(loadStatus, '불러오는 중...');
  setText(saveStatus, '');

  try {
    var id = fileList.value;
    if (!id) {
      throw new Error('불러올 문서를 선택하세요.');
    }

    var data = await fetchJson('/api/files/' + encodeURIComponent(id));
    state.currentId = data.item.id;
    resetTableState(data.item.rows);
    renderTable();

    setText(loadStatus, '불러오기 완료: ' + data.item.fileName);
  } catch (err) {
    setText(loadStatus, '오류: ' + err.message);
  }
});

addRowBtn.addEventListener('click', function () {
  syncTableMeta();

  var cols = getColCount();
  if (cols === 0) {
    state.headers = [''];
    state.headersDirty = true;
    cols = 1;
  }

  var newRow = [];
  for (var c = 0; c < cols; c += 1) {
    newRow.push('');
  }

  state.rows.push(newRow);
  markRowDirty(state.rows.length - 1);
  renderTable();
});

addColBtn.addEventListener('click', function () {
  syncTableMeta();

  if (getColCount() === 0) {
    state.headers = [''];
  } else {
    state.headers.push('');
    for (var r = 0; r < state.rows.length; r += 1) {
      state.rows[r].push('');
      markRowDirty(r);
    }
  }

  state.headersDirty = true;
  renderTable();
});

saveBtn.addEventListener('click', async function () {
  setText(saveStatus, '저장 중...');

  try {
    if (!state.currentId) {
      throw new Error('먼저 문서를 업로드하거나 불러오세요.');
    }

    syncTableMeta();

    var keys = Object.keys(state.dirtyRows);
    var updates = [];
    for (var i = 0; i < keys.length; i += 1) {
      var idx = Number(keys[i]);
      if (!isNaN(idx) && state.rows[idx]) {
        updates.push({ index: idx, row: state.rows[idx] });
      }
    }

    updates.sort(function (a, b) {
      return a.index - b.index;
    });

    if (updates.length === 0 && !state.headersDirty) {
      setText(saveStatus, '변경된 내용이 없습니다.');
      return;
    }

    var data = await fetchJson('/api/files/' + encodeURIComponent(state.currentId) + '/rows', {
      method: 'PUT',
      headers: {
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        headers: state.headers,
        updates: updates
      })
    });

    resetTableState(data.item.rows);
    await loadFileList();
    fileList.value = state.currentId;
    renderTable();

    setText(saveStatus, '저장 완료: ' + data.item.updatedAt + ' (수정 행: ' + updates.length + ')');
  } catch (err) {
    setText(saveStatus, '오류: ' + err.message);
  }
});

loadFileList().catch(function (err) {
  setText(loadStatus, '초기 목록 로드 실패: ' + err.message);
});
