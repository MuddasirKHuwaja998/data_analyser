// =============================================================
// Commesse — Analisi  |  app.js (REWRITTEN)
// Complete client-side Excel analysis with filters & charts
// =============================================================

(() => {
  'use strict';

  // ------ Global State ------
  let allRows = [];        // all parsed rows
  let filteredRows = [];   // rows after filters
  let charts = {};         // Chart.js instances
  let allColumns = [];     // all column names

  // ------ UI Elements ------
  const fileInput = document.getElementById('fileInput');
  const browseBtn = document.getElementById('browseBtn');
  const uploadZone = document.getElementById('uploadZone');
  const uploadFilename = document.getElementById('uploadFilename');
  const loadingOverlay = document.getElementById('loadingOverlay');
  const errorToast = document.getElementById('errorToast');
  const errorMessage = document.getElementById('errorMessage');
  const emptyState = document.getElementById('emptyState');
  const dashboard = document.getElementById('dashboard');
  const filtersSection = document.getElementById('filtersSection');
  const reloadSection = document.getElementById('reloadSection');
  const reloadBtn = document.getElementById('reloadBtn');

  // Initialize hidden state
  loadingOverlay.hidden = true;
  errorToast.hidden = true;

  // ------ Format helpers (Italian) ------
  const fmtNum = new Intl.NumberFormat('it-IT', { maximumFractionDigits: 0 });
  const fmtEur = new Intl.NumberFormat('it-IT', {
    style: 'currency',
    currency: 'EUR',
    minimumFractionDigits: 0,
    maximumFractionDigits: 0
  });
  const fmtDate = new Intl.DateTimeFormat('it-IT', {
    day: '2-digit',
    month: '2-digit',
    year: 'numeric'
  });

  function formatNumber(n) {
    if (n === null || n === undefined || isNaN(n)) return '—';
    return fmtNum.format(Math.round(n));
  }

  function formatCurrency(n) {
    if (n === null || n === undefined || isNaN(n)) return '—';
    return fmtEur.format(n);
  }

  function formatDate(d) {
    if (!d || !(d instanceof Date) || isNaN(d.getTime())) return '—';
    return fmtDate.format(d);
  }

  function toDateInputValue(d) {
    if (!d) return '';
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const dd = String(d.getDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }

  // ------ Error handling ------
  function showError(msg) {
    errorMessage.textContent = msg;
    errorToast.hidden = false;
    setTimeout(() => {
      errorToast.hidden = true;
    }, 6000);
  }

  // ------ File handling ------
  browseBtn.addEventListener('click', () => fileInput.click());

  uploadZone.addEventListener('click', (e) => {
    if (e.target !== browseBtn) fileInput.click();
  });

  reloadBtn.addEventListener('click', () => fileInput.click());

  ['dragenter', 'dragover'].forEach(evt =>
    uploadZone.addEventListener(evt, (e) => {
      e.preventDefault();
      uploadZone.classList.add('dragover');
    })
  );

  ['dragleave', 'drop'].forEach(evt =>
    uploadZone.addEventListener(evt, (e) => {
      e.preventDefault();
      uploadZone.classList.remove('dragover');
    })
  );

  uploadZone.addEventListener('drop', (e) => {
    const file = e.dataTransfer.files[0];
    if (file) processFile(file);
  });

  fileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (file) processFile(file);
  });

  document.getElementById('errorClose').addEventListener('click', () => {
    errorToast.hidden = true;
  });

  // ------ Main file processing ------
  function processFile(file) {
    loadingOverlay.hidden = false;
    const reader = new FileReader();

    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array', cellDates: true });
        
        // Smart sheet detection: find the sheet with most data
        let bestSheetName = workbook.SheetNames[0];
        let maxRows = 0;
        
        for (const sheetName of workbook.SheetNames) {
          const sheet = workbook.Sheets[sheetName];
          const json = XLSX.utils.sheet_to_json(sheet, { defval: null });
          // Count rows that have at least 3 non-empty cells
          const validRows = json.filter(row => 
            Object.values(row).filter(v => v !== null && v !== '').length >= 3
          ).length;
          
          if (validRows > maxRows) {
            maxRows = validRows;
            bestSheetName = sheetName;
          }
        }
        
        console.log(`Auto-selected sheet: "${bestSheetName}" with ${maxRows} valid rows`);
        
        const sheetName = bestSheetName;
        const sheet = workbook.Sheets[sheetName];

        // Convert to JSON
        const json = XLSX.utils.sheet_to_json(sheet, { defval: null });

        if (!json || json.length === 0) {
          throw new Error('File is empty or cannot be read.');
        }

        // Get all column names
        allColumns = Object.keys(json[0]);

        // Parse rows
        allRows = json.map((row, idx) => {
          const parsed = {};
          for (const col of allColumns) {
            let val = row[col];
            
            // Handle dates
            if (val instanceof Date) {
              parsed[col] = val;
            }
            // Handle numbers
            else if (typeof val === 'number') {
              parsed[col] = val;
            }
            // Handle strings that might be numbers
            else if (typeof val === 'string') {
              const trimmed = val.trim();
              if (trimmed === '') {
                parsed[col] = null;
              } else {
                // Try to parse as number (handle Italian format 1.234,56)
                const numStr = trimmed.replace(/\./g, '').replace(',', '.');
                const asNum = parseFloat(numStr);
                parsed[col] = isNaN(asNum) ? val : asNum;
              }
            } else {
              parsed[col] = val;
            }
          }
          return parsed;
        });

        console.log(`Loaded ${allRows.length} rows with ${allColumns.length} columns`);
        console.log('Columns:', allColumns);
        console.log('First row:', allRows[0]);

        // Update UI
        uploadFilename.textContent = file.name;
        emptyState.hidden = true;
        dashboard.hidden = false;
        filtersSection.hidden = false;
        reloadSection.hidden = false;

        // Build filters and render
        buildFilters();
        resetFiltersUI();
        applyFilters();

        loadingOverlay.hidden = true;
      } catch (err) {
        loadingOverlay.hidden = true;
        console.error(err);
        showError('Error reading file: ' + err.message);
      }
    };

    reader.onerror = () => {
      loadingOverlay.hidden = true;
      showError('Cannot read file.');
    };

    reader.readAsArrayBuffer(file);
  }

  // ------ Detect column types ------
  function isDateColumn(col) {
    return allRows.some(r => r[col] instanceof Date);
  }

  function isNumberColumn(col) {
    return allRows.some(r => typeof r[col] === 'number');
  }

  function getDistinctValues(col) {
    const vals = new Set();
    for (const r of allRows) {
      const v = r[col];
      if (v !== null && v !== undefined && v !== '') {
        vals.add(String(v));
      }
    }
    return Array.from(vals).sort();
  }

  function getNumberStats(col) {
    let min = Infinity, max = -Infinity, sum = 0, count = 0;
    for (const r of allRows) {
      const v = r[col];
      if (typeof v === 'number') {
        min = Math.min(min, v);
        max = Math.max(max, v);
        sum += v;
        count++;
      }
    }
    return { min, max, sum, avg: count > 0 ? sum / count : 0, count };
  }

  // ------ Build filter controls ------
  function buildFilters() {
    const filterContainer = filtersSection;
    filterContainer.innerHTML = '<h3 class="sidebar-heading">Filtri per colonna</h3>';

    for (const col of allColumns) {
      if (isDateColumn(col)) {
        // Date range filter
        const wrapper = document.createElement('div');
        wrapper.style.marginTop = '12px';
        wrapper.innerHTML = `
          <label class="field-label">${col}</label>
          <div class="field-row">
            <input type="date" class="input" data-filter-col="${col}" data-filter-type="date-from">
            <span class="field-sep">→</span>
            <input type="date" class="input" data-filter-col="${col}" data-filter-type="date-to">
          </div>
        `;
        filterContainer.appendChild(wrapper);
      } else if (isNumberColumn(col)) {
        // Number range filter
        const stats = getNumberStats(col);
        const wrapper = document.createElement('div');
        wrapper.style.marginTop = '12px';
        wrapper.innerHTML = `
          <label class="field-label">${col} (${formatNumber(stats.min)} – ${formatNumber(stats.max)})</label>
          <div class="field-row">
            <input type="number" class="input" data-filter-col="${col}" data-filter-type="num-from" placeholder="Min">
            <span class="field-sep">→</span>
            <input type="number" class="input" data-filter-col="${col}" data-filter-type="num-to" placeholder="Max">
          </div>
        `;
        filterContainer.appendChild(wrapper);
      } else {
        // Text select filter
        const vals = getDistinctValues(col);
        if (vals.length > 1 && vals.length < 50) {
          const wrapper = document.createElement('div');
          wrapper.style.marginTop = '12px';
          wrapper.innerHTML = `<label class="field-label">${col}</label>`;
          const select = document.createElement('select');
          select.className = 'input';
          select.dataset.filterCol = col;
          select.dataset.filterType = 'text';
          select.innerHTML = `<option value="">Tutti</option>`;
          for (const v of vals) {
            const opt = document.createElement('option');
            opt.value = v;
            opt.textContent = v;
            select.appendChild(opt);
          }
          wrapper.appendChild(select);
          filterContainer.appendChild(wrapper);
        }
      }
    }

    // Reset button
    const btnWrapper = document.createElement('div');
    btnWrapper.style.marginTop = '16px';
    btnWrapper.innerHTML = `<button class="btn btn-ghost" id="resetBtn">Azzera tutti i filtri</button>`;
    filterContainer.appendChild(btnWrapper);

    document.getElementById('resetBtn').addEventListener('click', () => {
      resetFiltersUI();
      applyFilters();
    });

    // Attach listeners to all filter inputs
    document.querySelectorAll('[data-filter-col]').forEach(el => {
      el.addEventListener('change', () => applyFilters());
      el.addEventListener('input', () => applyFilters());
    });
  }

  // ------ Filter UI ------
  function resetFiltersUI() {
    document.querySelectorAll('[data-filter-col]').forEach(el => {
      if (el.tagName === 'SELECT' || el.dataset.filterType === 'text') {
        el.value = '';
      } else {
        el.value = '';
      }
    });
  }

  // ------ Apply filters ------
  function applyFilters() {
    filteredRows = allRows.filter(row => {
      // Check all filter inputs
      const inputs = document.querySelectorAll('[data-filter-col]');
      for (const input of inputs) {
        const col = input.dataset.filterCol;
        const type = input.dataset.filterType;
        const val = input.value;

        if (!val) continue; // Skip empty filters

        const cellVal = row[col];

        if (type === 'date-from') {
          const dateFrom = new Date(val);
          if (cellVal instanceof Date && cellVal < dateFrom) return false;
        } else if (type === 'date-to') {
          const dateTo = new Date(val);
          dateTo.setHours(23, 59, 59, 999);
          if (cellVal instanceof Date && cellVal > dateTo) return false;
        } else if (type === 'num-from') {
          const numFrom = parseFloat(val);
          if (typeof cellVal === 'number' && cellVal < numFrom) return false;
        } else if (type === 'num-to') {
          const numTo = parseFloat(val);
          if (typeof cellVal === 'number' && cellVal > numTo) return false;
        } else if (type === 'text') {
          if (String(cellVal || '').trim() !== val) return false;
        }
      }
      return true;
    });

    console.log(`Filtered to ${filteredRows.length} rows`);
    renderDashboard();
  }

  // ------ Dashboard rendering ------
  function renderDashboard() {
    renderKPIs();
    renderCharts();
    renderTable();
  }

  // ------ KPI cards ------
  function renderKPIs() {
    const dashTitle = document.getElementById('dashTitle');
    const dashSub = document.getElementById('dashSub');

    dashTitle.textContent = 'Analisi Dati Commerciali';

    if (filteredRows.length === 0) {
      dashSub.textContent = 'Nessun dato corrisponde ai filtri selezionati';
      return;
    }

    // Find date range
    let minDate = null, maxDate = null;
    for (const col of allColumns) {
      if (isDateColumn(col)) {
        for (const r of filteredRows) {
          if (r[col] instanceof Date) {
            if (!minDate || r[col] < minDate) minDate = r[col];
            if (!maxDate || r[col] > maxDate) maxDate = r[col];
          }
        }
        break;
      }
    }

    dashSub.textContent = minDate && maxDate
      ? `Periodo: ${formatDate(minDate)} – ${formatDate(maxDate)} | ${formatNumber(filteredRows.length)} record`
      : `${formatNumber(filteredRows.length)} record`;

    // Build KPI cards dynamically
    const kpiGrid = document.querySelector('.kpi-grid');
    kpiGrid.innerHTML = '';

    // Count rows
    const kpiCount = document.createElement('div');
    kpiCount.className = 'kpi-card kpi-primary';
    kpiCount.innerHTML = `
      <span class="kpi-label">Record totali</span>
      <span class="kpi-value">${formatNumber(filteredRows.length)}</span>
      <span class="kpi-foot">nel filtro attuale</span>
    `;
    kpiGrid.appendChild(kpiCount);

    // Create KPI for each numeric column
    for (const col of allColumns) {
      if (isNumberColumn(col)) {
        const stats = getNumberStats(col);
        const sum = filteredRows.reduce((acc, r) => {
          const v = r[col];
          return acc + (typeof v === 'number' ? v : 0);
        }, 0);

        const card = document.createElement('div');
        card.className = 'kpi-card';
        card.innerHTML = `
          <span class="kpi-label">${col}</span>
          <span class="kpi-value">${formatCurrency(sum)}</span>
          <span class="kpi-foot">Totale | Media: ${formatCurrency(sum / filteredRows.length)}</span>
        `;
        kpiGrid.appendChild(card);

        if (kpiGrid.children.length >= 4) break; // Limit to 4 cards
      }
    }
  }

  // ------ Charts ------
  function renderCharts() {
    destroyAllCharts();

    const chartsGrid = document.querySelector('.charts-grid');
    chartsGrid.innerHTML = '';

    // Find a text column for pie chart (e.g., StatoComm, Comune, Consulente)
    const textCols = allColumns.filter(c => !isDateColumn(c) && !isNumberColumn(c));
    const pieCol = textCols.find(c => c.toLowerCase().includes('stato')) ||
                   textCols.find(c => c.toLowerCase().includes('comune')) ||
                   textCols[0];

    if (pieCol) {
      renderPieChart(pieCol, chartsGrid);
    }

    // Find numeric columns for bar chart
    const numCols = allColumns.filter(isNumberColumn);
    if (numCols.length > 0) {
      renderBarChart(numCols[0], chartsGrid);
    }
  }

  function renderPieChart(col, container) {
    const counts = {};
    for (const r of filteredRows) {
      const v = String(r[col] || 'N/A');
      counts[v] = (counts[v] || 0) + 1;
    }

    const sorted = Object.entries(counts)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 10);
    const labels = sorted.map(([k]) => (k.length > 20 ? k.slice(0, 17) + '...' : k));
    const data = sorted.map(([, v]) => v);
    const colors = [
      '#2E7D5B', '#3D6FB4', '#C8923A', '#C45D3E', '#8B92A0',
      '#FF6B6B', '#4ECDC4', '#45B7D1', '#FFA07A', '#98D8C8'
    ];

    const cardHtml = `
      <div class="chart-card">
        <div class="chart-card-head">
          <h2>Distribuzione: ${col}</h2>
          <span class="chart-card-sub">Valori più frequenti</span>
        </div>
        <div class="chart-canvas-wrap chart-canvas-square">
          <canvas id="chartPie"></canvas>
        </div>
      </div>
    `;
    container.innerHTML += cardHtml;

    setTimeout(() => {
      const ctx = document.getElementById('chartPie');
      if (ctx) {
        charts.pie = new Chart(ctx, {
          type: 'doughnut',
          data: {
            labels,
            datasets: [{
              data,
              backgroundColor: colors.slice(0, data.length),
              borderWidth: 3,
              borderColor: '#fff'
            }]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            cutout: '60%',
            plugins: {
              legend: { 
                position: 'bottom', 
                labels: { 
                  font: { size: 14, weight: 'bold' },
                  padding: 15,
                  boxWidth: 16,
                  color: '#1A2332'
                } 
              },
              tooltip: {
                backgroundColor: 'rgba(26,35,50,0.95)',
                titleFont: { size: 14, weight: 'bold' },
                bodyFont: { size: 13 },
                padding: 12,
                borderColor: '#2E7D5B',
                borderWidth: 2,
                callbacks: {
                  label: (ctx) => {
                    const total = data.reduce((a, b) => a + b, 0);
                    const pct = ((ctx.parsed / total) * 100).toFixed(1);
                    return ` ${ctx.label}: ${ctx.parsed} (${pct}%)`;
                  }
                }
              }
            }
          }
        });
      }
    }, 100);
  }

  function renderBarChart(col, container) {
    // Sum by month or by first letter
    const monthly = {};
    for (const r of filteredRows) {
      let key = 'Total';
      if (r['DataIni'] instanceof Date) {
        const d = r['DataIni'];
        key = `${d.getMonth() + 1}/${d.getFullYear()}`;
      }
      const v = r[col];
      if (typeof v === 'number') {
        monthly[key] = (monthly[key] || 0) + v;
      }
    }

    const sorted = Object.entries(monthly).sort();
    const labels = sorted.map(([k]) => k);
    const data = sorted.map(([, v]) => v);

    const cardHtml = `
      <div class="chart-card chart-wide">
        <div class="chart-card-head">
          <h2>Somma: ${col}</h2>
          <span class="chart-card-sub">Per periodo/categoria</span>
        </div>
        <div class="chart-canvas-wrap">
          <canvas id="chartBar"></canvas>
        </div>
      </div>
    `;
    container.innerHTML += cardHtml;

    setTimeout(() => {
      const ctx = document.getElementById('chartBar');
      if (ctx) {
        charts.bar = new Chart(ctx, {
          type: 'bar',
          data: {
            labels,
            datasets: [{
              label: col,
              data,
              backgroundColor: 'rgba(46, 125, 91, 0.75)',
              borderRadius: 4
            }]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              legend: { display: false },
              tooltip: { callbacks: { label: (ctx) => formatCurrency(ctx.parsed.y) } }
            },
            scales: {
              y: { beginAtZero: true, ticks: { callback: (v) => formatCurrency(v) } },
              x: { grid: { display: false } }
            }
          }
        });
      }
    }, 100);
  }

  function destroyAllCharts() {
    for (const key in charts) {
      if (charts[key]) {
        charts[key].destroy();
        delete charts[key];
      }
    }
  }

  // ------ Table rendering ------
  function renderTable() {
    const tableBody = document.getElementById('tableBody');
    tableBody.innerHTML = '';

    if (filteredRows.length === 0) {
      const tr = document.createElement('tr');
      const td = document.createElement('td');
      td.colSpan = 5;
      td.textContent = 'Nessun dato';
      td.style.textAlign = 'center';
      td.style.padding = '20px';
      tr.appendChild(td);
      tableBody.appendChild(tr);
      return;
    }

    // Show first 50 rows
    const toShow = filteredRows.slice(0, 50);
    for (const r of toShow) {
      const tr = document.createElement('tr');
      tr.innerHTML = allColumns.slice(0, 5).map(col => {
        const val = r[col];
        let display = '';
        if (val instanceof Date) {
          display = formatDate(val);
        } else if (typeof val === 'number') {
          display = formatCurrency(val);
        } else {
          display = String(val || '');
        }
        return `<td>${escapeHtml(display.substring(0, 30))}</td>`;
      }).join('');
      tableBody.appendChild(tr);
    }

    const tableInfo = document.getElementById('tableCount');
    if (tableInfo) {
      tableInfo.textContent = `${formatNumber(filteredRows.length)} record` +
        (filteredRows.length > 50 ? ` (mostrando primi 50)` : '');
    }
  }

  function escapeHtml(s) {
    return String(s || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  // ------ Sidebar resize functionality ------
  const sidebar = document.getElementById('sidebar');
  const resizeHandle = document.getElementById('resizeHandle');
  let isResizing = false;
  let startX = 0;
  let startWidth = 0;

  resizeHandle.addEventListener('mousedown', (e) => {
    isResizing = true;
    startX = e.clientX;
    startWidth = sidebar.offsetWidth;
    document.body.style.userSelect = 'none';
    document.body.style.cursor = 'col-resize';
  });

  document.addEventListener('mousemove', (e) => {
    if (!isResizing) return;
    
    const diff = e.clientX - startX;
    const newWidth = startWidth + diff;
    
    // Constrain between min (250px) and max (600px)
    if (newWidth >= 250 && newWidth <= 600) {
      sidebar.style.width = newWidth + 'px';
    }
  });

  document.addEventListener('mouseup', () => {
    if (isResizing) {
      isResizing = false;
      document.body.style.userSelect = 'auto';
      document.body.style.cursor = 'auto';
      // Save width to localStorage for persistence
      localStorage.setItem('sidebarWidth', sidebar.offsetWidth);
    }
  });

  // Load saved sidebar width on page load
  window.addEventListener('load', () => {
    const saved = localStorage.getItem('sidebarWidth');
    if (saved) {
      sidebar.style.width = saved + 'px';
    }
  });

})();