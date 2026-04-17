import streamlit as st
import pandas as pd
import io
import os
import tempfile
import streamlit.components.v1 as components

from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="Hybrid FTA Data Summarizer", layout="wide")

# --- HTML & JAVASCRIPT PAYLOAD ---
HTML_CONTENT = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>FTA Data Summarizer</title>
    <script src="https://cdn.sheetjs.com/xlsx-latest/package/dist/xlsx.full.min.js"></script>
    <style>
        body { 
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif; 
            margin: 0; padding: 0; 
            background: transparent; 
            color: var(--text-color, #31333F); 
        }
        h1 { margin-top: 0; border-bottom: 2px solid var(--border-color, #e5e7eb); padding-bottom: 10px; font-size: 2.2rem; font-weight: 700; }
        .subtitle { margin-bottom: 25px; font-size: 1rem; opacity: 0.8; }
        .section { background: var(--secondary-background-color, #f0f2f6); border: 1px solid var(--border-color, #e5e7eb); border-radius: 8px; padding: 20px; margin-bottom: 20px; }
        .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 15px; margin-bottom: 15px;}
        .flex-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 15px;}
        label { display: block; font-weight: 600; margin-bottom: 5px; font-size: 14px; color: inherit;}
        select, input[type="text"], input[type="file"] { width: 100%; padding: 8px; border: 1px solid var(--border-color, #d1d5db); border-radius: 4px; box-sizing: border-box; background: var(--background-color, #ffffff); color: inherit;}
        button { background: #ff4b4b; color: white; border: none; padding: 10px 20px; border-radius: 4px; cursor: pointer; font-size: 16px; font-weight: 500;}
        button:hover { background: #e03e3e; }
        .btn-green { background: #10b981; font-size: 14px; padding: 6px 12px; }
        .btn-green:hover { background: #059669; }
        table { width: 100%; border-collapse: collapse; margin-top: 15px; font-size: 14px; color: inherit; }
        th, td { border: 1px solid var(--border-color, #e5e7eb); padding: 10px; text-align: left; }
        
        /* Drag and Drop and Sort Styles */
        th { background-color: var(--secondary-background-color, #f3f4f6); font-weight: 600; position: relative; cursor: grab; user-select: none; transition: background-color 0.2s;}
        th:active { cursor: grabbing; }
        th:hover { background-color: var(--border-color, #e5e7eb); }
        th.dragging { opacity: 0.5; background-color: var(--border-color, #d1d5db); }
        th.over { border-left: 3px dashed #3b82f6; border-right: 3px dashed #3b82f6; }
        
        .hidden { display: none !important; }
        .info { background: rgba(59, 130, 246, 0.1); color: #3b82f6; padding: 10px; border-radius: 4px; border-left: 4px solid #3b82f6; margin-bottom: 15px;}
        
        /* Tooltip Styles */
        .tooltip {
            position: relative;
            display: inline-block;
            cursor: help;
            margin-left: 6px;
            color: #3b82f6;
            font-weight: bold;
            font-size: 16px;
        }
        .tooltip .tooltiptext {
            visibility: hidden;
            width: 240px;
            background-color: #333;
            color: #fff;
            text-align: left;
            border-radius: 6px;
            padding: 10px;
            position: absolute;
            z-index: 100;
            bottom: 125%;
            left: 50%;
            margin-left: -120px;
            opacity: 0;
            transition: opacity 0.3s;
            font-size: 12px;
            font-weight: normal;
            box-shadow: 0 4px 6px rgba(0,0,0,0.1);
            line-height: 1.4;
        }
        .tooltip:hover .tooltiptext {
            visibility: visible;
            opacity: 1;
        }
        .sort-icon { font-size: 12px; margin-left: 4px; color: #888; }
        
        /* Collapsible Raw Preview Styles */
        details > summary { font-weight: 600; cursor: pointer; font-size: 16px; color: #3b82f6; user-select: none; }
        .raw-table-container { max-height: 350px; overflow-y: auto; overflow-x: auto; margin-top: 15px; border: 1px solid var(--border-color, #e5e7eb); border-radius: 4px; }
        #rawTable { margin-top: 0; white-space: nowrap; }
        #rawTable th { position: sticky; top: 0; z-index: 2; cursor: default; }

        @media (prefers-color-scheme: dark) {
            body { color: #FAFAFA; }
            h1 { border-color: #333; }
            .section { background: #262730; border-color: #333; }
            select, input[type="text"], input[type="file"] { background: #0E1117; border-color: #333; color: #FAFAFA; }
            th, td { border-color: #333; }
            th { background-color: #262730; }
            th:hover { background-color: #333333; }
            .info { background: rgba(59, 130, 246, 0.15); color: #60a5fa; border-left-color: #60a5fa; }
            .tooltip .tooltiptext { background-color: #444; color: #eee; }
            .raw-table-container { border-color: #333; }
        }
    </style>
</head>
<body>

    <h1>📊 FTA Data Summarizer</h1>
    <p class="subtitle">Calculation & UI rendered in fast HTML/JS. Advanced formula Excel Export handled by Python.</p>

    <div class="section">
        <h3>1. Upload Excel or CSV file</h3>
        <input type="file" id="fileUpload" accept=".csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel">
    </div>

    <!-- RAW PREVIEW SECTION -->
    <div class="section hidden" id="rawPreviewSection">
        <details>
            <summary>👀 Preview Raw Dataset</summary>
            <div class="raw-table-container">
                <table id="rawTable">
                    <thead></thead>
                    <tbody></tbody>
                </table>
            </div>
        </details>
    </div>

    <div class="section hidden" id="mappingSection">
        <h3>2. Map Your Columns</h3>
        <div class="grid">
            <div>
                <label>Select 'Plant' Column</label>
                <select id="plantCol"></select>
            </div>
            <div>
                <label>Select 'FTA Savings' Column</label>
                <select id="savingsCol"></select>
            </div>
            <div>
                <label>Select 'FTA Potential' Column</label>
                <select id="potentialCol"></select>
            </div>
            <div>
                <label>Select 'Date' Column (Optional)</label>
                <select id="dateCol"></select>
            </div>
        </div>
        <button id="processBtn">Process Data & Prepare Summary</button>
    </div>

    <div class="section hidden" id="summarySection">
        <div class="flex-header">
            <h3 style="margin: 0;">3. Interactive Summary Preview</h3>
            <button id="downloadCsvBtn" class="btn-green hidden">Download as CSV 📥</button>
        </div>
        <div class="grid" id="filterGrid">
            <div>
                <label>Filter Preview by Year</label>
                <select id="yearFilter"><option value="All">All</option></select>
            </div>
            <div>
                <label>Filter Preview by Month</label>
                <select id="monthFilter"><option value="All">All</option></select>
            </div>
            <div>
                <label>Search Table (Any Element)</label>
                <input type="text" id="globalSearch" placeholder="Type to filter rows...">
            </div>
        </div>
        
        <table id="summaryTable">
            <thead></thead>
            <tbody></tbody>
            <tfoot></tfoot>
        </table>

        <h3 style="margin-top: 30px;">4. Export Excel Workbook via Python</h3>
        <div class="info">Clicking this will send the calculations to the Python backend to apply openpyxl templates and SUMIFS formulas! Note: Python export mirrors your dynamically ordered columns, but exports all unfiltered data rows.</div>
        <button id="exportBtn">Send Data to Python Backend 🐍</button>
    </div>

    <script>
        function sendMessageToStreamlitClient(type, data) {
            const outData = Object.assign({ isStreamlitMessage: true, type: type }, data);
            window.parent.postMessage(outData, "*");
        }
        function initStreamlit() { sendMessageToStreamlitClient("streamlit:componentReady", {apiVersion: 1}); }
        function setComponentValue(value) { sendMessageToStreamlitClient("streamlit:setComponentValue", {value: value}); }
        
        const resizeObserver = new ResizeObserver(() => {
            sendMessageToStreamlitClient("streamlit:setFrameHeight", {height: document.documentElement.scrollHeight + 10});
        });
        resizeObserver.observe(document.body);
        initStreamlit();

        let rawData = [];
        let calcData = [];
        let headers = [];
        let currentMappings = {};
        
        // Sorting and Column State
        let sortCol = 'Plant';
        let sortAsc = true;
        let isDragging = false;
        let dragSrcCol = null;

        // Dynamic Column Order State
        let columnOrder = ['Plant', 'GenEligible', 'Eligible', 'NotEligible', 'Potential'];
        const colConfig = {
            'Plant': { title: 'Plant', tooltip: '' },
            'GenEligible': { title: 'FTA General Eligibility', tooltip: 'Includes:<br>• FTA Missed<br>• FTA Not Eligible<br>• FTA Potential<br>• New<br>• Sustained' },
            'Eligible': { title: 'FTA Eligible', tooltip: 'Includes:<br>• FTA Missed<br>• New<br>• Sustained' },
            'NotEligible': { title: 'FTA Not Eligible', tooltip: 'Includes:<br>• FTA Not Eligible' },
            'Potential': { title: 'FTA Potential', tooltip: 'Includes:<br>• FTA Potential' }
        };

        const monthNames = ["", "January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
        
        const categoryMap = {
            'fta missed': 'missed',
            'fta not eligible': 'not_eligible',
            'fta potential': 'potential',
            'new': 'new_sustained',
            'sustained': 'new_sustained'
        };

        const formatNum = (num) => {
            return num.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        };

        document.getElementById('fileUpload').addEventListener('change', function(e) {
            const file = e.target.files[0];
            if (!file) return;
            const reader = new FileReader();
            reader.onload = function(event) {
                const data = new Uint8Array(event.target.result);
                const workbook = XLSX.read(data, {type: 'array', cellDates: true});
                const worksheet = workbook.Sheets[workbook.SheetNames[0]];
                rawData = XLSX.utils.sheet_to_json(worksheet, {defval: ""});
                if (rawData.length > 0) {
                    headers = Object.keys(rawData[0]);
                    
                    // Render Raw Dataset Preview
                    renderRawPreview();
                    
                    populateDropdowns();
                    document.getElementById('rawPreviewSection').classList.remove('hidden');
                    document.getElementById('mappingSection').classList.remove('hidden');
                }
            };
            reader.readAsArrayBuffer(file);
        });

        function renderRawPreview() {
            const thead = document.querySelector('#rawTable thead');
            const tbody = document.querySelector('#rawTable tbody');
            thead.innerHTML = '';
            tbody.innerHTML = '';

            // Generate Headers
            const trHead = document.createElement('tr');
            headers.forEach(h => {
                const th = document.createElement('th');
                th.textContent = h;
                trHead.appendChild(th);
            });
            thead.appendChild(trHead);

            // Generate Rows
            rawData.forEach(row => {
                const tr = document.createElement('tr');
                headers.forEach(h => {
                    const td = document.createElement('td');
                    // Safely handle missing values or dates
                    let cellVal = row[h];
                    if (cellVal instanceof Date) {
                        td.textContent = cellVal.toLocaleDateString();
                    } else {
                        td.textContent = cellVal !== undefined ? cellVal : '';
                    }
                    tr.appendChild(td);
                });
                tbody.appendChild(tr);
            });
        }

        function populateDropdowns() {
            const selects = ['plantCol', 'savingsCol', 'potentialCol', 'dateCol'];
            selects.forEach(id => {
                const el = document.getElementById(id);
                el.innerHTML = ''; 
                if(id === 'dateCol') el.innerHTML = '<option value="None">None</option>';
                headers.forEach(header => {
                    const opt = document.createElement('option');
                    opt.value = header; opt.textContent = header; el.appendChild(opt);
                });
            });
            if (headers.length > 2) document.getElementById('plantCol').value = headers[2];
            if (headers.length > 4) document.getElementById('dateCol').value = headers[4];
            if (headers.length > 108) document.getElementById('savingsCol').value = headers[108];
            if (headers.length > 109) document.getElementById('potentialCol').value = headers[109];
        }

        document.getElementById('processBtn').addEventListener('click', function() {
            currentMappings = {
                plant: document.getElementById('plantCol').value,
                savings: document.getElementById('savingsCol').value,
                potential: document.getElementById('potentialCol').value,
                date: document.getElementById('dateCol').value
            };

            calcData = [];
            let years = new Set();

            rawData.forEach(row => {
                let savingsStr = String(row[currentMappings.savings] || "0").replace(/[\\$,]/g, '');
                let savings = parseFloat(savingsStr);
                if (isNaN(savings)) savings = 0.0;

                let potRaw = String(row[currentMappings.potential] || "").toLowerCase().trim();
                let ftaBucket = categoryMap[potRaw] || 'other';

                let calcElig = (ftaBucket === 'missed' || ftaBucket === 'new_sustained') ? savings : 0.0;
                let calcNotElig = (ftaBucket === 'not_eligible') ? savings : 0.0;
                let calcPot = (ftaBucket === 'potential') ? savings : 0.0;
                let calcGenElig = calcElig + calcNotElig + calcPot;

                let calcYear = "(Blank)";
                let calcMonth = "(Blank)";
                if (currentMappings.date !== "None" && row[currentMappings.date]) {
                    let d = new Date(row[currentMappings.date]);
                    if (!isNaN(d.getTime())) {
                        calcYear = d.getFullYear().toString();
                        calcMonth = monthNames[d.getMonth() + 1];
                    }
                }

                if(calcYear !== "(Blank)") years.add(calcYear);

                calcData.push({
                    Plant: row[currentMappings.plant],
                    Eligible: calcElig,
                    NotEligible: calcNotElig,
                    Potential: calcPot,
                    GenEligible: calcGenElig,
                    Year: calcYear,
                    Month: calcMonth,
                    RawRow: row 
                });
            });

            if (currentMappings.date !== "None") {
                document.getElementById('filterGrid').classList.remove('hidden');
                updateFilterSelect('yearFilter', Array.from(years).sort());
                updateMonthDropdown(); 
            } else {
                document.getElementById('filterGrid').classList.remove('hidden');
                document.getElementById('yearFilter').parentElement.classList.add('hidden');
                document.getElementById('monthFilter').parentElement.classList.add('hidden');
            }

            document.getElementById('summarySection').classList.remove('hidden');
            document.getElementById('downloadCsvBtn').classList.remove('hidden');
            renderTable();
        });

        function updateFilterSelect(id, values) {
            const el = document.getElementById(id);
            const currentVal = el.value;
            el.innerHTML = '<option value="All">All</option>';
            values.forEach(v => {
                const opt = document.createElement('option');
                opt.value = v; opt.textContent = v; el.appendChild(opt);
            });
            if (values.includes(currentVal)) el.value = currentVal;
        }

        function updateMonthDropdown() {
            const selectedYear = document.getElementById('yearFilter').value;
            let availableMonths = new Set();
            calcData.forEach(d => {
                if (selectedYear === "All" || d.Year === selectedYear) {
                    if (d.Month !== "(Blank)") availableMonths.add(d.Month);
                }
            });
            const sortedMonths = Array.from(availableMonths).sort((a, b) => {
                return monthNames.indexOf(a) - monthNames.indexOf(b);
            });
            updateFilterSelect('monthFilter', sortedMonths);
        }

        document.getElementById('yearFilter').addEventListener('change', function() {
            updateMonthDropdown();
            renderTable();
        });

        document.getElementById('monthFilter').addEventListener('change', renderTable);
        document.getElementById('globalSearch').addEventListener('input', renderTable);

        // Sorting trigger
        function setSort(col) {
            if (sortCol === col) sortAsc = !sortAsc;
            else { sortCol = col; sortAsc = true; }
            renderTable();
        }

        // --- Drag and Drop Handlers ---
        function handleDragStart(e) {
            isDragging = true;
            dragSrcCol = this.dataset.colId;
            e.dataTransfer.effectAllowed = 'move';
            e.dataTransfer.setData('text/plain', dragSrcCol);
            this.classList.add('dragging');
        }
        function handleDragOver(e) {
            if (e.preventDefault) e.preventDefault();
            e.dataTransfer.dropEffect = 'move';
            return false;
        }
        function handleDragEnter(e) { this.classList.add('over'); }
        function handleDragLeave(e) { this.classList.remove('over'); }
        function handleDrop(e) {
            if (e.stopPropagation) e.stopPropagation();
            const dragDestCol = this.dataset.colId;
            if (dragSrcCol !== dragDestCol) {
                const fromIndex = columnOrder.indexOf(dragSrcCol);
                const toIndex = columnOrder.indexOf(dragDestCol);
                columnOrder.splice(fromIndex, 1);
                columnOrder.splice(toIndex, 0, dragSrcCol);
                renderTable(); 
            }
            return false;
        }
        function handleDragEnd(e) {
            this.classList.remove('dragging');
            document.querySelectorAll('th').forEach(th => th.classList.remove('over'));
            setTimeout(() => { isDragging = false; }, 50);
        }

        function renderTable() {
            const yFilter = document.getElementById('yearFilter').value;
            const mFilter = document.getElementById('monthFilter').value;
            const searchFilter = document.getElementById('globalSearch').value.toLowerCase();

            let filtered = calcData;
            if (currentMappings.date !== "None") {
                if (yFilter !== "All") filtered = filtered.filter(d => d.Year === yFilter);
                if (mFilter !== "All") filtered = filtered.filter(d => d.Month === mFilter);
            }

            // Group by Plant
            let summaryMap = {};
            filtered.forEach(d => {
                let p = d.Plant || "(Blank)";
                if (!summaryMap[p]) { summaryMap[p] = { GenEligible: 0, Eligible: 0, NotEligible: 0, Potential: 0 }; }
                summaryMap[p].GenEligible += d.GenEligible;
                summaryMap[p].Eligible += d.Eligible;
                summaryMap[p].NotEligible += d.NotEligible;
                summaryMap[p].Potential += d.Potential;
            });

            // Prepare array structure
            let tableData = Object.keys(summaryMap).map(plant => {
                return {
                    Plant: plant,
                    GenEligible: summaryMap[plant].GenEligible,
                    Eligible: summaryMap[plant].Eligible,
                    NotEligible: summaryMap[plant].NotEligible,
                    Potential: summaryMap[plant].Potential
                };
            });

            // Global Text Search dynamically checks against active columns and formatted outputs
            if (searchFilter) {
                const cleanSearchFilter = searchFilter.replace(/,/g, '');
                tableData = tableData.filter(row => {
                    return columnOrder.some(colId => {
                        let val = colId === 'Plant' ? row[colId] : formatNum(row[colId]);
                        let strVal = String(val).toLowerCase();
                        let cleanStrVal = strVal.replace(/,/g, '');
                        return strVal.includes(searchFilter) || cleanStrVal.includes(cleanSearchFilter);
                    });
                });
            }

            // Apply Sorting
            tableData.sort((a, b) => {
                let valA = a[sortCol]; let valB = b[sortCol];
                if (typeof valA === 'string') { valA = valA.toLowerCase(); valB = valB.toLowerCase(); }
                if (valA < valB) return sortAsc ? -1 : 1;
                if (valA > valB) return sortAsc ? 1 : -1;
                return 0;
            });

            // 1. Build Thead
            const thead = document.querySelector('#summaryTable thead');
            thead.innerHTML = '';
            const trHead = document.createElement('tr');
            
            columnOrder.forEach(colId => {
                const th = document.createElement('th');
                th.draggable = true;
                th.dataset.colId = colId;
                
                let html = colConfig[colId].title;
                if (sortCol === colId) {
                    html += ` <span class="sort-icon" style="color:#3b82f6;">${sortAsc ? '▲' : '▼'}</span>`;
                } else {
                    html += ` <span class="sort-icon"></span>`;
                }
                if (colConfig[colId].tooltip) {
                    html += ` <span class="tooltip">ⓘ<span class="tooltiptext">${colConfig[colId].tooltip}</span></span>`;
                }
                th.innerHTML = html;

                // Drag/Sort Binding
                th.addEventListener('dragstart', handleDragStart);
                th.addEventListener('dragover', handleDragOver);
                th.addEventListener('dragenter', handleDragEnter);
                th.addEventListener('dragleave', handleDragLeave);
                th.addEventListener('drop', handleDrop);
                th.addEventListener('dragend', handleDragEnd);
                
                th.addEventListener('click', (e) => {
                    if (isDragging || e.target.closest('.tooltip')) return;
                    setSort(colId);
                });
                trHead.appendChild(th);
            });
            thead.appendChild(trHead);

            // 2. Build Tbody
            const tbody = document.querySelector('#summaryTable tbody');
            tbody.innerHTML = '';
            let totals = { GenEligible: 0, Eligible: 0, NotEligible: 0, Potential: 0 };
            
            tableData.forEach(r => {
                totals.GenEligible += r.GenEligible; 
                totals.Eligible += r.Eligible;
                totals.NotEligible += r.NotEligible; 
                totals.Potential += r.Potential;
                
                const tr = document.createElement('tr');
                columnOrder.forEach(colId => {
                    const td = document.createElement('td');
                    td.innerText = colId === 'Plant' ? r[colId] : formatNum(r[colId]);
                    tr.appendChild(td);
                });
                tbody.appendChild(tr);
            });

            // 3. Build Tfoot
            const tfoot = document.querySelector('#summaryTable tfoot');
            tfoot.innerHTML = '';
            const trFoot = document.createElement('tr');
            trFoot.style.fontWeight = "bold";
            columnOrder.forEach(colId => {
                const td = document.createElement('td');
                td.innerText = colId === 'Plant' ? 'Total (Filtered)' : formatNum(totals[colId]);
                trFoot.appendChild(td);
            });
            tfoot.appendChild(trFoot);
        }

        // --- Easy CSV Download Generation ---
        document.getElementById('downloadCsvBtn').addEventListener('click', function() {
            let csv = [];
            let rows = document.querySelectorAll("#summaryTable tr");
            
            for (let i = 0; i < rows.length; i++) {
                let row = [], cols = rows[i].querySelectorAll("td, th");
                for (let j = 0; j < cols.length; j++) {
                    // Clone node to safely remove tooltips and sort icons from raw text
                    let clone = cols[j].cloneNode(true);
                    clone.querySelectorAll('.tooltip, .sort-icon').forEach(el => el.remove());
                    let text = clone.innerText.trim();
                    row.push('"' + text.replace(/"/g, '""') + '"');
                }
                csv.push(row.join(","));
            }
            
            let csvFile = new Blob([csv.join("\\n")], {type: "text/csv;charset=utf-8;"});
            let downloadLink = document.createElement("a");
            downloadLink.download = "FTA_Summary_Preview.csv";
            downloadLink.href = window.URL.createObjectURL(csvFile);
            downloadLink.style.display = "none";
            document.body.appendChild(downloadLink);
            downloadLink.click();
            document.body.removeChild(downloadLink);
        });

        // Backend Transfer
        document.getElementById('exportBtn').addEventListener('click', function() {
            const payload = { 
                calcData: calcData, 
                mappings: currentMappings,
                columnOrder: columnOrder // Passing dynamic column order back to Python!
            };
            setComponentValue(payload);
            this.innerText = "Data Transferred! Scroll down to download.";
            this.style.background = "#10b981";
        });
    </script>
</body>
</html>
"""

# Hosting the component
@st.cache_resource
def get_html_component():
    temp_dir = tempfile.mkdtemp()
    with open(os.path.join(temp_dir, "index.html"), "w", encoding="utf-8") as f:
        f.write(HTML_CONTENT)
    return components.declare_component("fta_html_calc", path=temp_dir)

fta_component = get_html_component()
payload = fta_component(key="fta_comp")

# Python Excel Export Logic
if payload:
    calcData = payload.get('calcData', [])
    mappings = payload.get('mappings', {})
    js_column_order = payload.get('columnOrder', ['Plant', 'GenEligible', 'Eligible', 'NotEligible', 'Potential'])
    
    if not calcData:
        st.warning("No data was processed.")
    else:
        with st.spinner("Applying openpyxl formatting to match UI column order..."):
            date_col = mappings.get('date', 'None')
            has_dates = date_col != 'None'
            
            df_calc = pd.DataFrame(calcData)
            df_calc = df_calc.rename(columns={
                'Plant': 'Calc_Plant',
                'Eligible': 'Calc_Elig',
                'NotEligible': 'Calc_Not_Elig',
                'Potential': 'Calc_Pot',
                'GenEligible': 'Calc_Gen_Elig',
                'Year': 'Calc_Year',
                'Month': 'Calc_Month'
            })
            
            raw_rows = [row['RawRow'] for row in calcData]
            df_export = pd.DataFrame(raw_rows)
            
            export_cols = []
            if has_dates:
                export_cols.append(date_col)
                df_export[date_col] = pd.to_datetime(df_export[date_col], errors='coerce')
                if df_export[date_col].dt.tz is not None:
                    df_export[date_col] = df_export[date_col].dt.tz_localize(None)

            export_cols.extend([mappings['plant'], mappings['savings'], mappings['potential']])
            df_export = df_export.reindex(columns=export_cols)

            excel_buffer = io.BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                df_export.to_excel(writer, index=False, sheet_name='Data')
                df_calc.to_excel(writer, index=False, sheet_name='CalcData')
                
                workbook = writer.book
                ws_data = writer.sheets['Data']
                ws_calc = writer.sheets['CalcData']
                ws_calc.sheet_state = 'hidden' 
                
                ws_summary = workbook.create_sheet('Summary', index=0)
                
                # Setup Column Mappings based on Drag and Drop Order
                headers_map = {
                    'Plant': 'Plant',
                    'GenEligible': 'FTA General Eligibility',
                    'Eligible': 'FTA Eligible',
                    'NotEligible': 'FTA Not Eligible',
                    'Potential': 'FTA Potential'
                }
                
                calc_col_map = {
                    'GenEligible': get_column_letter(df_calc.columns.get_loc('Calc_Gen_Elig') + 1),
                    'Eligible': get_column_letter(df_calc.columns.get_loc('Calc_Elig') + 1),
                    'NotEligible': get_column_letter(df_calc.columns.get_loc('Calc_Not_Elig') + 1),
                    'Potential': get_column_letter(df_calc.columns.get_loc('Calc_Pot') + 1),
                    'Plant': get_column_letter(df_calc.columns.get_loc('Calc_Plant') + 1)
                }
                
                calc_plant_col = calc_col_map['Plant']
                summary_plant_col_letter = get_column_letter(js_column_order.index('Plant') + 1)
                
                if has_dates:
                    col_year = get_column_letter(df_calc.columns.get_loc('Calc_Year') + 1)
                    col_month = get_column_letter(df_calc.columns.get_loc('Calc_Month') + 1)
                    years = ['All'] + [str(y) for y in sorted(df_calc['Calc_Year'].unique().tolist()) if str(y) not in ['nan', '(Blank)']]
                    months = ['All'] + ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
                else:
                    col_year = col_month = None

                current_row = 1
                if has_dates:
                    ws_summary[f'A{current_row}'] = "Master Filter - Year:"
                    ws_summary[f'A{current_row}'].font = Font(bold=True)
                    dv_year = DataValidation(type="list", formula1=f'"{",".join(years)}"', allow_blank=False)
                    ws_summary.add_data_validation(dv_year)
                    dv_year.add(f'B{current_row}')
                    ws_summary[f'B{current_row}'] = 'All'
                    ws_summary[f'B{current_row}'].fill = PatternFill(start_color="FFFFE0", end_color="FFFFE0", fill_type="solid")
                    current_row += 1

                    ws_summary[f'A{current_row}'] = "Master Filter - Month:"
                    ws_summary[f'A{current_row}'].font = Font(bold=True)
                    dv_month = DataValidation(type="list", formula1=f'"{",".join(months)}"', allow_blank=False)
                    ws_summary.add_data_validation(dv_month)
                    dv_month.add(f'B{current_row}')
                    ws_summary[f'B{current_row}'] = 'All'
                    ws_summary[f'B{current_row}'].fill = PatternFill(start_color="FFFFE0", end_color="FFFFE0", fill_type="solid")
                    current_row += 2 

                # Write Dynamically Sorted Headers
                for col_num, col_id in enumerate(js_column_order, 1):
                    ws_summary.cell(row=current_row, column=col_num, value=headers_map[col_id])
                
                header_row = current_row
                current_row += 1
                unique_plants = sorted(df_calc['Calc_Plant'].dropna().unique().tolist())
                
                # Write rows and dynamically targeted SUMIFS formula based on JS Array index
                for plant in unique_plants:
                    ws_summary.cell(row=current_row, column=js_column_order.index('Plant') + 1, value=plant)
                    
                    for col_num, col_id in enumerate(js_column_order, 1):
                        if col_id == 'Plant': continue
                        
                        calc_letter = calc_col_map[col_id]
                        base = f"SUMIFS(CalcData!{calc_letter}:{calc_letter}, CalcData!{calc_plant_col}:{calc_plant_col}, ${summary_plant_col_letter}{current_row})"
                        
                        if not has_dates: 
                            formula = f"={base}"
                        else:
                            cond_year = f"CalcData!{col_year}:{col_year}, $B$1"
                            cond_month = f"CalcData!{col_month}:{col_month}, $B$2"
                            formula = (f'=IF(AND($B$1="All", $B$2="All"), {base}, '
                                    f'IF($B$1="All", SUMIFS(CalcData!{calc_letter}:{calc_letter}, CalcData!{calc_plant_col}:{calc_plant_col}, ${summary_plant_col_letter}{current_row}, {cond_month}), '
                                    f'IF($B$2="All", SUMIFS(CalcData!{calc_letter}:{calc_letter}, CalcData!{calc_plant_col}:{calc_plant_col}, ${summary_plant_col_letter}{current_row}, {cond_year}), '
                                    f'SUMIFS(CalcData!{calc_letter}:{calc_letter}, CalcData!{calc_plant_col}:{calc_plant_col}, ${summary_plant_col_letter}{current_row}, {cond_year}, {cond_month}))))')

                        ws_summary.cell(row=current_row, column=col_num, value=formula)
                    current_row += 1

                # Calculate Totals 
                total_row = current_row
                ws_summary.cell(row=total_row, column=js_column_order.index('Plant') + 1, value="Total")
                ws_summary.cell(row=total_row, column=js_column_order.index('Plant') + 1).font = Font(bold=True)
                
                for col_num, col_id in enumerate(js_column_order, 1):
                    if col_id == 'Plant': continue
                    col_letter = get_column_letter(col_num)
                    formula = f"=SUM({col_letter}{header_row + 1}:{col_letter}{total_row - 1})"
                    ws_summary.cell(row=total_row, column=col_num, value=formula)
                    ws_summary.cell(row=total_row, column=col_num).font = Font(bold=True)

                # Format Datatables
                max_row_data = len(df_export) + 1
                if len(df_export.columns) > 0 and max_row_data > 1:
                    tab_data = Table(displayName="RawDataTable", ref=f"A1:{get_column_letter(len(df_export.columns))}{max_row_data}")
                    tab_data.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
                    ws_data.add_table(tab_data)
                
                if has_dates and max_row_data > 1:
                    for r in range(2, max_row_data + 1):
                        ws_data.cell(row=r, column=1).number_format = 'mm-dd-yyyy'
                        
                tab_sum = Table(displayName="SummaryDataTable", ref=f"A{header_row}:{get_column_letter(len(js_column_order))}{total_row - 1}")
                tab_sum.tableStyleInfo = TableStyleInfo(name="TableStyleMedium14", showRowStripes=True)
                ws_summary.add_table(tab_sum)
                
                # Apply customized column widths depending on what element was dragged where
                for col_num, col_id in enumerate(js_column_order, 1):
                    col_letter = get_column_letter(col_num)
                    ws_summary.column_dimensions[col_letter].width = 30 if col_id == 'Plant' else 25
                    if col_id != 'Plant':
                        for r in range(header_row + 1, total_row + 1):
                            ws_summary.cell(row=r, column=col_num).number_format = '#,##0.00'

        st.success("✅ Workbook Generated by Python Backend!")
        st.download_button(
            label="Download Excel Workbook 📊",
            data=excel_buffer.getvalue(),
            file_name="fta_structured_summary.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )