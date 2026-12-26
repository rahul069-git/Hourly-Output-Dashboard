const SUPABASE_URL = "https://lwggwlwkhoyqvgullkjq.supabase.co";
const SUPABASE_ANON_KEY = "sb_publishable_00t0tenjKd9V4yS-HtgW9g_CK1LoCai";

let supabaseClient = null;
try {
    if (window.supabase) {
        supabaseClient = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);
    }
} catch (e) {
    console.error("Supabase init error:", e);
}

let productionData = [];
let adjustmentMap = {}; 
let processMasterMap = {};

let dailyChartInstance = null;
let hourlyChartInstance = null;
const SHIFT_HOURS = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 0, 1, 2, 3, 4, 5, 6];

function cleanProcessName(rawProc) {
    if (!rawProc) return "";
    const trimmed = String(rawProc).trim();
    const key = trimmed.toLowerCase();
    
    if (processMasterMap[key]) {
        return processMasterMap[key];
    }
    
    return trimmed.replace(/\s*[\[\(][RAra][\]\)]\s*/g, ' ').replace(/\s+/g, ' ').trim();
}

function parseFileToRows(file, callback) {
    const fileName = file.name.toLowerCase();
    if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls')) {
        const reader = new FileReader();
        reader.onload = function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array', cellDates: false });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, raw: true, defval: '' });
                callback(rows);
            } catch (err) {
                alert("Excel file read error: " + err.message);
            }
        };
        reader.readAsArrayBuffer(file);
    } else {
        Papa.parse(file, {
            complete: (res) => callback(res.data),
            error: (err) => alert("CSV read error: " + err.message)
        });
    }
}

window.addEventListener('DOMContentLoaded', async () => {
    await loadFromCloud();

    document.getElementById('prodFileInput').addEventListener('change', (e) => {
        if (e.target.files[0]) {
            updateStatus("⏳ Processing Procedure Tracker...");
            parseFileToRows(e.target.files[0], (rows) => handleProductionUpload(rows));
            e.target.value = '';
        }
    });

    document.getElementById('adjFileInput').addEventListener('change', (e) => {
        if (e.target.files[0]) {
            updateStatus("⏳ Processing Adjustments Summary...");
            parseFileToRows(e.target.files[0], (rows) => handleAdjustmentsUpload(rows));
            e.target.value = '';
        }
    });

    document.getElementById('masterFileInput').addEventListener('change', (e) => {
        if (e.target.files[0]) {
            updateStatus("⏳ Processing XLOOKUP Master File...");
            parseFileToRows(e.target.files[0], (rows) => handleMasterUpload(rows));
            e.target.value = '';
        }
    });

    document.getElementById('clearDataBtn').addEventListener('click', async () => {
        if (confirm("Kya aap sach mein cloud aur local se saara data reset karna chahte hain?")) {
            productionData = [];
            adjustmentMap = {};
            processMasterMap = {};
            localStorage.removeItem('leixir_prod');
            localStorage.removeItem('leixir_adj');
            localStorage.removeItem('leixir_master');
            
            if (supabaseClient) {
                await supabaseClient.from('leixir_lab_store').upsert([
                    { id: 'production', payload: [] },
                    { id: 'adjustments', payload: {} },
                    { id: 'master', payload: {} }
                ]);
            }
            refreshFiltersAndUI();
            updateStatus("✅ All Data Cleared!");
        }
    });

    ['dateFilter', 'deptFilter', 'processFilter', 'searchInput'].forEach(id => {
        document.getElementById(id).addEventListener('input', updateDashboard);
    });
});

function updateStatus(msg) {
    document.getElementById('syncStatus').textContent = msg;
}

async function loadFromCloud() {
    try {
        const localProd = localStorage.getItem('leixir_prod');
        const localAdj = localStorage.getItem('leixir_adj');
        const localMaster = localStorage.getItem('leixir_master');
        if (localProd) productionData = JSON.parse(localProd);
        if (localAdj) adjustmentMap = JSON.parse(localAdj);
        if (localMaster) processMasterMap = JSON.parse(localMaster);
        if (productionData.length > 0) refreshFiltersAndUI();
    } catch (e) {}

    if (!supabaseClient) {
        updateStatus("⚠️ Offline Mode (Supabase library not loaded)");
        return;
    }

    try {
        const { data, error } = await supabaseClient
            .from('leixir_lab_store')
            .select('id, payload');

        if (error) throw error;

        if (data && data.length > 0) {
            data.forEach(row => {
                if (row.id === 'production' && Array.isArray(row.payload)) productionData = row.payload;
                if (row.id === 'adjustments' && row.payload) adjustmentMap = row.payload;
                if (row.id === 'master' && row.payload) processMasterMap = row.payload;
            });
            localStorage.setItem('leixir_prod', JSON.stringify(productionData));
            localStorage.setItem('leixir_adj', JSON.stringify(adjustmentMap));
            localStorage.setItem('leixir_master', JSON.stringify(processMasterMap));
        }

        refreshFiltersAndUI();
        updateStatus(`✅ Cloud Synced (${productionData.length} records | ${Object.keys(processMasterMap).length} XLOOKUP rules)`);
    } catch (error) {
        console.error("Supabase Load Error:", error);
        updateStatus(`⚠️ Local Mode Active (Supabase Error: ${error.message || 'Check SQL Table'})`);
        refreshFiltersAndUI();
    }
}

function parseFlexibleDate(val) {
    if (val === null || val === undefined || val === '') return null;
    
    if (typeof val === 'number') {
        const utcDays = Math.floor(val - 25569);
        const utcValue = utcDays * 86400;
        const dateInfo = new Date(utcValue * 1000);
        const fractionalDay = val - Math.floor(val) + 0.0000001;
        let totalSeconds = Math.floor(86400 * fractionalDay);
        const seconds = totalSeconds % 60;
        totalSeconds -= seconds;
        const hours = Math.floor(totalSeconds / (60 * 60));
        const minutes = Math.floor(totalSeconds / 60) % 60;
        return new Date(dateInfo.getUTCFullYear(), dateInfo.getUTCMonth(), dateInfo.getUTCDate(), hours, minutes, seconds);
    }

    const str = String(val).trim();
    const dmyMatch = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
    if (dmyMatch) {
        const day = parseInt(dmyMatch[1], 10);
        const month = parseInt(dmyMatch[2], 10) - 1;
        const year = parseInt(dmyMatch[3], 10);
        const hr = parseInt(dmyMatch[4] || '0', 10);
        const min = parseInt(dmyMatch[5] || '0', 10);
        const sec = parseInt(dmyMatch[6] || '0', 10);
        if (day > 12 || str.includes('-')) {
            const dt = new Date(year, month, day, hr, min, sec);
            if (!isNaN(dt.getTime())) return dt;
        }
    }

    let dt = new Date(str.replace(' ', 'T'));
    if (!isNaN(dt.getTime())) return dt;

    dt = new Date(str);
    if (!isNaN(dt.getTime())) return dt;

    return null;
}

async function handleMasterUpload(rows) {
    let count = 0;
    for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length < 2) continue;
        const rawProc = String(row[0] || '').trim();
        const cleanProc = String(row[1] || '').trim();
        if (!rawProc || !cleanProc) continue;
        if (rawProc.toLowerCase() === 'procedure' || rawProc.toLowerCase() === 'process') continue;

        processMasterMap[rawProc.toLowerCase()] = cleanProc;
        count++;
    }

    productionData.forEach(item => {
        const raw = item.rawProcedure || item.procedure;
        item.procedure = cleanProcessName(raw);
    });

    localStorage.setItem('leixir_master', JSON.stringify(processMasterMap));
    localStorage.setItem('leixir_prod', JSON.stringify(productionData));

    refreshFiltersAndUI();
    updateStatus(`✅ XLOOKUP Updated (${count} rules)! Syncing to Cloud...`);

    if (supabaseClient) {
        const { error } = await supabaseClient.from('leixir_lab_store').upsert([
            { id: 'master', payload: processMasterMap },
            { id: 'production', payload: productionData }
        ]);
        if (error) {
            updateStatus(`⚠️ Saved Locally (Cloud sync error: ${error.message})`);
        } else {
            updateStatus(`✅ XLOOKUP & Production Synced to Supabase! (${count} rules)`);
        }
    }
}

async function handleProductionUpload(rows) {
    if (!rows || rows.length === 0) {
        alert("File empty hai!");
        return;
    }

    const COL_PROC = 0;
    const COL_DATE = 1;
    const COL_DEPT = 2;
    const COL_TECH = 4;
    const COL_CASE = 5;
    const COL_UNITS = 10;

    let startRow = 0;
    for (let r = 0; r < Math.min(10, rows.length); r++) {
        const colA = String(rows[r][COL_PROC] || '').toLowerCase().trim();
        const colE = String(rows[r][COL_TECH] || '').toLowerCase().trim();
        if (colA === 'procedure' || colA === 'process' || colE.includes('tech')) {
            startRow = r + 1;
            break;
        }
    }

    const uniqueMap = new Map();
    productionData.forEach(item => uniqueMap.set(item.uid, item));

    let addedCount = 0;
    for (let i = startRow; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length <= COL_TECH) continue;

        const rawProcedure = String(row[COL_PROC] || '').trim();
        const bookedOffVal = row[COL_DATE];
        const dept = String(row[COL_DEPT] || '').trim();
        const techName = String(row[COL_TECH] || '').trim();
        const caseId = String(row[COL_CASE] || i).trim();
        const units = parseFloat(row[COL_UNITS]) || 0;

        if (!bookedOffVal || !techName || !rawProcedure) continue;
        if (rawProcedure.toLowerCase() === 'procedure') continue;

        const dt = parseFlexibleDate(bookedOffVal);
        if (!dt) continue;

        const shiftDateObj = new Date(dt);
        if (dt.getHours() < 7) {
            shiftDateObj.setDate(shiftDateObj.getDate() - 1);
        }
        const year = shiftDateObj.getFullYear();
        const month = String(shiftDateObj.getMonth() + 1).padStart(2, '0');
        const day = String(shiftDateObj.getDate()).padStart(2, '0');
        const shiftDateStr = `${year}-${month}-${day}`;

        const cleanedProcedure = cleanProcessName(rawProcedure);
        const uid = `${caseId}_${rawProcedure}_${dt.getTime()}_${techName}`;

        uniqueMap.set(uid, {
            uid,
            rawProcedure,
            procedure: cleanedProcedure,
            dept,
            techName,
            units,
            hour: dt.getHours(),
            shiftDate: shiftDateStr
        });
        addedCount++;
    }

    if (addedCount === 0) {
        alert("File mein valid records nahi mile! Check karein: A=Procedure, B=Booked Off, C=Dept, E=Tech Name, K=Units.");
        updateStatus("⚠️ No valid rows found in file");
        return;
    }

    productionData = Array.from(uniqueMap.values());
    localStorage.setItem('leixir_prod', JSON.stringify(productionData));
    refreshFiltersAndUI();
    updateStatus(`✅ Loaded ${addedCount} rows (Tech Name = Col E)! Saving to Supabase...`);

    if (supabaseClient) {
        const { error } = await supabaseClient
            .from('leixir_lab_store')
            .upsert({ id: 'production', payload: productionData });

        if (error) {
            updateStatus(`⚠️ Saved Locally (${productionData.length} records) - Cloud Error: ${error.message}`);
        } else {
            updateStatus(`✅ Saved to Supabase! Total Records: ${productionData.length}`);
        }
    }
}

async function handleAdjustmentsUpload(rows) {
    let currentEmp = null;
    const newAdj = {};
    let empCount = 0;

    for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length === 0) continue;

        const colA = String(row[0] || '').trim();
        const colB = String(row[1] || '').trim();
        const colC = String(row[2] || '').trim();

        if (colA.startsWith('Powered by') || colA === '') continue;

        if (colA !== '' && colB === '' && colC === '') {
            currentEmp = colA;
            if (!newAdj[currentEmp]) {
                newAdj[currentEmp] = { units: 0, uta: 0 };
                empCount++;
            }
            continue;
        }

        if (currentEmp && !isNaN(parseFloat(colA)) && !isNaN(parseFloat(colB)) && colC === '') {
            currentEmp = null;
            continue;
        }

        if (currentEmp && colA !== '' && !isNaN(parseFloat(colB))) {
            newAdj[currentEmp].units += parseFloat(colB) || 0;
            newAdj[currentEmp].uta += parseFloat(colC) || 0;
        }
    }

    Object.keys(newAdj).forEach(emp => {
        if (!adjustmentMap[emp]) {
            adjustmentMap[emp] = newAdj[emp];
        } else {
            adjustmentMap[emp].units += newAdj[emp].units;
            adjustmentMap[emp].uta += newAdj[emp].uta;
        }
    });

    localStorage.setItem('leixir_adj', JSON.stringify(adjustmentMap));
    updateDashboard();
    updateStatus(`✅ Loaded Adjustments (${empCount} employees)! Saving to Cloud...`);

    if (supabaseClient) {
        const { error } = await supabaseClient
            .from('leixir_lab_store')
            .upsert({ id: 'adjustments', payload: adjustmentMap });

        if (error) {
            updateStatus(`⚠️ Adjustments Saved Locally - Cloud Error: ${error.message}`);
        } else {
            updateStatus(`✅ Adjustments Saved to Supabase!`);
        }
    }
}

function refreshFiltersAndUI() {
    const depts = new Set();
    const processes = new Set();
    const dates = new Set();

    productionData.forEach(d => {
        if (d.dept) depts.add(d.dept);
        if (d.procedure) processes.add(d.procedure);
        if (d.shiftDate) dates.add(d.shiftDate);
    });

    populateDropdown('deptFilter', Array.from(depts).sort(), 'All Departments');
    populateDropdown('processFilter', Array.from(processes).sort(), 'All Processes');

    const sortedDates = Array.from(dates).sort();
    const dateInput = document.getElementById('dateFilter');
    if (sortedDates.length > 0 && !dateInput.value) {
        dateInput.value = sortedDates[sortedDates.length - 1];
    }

    updateDashboard();
}

function populateDropdown(elementId, items, defaultText) {
    const select = document.getElementById(elementId);
    const currentVal = select.value;
    select.innerHTML = `<option value="ALL">${defaultText}</option>`;
    items.forEach(item => {
        const opt = document.createElement('option');
        opt.value = item;
        opt.textContent = item;
        select.appendChild(opt);
    });
    if (items.includes(currentVal)) select.value = currentVal;
}

function updateDashboard() {
    const selectedDate = document.getElementById('dateFilter').value;
    const selectedDept = document.getElementById('deptFilter').value;
    const selectedProcess = document.getElementById('processFilter').value;
    const searchQuery = document.getElementById('searchInput').value.toLowerCase().trim();

    const trendFilteredData = productionData.filter(d => {
        const matchDept = selectedDept === 'ALL' || d.dept === selectedDept;
        const matchProc = selectedProcess === 'ALL' || d.procedure === selectedProcess;
        const matchSearch = searchQuery === '' || d.techName.toLowerCase().includes(searchQuery);
        return matchDept && matchProc && matchSearch;
    });

    const currentDayData = trendFilteredData.filter(d => !selectedDate || d.shiftDate === selectedDate);
    const totalUnits = currentDayData.reduce((sum, item) => sum + item.units, 0);

    const activeEmployees = new Set(currentDayData.map(d => d.techName));
    let totalAdjUnits = 0;

    if (selectedDept === 'ALL' && selectedProcess === 'ALL' && searchQuery === '') {
        Object.values(adjustmentMap).forEach(val => totalAdjUnits += val.units);
    } else {
        activeEmployees.forEach(emp => {
            if (adjustmentMap[emp]) totalAdjUnits += adjustmentMap[emp].units;
        });
    }

    const adjPercentage = totalUnits > 0 ? ((totalAdjUnits / totalUnits) * 100).toFixed(2) : "0.00";

    document.getElementById('kpiTotalUnits').textContent = totalUnits.toLocaleString();
    document.getElementById('kpiAdjUnits').textContent = totalAdjUnits.toLocaleString();
    document.getElementById('kpiAdjPercent').textContent = `${adjPercentage}%`;

    renderDailyChart(trendFilteredData);
    renderHourlyChart(currentDayData);
    renderEmployeeTable(currentDayData);
}

function renderDailyChart(data) {
    const dailyTotals = {};
    data.forEach(d => {
        dailyTotals[d.shiftDate] = (dailyTotals[d.shiftDate] || 0) + d.units;
    });

    const labels = Object.keys(dailyTotals).sort();
    const values = labels.map(date => dailyTotals[date]);

    const ctx = document.getElementById('dailyChart').getContext('2d');
    if (dailyChartInstance) dailyChartInstance.destroy();

    dailyChartInstance = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: labels,
            datasets: [{
                label: 'Daily Units',
                data: values,
                backgroundColor: 'rgba(16, 185, 129, 0.8)',
                borderRadius: 6
            }]
        },
        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } }
    });
}

function renderHourlyChart(data) {
    const hourlyTotals = {};
    SHIFT_HOURS.forEach(h => hourlyTotals[h] = 0);

    data.forEach(d => {
        hourlyTotals[d.hour] = (hourlyTotals[d.hour] || 0) + d.units;
    });

    const labels = SHIFT_HOURS.map(h => formatHourLabel(h));
    const values = SHIFT_HOURS.map(h => hourlyTotals[h]);

    const ctx = document.getElementById('hourlyChart').getContext('2d');
    if (hourlyChartInstance) hourlyChartInstance.destroy();

    hourlyChartInstance = new Chart(ctx, {
        type: 'line',
        data: {
            labels: labels,
            datasets: [{
                label: 'Hourly Units',
                data: values,
                borderColor: '#059669',
                backgroundColor: 'rgba(5, 150, 105, 0.1)',
                borderWidth: 2,
                fill: true,
                tension: 0.3,
                pointRadius: 3
            }]
        },
        options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } } }
    });
}

function renderEmployeeTable(data) {
    const empStats = {};

    data.forEach(d => {
        if (!empStats[d.techName]) {
            empStats[d.techName] = { name: d.techName, dept: d.dept, total: 0, hours: {} };
            SHIFT_HOURS.forEach(h => empStats[d.techName].hours[h] = 0);
        }
        empStats[d.techName].total += d.units;
        empStats[d.techName].hours[d.hour] += d.units;
    });

    const tbody = document.getElementById('hourlyTableBody');
    tbody.innerHTML = '';

    const sortedEmployees = Object.values(empStats).sort((a, b) => b.total - a.total);
    document.getElementById('empCountBadge').textContent = `${sortedEmployees.length} Employees`;

    sortedEmployees.forEach(emp => {
        const adjUnits = adjustmentMap[emp.name] ? adjustmentMap[emp.name].units : 0;
        let hourCells = '';
        SHIFT_HOURS.forEach(h => {
            const val = emp.hours[h];
            const cellClass = val > 0 ? 'font-semibold text-gray-800 bg-emerald-50/40' : 'text-gray-300';
            hourCells += `<td class="p-2 text-center border-l border-gray-50 ${cellClass}">${val > 0 ? val : '-'}</td>`;
        });

        const tr = document.createElement('tr');
        tr.className = 'hover:bg-emerald-50/50 transition';
        tr.innerHTML = `
            <td class="p-3 font-medium text-gray-900 sticky left-0 bg-white border-r border-gray-100 whitespace-nowrap">${emp.name}</td>
            <td class="p-3 text-gray-500">${emp.dept}</td>
            <td class="p-3 text-center font-bold text-emerald-700 bg-emerald-50/50">${emp.total}</td>
            <td class="p-3 text-center font-bold text-amber-700 bg-amber-50/50">${adjUnits}</td>
            ${hourCells}
        `;
        tbody.appendChild(tr);
    });
}

function formatHourLabel(hour24) {
    if (hour24 === 0) return '12 AM';
    if (hour24 === 12) return '12 PM';
    return hour24 > 12 ? `${hour24 - 12} PM` : `${hour24} AM`;
}