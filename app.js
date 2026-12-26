const SUPABASE_URL = "https://lwggwlwkhoyqvgullkjq.supabase.co";
const SUPABASE_ANON_KEY = "sb_publishable_00t0tenjKd9V4yS-HtgW9g_CK1LoCai";

const supabaseClient = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

let productionData = [];
let adjustmentMap = {}; 

let dailyChartInstance = null;
let hourlyChartInstance = null;
const SHIFT_HOURS = [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 0, 1, 2, 3, 4, 5, 6];

window.addEventListener('DOMContentLoaded', async () => {
    await loadFromCloud();

    document.getElementById('prodFileInput').addEventListener('change', (e) => {
        if (e.target.files[0]) {
            updateStatus("⏳ Uploading & Saving Production Data...");
            Papa.parse(e.target.files[0], { complete: (res) => handleProductionUpload(res.data) });
        }
    });

    document.getElementById('adjFileInput').addEventListener('change', (e) => {
        if (e.target.files[0]) {
            updateStatus("⏳ Uploading & Saving Adjustments Data...");
            Papa.parse(e.target.files[0], { complete: (res) => handleAdjustmentsUpload(res.data) });
        }
    });

    document.getElementById('clearDataBtn').addEventListener('click', async () => {
        if (confirm("Kya aap sach mein Supabase cloud se is dashboard ka saara data delete karna chahte hain?")) {
            updateStatus("🗑️ Clearing Cloud Data...");
            await supabaseClient.from('leixir_lab_store').upsert([
                { id: 'production', payload: [] },
                { id: 'adjustments', payload: {} }
            ]);
            productionData = [];
            adjustmentMap = {};
            refreshFiltersAndUI();
            updateStatus("✅ Cloud Data Cleared!");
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
        const { data, error } = await supabaseClient
            .from('leixir_lab_store')
            .select('id, payload');

        if (error) throw error;

        if (data) {
            data.forEach(row => {
                if (row.id === 'production' && Array.isArray(row.payload)) {
                    productionData = row.payload;
                }
                if (row.id === 'adjustments' && row.payload) {
                    adjustmentMap = row.payload;
                }
            });
        }

        refreshFiltersAndUI();
        updateStatus(`✅ Supabase Synced (${productionData.length} records loaded)`);
    } catch (error) {
        console.error("Supabase Load Error:", error);
        updateStatus("❌ Supabase Config / Table Check Karein (Error loading data)");
    }
}

async function handleProductionUpload(rows) {
    const uniqueMap = new Map();
    productionData.forEach(item => {
        uniqueMap.set(item.uid, item);
    });

    for (let i = 2; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length < 11) continue;

        const procedure = (row[0] || '').trim();
        const bookedOffStr = (row[1] || '').trim();
        const dept = (row[2] || '').trim();
        const techName = (row[4] || '').trim();
        const caseId = (row[5] || '').trim();
        const units = parseFloat(row[10]) || 0;

        if (!bookedOffStr || !techName) continue;

        const dt = new Date(bookedOffStr.replace(' ', 'T'));
        if (isNaN(dt.getTime())) continue;

        const shiftDateObj = new Date(dt);
        if (dt.getHours() < 7) {
            shiftDateObj.setDate(shiftDateObj.getDate() - 1);
        }
        const shiftDateStr = shiftDateObj.toISOString().split('T')[0];

        const uid = `${caseId}_${procedure}_${bookedOffStr}_${techName}`;
        uniqueMap.set(uid, {
            uid,
            procedure,
            dept,
            techName,
            units,
            hour: dt.getHours(),
            shiftDate: shiftDateStr
        });
    }

    productionData = Array.from(uniqueMap.values());

    const { error } = await supabaseClient
        .from('leixir_lab_store')
        .upsert({ id: 'production', payload: productionData });

    if (error) {
        alert("Supabase save error: " + error.message);
        updateStatus("❌ Save Failed");
    } else {
        refreshFiltersAndUI();
        updateStatus(`✅ Saved to Supabase! Total Records: ${productionData.length}`);
    }
}

async function handleAdjustmentsUpload(rows) {
    let currentEmp = null;
    const newAdj = {};

    for (let i = 0; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length === 0) continue;

        const colA = (row[0] || '').trim();
        const colB = (row[1] || '').trim();
        const colC = (row[2] || '').trim();

        if (colA.startsWith('Powered by') || colA === '') continue;

        if (colA !== '' && colB === '' && colC === '') {
            currentEmp = colA;
            if (!newAdj[currentEmp]) newAdj[currentEmp] = { units: 0, uta: 0 };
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

    const { error } = await supabaseClient
        .from('leixir_lab_store')
        .upsert({ id: 'adjustments', payload: adjustmentMap });

    if (error) {
        alert("Supabase adjustments save error: " + error.message);
        updateStatus("❌ Save Failed");
    } else {
        updateDashboard();
        updateStatus(`✅ Adjustments Saved to Supabase!`);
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