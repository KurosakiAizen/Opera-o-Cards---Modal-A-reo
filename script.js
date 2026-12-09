let rawData = [];
let filteredData = [];
let charts = {};

document.addEventListener('DOMContentLoaded', function() {
    const fileInput = document.getElementById('file-input');
    const fileInputMain = document.getElementById('file-input-main');
    
    fileInput.addEventListener('change', handleFileUpload);
    fileInputMain.addEventListener('change', handleFileUpload);
    
    document.getElementById('filter-period').addEventListener('change', applyFilters);
    document.getElementById('filter-modal').addEventListener('change', applyFilters);
    document.getElementById('filter-station').addEventListener('change', applyFilters);
    document.getElementById('filter-client').addEventListener('change', applyFilters);
    document.getElementById('clear-filters').addEventListener('click', clearFilters);
});

function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = function(event) {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
        processData(jsonData);
    };
    reader.readAsArrayBuffer(file);
}

function findColumnIndex(row, pattern) {
    for (let i = 0; i < row.length; i++) {
        const val = String(row[i] || '').trim();
        if (pattern.test(val)) return i;
    }
    return -1;
}

function processData(data) {
    rawData = [];
    
    // Detecta colunas dinamicamente olhando primeira linha com dados completos
    let slaCol = -1, daysCol = -1, revenueCol = -1, costCol = -1;
    
    for (const row of data) {
        if (!row || row.length < 8) continue;
        
        // Procura coluna SLA (contém %)
        if (slaCol === -1) {
            for (let i = 0; i < row.length; i++) {
                const val = String(row[i] || '').trim();
                if (/^\d+%$/.test(val)) { slaCol = i; break; }
            }
        }
        
        // Procura coluna com R$ (receita ou custo)
        if (revenueCol === -1) {
            for (let i = 0; i < row.length; i++) {
                const val = String(row[i] || '').trim();
                if (/^R\$\s*[\d.,]+$/.test(val)) {
                    if (revenueCol === -1) revenueCol = i;
                    else if (costCol === -1) costCol = i;
                }
            }
        }
        
        // Dias = coluna logo antes do SLA
        if (slaCol > 0 && daysCol === -1) {
            daysCol = slaCol - 1;
        }
        
        if (slaCol !== -1) break;
    }
    
    data.forEach(row => {
        if (!row || row.length < 8) return;
        
        const date = row[0];
        const monthYear = row[1];
        const operationCode = row[2];
        const modal = row[4];
        const station = row[5];
        const volume = parseFloat(row[6]) || 0;
        const client = row[7] || '';
        
        let days = null;
        let sla = null;
        let revenue = null;
        let cost = null;
        
        if (daysCol !== -1 && row[daysCol] !== undefined && row[daysCol] !== '') {
            const d = parseFloat(row[daysCol]);
            if (!isNaN(d)) days = d;
        }
        
        if (slaCol !== -1 && row[slaCol] !== undefined && row[slaCol] !== '') {
            const s = String(row[slaCol]).replace('%', '').trim();
            const sNum = parseFloat(s);
            if (!isNaN(sNum)) sla = sNum;
        }
        
        if (revenueCol !== -1 && row[revenueCol] !== undefined && row[revenueCol] !== '') {
            revenue = parseCurrency(row[revenueCol]);
        }
        
        if (costCol !== -1 && row[costCol] !== undefined && row[costCol] !== '') {
            cost = parseCurrency(row[costCol]);
        }
        
        rawData.push({ date, monthYear, operationCode, modal, station, volume, client, days, sla, revenue, cost });
    });
    
    document.getElementById('upload-section').style.display = 'none';
    document.getElementById('dashboard-content').style.display = 'block';
    document.getElementById('clear-filters').style.display = 'inline-block';
    
    populateFilters();
    applyFilters();
}

function parseCurrency(value) {
    if (!value) return null;
    const str = String(value).replace('R$', '').replace(/\./g, '').replace(',', '.').trim();
    const num = parseFloat(str);
    return isNaN(num) ? null : num;
}

function populateFilters() {
    const periods = [...new Set(rawData.map(d => d.monthYear).filter(v => v))].sort();
    const periodSelect = document.getElementById('filter-period');
    periodSelect.innerHTML = '<option value="">Todos</option>';
    periods.forEach(p => periodSelect.innerHTML += `<option value="${p}">${p}</option>`);
    
    const modals = [...new Set(rawData.map(d => d.modal).filter(v => v))].sort();
    const modalSelect = document.getElementById('filter-modal');
    modalSelect.innerHTML = '<option value="">Todos</option>';
    modals.forEach(m => modalSelect.innerHTML += `<option value="${m}">${m}</option>`);
    
    const stations = [...new Set(rawData.map(d => d.station).filter(v => v))].sort();
    const stationSelect = document.getElementById('filter-station');
    stationSelect.innerHTML = '<option value="">Todas</option>';
    stations.forEach(s => stationSelect.innerHTML += `<option value="${s}">${s}</option>`);
    
    const clients = [...new Set(rawData.map(d => d.client).filter(v => v))].sort();
    const clientSelect = document.getElementById('filter-client');
    clientSelect.innerHTML = '<option value="">Todos</option>';
    clients.forEach(c => clientSelect.innerHTML += `<option value="${c}">${c}</option>`);
}

function applyFilters() {
    const period = document.getElementById('filter-period').value;
    const modal = document.getElementById('filter-modal').value;
    const station = document.getElementById('filter-station').value;
    const client = document.getElementById('filter-client').value;
    
    filteredData = rawData.filter(d => {
        if (period && d.monthYear !== period) return false;
        if (modal && d.modal !== modal) return false;
        if (station && d.station !== station) return false;
        if (client && d.client !== client) return false;
        return true;
    });
    
    updateDashboard();
}

function clearFilters() {
    document.getElementById('filter-period').value = '';
    document.getElementById('filter-modal').value = '';
    document.getElementById('filter-station').value = '';
    document.getElementById('filter-client').value = '';
    applyFilters();
}

function updateDashboard() {
    updateKPIs();
    updateCharts();
    updateInsights();
}

function updateKPIs() {
    const uniqueOperations = new Set(filteredData.map(d => d.operationCode));
    document.getElementById('kpi-total-operations').textContent = uniqueOperations.size.toLocaleString('pt-BR');
    
    const totalVolume = filteredData.reduce((sum, d) => sum + d.volume, 0);
    document.getElementById('kpi-total-volume').textContent = totalVolume.toLocaleString('pt-BR');
    
    const slaValues = filteredData.filter(d => d.sla !== null).map(d => d.sla);
    const avgSLA = slaValues.length > 0 ? slaValues.reduce((a, b) => a + b, 0) / slaValues.length : 0;
    document.getElementById('kpi-sla-medio').textContent = avgSLA.toFixed(1) + '%';
    
    const sla100 = filteredData.filter(d => d.sla === 100).length;
    document.getElementById('kpi-sla-100').textContent = sla100.toLocaleString('pt-BR');
    
    const daysValues = filteredData.filter(d => d.days !== null).map(d => d.days);
    const avgDays = daysValues.length > 0 ? daysValues.reduce((a, b) => a + b, 0) / daysValues.length : 0;
    document.getElementById('kpi-dias-medios').textContent = avgDays.toFixed(1);
    
    const totalRevenue = filteredData.filter(d => d.revenue !== null).reduce((sum, d) => sum + d.revenue, 0);
    document.getElementById('kpi-receita').textContent = formatCurrency(totalRevenue);
    
    const totalCost = filteredData.filter(d => d.cost !== null).reduce((sum, d) => sum + d.cost, 0);
    document.getElementById('kpi-custo').textContent = formatCurrency(totalCost);
    
    const margin = totalRevenue - totalCost;
    document.getElementById('kpi-margem').textContent = formatCurrency(margin);
}

function formatCurrency(value) {
    return value.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
}

function updateCharts() {
    updateChartStations();
    updateChartClients();
    updateChartMonthly();
    updateChartModal();
    updateChartSLA();
    updateChartRevenueCost();
}

function updateChartStations() {
    const stationData = {};
    filteredData.forEach(d => {
        if (d.station) stationData[d.station] = (stationData[d.station] || 0) + 1;
    });
    
    const sorted = Object.entries(stationData).sort((a, b) => b[1] - a[1]).slice(0, 15);
    
    if (charts.stations) charts.stations.destroy();
    charts.stations = new Chart(document.getElementById('chart-stations'), {
        type: 'bar',
        data: {
            labels: sorted.map(s => s[0]),
            datasets: [{ label: 'Operações', data: sorted.map(s => s[1]), backgroundColor: '#BE1F25', borderRadius: 6 }]
        },
        options: { responsive: true, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true } } }
    });
}

function updateChartClients() {
    const clientData = {};
    filteredData.forEach(d => {
        if (d.client) clientData[d.client] = (clientData[d.client] || 0) + d.volume;
    });
    
    const sorted = Object.entries(clientData).sort((a, b) => b[1] - a[1]).slice(0, 10);
    
    if (charts.clients) charts.clients.destroy();
    charts.clients = new Chart(document.getElementById('chart-clients'), {
        type: 'bar',
        data: {
            labels: sorted.map(s => s[0]),
            datasets: [{ label: 'Volume', data: sorted.map(s => s[1]), backgroundColor: '#181D3E', borderRadius: 6 }]
        },
        options: { responsive: true, indexAxis: 'y', plugins: { legend: { display: false } }, scales: { x: { beginAtZero: true } } }
    });
}

function updateChartMonthly() {
    const monthData = {};
    filteredData.forEach(d => {
        if (d.monthYear) monthData[d.monthYear] = (monthData[d.monthYear] || 0) + 1;
    });
    
    const sorted = Object.entries(monthData).sort((a, b) => a[0].localeCompare(b[0]));
    
    if (charts.monthly) charts.monthly.destroy();
    charts.monthly = new Chart(document.getElementById('chart-monthly'), {
        type: 'line',
        data: {
            labels: sorted.map(s => s[0]),
            datasets: [{ label: 'Operações', data: sorted.map(s => s[1]), borderColor: '#BE1F25', backgroundColor: 'rgba(190, 31, 37, 0.1)', tension: 0.3, fill: true }]
        },
        options: { responsive: true, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true } } }
    });
}

function updateChartModal() {
    const modalData = {};
    filteredData.forEach(d => {
        if (d.modal) modalData[d.modal] = (modalData[d.modal] || 0) + 1;
    });
    
    if (charts.modal) charts.modal.destroy();
    charts.modal = new Chart(document.getElementById('chart-modal'), {
        type: 'doughnut',
        data: {
            labels: Object.keys(modalData),
            datasets: [{ data: Object.values(modalData), backgroundColor: ['#BE1F25', '#181D3E', '#D4202A'], borderWidth: 0 }]
        },
        options: { responsive: true, plugins: { legend: { position: 'bottom' } } }
    });
}

function updateChartSLA() {
    const slaRanges = { '100%': 0, '50-99%': 0, '<50%': 0 };
    
    filteredData.forEach(d => {
        if (d.sla !== null) {
            if (d.sla === 100) slaRanges['100%']++;
            else if (d.sla >= 50) slaRanges['50-99%']++;
            else slaRanges['<50%']++;
        }
    });
    
    if (charts.sla) charts.sla.destroy();
    charts.sla = new Chart(document.getElementById('chart-sla'), {
        type: 'pie',
        data: {
            labels: Object.keys(slaRanges),
            datasets: [{ data: Object.values(slaRanges), backgroundColor: ['#28a745', '#ffc107', '#dc3545'], borderWidth: 0 }]
        },
        options: { responsive: true, plugins: { legend: { position: 'bottom' } } }
    });
}

function updateChartRevenueCost() {
    const stationRevenue = {};
    const stationCost = {};
    
    filteredData.forEach(d => {
        if (d.station && d.revenue !== null) stationRevenue[d.station] = (stationRevenue[d.station] || 0) + d.revenue;
        if (d.station && d.cost !== null) stationCost[d.station] = (stationCost[d.station] || 0) + d.cost;
    });
    
    const stations = Object.keys(stationRevenue).sort((a, b) => (stationRevenue[b] || 0) - (stationRevenue[a] || 0)).slice(0, 10);
    
    if (charts.revenueCost) charts.revenueCost.destroy();
    charts.revenueCost = new Chart(document.getElementById('chart-revenue-cost'), {
        type: 'bar',
        data: {
            labels: stations,
            datasets: [
                { label: 'Receita', data: stations.map(s => stationRevenue[s] || 0), backgroundColor: '#28a745', borderRadius: 6 },
                { label: 'Custo', data: stations.map(s => stationCost[s] || 0), backgroundColor: '#dc3545', borderRadius: 6 }
            ]
        },
        options: { responsive: true, plugins: { legend: { display: true } }, scales: { y: { beginAtZero: true } } }
    });
}

function updateInsights() {
    const insights = [];
    
    const stationVolume = {};
    filteredData.forEach(d => {
        if (d.station) stationVolume[d.station] = (stationVolume[d.station] || 0) + d.volume;
    });
    const topStation = Object.entries(stationVolume).sort((a, b) => b[1] - a[1])[0];
    if (topStation) {
        insights.push({
            title: '🏆 Estação com Maior Volume',
            text: `<span class="insight-value">${topStation[0]}</span> com <span class="insight-value">${topStation[1].toLocaleString('pt-BR')}</span> peças`,
            highlight: true
        });
    }
    
    const clientVolume = {};
    filteredData.forEach(d => {
        if (d.client) clientVolume[d.client] = (clientVolume[d.client] || 0) + d.volume;
    });
    const topClient = Object.entries(clientVolume).sort((a, b) => b[1] - a[1])[0];
    if (topClient) {
        insights.push({
            title: '👤 Cliente com Maior Volume',
            text: `<span class="insight-value">${topClient[0]}</span> com <span class="insight-value">${topClient[1].toLocaleString('pt-BR')}</span> peças`,
            highlight: true
        });
    }
    
    const slaValues = filteredData.filter(d => d.sla !== null).map(d => d.sla);
    if (slaValues.length > 0) {
        const avgSLA = slaValues.reduce((a, b) => a + b, 0) / slaValues.length;
        insights.push({
            title: '📊 SLA Médio',
            text: `<span class="insight-value">${avgSLA.toFixed(1)}%</span> de cumprimento de SLA`,
            highlight: avgSLA >= 80
        });
    }
    
    const criticalSLA = filteredData.filter(d => d.sla !== null && d.sla < 50).length;
    if (criticalSLA > 0) {
        insights.push({
            title: '⚠️ Operações com SLA Crítico',
            text: `<span class="insight-value">${criticalSLA}</span> operações com SLA abaixo de 50%`,
            highlight: true
        });
    }
    
    const modalCount = {};
    filteredData.forEach(d => {
        if (d.modal) modalCount[d.modal] = (modalCount[d.modal] || 0) + 1;
    });
    if (modalCount.GAR && modalCount.AER) {
        const diff = Math.abs(modalCount.GAR - modalCount.AER);
        const winner = modalCount.GAR > modalCount.AER ? 'GAR' : 'AER';
        insights.push({
            title: '🔄 Comparação Modal',
            text: `<span class="insight-value">${winner}</span> lidera com <span class="insight-value">${diff}</span> operações a mais`,
            highlight: false
        });
    }
    
    const stationDays = {};
    filteredData.forEach(d => {
        if (d.station && d.days !== null) {
            if (!stationDays[d.station]) stationDays[d.station] = [];
            stationDays[d.station].push(d.days);
        }
    });
    const stationAvgDays = Object.entries(stationDays).map(([station, days]) => ({
        station, avg: days.reduce((a, b) => a + b, 0) / days.length
    })).sort((a, b) => b.avg - a.avg)[0];
    if (stationAvgDays) {
        insights.push({
            title: '⏱️ Maior Tempo de Trânsito',
            text: `<span class="insight-value">${stationAvgDays.station}</span> com média de <span class="insight-value">${stationAvgDays.avg.toFixed(1)}</span> dias`,
            highlight: false
        });
    }
    
    const top3Clients = Object.entries(clientVolume).sort((a, b) => b[1] - a[1]).slice(0, 3);
    if (top3Clients.length > 0) {
        insights.push({
            title: '🥇 Top 3 Clientes',
            text: top3Clients.map((c, i) => `${i + 1}. ${c[0]} (${c[1].toLocaleString('pt-BR')} peças)`).join('<br>'),
            highlight: true
        });
    }
    
    const totalRevenue = filteredData.filter(d => d.revenue !== null).reduce((sum, d) => sum + d.revenue, 0);
    const totalCost = filteredData.filter(d => d.cost !== null).reduce((sum, d) => sum + d.cost, 0);
    if (totalRevenue > 0) {
        insights.push({
            title: '💰 Resultado Financeiro',
            text: `Receita: <span class="insight-value">${formatCurrency(totalRevenue)}</span><br>Custo: <span class="insight-value">${formatCurrency(totalCost)}</span><br>Margem: <span class="insight-value">${formatCurrency(totalRevenue - totalCost)}</span>`,
            highlight: true
        });
    }
    
    const container = document.getElementById('insights-container');
    container.innerHTML = insights.map(insight => `
        <div class="insight-card ${insight.highlight ? 'highlight' : ''}">
            <h4>${insight.title}</h4>
            <p>${insight.text}</p>
        </div>
    `).join('');
}
