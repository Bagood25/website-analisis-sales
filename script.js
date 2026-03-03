// script.js - VERSI SUPPORT CSV & EXCEL

// --- VARIABLES ---
let combinedData = [];
let chartInstances = {};

// FORMATTER
const formatRupiah = new Intl.NumberFormat('id-ID', {
    style: 'currency', currency: 'IDR', minimumFractionDigits: 0, maximumFractionDigits: 0
});
const formatNumber = new Intl.NumberFormat('id-ID');

// --- EVENT LISTENERS ---
document.getElementById('fileInput').addEventListener('change', handleFileUpload);
document.getElementById('monthFilter').addEventListener('change', handleFilterChange);

// --- 1. HANDLE UPLOAD (DIPERBAIKI UNTUK CSV) ---
function handleFileUpload(e) {
    const files = e.target.files;
    if (files.length === 0) return;

    combinedData = [];
    let filesProcessed = 0;
    const statusEl = document.getElementById('status');
    statusEl.innerText = `Memproses ${files.length} file...`;

    Array.from(files).forEach(file => {
        const reader = new FileReader();
        
        // Teknik membaca file yang lebih aman (Binary String)
        reader.onload = function(evt) {
            try {
                const data = evt.target.result;
                // Baca workbook (SheetJS otomatis mendeteksi apakah itu Excel atau CSV)
                const workbook = XLSX.read(data, {type: 'binary', cellDates: true});
                
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // Konversi ke JSON
                const jsonData = XLSX.utils.sheet_to_json(worksheet, {raw: true});

                if (jsonData.length === 0) {
                    console.warn(`File ${file.name} kosong atau format salah.`);
                }

                combinedData = combinedData.concat(jsonData);
                filesProcessed++;

                if (filesProcessed === files.length) {
                    statusEl.innerText = `Sukses! ${combinedData.length} baris data dimuat.`;
                    initDashboard();
                }
            } catch (err) {
                console.error("Error detail:", err);
                statusEl.innerText = `Gagal membaca file ${file.name}. Pastikan format .csv atau .xlsx benar.`;
            }
        };
        
        reader.onerror = function() {
            statusEl.innerText = "Error saat upload file.";
        };

        // Gunakan readAsBinaryString agar lebih kuat membaca CSV & Excel lama
        reader.readAsBinaryString(file);
    });
}

// --- 2. INISIALISASI DASHBOARD ---
function initDashboard() {
    document.getElementById('filterContainer').style.display = 'block';
    document.getElementById('summarySection').style.display = 'grid';
    const tbl = document.getElementById('tablesSection');
    if(tbl) tbl.style.display = 'grid';

    populateFilterOptions(combinedData);
    processDataAndRender(combinedData);
}

// --- 3. FILTER HANDLING ---
function handleFilterChange(e) {
    const val = e.target.value;
    let filteredData = combinedData;

    if (val !== 'all') {
        filteredData = combinedData.filter(row => {
            if (!row['SellDate']) return false;
            const d = excelDateToJS(row['SellDate']);
            // Fallback: Jika tanggal gagal dibaca (misal CSV format teks "2024-05-01"), coba parse biasa
            let dateObj = d;
            if (isNaN(d.getTime()) && typeof row['SellDate'] === 'string') {
                dateObj = new Date(row['SellDate']);
            }
            
            if (!isNaN(dateObj.getTime())) {
                const key = `${dateObj.getFullYear()}-${String(dateObj.getMonth()+1).padStart(2,'0')}`;
                return key === val;
            }
            return false;
        });
    }
    processDataAndRender(filteredData);
}

// --- 4. PROSES DATA ---
function processDataAndRender(data) {
    const aggs = {
        totalOmzet: 0, totalQty: 0,
        category: {}, brand: {},
        dateOmzet: {}, dateQty: {},
        items: {}, customers: {}
    };

    data.forEach(row => {
        // Ambil data dengan fallback angka 0 jika error/kosong
        const amount = Number(row['AmountNett']) || 0;
        const qty = Number(row['Qty']) || 0;
        
        const cat = row['ItemCategoryName'] || "Lainnya";
        const brand = row['BrandName'] || "No Brand";
        const item = row['ItemName'] || "Unknown Item";
        const cust = row['CustomerName'] || "Unknown Customer";

        aggs.totalOmzet += amount;
        aggs.totalQty += qty;
        
        aggs.category[cat] = (aggs.category[cat] || 0) + amount;
        aggs.brand[brand] = (aggs.brand[brand] || 0) + amount;
        
        if (!aggs.items[item]) aggs.items[item] = { qty: 0, amount: 0 };
        aggs.items[item].qty += qty;
        aggs.items[item].amount += amount;

        if (!aggs.customers[cust]) aggs.customers[cust] = { qty: 0, amount: 0 };
        aggs.customers[cust].qty += qty;
        aggs.customers[cust].amount += amount;

        // Date processing yang lebih kuat untuk CSV/Excel
        let dateObj = null;
        if (row['SellDate']) {
            // Coba anggap Serial Number Excel dulu
            dateObj = excelDateToJS(row['SellDate']);
            // Jika gagal (Invalid Date), coba anggap Text biasa (untuk CSV kadang teks)
            if (isNaN(dateObj.getTime())) {
                dateObj = new Date(row['SellDate']);
            }
        }

        if (dateObj && !isNaN(dateObj.getTime())) {
            const key = `${dateObj.getFullYear()}-${String(dateObj.getMonth()+1).padStart(2,'0')}`;
            aggs.dateOmzet[key] = (aggs.dateOmzet[key] || 0) + amount;
            aggs.dateQty[key] = (aggs.dateQty[key] || 0) + qty;
        }
    });

    updateSummaryCards(aggs);
    
    // Charts
    renderLineChart('trendChart', aggs.dateOmzet, 'Omzet (Rp)', '#4BC0C0', true);
    renderLineChart('qtyChart', aggs.dateQty, 'Terjual (Pcs)', '#FF9F40', false);
    
    const sortedCats = Object.entries(aggs.category).sort((a,b)=>b[1]-a[1]).slice(0,5).map(e=>[e[0], Math.round(e[1])]);
    renderDoughnutChart('categoryChart', sortedCats);

    const sortedBrand = Object.entries(aggs.brand).sort((a,b)=>b[1]-a[1]).slice(0,10);
    renderBarChart('brandChart', sortedBrand);

    // Tables
    renderTopCustomerTable(aggs.customers);
    renderTopProductTable(aggs.items);
}

// --- 5. UPDATE SUMMARY CARDS ---
function updateSummaryCards(aggs) {
    document.getElementById('totalRevenue').innerText = formatRupiah.format(aggs.totalOmzet);
    document.getElementById('totalQty').innerText = formatNumber.format(aggs.totalQty) + " pcs";

    // Top Item
    let topItem = {name:'-', qty:0};
    Object.entries(aggs.items).forEach(([name, d]) => {
        if(d.qty > topItem.qty) topItem = {name, qty: d.qty};
    });
    const dItem = topItem.name.length > 25 ? topItem.name.substring(0,25)+'...' : topItem.name;
    document.getElementById('topItemName').innerText = dItem;
    document.getElementById('topItemQty').innerText = formatNumber.format(topItem.qty) + " pcs terjual";

    // Top Customer
    let topCust = {name:'-', amount:0};
    Object.entries(aggs.customers).forEach(([name, d]) => {
        if(d.amount > topCust.amount) topCust = {name, amount: d.amount};
    });
    const dCust = topCust.name.length > 20 ? topCust.name.substring(0,20)+'...' : topCust.name;
    document.getElementById('topCustomerName').innerText = dCust;
    document.getElementById('topCustomerOmzet').innerText = formatRupiah.format(topCust.amount);
}

// --- 6. RENDER TABEL ---
function renderTopCustomerTable(data) {
    const tbody = document.querySelector('#customerTable tbody');
    if(!tbody) return; tbody.innerHTML = '';
    
    Object.entries(data)
        .map(([name, d]) => ({name, ...d}))
        .sort((a,b) => b.amount - a.amount)
        .slice(0,10)
        .forEach((c, i) => {
            const tr = document.createElement('tr');
            tr.innerHTML = `<td>#${i+1}</td><td style="font-weight:500">${c.name}</td><td>${formatNumber.format(c.qty)} pcs</td><td style="font-weight:bold">${formatRupiah.format(c.amount)}</td>`;
            tbody.appendChild(tr);
        });
}

function renderTopProductTable(data) {
    const tbody = document.querySelector('#productTable tbody');
    if(!tbody) return; tbody.innerHTML = '';
    
    Object.entries(data)
        .map(([name, d]) => ({name, ...d}))
        .sort((a,b) => b.qty - a.qty)
        .slice(0,10)
        .forEach((item, i) => {
            let name = item.name.length > 35 ? item.name.substring(0,35)+'...' : item.name;
            const tr = document.createElement('tr');
            tr.innerHTML = `<td>#${i+1}</td><td title="${item.name}">${name}</td><td style="font-weight:bold;color:#e67e22">${formatNumber.format(item.qty)}</td><td>${formatRupiah.format(item.amount)}</td>`;
            tbody.appendChild(tr);
        });
}

// --- 7. CHARTS (Sama) ---
function renderLineChart(id, data, label, color, isRp) {
    const ctx = document.getElementById(id).getContext('2d');
    if(chartInstances[id]) chartInstances[id].destroy();
    const keys = Object.keys(data).sort();
    const labels = keys.map(k => {
        const [y,m] = k.split('-'); return new Date(y, m-1).toLocaleDateString('id-ID',{month:'short',year:'2-digit'});
    });
    chartInstances[id] = new Chart(ctx, {
        type: 'line',
        data: { labels, datasets: [{ label, data: keys.map(k=>data[k]), borderColor:color, backgroundColor:color+'33', fill:true, tension:0.3 }] },
        options: { responsive:true, maintainAspectRatio:false, plugins:{tooltip:{callbacks:{label:c=>isRp?formatRupiah.format(c.raw):formatNumber.format(c.raw)+' Pcs'}}}, scales:{y:{beginAtZero:true, ticks:{callback:v=>isRp?(v/1000000).toFixed(0)+'Jt':v}}} }
    });
}

function renderDoughnutChart(id, data) {
    const ctx = document.getElementById(id).getContext('2d');
    if(chartInstances[id]) chartInstances[id].destroy();
    chartInstances[id] = new Chart(ctx, {
        type: 'doughnut', data: { labels: data.map(e=>e[0]), datasets: [{ data: data.map(e=>e[1]), backgroundColor: ['#FF6384','#36A2EB','#FFCE56','#4BC0C0','#9966FF'] }] },
        options: { responsive:true, maintainAspectRatio:false, plugins:{tooltip:{callbacks:{label:c=>c.label+': '+formatRupiah.format(c.raw)}}} }
    });
}

function renderBarChart(id, data) {
    const ctx = document.getElementById(id).getContext('2d');
    if(chartInstances[id]) chartInstances[id].destroy();
    chartInstances[id] = new Chart(ctx, {
        type: 'bar', data: { labels: data.map(e=>e[0]), datasets: [{ label:'Omzet', data: data.map(e=>e[1]), backgroundColor:'#36A2EB', borderRadius:4 }] },
        options: { indexAxis:'y', responsive:true, maintainAspectRatio:false, plugins:{tooltip:{callbacks:{label:c=>formatRupiah.format(c.raw)}}}, scales:{x:{ticks:{callback:v=>(v/1000000).toFixed(0)+'Jt'}}} }
    });
}

// --- 8. HELPER ---
function populateFilterOptions(data) {
    const sel = document.getElementById('monthFilter');
    sel.innerHTML = '<option value="all">Semua Periode (Summary Tahunan)</option>';
    const months = new Set();
    data.forEach(row => {
        if(row['SellDate']) {
            let d = excelDateToJS(row['SellDate']);
            if(isNaN(d.getTime())) d = new Date(row['SellDate']); // Coba parse text
            if(!isNaN(d.getTime())) months.add(`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`);
        }
    });
    Array.from(months).sort().forEach(k => {
        const [y,m] = k.split('-');
        sel.innerHTML += `<option value="${k}">${new Date(y,m-1).toLocaleDateString('id-ID',{month:'long',year:'numeric'})}</option>`;
    });
}

function excelDateToJS(serial) {
    // Jika input sudah berupa tanggal JS, return langsung (kadang CSV dibaca otomatis)
    if (serial instanceof Date) return serial;
    // Jika angka (Excel Serial)
    if (typeof serial === 'number') {
        const utc_days = Math.floor(serial - 25569);
        return new Date(utc_days * 86400 * 1000);
    }
    // Jika string angka
    if (!isNaN(parseFloat(serial)) && isFinite(serial)) {
        return excelDateToJS(parseFloat(serial));
    }
    return new Date(NaN); // Error
}