// ===================================================
// 1. KONFIGURASI FIREBASE & FONNTE API
// ===================================================
const firebaseConfig = {
    apiKey: "AIzaSyB3cGe04xRlhvnN2Kx7xjX_ktGfLf-zQwI",
    authDomain: "monitoring-delivery-369fb.firebaseapp.com",
    projectId: "monitoring-delivery-369fb",
    storageBucket: "monitoring-delivery-369fb.firebasestorage.app",
    messagingSenderId: "951925658055",
    appId: "1:951925658055:web:6df8a1367492fc2a2649e2",
    measurementId: "G-MHC5GCH4Z1"
};

if (!firebase.apps.length) {
    firebase.initializeApp(firebaseConfig);
}
const db = firebase.firestore();
const archivesCol = db.collection('tms_archives');

// Masukkan token Fonnte akun Anda di sini
const FONNTE_TOKEN = "1Tr7c2U56yJuAMoK7S6j";

// Mapping ID WhatsApp Group tujuan untuk masing-masing ekspedisi
const WA_GROUP_IDS = {
    "PT WIRA TRANS MANDIRI-": "6282135357171-1528080056@g.us",
    "PT RESWARA PRIMA EXPRESS": "120363071747934145@g.us",
    "MAERSK": "120363423423967682@g.us",
    "PT HUMALA GIAT MANDIRI": "6282135357171-1536552759@g.us"
};

// URL link portal update.html
const BASE_UPDATE_URL = window.location.origin + window.location.pathname.replace("index.html", "") + "update.html";

// State Global Dashboard
let globalData = [];
let filteredData = [];
let statusChartInstance = null;
let transporterChartInstance = null;
let firebaseList = [];
let overdueGroups = {};
let currentActiveDocId = null;

const excelUpload = document.getElementById('excelUpload');
const statusBadge = document.getElementById('statusBadge');
const searchInput = document.getElementById('searchInput');
const btnSaveCard = document.getElementById('btnSaveCard');
const btnOpenReminder = document.getElementById('btnOpenReminder');
const btnDownloadExcel = document.getElementById('btnDownloadExcel');

// Listener Realtime Firestore
archivesCol.orderBy('createdAt', 'desc').onSnapshot(snapshot => {
    firebaseList = [];
    snapshot.forEach(doc => {
        firebaseList.push({ id: doc.id, ...doc.data() });
    });
    renderArchiveGrid();

    // Sinkronisasi otomatis jika kartu yang sedang dibuka diupdate dari update.html
    if (currentActiveDocId) {
        const updatedDoc = firebaseList.find(d => d.id === currentActiveDocId);
        if (updatedDoc && updatedDoc.sampleData && updatedDoc.lastUpdatedByVendor) {
            try {
                const parsedRows = JSON.parse(updatedDoc.sampleData);
                globalData = parsedRows;
                filteredData = [...globalData];
                processDashboard(filteredData);
            } catch (e) {
                console.warn("Gagal sync data terbaru:", e);
            }
        }
    }
}, err => {
    console.error("Gagal sinkronisasi data Firestore:", err);
});

function generateAutoTitle(customFileName = "") {
    const months = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
    const now = new Date();
    // Jika nama file mengandung pola tanggal DDMMYYYY (misal: Delivery_Order_Monitoring08122026_025332.xlsx)
    const match = customFileName.match(/(0[1-9]|[12]\d|3[01])(0[1-9]|1[0-2])(20\d{2})/);
    if (match) {
        const day = parseInt(match[1], 10);
        const monthIdx = parseInt(match[2], 10) - 1;
        const year = match[3];
        return `Pengiriman tanggal ${day} ${months[monthIdx]} ${year}`;
    }
    return `Pengiriman tanggal ${now.getDate()} ${months[now.getMonth()]} ${now.getFullYear()}`;
}

// ===================================================
// SMART PARSER FORMAT DELIVERY ORDER MONITORING (.XLSX)
// ===================================================
function parseTMSExcelWorksheet(worksheet) {
    // Baca seluruh sheet sebagai array 2 dimensi (baris x kolom)
    const rawMatrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "", raw: false });
    if (!rawMatrix || rawMatrix.length === 0) return [];

    // Kata kunci kolom yang umum muncul pada export Delivery Order Monitoring
    const headerKeywords = [
        'status', 'transporter', 'ttsj', 'ticket', 'delivery',
        'order', 'ship to', 'customer', 'truck', 'driver', 'so', 'do', 'no'
    ];

    let headerRowIndex = 0;
    let bestScore = -1;

    // Scan 20 baris pertama untuk menemukan baris header tabel sebenarnya
    const maxScan = Math.min(20, rawMatrix.length);
    for (let r = 0; r < maxScan; r++) {
        const rowCells = rawMatrix[r].map(c => String(c || "").trim().toLowerCase());
        const nonEmptyCount = rowCells.filter(c => c !== "").length;
        if (nonEmptyCount < 3) continue; // Abaikan baris judul tunggal / metadata

        let score = 0;
        rowCells.forEach(cell => {
            if (!cell) return;
            if (headerKeywords.some(kw => cell === kw || cell.includes(kw))) {
                score += 3;
            }
        });

        // Penalti jika baris berisi angka murni (kemungkinan sudah masuk baris data)
        const numericCells = rowCells.filter(c => /^\d+$/.test(c)).length;
        score -= numericCells;

        if (score > bestScore) {
            bestScore = score;
            headerRowIndex = r;
        }
    }

    // Bangun daftar nama kolom unik dari headerRowIndex
    const rawHeaders = rawMatrix[headerRowIndex];
    const cleanHeaders = [];
    const seenHeaders = {};

    rawHeaders.forEach((h, idx) => {
        let name = String(h || "").replace(/\s+/g, " ").trim();
        if (!name) name = `Kolom_${idx + 1}`;
        if (seenHeaders[name]) {
            seenHeaders[name]++;
            name = `${name}_${seenHeaders[name]}`;
        } else {
            seenHeaders[name] = 1;
        }
        cleanHeaders.push(name);
    });

    // Konversi baris setelah headerRowIndex menjadi array of objects
    const parsedRows = [];
    for (let r = headerRowIndex + 1; r < rawMatrix.length; r++) {
        const rowArr = rawMatrix[r];
        if (!rowArr || rowArr.every(cell => String(cell || "").trim() === "")) continue;

        // Lewati baris footer/rekap "Grand Total" / "Total" jika ada di paling bawah
        const firstNonEmpty = String(rowArr.find(c => String(c || "").trim() !== "") || "").trim().toLowerCase();
        if (firstNonEmpty === "total" || firstNonEmpty === "grand total") continue;

        const rowObj = {};
        let hasMeaningfulValue = false;

        cleanHeaders.forEach((colName, colIdx) => {
            let val = rowArr[colIdx] !== undefined && rowArr[colIdx] !== null ? String(rowArr[colIdx]).trim() : "";
            const lk = colName.toLowerCase();

            if (lk.includes('date') || lk.includes('tanggal') || lk.includes('tgl')) {
                val = formatDateValue(val);
            }

            if (val !== "") hasMeaningfulValue = true;
            rowObj[colName] = val;
        });

        // Pastikan baris punya Status atau minimal 3 kolom terisi
        const filledCols = Object.values(rowObj).filter(v => v !== "").length;
        if (hasMeaningfulValue && filledCols >= 2) {
            // Normalisasi jika kolom status kosong pada export monitoring -> default ON_DELIVERY
            for (let k in rowObj) {
                if (k.toLowerCase() === 'status' && !rowObj[k]) {
                    rowObj[k] = 'ON_DELIVERY';
                }
            }
            parsedRows.push(rowObj);
        }
    }

    return parsedRows;
}

// ATURAN SLA EKSPEDISI
function getTransporterSLA(transporterName) {
    if (!transporterName) return 7;
    const t = transporterName.toUpperCase();
    if (t.includes("WIRA TRANS MANDIRI")) return 1;
    if (t.includes("RESWARA PRIMA EXPRESS")) return 2;
    if (t.includes("MAERSK")) return 2;
    if (t.includes("HUMALA GIAT MANDIRI")) return 3;
    return 7;
}

// Ekstraksi Tanggal Tiket dari Nomor TTSJ atau kolom tanggal
function extractDateFromRow(row) {
    for (let k in row) {
        const val = String(row[k]);
        const match = val.match(/20\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])/);
        if (match) {
            const str = match[0];
            const y = parseInt(str.substring(0, 4));
            const m = parseInt(str.substring(4, 6)) - 1;
            const d = parseInt(str.substring(6, 8));
            return new Date(y, m, d);
        }
    }

    for (let k in row) {
        const lk = k.toLowerCase();
        if (lk.includes('date') || lk.includes('tanggal') || lk.includes('tgl')) {
            const val = String(row[k]).trim();
            const parts = val.split(/[-/]/);
            if (parts.length === 3) {
                if (parts[0].length === 4) {
                    return new Date(`${parts[0]}-${parts[1]}-${parts[2]}`);
                }
                return new Date(`${parts[2]}-${parts[1]}-${parts[0]}`);
            }
        }
    }
    return new Date();
}

// Hitung SLA per baris (dipakai di tabel & export Excel)
function evaluateRowSLA(row, todayRef) {
    let statusVal = "";
    let transpVal = "";
    for (let key in row) {
        let lKey = key.toLowerCase();
        if (lKey === 'status') statusVal = String(row[key]).trim().toUpperCase();
        if (lKey.includes('transporter') || lKey.includes('ekspedisi') || lKey.includes('vendor')) {
            transpVal = String(row[key]).trim();
        }
    }

    const maxSla = getTransporterSLA(transpVal);

    if (statusVal.includes('DELIVERED')) {
        return {
            statusVal,
            transpVal,
            diffDays: 0,
            maxSla,
            slaStatus: 'Selesai (Delivered)',
            badgeHtml: `<span class="text-emerald-600 font-semibold text-[11px]"><i class="fa-solid fa-check"></i> Selesai</span>`
        };
    }

    if (statusVal.includes('CANCEL')) {
        return {
            statusVal,
            transpVal,
            diffDays: 0,
            maxSla,
            slaStatus: 'Canceled',
            badgeHtml: `<span class="text-rose-500 font-semibold text-[11px]">Canceled</span>`
        };
    }

    if (statusVal.includes('ON_DELIVERY') || statusVal.includes('ON DELIVERY') || statusVal.includes('TRANSIT') || statusVal.includes('OPEN')) {
        const ticketDate = extractDateFromRow(row);
        ticketDate.setHours(0, 0, 0, 0);
        const diffDays = Math.max(0, Math.floor((todayRef - ticketDate) / (1000 * 60 * 60 * 24)));

        if (diffDays > maxSla) {
            const overdueDays = diffDays - maxSla;
            return {
                statusVal,
                transpVal,
                diffDays,
                maxSla,
                slaStatus: `Overdue ${overdueDays} Hari (Jalan ${diffDays}/${maxSla} Hari)`,
                badgeHtml: `
                    <span class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[10px] font-bold bg-rose-50 text-rose-600 border border-rose-200">
                        <i class="fa-solid fa-triangle-exclamation"></i> Overdue ${overdueDays} Hari (Jalan ${diffDays} Hari)
                    </span>
                `
            };
        }

        return {
            statusVal,
            transpVal,
            diffDays,
            maxSla,
            slaStatus: `On-Track (Hari ke-${diffDays}/${maxSla})`,
            badgeHtml: `
                <span class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[10px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-100">
                    <i class="fa-solid fa-clock"></i> On-Track (Hari ke-${diffDays}/${maxSla})
                </span>
            `
        };
    }

    return {
        statusVal,
        transpVal,
        diffDays: 0,
        maxSla,
        slaStatus: statusVal || '-',
        badgeHtml: `<span class="text-indigo-600 font-semibold text-[11px]">${statusVal || '-'}</span>`
    };
}

function switchTab(tab) {
    const tabOverview = document.getElementById('tabOverview');
    const tabTransporter = document.getElementById('tabTransporter');
    const tabArchive = document.getElementById('tabArchive');
    const navOverview = document.getElementById('navOverview');
    const navTransporter = document.getElementById('navTransporter');
    const navArchive = document.getElementById('navArchive');
    const headerTitle = document.getElementById('headerTitle');
    const headerSub = document.getElementById('headerSub');

    tabOverview.classList.add('hidden');
    tabTransporter.classList.add('hidden');
    tabArchive.classList.add('hidden');
    
    const activeNav = "flex items-center gap-3.5 px-3.5 py-3 bg-indigo-600 text-white rounded-xl font-medium text-xs shadow-sm shadow-indigo-500/20 transition-all";
    const inactiveNav = "flex items-center gap-3.5 px-3.5 py-3 hover:bg-slate-900 text-slate-400 hover:text-slate-100 rounded-xl font-medium text-xs transition-all";

    navOverview.className = inactiveNav;
    navTransporter.className = inactiveNav;
    navArchive.className = inactiveNav;

    if (tab === 'overview') {
        tabOverview.classList.remove('hidden');
        navOverview.className = activeNav;
        headerTitle.innerText = "Status Pengiriman & Delivery Ticket";
        headerSub.innerText = "Monitoring muatan, tracking SLA batas kirim, dan auto reminder Fonnte WhatsApp";
    } else if (tab === 'transporter') {
        tabTransporter.classList.remove('hidden');
        navTransporter.className = activeNav;
        headerTitle.innerText = "Performance Per Transporter";
        headerSub.innerText = "Evaluasi rasio keberhasilan vendor dan muatan berjalan";
        renderTransporterCards(filteredData);
    } else if (tab === 'archive') {
        tabArchive.classList.remove('hidden');
        navArchive.className = activeNav;
        headerTitle.innerText = "Arsip Kartu Pengiriman (Firebase)";
        headerSub.innerText = "Riwayat data pengiriman harian yang tersimpan di cloud database";
        renderArchiveGrid();
    }
}

function formatDateValue(val) {
    if (!val) return "";
    if (val instanceof Date && !isNaN(val)) {
        let d = String(val.getDate()).padStart(2, '0');
        let m = String(val.getMonth() + 1).padStart(2, '0');
        return `${d}-${m}-${val.getFullYear()}`;
    }
    const str = String(val).trim();
    // Ubah format YYYY-MM-DD atau YYYY/MM/DD menjadi DD-MM-YYYY
    const isoMatch = str.match(/^(20\d{2})[-/](0[1-9]|1[0-2])[-/](0[1-9]|[12]\d|3[01])/);
    if (isoMatch) {
        return `${isoMatch[3]}-${isoMatch[2]}-${isoMatch[1]}`;
    }
    // Ubah format DD/MM/YYYY menjadi DD-MM-YYYY
    const slashMatch = str.match(/^(0[1-9]|[12]\d|3[01])\/(0[1-9]|1[0-2])\/(20\d{2})/);
    if (slashMatch) {
        return `${slashMatch[1]}-${slashMatch[2]}-${slashMatch[3]}`;
    }
    // Ubah format M/D/YY (default raw:false SheetJS US date) menjadi DD-MM-YYYY
    const usMatch = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s.*)?$/);
    if (usMatch) {
        const m = usMatch[1].padStart(2, '0');
        const d = usMatch[2].padStart(2, '0');
        const y = usMatch[3].length === 2 ? `20${usMatch[3]}` : usMatch[3];
        return `${d}-${m}-${y}`;
    }
    return str;
}

function enableActionButtons() {
    btnSaveCard.disabled = false;
    btnSaveCard.className = "bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 cursor-pointer px-4 py-2.5 rounded-xl text-xs font-semibold shadow-xs transition flex items-center gap-2";

    if (btnDownloadExcel) {
        btnDownloadExcel.disabled = false;
        btnDownloadExcel.className = "bg-indigo-600 hover:bg-indigo-700 text-white cursor-pointer px-4 py-2.5 rounded-xl text-xs font-semibold shadow-xs transition flex items-center gap-2";
    }
}

// Upload Excel & Auto-Save (Support Format Delivery_Order_Monitoring*.xlsx)
excelUpload.addEventListener('change', function(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = async function(evt) {
        try {
            statusBadge.className = "text-xs bg-indigo-50 text-indigo-600 px-3 py-2 rounded-xl font-semibold border border-indigo-100 flex items-center gap-2";
            statusBadge.innerHTML = `<i class="fa-solid fa-circle-notch fa-spin"></i><span>Membaca format Excel...</span>`;

            const data = new Uint8Array(evt.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            const worksheet = workbook.Sheets[workbook.SheetNames[0]];

            const parsedData = parseTMSExcelWorksheet(worksheet);

            if (!parsedData || parsedData.length === 0) {
                alert("File Excel kosong atau header tabel tidak terdeteksi.");
                statusBadge.className = "text-xs bg-rose-50 text-rose-600 px-3 py-2 rounded-xl font-semibold border border-rose-100 flex items-center gap-2";
                statusBadge.innerHTML = `<span class="w-2 h-2 rounded-full bg-rose-500"></span><span>Format Tidak Sesuai</span>`;
                return;
            }

            globalData = parsedData;
            filteredData = [...globalData];
            processDashboard(filteredData);
            enableActionButtons();

            statusBadge.innerHTML = `<i class="fa-solid fa-cloud-arrow-up fa-fade"></i><span>Menyimpan ke Firebase...</span>`;
            const autoTitle = generateAutoTitle(file.name);
            const newDocId = await saveRecordToFirebase(autoTitle, filteredData);
            currentActiveDocId = newDocId;

            statusBadge.className = "text-xs bg-emerald-50 text-emerald-700 px-3 py-2 rounded-xl font-semibold border border-emerald-100 flex items-center gap-2";
            statusBadge.innerHTML = `<span class="w-2 h-2 rounded-full bg-emerald-500"></span><span>Tersimpan (${globalData.length} Baris)</span>`;

        } catch (err) {
            console.error("Gagal memproses file:", err);
            alert("Terjadi kesalahan saat memproses data Excel.");
            statusBadge.className = "text-xs bg-rose-50 text-rose-600 px-3 py-2 rounded-xl font-semibold border border-rose-100 flex items-center gap-2";
            statusBadge.innerHTML = `<span class="w-2 h-2 rounded-full bg-rose-500"></span><span>Gagal Upload</span>`;
        } finally {
            e.target.value = "";
        }
    };
    reader.readAsArrayBuffer(file);
});

// Simpan Data ke Firestore
async function saveRecordToFirebase(title, dataset) {
    let delivered = 0, onDelivery = 0, canceled = 0;
    dataset.forEach(row => {
        let s = "";
        for (let k in row) {
            if (k.toLowerCase() === 'status') {
                s = String(row[k]).trim().toUpperCase();
                break;
            }
        }
        if (s.includes('DELIVERED')) delivered++;
        else if (s.includes('CANCELED') || s.includes('CANCEL')) canceled++;
        else onDelivery++;
    });

    const dateStr = new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric' });
    const cacheKey = `cache_${Date.now()}`;
    try {
        sessionStorage.setItem(cacheKey, JSON.stringify(dataset));
    } catch(e) {
        console.warn("Storage sesi penuh");
    }

    const docData = {
        title: title,
        total: dataset.length,
        delivered: delivered,
        onDelivery: onDelivery,
        canceled: canceled,
        dateStr: dateStr,
        cacheKey: cacheKey,
        sampleData: JSON.stringify(dataset),
        createdAt: firebase.firestore.FieldValue.serverTimestamp()
    };

    const res = await archivesCol.add(docData);
    return res.id;
}

// Process SLA, Dashboard & Table
function processDashboard(data) {
    let delivered = 0, onDelivery = 0, canceled = 0, totalOverdue = 0;
    let transporterCounts = {};
    let transporterListSet = new Set();
    overdueGroups = {};

    const today = new Date();
    today.setHours(0, 0, 0, 0);

    data.forEach(row => {
        let statusVal = "";
        let transpVal = "Lainnya";
        let ttSJ = "";
        let driver = "";
        let truck = "";
        let shipTo = "";

        for (let key in row) {
            let lKey = key.toLowerCase();
            if (lKey === 'status') statusVal = String(row[key]).trim().toUpperCase();
            if (lKey.includes('transporter') || lKey.includes('ekspedisi') || lKey.includes('vendor')) {
                transpVal = String(row[key]).trim() || "Lainnya";
            }
            if (lKey.includes('ttsj')) ttSJ = String(row[key]).trim();
            if (lKey.includes('driver')) driver = String(row[key]).trim();
            if (lKey.includes('truck') || lKey.includes('nopol') || lKey.includes('vehicle')) truck = String(row[key]).trim();
            if (lKey.includes('ship to') || lKey.includes('area') || lKey.includes('tujuan') || lKey.includes('customer')) {
                if (!shipTo) shipTo = String(row[key]).trim();
            }
        }

        if (statusVal.includes('DELIVERED')) delivered++;
        else if (statusVal.includes('CANCELED') || statusVal.includes('CANCEL')) canceled++;
        else {
            onDelivery++;

            const ticketDate = extractDateFromRow(row);
            ticketDate.setHours(0, 0, 0, 0);
            const diffDays = Math.max(0, Math.floor((today - ticketDate) / (1000 * 60 * 60 * 24)));
            const maxSla = getTransporterSLA(transpVal);

            if (diffDays > maxSla) {
                totalOverdue++;
                if (!overdueGroups[transpVal]) {
                    overdueGroups[transpVal] = [];
                }
                overdueGroups[transpVal].push({
                    ttsj: ttSJ || 'N/A',
                    transporter: transpVal,
                    truck: truck || '-',
                    driver: driver || '-',
                    destination: shipTo || '-',
                    daysRunning: diffDays,
                    slaLimit: maxSla,
                    overdueBy: diffDays - maxSla
                });
            }
        }

        transporterCounts[transpVal] = (transporterCounts[transpVal] || 0) + 1;
        transporterListSet.add(transpVal);
    });

    let selectTransp = document.getElementById('transporterFilterSelect');
    if (selectTransp) {
        let selectHTML = '<option value="ALL">Semua Transporter</option>';
        transporterListSet.forEach(t => {
            selectHTML += `<option value="${t}">${t}</option>`;
        });
        selectTransp.innerHTML = selectHTML;
    }

    document.getElementById('statTotal').innerText = data.length.toLocaleString('id-ID');
    document.getElementById('statDelivered').innerText = delivered.toLocaleString('id-ID');
    document.getElementById('statOnDelivery').innerText = onDelivery.toLocaleString('id-ID');
    document.getElementById('statOverdue').innerText = totalOverdue.toLocaleString('id-ID');
    document.getElementById('statCanceled').innerText = canceled.toLocaleString('id-ID');
    document.getElementById('overdueCountBadge').innerText = totalOverdue;

    if (totalOverdue > 0) {
        btnOpenReminder.disabled = false;
        btnOpenReminder.className = "bg-emerald-600 hover:bg-emerald-700 text-white cursor-pointer px-4 py-2.5 rounded-xl text-xs font-semibold shadow-xs transition flex items-center gap-2 animate-pulse";
    } else {
        btnOpenReminder.disabled = true;
        btnOpenReminder.className = "bg-slate-100 text-slate-400 cursor-not-allowed px-4 py-2.5 rounded-xl text-xs font-semibold transition flex items-center gap-2";
    }

    renderStatusChart(delivered, onDelivery, canceled);
    renderTransporterChart(transporterCounts);
    renderTableWithSLA(data);
}

// Render Tabel dengan Kolom SLA
function renderTableWithSLA(data) {
    if (data.length === 0) {
        document.getElementById('tableHeader').innerHTML = `<tr><th class="p-4 text-center text-slate-400">Tidak ada data</th></tr>`;
        document.getElementById('tableBody').innerHTML = `<tr><td class="p-8 text-center text-slate-400">Data kosong sesuai filter.</td></tr>`;
        return;
    }
    const columns = Object.keys(data[0]);
    let headerHTML = '<tr>';
    columns.forEach(col => {
        headerHTML += `<th class="p-3.5 whitespace-nowrap">${col}</th>`;
    });
    headerHTML += `<th class="p-3.5 whitespace-nowrap bg-slate-100 text-indigo-900">SLA Tracking</th>`;
    headerHTML += '</tr>';
    document.getElementById('tableHeader').innerHTML = headerHTML;

    const today = new Date();
    today.setHours(0, 0, 0, 0);

    let bodyHTML = '';
    data.forEach(row => {
        bodyHTML += '<tr class="hover:bg-slate-50/70 transition-colors">';
        let statusVal = "";

        for (let key in row) {
            let val = row[key];
            let lk = key.toLowerCase();
            if (lk === 'status') statusVal = String(val).toUpperCase();

            if (lk === 'status') {
                let dot = 'bg-indigo-500';
                let badgeStyle = 'bg-indigo-50 text-indigo-700 border-indigo-100';
                if (statusVal.includes('DELIVERED')) {
                    dot = 'bg-emerald-500';
                    badgeStyle = 'bg-emerald-50 text-emerald-700 border-emerald-100';
                } else if (statusVal.includes('ON_DELIVERY') || statusVal.includes('ON DELIVERY')) {
                    dot = 'bg-amber-500';
                    badgeStyle = 'bg-amber-50 text-amber-700 border-amber-100';
                } else if (statusVal.includes('CANCELED') || statusVal.includes('CANCEL')) {
                    dot = 'bg-rose-500';
                    badgeStyle = 'bg-rose-50 text-rose-700 border-rose-100';
                }

                val = `
                    <span class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-[11px] font-semibold border ${badgeStyle}">
                        <span class="w-1.5 h-1.5 rounded-full ${dot}"></span>
                        ${val}
                    </span>
                `;
            }
            bodyHTML += `<td class="p-3.5 whitespace-nowrap">${val !== null && val !== undefined ? val : ''}</td>`;
        }

        const slaInfo = evaluateRowSLA(row, today);
        bodyHTML += `<td class="p-3.5 whitespace-nowrap bg-slate-50/40">${slaInfo.badgeHtml}</td>`;
        bodyHTML += '</tr>';
    });
    document.getElementById('tableBody').innerHTML = bodyHTML;
}

// ===================================================
// EXPORT REPORT KE EXCEL (.XLSX)
// ===================================================
function buildExcelWorkbookFromRows(rows, reportTitle) {
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    const detailRows = rows.map(row => {
        const slaInfo = evaluateRowSLA(row, today);
        return {
            ...row,
            "Batas SLA (Hari)": slaInfo.maxSla,
            "Hari Berjalan": slaInfo.statusVal.includes('ON_DELIVERY') || slaInfo.statusVal.includes('ON DELIVERY') ? slaInfo.diffDays : 0,
            "SLA Tracking": slaInfo.slaStatus
        };
    });

    const summaryMap = {};
    rows.forEach(row => {
        let transp = "Lainnya";
        let status = "";
        for (let k in row) {
            let lk = k.toLowerCase();
            if (lk.includes('transporter') || lk.includes('ekspedisi')) transp = String(row[k]).trim() || "Lainnya";
            if (lk === 'status') status = String(row[k]).trim().toUpperCase();
        }
        if (!summaryMap[transp]) {
            summaryMap[transp] = {
                "Transporter": transp,
                "Batas SLA (Hari)": getTransporterSLA(transp),
                "Total Shipment": 0,
                "Delivered": 0,
                "On Delivery": 0,
                "Canceled": 0,
                "Manual / Lainnya": 0
            };
        }
        summaryMap[transp]["Total Shipment"]++;
        if (status.includes('DELIVERED')) summaryMap[transp]["Delivered"]++;
        else if (status.includes('ON_DELIVERY') || status.includes('ON DELIVERY')) summaryMap[transp]["On Delivery"]++;
        else if (status.includes('CANCEL')) summaryMap[transp]["Canceled"]++;
        else summaryMap[transp]["Manual / Lainnya"]++;
    });

    const summaryRows = Object.values(summaryMap).map(item => ({
        ...item,
        "Success Rate (%)": item["Total Shipment"] > 0 ? Math.round((item["Delivered"] / item["Total Shipment"]) * 100) : 0
    }));

    const wb = XLSX.utils.book_new();
    const wsDetail = XLSX.utils.json_to_sheet(detailRows);
    const wsSummary = XLSX.utils.json_to_sheet(summaryRows);

    XLSX.utils.book_append_sheet(wb, wsDetail, "Detail Pengiriman");
    XLSX.utils.book_append_sheet(wb, wsSummary, "Ringkasan Transporter");

    const safeFileName = (reportTitle || "Report_TMS")
        .replace(/[^a-zA-Z0-9_-]+/g, "_")
        .replace(/_+/g, "_");
    const stamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `${safeFileName}_${stamp}.xlsx`);
}

function exportFilteredToExcel() {
    const term = (searchInput ? searchInput.value : "").trim().toLowerCase();
    const rowsToExport = term
        ? filteredData.filter(row => Object.values(row).some(val => String(val).toLowerCase().includes(term)))
        : filteredData;

    if (!rowsToExport || rowsToExport.length === 0) {
        alert("Tidak ada data pengiriman untuk diunduh.");
        return;
    }

    const activeCard = firebaseList.find(x => x.id === currentActiveDocId);
    const title = activeCard ? activeCard.title : "Report_TMS_Update";
    buildExcelWorkbookFromRows(rowsToExport, title);
}

function exportArchiveCardToExcel(id) {
    const item = firebaseList.find(x => x.id === id);
    if (!item) return;

    let rows = null;
    if (item.sampleData) {
        rows = JSON.parse(item.sampleData);
    } else if (item.cacheKey && sessionStorage.getItem(item.cacheKey)) {
        rows = JSON.parse(sessionStorage.getItem(item.cacheKey));
    } else if (item.data && Array.isArray(item.data)) {
        rows = item.data;
    }

    if (!rows || rows.length === 0) {
        alert("Data rincian pada kartu ini tidak tersedia.");
        return;
    }

    buildExcelWorkbookFromRows(rows, item.title || "Arsip_TMS");
}

// ===================================================
// 2. FONNTE & WHATSAPP AUTO REMINDER MODAL
// ===================================================
function openReminderModal() {
    const container = document.getElementById('reminderContent');
    const keys = Object.keys(overdueGroups);

    if (keys.length === 0) {
        container.innerHTML = `
            <div class="p-8 text-center text-slate-400">
                <i class="fa-solid fa-circle-check text-emerald-500 text-3xl mb-2"></i>
                <p class="font-bold text-slate-700 text-sm">Semua Pengiriman Masih Sesuai SLA!</p>
                <p class="text-xs text-slate-400">Tidak ada pengiriman ON_DELIVERY yang melewati batas waktu.</p>
            </div>
        `;
    } else {
        let html = '';
        keys.forEach(transp => {
            const items = overdueGroups[transp];
            const count = items.length;

            const docParam = currentActiveDocId || (firebaseList[0] ? firebaseList[0].id : '');
            const updateLink = `${BASE_UPDATE_URL}?docId=${docParam}&vendor=${encodeURIComponent(transp)}`;

            let listTTSJ = items.map((item, idx) => `${idx + 1}. *${item.ttsj}* (Tujuan: ${item.destination})`).join("\n");

            let textWA = `Hi Tim *${transp}*,\n\nMohon bantuannya untuk TTSJ berikut apakah sudah terkirim semua?\n${listTTSJ}\n\nSilakan klik link berikut untuk update status pengiriman dan nomor Delivery Ticket (DT):\n👉 ${updateLink}\n\nTerima kasih atas kerja samanya! 🙏`;

            const encodedText = encodeURIComponent(textWA);

            html += `
                <div class="bg-slate-50 p-4 rounded-2xl border border-slate-200/80 space-y-3">
                    <div class="flex flex-wrap justify-between items-center gap-2">
                        <div>
                            <h4 class="font-bold text-slate-900 text-xs flex items-center gap-2">
                                <i class="fa-solid fa-truck text-indigo-600"></i> ${transp}
                            </h4>
                            <p class="text-[11px] text-rose-500 font-semibold">${count} Tiket Melewati SLA</p>
                        </div>
                        <div class="flex items-center gap-2">
                            <button onclick="sendFonnteBlast('${transp}')" class="px-3.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-semibold flex items-center gap-1.5 shadow-xs transition">
                                <i class="fa-solid fa-paper-plane"></i> Blast Fonnte
                            </button>
                            <a href="https://wa.me/?text=${encodedText}" target="_blank" class="px-3 py-1.5 bg-slate-900 hover:bg-slate-800 text-white rounded-xl text-xs font-semibold flex items-center gap-1.5 shadow-xs transition">
                                <i class="fa-brands fa-whatsapp"></i> Manual WA
                            </a>
                        </div>
                    </div>
                    <div class="bg-white p-3 rounded-xl border border-slate-200 text-[11px] font-mono text-slate-600 whitespace-pre-wrap max-h-36 overflow-y-auto leading-relaxed">${textWA}</div>
                </div>
            `;
        });
        container.innerHTML = html;
    }

    document.getElementById('reminderModal').classList.remove('hidden');
}

function closeReminderModal() {
    document.getElementById('reminderModal').classList.add('hidden');
}

// Fungsi Mengirim Blast langsung via Fonnte API
async function sendFonnteBlast(transporterName) {
    const targetGroup = WA_GROUP_IDS[transporterName];
    if (!targetGroup) {
        alert(`ID Grup WhatsApp untuk ${transporterName} belum dikonfigurasi pada objek WA_GROUP_IDS di app.js.`);
        return;
    }

    const docParam = currentActiveDocId || (firebaseList[0] ? firebaseList[0].id : '');
    const updateLink = `${BASE_UPDATE_URL}?docId=${docParam}&vendor=${encodeURIComponent(transporterName)}`;

    const items = overdueGroups[transporterName] || [];
    let listTTSJ = items.map((item, idx) => `${idx + 1}. *${item.ttsj}* (Tujuan: ${item.destination})`).join("\n");

    const message = `Hi Tim *${transporterName}*,\n\nMohon bantuannya untuk TTSJ berikut apakah sudah terkirim semua?\n${listTTSJ}\n\nSilakan klik link berikut untuk update status pengiriman dan nomor Delivery Ticket (DT):\n👉 ${updateLink}\n\nTerima kasih atas kerja samanya! 🙏`;

    try {
        const response = await fetch("https://api.fonnte.com/send", {
            method: "POST",
            headers: {
                "Authorization": FONNTE_TOKEN
            },
            body: new URLSearchParams({
                target: targetGroup,
                message: message,
                countryCode: "62"
            })
        });

        const result = await response.json();
        if (result.status) {
            alert(`Pesan berhasil dikirim via Fonnte ke grup WhatsApp ${transporterName}!`);
        } else {
            alert(`Fonnte respon: ${result.reason || "Pastikan device connected dan target valid"}`);
        }
    } catch (err) {
        console.error(err);
        alert("Gagal koneksi ke server Fonnte.");
    }
}

// Chart Logic
function renderStatusChart(del, onDel, can) {
    const ctx = document.getElementById('statusChart').getContext('2d');
    if (statusChartInstance) statusChartInstance.destroy();

    statusChartInstance = new Chart(ctx, {
        type: 'doughnut',
        data: {
            labels: ['Delivered', 'On Delivery', 'Canceled'],
            datasets: [{
                data: [del, onDel, can],
                backgroundColor: ['#10b981', '#f59e0b', '#f43f5e'],
                borderWidth: 3,
                borderColor: '#ffffff'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { position: 'bottom', labels: { boxWidth: 10, font: { family: 'Plus Jakarta Sans', size: 11, weight: '500' } } }
            },
            cutout: '72%'
        }
    });
}

function renderTransporterChart(transpMap) {
    const sorted = Object.entries(transpMap).sort((a,b) => b[1] - a[1]).slice(0, 5);
    const labels = sorted.map(item => item[0]);
    const counts = sorted.map(item => item[1]);

    const ctx = document.getElementById('transporterChart').getContext('2d');
    if (transporterChartInstance) transporterChartInstance.destroy();

    transporterChartInstance = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: labels,
            datasets: [{
                label: 'Jumlah Shipment',
                data: counts,
                backgroundColor: '#6366f1',
                borderRadius: 10
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { display: false } },
            scales: {
                y: { beginAtZero: true, grid: { color: '#f1f5f9' }, ticks: { font: { family: 'Plus Jakarta Sans', size: 10 } } },
                x: { grid: { display: false }, ticks: { font: { family: 'Plus Jakarta Sans', size: 10, weight: '600' } } }
            }
        }
    });
}

// Filter Logic
searchInput.addEventListener('keyup', function(e) {
    const term = e.target.value.toLowerCase();
    const searched = filteredData.filter(row => {
        return Object.values(row).some(val => String(val).toLowerCase().includes(term));
    });
    renderTableWithSLA(searched);
});

function applyDateFilters() {
    if (globalData.length === 0) return;
    const monthVal = document.getElementById('filterMonth').value;
    const startDateVal = document.getElementById('filterStartDate').value;
    const endDateVal = document.getElementById('filterEndDate').value;

    filteredData = globalData.filter(row => {
        let rowDateStr = "";
        for (let key in row) {
            if (key.toLowerCase().includes('date') || key.toLowerCase().includes('tanggal')) {
                rowDateStr = String(row[key]);
                break;
            }
        }
        if (!rowDateStr) return true;
        let parts = rowDateStr.split('-');
        if (parts.length !== 3) return true;
        let rDate = new Date(`${parts[2]}-${parts[1]}-${parts[0]}`);
        if (isNaN(rDate)) return true;

        if (monthVal !== "ALL" && parts[1] !== monthVal) return false;
        if (startDateVal && rDate < new Date(startDateVal)) return false;
        if (endDateVal && rDate > new Date(endDateVal)) return false;
        return true;
    });

    processDashboard(filteredData);
}

function resetDateFilters() {
    document.getElementById('filterMonth').value = "ALL";
    document.getElementById('filterStartDate').value = "";
    document.getElementById('filterEndDate').value = "";
    filteredData = [...globalData];
    processDashboard(filteredData);
}

function renderTransporterCards(data, filterTransp = "ALL") {
    const grid = document.getElementById('transporterCardsGrid');
    if (!data || data.length === 0) {
        grid.innerHTML = `<div class="col-span-full bg-white p-12 rounded-3xl text-center text-slate-400 border border-slate-200/80">Belum ada data transporter dimuat.</div>`;
        return;
    }

    let mapTransp = {};
    data.forEach(row => {
        let transp = "Lainnya";
        let status = "";
        for (let k in row) {
            let lk = k.toLowerCase();
            if (lk.includes('transporter') || lk.includes('ekspedisi')) transp = String(row[k]).trim() || "Lainnya";
            if (lk === 'status') status = String(row[k]).trim().toUpperCase();
        }

        if (filterTransp !== "ALL" && transp !== filterTransp) return;

        if (!mapTransp[transp]) {
            mapTransp[transp] = { total: 0, delivered: 0, onDelivery: 0, canceled: 0 };
        }
        mapTransp[transp].total++;
        if (status.includes('DELIVERED')) mapTransp[transp].delivered++;
        else if (status.includes('CANCELED') || status.includes('CANCEL')) mapTransp[transp].canceled++;
        else mapTransp[transp].onDelivery++;
    });

    let html = '';
    for (let [name, stat] of Object.entries(mapTransp)) {
        let successRate = stat.total > 0 ? Math.round((stat.delivered / stat.total) * 100) : 0;
        let slaHari = getTransporterSLA(name);
        html += `
            <div class="bg-white rounded-3xl border border-slate-200/80 p-6 flex flex-col justify-between card-subtle-glow">
                <div>
                    <div class="flex items-center justify-between mb-5">
                        <div class="flex items-center gap-3.5">
                            <div class="w-11 h-11 bg-slate-50 text-indigo-600 rounded-2xl flex items-center justify-center font-bold border border-slate-100">
                                <i class="fa-solid fa-truck text-base"></i>
                            </div>
                            <div>
                                <h3 class="font-bold text-slate-900 text-sm">${name}</h3>
                                <p class="text-[11px] text-slate-400 font-medium">Batas SLA: <b>${slaHari} Hari</b></p>
                            </div>
                        </div>
                    </div>

                    <div class="space-y-3 mb-6">
                        <div class="flex justify-between text-xs font-semibold text-slate-600 bg-slate-50/80 p-3 rounded-2xl border border-slate-100">
                            <span>Total Shipment:</span>
                            <span class="text-slate-900 font-bold">${stat.total} Muatan</span>
                        </div>
                        <div class="grid grid-cols-3 gap-2 text-center text-xs">
                            <div class="bg-emerald-50/50 text-emerald-700 p-2.5 rounded-2xl border border-emerald-100/60">
                                <p class="font-extrabold text-sm">${stat.delivered}</p>
                                <span class="text-[10px] font-medium text-emerald-600">Delivered</span>
                            </div>
                            <div class="bg-amber-50/50 text-amber-700 p-2.5 rounded-2xl border border-amber-100/60">
                                <p class="font-extrabold text-sm">${stat.onDelivery}</p>
                                <span class="text-[10px] font-medium text-amber-600">On Delivery</span>
                            </div>
                            <div class="bg-rose-50/50 text-rose-700 p-2.5 rounded-2xl border border-rose-100/60">
                                <p class="font-extrabold text-sm">${stat.canceled}</p>
                                <span class="text-[10px] font-medium text-rose-600">Canceled</span>
                            </div>
                        </div>
                    </div>
                </div>

                <div>
                    <div class="flex justify-between items-center text-xs mb-1.5 font-semibold text-slate-400">
                        <span>Tingkat Keberhasilan Kirim</span>
                        <span class="text-slate-800 font-bold">${successRate}%</span>
                    </div>
                    <div class="w-full bg-slate-100 h-2 rounded-full overflow-hidden">
                        <div class="bg-indigo-600 h-full rounded-full transition-all duration-500" style="width: ${successRate}%"></div>
                    </div>
                </div>
            </div>
        `;
    }
    grid.innerHTML = html;
}

function filterTransporterDetail(val) {
    renderTransporterCards(filteredData, val);
}

// Render Arsip Firebase
function renderArchiveGrid() {
    const grid = document.getElementById('archiveGrid');
    if (!grid) return;

    if (firebaseList.length === 0) {
        grid.innerHTML = `
            <div class="col-span-full bg-white p-12 rounded-3xl border border-slate-200/80 text-center text-slate-400">
                <div class="w-14 h-14 rounded-2xl bg-slate-50 flex items-center justify-center mx-auto mb-3 text-slate-400 text-xl border border-slate-100">
                    <i class="fa-solid fa-box-archive"></i>
                </div>
                <p class="font-semibold text-sm text-slate-700">Belum ada kartu tersimpan</p>
            </div>
        `;
        return;
    }

    let html = '';
    firebaseList.forEach(item => {
        const totalCount = item.total || (item.data ? item.data.length : 0);
        html += `
            <div class="bg-white rounded-3xl border border-slate-200/80 p-6 flex flex-col justify-between card-subtle-glow">
                <div>
                    <div class="flex items-start justify-between gap-3 mb-3">
                        <div class="flex items-center gap-3">
                            <div class="w-10 h-10 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center text-base border border-indigo-100/60 font-bold">
                                <i class="fa-regular fa-calendar-check"></i>
                            </div>
                            <div>
                                <h3 class="font-bold text-slate-900 text-sm tracking-tight line-clamp-1">${item.title || 'Pengiriman'}</h3>
                                <p class="text-[11px] text-slate-400">${item.dateStr || '-'}</p>
                            </div>
                        </div>
                        <button onclick="deleteCard('${item.id}')" class="text-slate-400 hover:text-rose-500 w-8 h-8 rounded-lg flex items-center justify-center hover:bg-rose-50 transition">
                            <i class="fa-regular fa-trash-can text-xs"></i>
                        </button>
                    </div>

                    <div class="grid grid-cols-3 gap-2.5 my-5">
                        <div class="bg-slate-50 p-3 rounded-2xl border border-slate-100 text-center">
                            <p class="text-[10px] text-slate-400 font-bold uppercase tracking-wider">Total</p>
                            <p class="text-base font-extrabold text-slate-800 mt-0.5">${totalCount}</p>
                        </div>
                        <div class="bg-emerald-50/60 p-3 rounded-2xl border border-emerald-100/60 text-center">
                            <p class="text-[10px] text-emerald-600 font-bold uppercase tracking-wider">Delivered</p>
                            <p class="text-base font-extrabold text-emerald-700 mt-0.5">${item.delivered || 0}</p>
                        </div>
                        <div class="bg-amber-50/60 p-3 rounded-2xl border border-amber-100/60 text-center">
                            <p class="text-[10px] text-amber-600 font-bold uppercase tracking-wider">On Delivery</p>
                            <p class="text-base font-extrabold text-amber-600 mt-0.5">${item.onDelivery || 0}</p>
                        </div>
                    </div>
                </div>

                <div class="flex items-center gap-2">
                    <button onclick="loadCard('${item.id}')" class="flex-1 py-2.5 bg-slate-900 hover:bg-indigo-600 text-white rounded-xl text-xs font-semibold shadow-xs transition duration-200 flex items-center justify-center gap-2">
                        <i class="fa-solid fa-arrow-up-right-from-square text-[11px]"></i>
                        <span>Buka Data</span>
                    </button>
                    <button onclick="exportArchiveCardToExcel('${item.id}')" title="Download Report Excel" class="py-2.5 px-3.5 bg-emerald-50 hover:bg-emerald-600 text-emerald-700 hover:text-white border border-emerald-200 rounded-xl text-xs font-semibold transition duration-200 flex items-center justify-center gap-1.5">
                        <i class="fa-solid fa-file-excel"></i>
                        <span>Excel</span>
                    </button>
                </div>
            </div>
        `;
    });
    grid.innerHTML = html;
}

function loadCard(id) {
    const item = firebaseList.find(x => x.id === id);
    if (!item) return;

    currentActiveDocId = id;

    let loadedRows = null;
    if (item.sampleData) {
        loadedRows = JSON.parse(item.sampleData);
    } else if (item.cacheKey && sessionStorage.getItem(item.cacheKey)) {
        loadedRows = JSON.parse(sessionStorage.getItem(item.cacheKey));
    } else if (item.data && Array.isArray(item.data)) {
        loadedRows = item.data;
    }

    if (loadedRows) {
        globalData = loadedRows;
        filteredData = [...globalData];
        enableActionButtons();
        statusBadge.className = "text-xs bg-indigo-50 text-indigo-700 px-3 py-2 rounded-xl font-semibold border border-indigo-100 flex items-center gap-2";
        statusBadge.innerHTML = `<span class="w-2 h-2 rounded-full bg-indigo-500"></span><span>Memuat: ${item.title}</span>`;
        processDashboard(filteredData);
        switchTab('overview');
    } else {
        alert("Rincian baris data pada kartu ini tidak tersedia.");
    }
}

async function deleteCard(id) {
    if (!confirm("Hapus kartu arsip ini dari database?")) return;
    try {
        await archivesCol.doc(id).delete();
    } catch(e) {
        console.error("Gagal menghapus:", e);
        alert("Gagal menghapus kartu.");
    }
}

function openSaveModal() {
    if (globalData.length === 0) return;
    document.getElementById('modalTotalRows').innerText = filteredData.length;
    document.getElementById('archiveTitleInput').value = generateAutoTitle();
    document.getElementById('saveModal').classList.remove('hidden');
}

function closeSaveModal() {
    document.getElementById('saveModal').classList.add('hidden');
}

async function confirmManualSave() {
    const title = document.getElementById('archiveTitleInput').value.trim() || generateAutoTitle();
    closeSaveModal();
    statusBadge.innerHTML = `<i class="fa-solid fa-circle-notch fa-spin"></i><span>Menyimpan...</span>`;
    currentActiveDocId = await saveRecordToFirebase(title, filteredData);
    statusBadge.className = "text-xs bg-emerald-50 text-emerald-700 px-3 py-2 rounded-xl font-semibold border border-emerald-100 flex items-center gap-2";
    statusBadge.innerHTML = `<span class="w-2 h-2 rounded-full bg-emerald-500"></span><span>Kartu Baru Disimpan!</span>`;
    switchTab('archive');
}
