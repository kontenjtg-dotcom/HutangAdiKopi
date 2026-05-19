<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Aplikasi Catat Hutang Mobile v6</title>
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <style>
        :root {
            --primary: #4f46e5;
            --primary-hover: #4338ca;
            --bg: #f3f4f6;
            --card-bg: #ffffff;
            --text-main: #1f2937;
            --text-muted: #6b7280;
            --border: #e5e7eb;
            --success: #10b981;
            --danger: #ef4444;
            --warning: #f59e0b;
            --info: #06b6d4;
        }

        * {
            box-sizing: border-box;
            margin: 0;
            padding: 0;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
        }

        body {
            background-color: var(--bg);
            color: var(--text-main);
            padding: 12px;
            font-size: 14px;
        }

        .container {
            max-width: 480px;
            margin: 0 auto;
        }

        header {
            text-align: center;
            margin-bottom: 16px;
            padding: 12px 0;
            background: var(--primary);
            color: white;
            border-radius: 12px;
            box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
        }

        header h1 {
            font-size: 1.2rem;
            font-weight: 700;
        }

        .card {
            background: var(--card-bg);
            border-radius: 12px;
            padding: 16px;
            margin-bottom: 16px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.05);
            border: 1px solid var(--border);
        }

        .card-title {
            font-size: 1rem;
            font-weight: 600;
            margin-bottom: 12px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            color: var(--primary);
        }

        .dashboard-summary {
            background: #fee2e2;
            border: 1px solid #fecaca;
            padding: 12px;
            border-radius: 8px;
            margin-bottom: 14px;
            text-align: center;
        }
        .dashboard-summary .summary-title {
            font-size: 11px;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            color: #991b1b;
            font-weight: 700;
        }
        .dashboard-summary .summary-value {
            font-size: 20px;
            font-weight: 800;
            color: var(--danger);
            margin-top: 2px;
        }

        .form-group {
            margin-bottom: 12px;
        }

        .form-group label {
            display: block;
            font-weight: 500;
            margin-bottom: 4px;
            color: var(--text-main);
        }

        .form-control {
            width: 100%;
            padding: 10px;
            border: 1px solid var(--border);
            border-radius: 8px;
            font-size: 14px;
            background-color: #f9fafb;
            outline: none;
            transition: border-color 0.2s;
        }

        .form-control:focus {
            border-color: var(--primary);
            background-color: #fff;
        }

        .row-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 10px;
        }

        .btn {
            display: block;
            width: 100%;
            padding: 12px;
            border: none;
            border-radius: 8px;
            font-size: 14px;
            font-weight: 600;
            cursor: pointer;
            text-align: center;
            transition: background 0.2s;
        }

        .btn-primary { background: var(--primary); color: white; }
        .btn-primary:hover { background: var(--primary-hover); }
        .btn-secondary { background: #e5e7eb; color: var(--text-main); margin-top: 8px; }
        .btn-success { background: var(--success); color: white; }
        .btn-danger-all { background: var(--danger); color: white; margin-bottom: 12px; padding: 10px; font-weight: bold;}

        .hidden { display: none !important; }

        /* Sync Data & Backup Area */
        .sync-box {
            background: #f0fdf4;
            border: 1px dashed var(--success);
            border-radius: 8px;
            padding: 12px;
            margin-bottom: 14px;
        }
        .grid-buttons {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 8px;
            margin-top: 8px;
        }
        .btn-sync {
            padding: 8px;
            font-size: 11px;
            font-weight: bold;
            border-radius: 6px;
            border: none;
            cursor: pointer;
            color: white;
            text-align: center;
        }

        /* Database Section */
        .db-item {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 10px 0;
            border-bottom: 1px solid var(--border);
            gap: 10px;
        }
        .db-item:last-child { border-bottom: none; }
        .db-item .menu-name-label { font-weight: 500; flex-grow: 1; word-break: break-word; }
        .db-item input { width: 90px; text-align: right; padding: 6px; }
        .add-db-box { background: #f9fafb; border: 1px dashed #cbd5e1; border-radius: 8px; padding: 12px; margin-bottom: 14px; }

        /* Filter Tabs */
        .filter-tabs {
            display: grid;
            grid-template-columns: 1fr 1fr 1fr;
            gap: 6px;
            margin-bottom: 12px;
        }
        .tab-btn {
            padding: 8px;
            background: #e5e7eb;
            border: none;
            border-radius: 6px;
            font-weight: 600;
            font-size: 12px;
            cursor: pointer;
            text-align: center;
        }
        .tab-btn.active {
            background: var(--primary);
            color: white;
        }

        /* Controls */
        .table-controls {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 12px;
            font-size: 13px;
        }
        .view-select { padding: 4px 6px; border-radius: 6px; border: 1px solid var(--border); }

        /* Card List Hutang */
        .debt-list-item {
            border-left: 4px solid var(--danger);
            background: white;
            padding: 12px;
            border-radius: 0 8px 8px 0;
            margin-bottom: 10px;
            box-shadow: 0 1px 2px rgba(0,0,0,0.05);
        }
        .debt-list-item.lunas { border-left-color: var(--success); }
        .debt-list-item.cicil { border-left-color: var(--warning); }

        .debt-header {
            display: flex;
            justify-content: space-between;
            font-weight: bold;
            margin-bottom: 4px;
        }
        .debt-details { font-size: 12px; color: var(--text-muted); line-height: 1.4; }
        .debt-action { margin-top: 8px; display: flex; gap: 6px; justify-content: flex-end; flex-wrap: wrap; }

        .btn-sm { padding: 6px 10px; font-size: 11px; border-radius: 4px; border: none; cursor: pointer; font-weight: bold; }
        .btn-sm.btn-pay { background: var(--warning); color: white; }
        .btn-sm.btn-edit { background: #3b82f6; color: white; }
        .btn-sm.btn-del { background: #9ca3af; color: white; }

        .status-badge { display: inline-block; padding: 2px 6px; border-radius: 4px; font-size: 10px; font-weight: bold; margin-top: 2px;}
        .bg-danger { background: #fee2e2; color: var(--danger); }
        .bg-success { background: #d1fae5; color: var(--success); }
        .bg-warning { background: #fef3c7; color: var(--warning); }

        /* Pagination */
        .pagination { display: flex; justify-content: center; align-items: center; gap: 12px; margin-top: 16px; }
        .pagination button { padding: 6px 12px; border: 1px solid var(--border); background: white; border-radius: 6px; cursor: pointer; }
        .pagination button:disabled { opacity: 0.5; cursor: not-allowed; }
    </style>
</head>
<body>

<div class="container">
    <header>
        <h1>PENCATATAN HUTANG</h1>
    </header>

    <div class="card">
        <div class="card-title" id="formTitle">Tambah Hutang Baru</div>
        <form id="debtForm">
            <input type="hidden" id="editId">
            
            <div class="form-group">
                <label>Nama Penghutang</label>
                <input type="text" id="buyerName" class="form-control" placeholder="Masukkan nama..." required>
            </div>

            <div class="form-group">
                <label>Pilih Menu</label>
                <select id="menuSelect" class="form-control" onchange="handleMenuChange()">
                    </select>
            </div>

            <div id="customMenuFields" class="hidden">
                <div class="form-group">
                    <label>Nama Menu Custom</label>
                    <input type="text" id="customName" class="form-control" placeholder="Nama makanan/minuman">
                </div>
                <div class="form-group">
                    <label>Harga Satuan (Rp)</label>
                    <input type="number" id="customPrice" class="form-control" placeholder="Harga nominal">
                </div>
            </div>

            <div class="row-grid">
                <div class="form-group">
                    <label>Jumlah Item</label>
                    <input type="number" id="itemQty" class="form-control" value="1" min="1" required>
                </div>
                <div class="form-group">
                    <label>Tanggal Hutang</label>
                    <input type="date" id="debtDate" class="form-control" required>
                </div>
            </div>

            <div class="form-group">
                <label>Tanggal Pelunasan <small style="color:var(--text-muted); font-weight:normal;">(Opsional)</small></label>
                <input type="date" id="paidDate" class="form-control">
            </div>

            <button type="submit" id="submitBtn" class="btn btn-primary">Simpan Catatan</button>
            <button type="button" id="cancelEditBtn" class="btn btn-secondary hidden" onclick="resetForm()">Batal Edit</button>
        </form>
    </div>

    <div class="card">
        <div class="card-title">
            <span>Backup & Restore Data</span>
            <button class="btn-sm btn-primary" style="background:var(--info)" onclick="toggleSyncMenu()">Buka/Tutup Menu</button>
        </div>
        
        <div id="syncMenuSection" class="hidden">
            <div class="sync-box">
                <div style="font-weight: 600; font-size: 13px; color: #166534; margin-bottom: 4px;">📥 Ambil / Cadangkan Data (Export)</div>
                <div class="grid-buttons">
                    <button class="btn-sync" style="background: #15803d;" onclick="exportKeExcel()">Export ke Excel (.xlsx)</button>
                    <button class="btn-sync" style="background: #1e293b;" onclick="exportKeJson()">Export ke JSON (.json)</button>
                </div>
            </div>

            <div class="sync-box" style="background:#fef8e7; border-color: var(--warning);">
                <div style="font-weight: 600; font-size: 13px; color: #854d0e; margin-bottom: 2px;">📤 Masukkan Kembali Data (Import)</div>
                <div style="font-size: 11px; color:#a16207; margin-bottom: 8px;">Pilih file cetakan Excel atau JSON cadangan Anda sebelumnya:</div>
                <input type="file" id="importFile" class="form-control" accept=".xlsx, .xls, .json" style="padding:5px; font-size:12px;" onchange="prosesImportFile(this)">
            </div>
        </div>
    </div>

    <div class="card">
        <div class="card-title">
            <span>Kelola Database Menu</span>
            <button class="btn-sm btn-primary" style="background:#4b5563" onclick="toggleDbMenu()">Buka/Tutup Menu</button>
        </div>
        
        <div id="dbMenuSection" class="hidden">
            <div class="add-db-box">
                <div style="font-weight: 600; margin-bottom: 8px; font-size: 13px; color: #374151;">+ Tambah Menu Baru ke Database</div>
                <div class="form-group">
                    <input type="text" id="newDbName" class="form-control" placeholder="Nama menu baru (ex: Nabati)" style="padding: 6px 10px; font-size: 13px; margin-bottom: 6px;">
                    <input type="number" id="newDbPrice" class="form-control" placeholder="Harga (ex: 2000)" style="padding: 6px 10px; font-size: 13px;">
                </div>
                <button type="button" class="btn-sm btn-success" style="width:100%; padding: 8px;" onclick="addNewItemToDatabase()">Masukkan ke Database</button>
            </div>

            <div style="font-weight: 600; margin-bottom: 6px; font-size: 13px; color: #374151;">List Nominal Harga Terdaftar:</div>
            <div id="dbList">
                </div>
            <button class="btn btn-secondary" onclick="saveDatabasePrices()">Update Semua Nominal Harga</button>
        </div>
    </div>

    <div class="card">
        <div class="card-title">Dashboard Riwayat</div>
        
        <div class="dashboard-summary">
            <div class="summary-title" id="summaryTitleLabel">Total Tagihan Belum Lunas</div>
            <div class="summary-value" id="totalHutangBadge">Rp 0</div>
        </div>

        <div class="filter-tabs">
            <button class="tab-btn active" id="tab-all" onclick="filterStatus('Semua')">Semua</button>
            <button class="tab-btn" id="tab-debt" onclick="filterStatus('Hutang')">Belum Lunas</button>
            <button class="tab-btn" id="tab-paid" onclick="filterStatus('Lunas')">Lunas</button>
        </div>

        <button id="btnLunasiSemua" class="btn btn-danger-all hidden" onclick="aksiLunasiSemua()">⚡ LUNASI SEMUA DATA DI ATAS</button>

        <div class="table-controls">
            <div>
                <input type="text" id="searchName" class="form-control" placeholder="Cari nama..." oninput="renderDebtList()" style="padding: 4px 8px; font-size: 12px; width: 140px;">
            </div>
            <div>
                <label>View:</label>
                <select id="viewSelect" class="view-select" onchange="changeLimit()">
                    <option value="10">10</option>
                    <option value="30">30</option>
                    <option value="50">50</option>
                    <option value="100">100</option>
                </select>
            </div>
        </div>

        <div id="debtContainer">
            </div>

        <div class="pagination">
            <button id="prevBtn" onclick="prevPage()">Prev</button>
            <span id="pageInfo">Halaman 1</span>
            <button id="nextBtn" onclick="nextPage()">Next</button>
        </div>
    </div>
</div>

<script>
    // Database Menu awal
    const defaultMenu = [
        { id: "m1", name: "Indocafe", price: 4000, isDefault: true },
        { id: "m2", name: "Freeze", price: 6000, isDefault: true },
        { id: "m3", name: "Freeze + Susu", price: 8000, isDefault: true },
        { id: "m4", name: "Gabin", price: 3000, isDefault: true }
    ];

    let menuDatabase = JSON.parse(localStorage.getItem('menuDb_v4')) || defaultMenu;
    let debtData = JSON.parse(localStorage.getItem('debtLogs_v4')) || [];

    let currentPage = 1;
    let rowsPerPage = 10;
    let currentFilter = 'Semua';

    document.getElementById('debtDate').value = new Date().toISOString().split('T')[0];

    function renderMenuSelect() {
        const select = document.getElementById('menuSelect');
        select.innerHTML = '';
        menuDatabase.forEach(item => {
            select.innerHTML += `<option value="${item.id}">${item.name} - Rp ${item.price.toLocaleString()}</option>`;
        });
        select.innerHTML += `<option value="custom">Custom Nama & Harga (Input Manual)</option>`;
    }

    function handleMenuChange() {
        const select = document.getElementById('menuSelect');
        const customFields = document.getElementById('customMenuFields');
        if (select.value === 'custom') {
            customFields.classList.remove('hidden');
        } else {
            customFields.classList.add('hidden');
        }
    }

    function toggleDbMenu() {
        const sect = document.getElementById('dbMenuSection');
        sect.classList.toggle('hidden');
        if(!sect.classList.contains('hidden')) renderDbList();
    }

    function toggleSyncMenu() {
        document.getElementById('syncMenuSection').classList.toggle('hidden');
    }

    function renderDbList() {
        const container = document.getElementById('dbList');
        container.innerHTML = '';
        menuDatabase.forEach(item => {
            let deleteBtn = !item.isDefault ? `<button class="btn-sm btn-danger" style="padding: 4px 6px; margin-left: 5px; background: #94a3b8;" onclick="deleteItemFromDatabase('${item.id}')">X</button>` : '';
            container.innerHTML += `
                <div class="db-item">
                    <span class="menu-name-label">${item.name}</span>
                    <div style="display: flex; align-items: center;">
                        <input type="number" id="db_price_${item.id}" class="form-control" value="${item.price}">
                        ${deleteBtn}
                    </div>
                </div>`;
        });
    }

    function addNewItemToDatabase() {
        const nameInput = document.getElementById('newDbName').value.trim();
        const priceInput = parseInt(document.getElementById('newDbPrice').value);
        if (!nameInput || isNaN(priceInput)) { alert('Mohon isi data dengan benar!'); return; }
        
        menuDatabase.push({ id: 'db_' + Date.now(), name: nameInput, price: priceInput, isDefault: false });
        localStorage.setItem('menuDb_v4', JSON.stringify(menuDatabase));
        document.getElementById('newDbName').value = '';
        document.getElementById('newDbPrice').value = '';
        renderMenuSelect(); renderDbList();
        alert('Menu berhasil dimasukkan ke database!');
    }

    function deleteItemFromDatabase(id) {
        if (confirm('Hapus menu dari database?')) {
            menuDatabase = menuDatabase.filter(item => item.id !== id);
            localStorage.setItem('menuDb_v4', JSON.stringify(menuDatabase));
            renderMenuSelect(); renderDbList();
        }
    }

    function saveDatabasePrices() {
        menuDatabase.forEach(item => {
            item.price = parseInt(document.getElementById(`db_price_${item.id}`).value) || 0;
        });
        localStorage.setItem('menuDb_v4', JSON.stringify(menuDatabase));
        renderMenuSelect(); renderDebtList();
        alert('Harga database diperbarui!');
        toggleDbMenu();
    }

    // FORM SUBMIT
    document.getElementById('debtForm').addEventListener('submit', function(e) {
        e.preventDefault();
        
        const editId = document.getElementById('editId').value;
        const name = document.getElementById('buyerName').value;
        const menuId = document.getElementById('menuSelect').value;
        const qty = parseInt(document.getElementById('itemQty').value);
        const dDate = document.getElementById('debtDate').value;
        const pDate = document.getElementById('paidDate').value;

        let menuName = "";
        let unitPrice = 0;

        if (menuId === 'custom') {
            menuName = document.getElementById('customName').value || "Menu Custom";
            unitPrice = parseInt(document.getElementById('customPrice').value) || 0;
        } else {
            const selectedItem = menuDatabase.find(item => item.id === menuId);
            menuName = selectedItem ? selectedItem.name : "Menu";
            unitPrice = selectedItem ? selectedItem.price : 0;
        }

        const totalPrice = unitPrice * qty;

        if (editId) {
            debtData = debtData.map(item => {
                if (item.id == editId) {
                    return {
                        ...item,
                        name: name,
                        menuName: menuName,
                        unitPrice: unitPrice,
                        qty: qty,
                        totalPrice: totalPrice,
                        debtDate: dDate,
                        paidDate: pDate ? pDate : item.paidDate,
                        status: pDate ? 'Lunas' : item.status,
                        remainingDebt: pDate ? 0 : (item.status === 'Lunas' ? 0 : totalPrice)
                    };
                }
                return item;
            });
            alert('Catatan berhasil diperbarui!');
        } else {
            const newDebt = {
                id: Date.now(),
                name: name,
                menuName: menuName,
                unitPrice: unitPrice,
                qty: qty,
                totalPrice: totalPrice,
                remainingDebt: totalPrice,
                debtDate: dDate,
                paidDate: pDate ? pDate : null,
                status: pDate ? 'Lunas' : 'Hutang'
            };
            if(pDate) newDebt.remainingDebt = 0;
            debtData.unshift(newDebt);
            alert('Catatan hutang ditambahkan!');
        }

        localStorage.setItem('debtLogs_v4', JSON.stringify(debtData));
        resetForm();
        renderDebtList();
    });

    function resetForm() {
        document.getElementById('editId').value = '';
        document.getElementById('buyerName').value = '';
        document.getElementById('itemQty').value = '1';
        document.getElementById('customName').value = '';
        document.getElementById('customPrice').value = '';
        document.getElementById('paidDate').value = '';
        document.getElementById('menuSelect').selectedIndex = 0;
        document.getElementById('formTitle').innerText = 'Tambah Hutang Baru';
        document.getElementById('submitBtn').innerText = 'Simpan Catatan';
        document.getElementById('cancelEditBtn').classList.add('hidden');
        handleMenuChange();
    }

    function siapkanEdit(id) {
        const item = debtData.find(d => d.id == id);
        if (!item) return;

        document.getElementById('editId').value = item.id;
        document.getElementById('buyerName').value = item.name;
        document.getElementById('itemQty').value = item.qty;
        document.getElementById('debtDate').value = item.debtDate;
        document.getElementById('paidDate').value = item.paidDate || '';

        const dbMenu = menuDatabase.find(m => m.name === item.menuName);
        if (dbMenu) {
            document.getElementById('menuSelect').value = dbMenu.id;
            document.getElementById('customMenuFields').classList.add('hidden');
        } else {
            document.getElementById('menuSelect').value = 'custom';
            document.getElementById('customMenuFields').classList.remove('hidden');
            document.getElementById('customName').value = item.menuName;
            document.getElementById('customPrice').value = item.unitPrice;
        }

        document.getElementById('formTitle').innerText = 'Edit Catatan';
        document.getElementById('submitBtn').innerText = 'Perbarui Data';
        document.getElementById('cancelEditBtn').classList.remove('hidden');
        window.scrollTo({top: 0, behavior: 'smooth'});
    }

    function bayarHutang(id) {
        const item = debtData.find(d => d.id == id);
        if (!item) return;

        const bayarStr = prompt(`Total Hutang: Rp ${item.totalPrice.toLocaleString()}\nSisa Hutang: Rp ${item.remainingDebt.toLocaleString()}\n\nMasukkan Nominal Pembayaran:`, item.remainingDebt);
        if (bayarStr === null) return;

        const nominalBayar = parseInt(bayarStr);
        if (isNaN(nominalBayar) || nominalBayar <= 0) { alert('Nominal tidak valid!'); return; }

        const hariIni = new Date().toISOString().split('T')[0];

        if (nominalBayar >= item.remainingDebt) {
            item.remainingDebt = 0;
            item.status = 'Lunas';
            item.paidDate = hariIni;
            alert('Pembayaran Lunas!');
        } else {
            item.remainingDebt -= nominalBayar;
            item.status = 'Hutang';
            alert(`Berhasil mencicil! Sisa hutang: Rp ${item.remainingDebt.toLocaleString()}`);
        }

        localStorage.setItem('debtLogs_v4', JSON.stringify(debtData));
        renderDebtList();
    }

    // REVISI FORM REKAP NOTA BILL LUNASI SEMUA
    function aksiLunasiSemua() {
        const dataBelumLunas = debtData.filter(item => {
            const kataKunci = document.getElementById('searchName').value.toLowerCase();
            return item.name.toLowerCase().includes(kataKunci) && item.status !== 'Lunas';
        });

        if (dataBelumLunas.length === 0) {
            alert('Tidak ada data belum lunas untuk dilunasi.');
            return;
        }

        let totalBill = 0;
        let rincianNota = "=== REKAP BILL NOMINAL ===\n\n";
        
        dataBelumLunas.forEach((item, index) => {
            // Ambil harga ter-update dari database menu
            const dbMenu = menuDatabase.find(m => m.name.toLowerCase() === item.menuName.toLowerCase());
            const hargaTerbaru = dbMenu ? dbMenu.price : item.unitPrice;
            
            // Kalkulasi subtotal berdasarkan harga database terbaru
            const kalkulasiTotalItem = hargaTerbaru * item.qty;
            totalBill += kalkulasiTotalItem;
            
            // Format keluaran nota revisi: 1. Indocafe / 6 x 4.000 = 24.000
            rincianNota += `${index + 1}. ${item.menuName} / ${item.qty} x ${hargaTerbaru.toLocaleString('id-ID')} = ${kalkulasiTotalItem.toLocaleString('id-ID')}\n`;
        });

        rincianNota += `\n-----------------------------------\n`;
        rincianNota += `TOTAL YANG HARUS DIBAYAR:\nRp ${totalBill.toLocaleString('id-ID')}\n`;
        rincianNota += `-----------------------------------\n\n`;
        rincianNota += `Apakah Anda ingin MELUNASI SEMUA data di atas sekarang?`;

        if (confirm(rincianNota)) {
            const hariIni = new Date().toISOString().split('T')[0];
            const listIdDilunasi = dataBelumLunas.map(d => d.id);

            debtData = debtData.map(item => {
                if (listIdDilunasi.includes(item.id)) {
                    const dbMenu = menuDatabase.find(m => m.name.toLowerCase() === item.menuName.toLowerCase());
                    const hargaTerbaru = dbMenu ? dbMenu.price : item.unitPrice;
                    const totalBaru = hargaTerbaru * item.qty;

                    return { 
                        ...item, 
                        unitPrice: hargaTerbaru,
                        totalPrice: totalBaru,
                        status: 'Lunas', 
                        remainingDebt: 0, 
                        paidDate: hariIni 
                    };
                }
                return item;
            });

            localStorage.setItem('debtLogs_v4', JSON.stringify(debtData));
            alert('Semua data berhasil dilunasi!');
            filterStatus('Lunas');
        }
    }

    // EXPORT & IMPORT SYSTEM
    function exportKeJson() {
        if(debtData.length === 0) { alert('Tidak ada data riwayat untuk diexport!'); return; }
        const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(debtData, null, 2));
        const downloadAnchor = document.createElement('a');
        downloadAnchor.setAttribute("href", dataStr);
        downloadAnchor.setAttribute("download", `Backup_Hutang_${new Date().toISOString().split('T')[0]}.json`);
        document.body.appendChild(downloadAnchor);
        downloadAnchor.click();
        downloadAnchor.remove();
    }

    function exportKeExcel() {
        if(debtData.length === 0) { alert('Tidak ada data riwayat untuk diexport!'); return; }
        
        const dataExcel = debtData.map((item, idx) => ({
            "No": idx + 1,
            "ID Sistem": item.id,
            "Nama Pelanggan": item.name,
            "Nama Menu": item.menuName,
            "Harga Satuan": item.unitPrice,
            "Jumlah Qty": item.qty,
            "Total Tagihan": item.totalPrice,
            "Sisa Hutang": item.remainingDebt,
            "Tanggal Hutang": item.debtDate,
            "Tanggal Lunas": item.paidDate || "-",
            "Status": item.status
        }));

        const worksheet = XLSX.utils.json_to_sheet(dataExcel);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "Data Hutang");
        XLSX.writeFile(workbook, `Backup_Hutang_${new Date().toISOString().split('T')[0]}.xlsx`);
    }

    function prosesImportFile(input) {
        const file = input.files[0];
        if(!file) return;

        const tipeFile = file.name.split('.').pop().toLowerCase();
        const reader = new FileReader();

        if (tipeFile === 'json') {
            reader.onload = function(e) {
                try {
                    const dataHasilParsing = JSON.parse(e.target.result);
                    validasiDanSimpanDataImport(dataHasilParsing);
                } catch (error) {
                    alert('Gagal membaca file JSON. Format file rusak!');
                }
            };
            reader.readAsText(file);
        } 
        else if (tipeFile === 'xlsx' || tipeFile === 'xls') {
            reader.onload = function(e) {
                try {
                    const dataBinary = e.target.result;
                    const workbook = XLSX.read(dataBinary, { type: 'binary' });
                    const namaSheetPertama = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[namaSheetPertama];
                    const dataMentahExcel = XLSX.utils.sheet_to_json(worksheet);
                    
                    const dataTerformat = dataMentahExcel.map(row => ({
                        id: Number(row["ID Sistem"]) || Date.now() + Math.random(),
                        name: String(row["Nama Pelanggan"] || ""),
                        menuName: String(row["Nama Menu"] || ""),
                        unitPrice: Number(row["Harga Satuan"]) || 0,
                        qty: Number(row["Jumlah Qty"]) || 1,
                        totalPrice: Number(row["Total Tagihan"]) || 0,
                        remainingDebt: Number(row["Sisa Hutang"]) || 0,
                        debtDate: String(row["Tanggal Hutang"] || ""),
                        paidDate: row["Tanggal Lunas"] === "-" ? null : String(row["Tanggal Lunas"]),
                        status: String(row["Status"] || "Hutang")
                    }));

                    validasiDanSimpanDataImport(dataTerformat);
                } catch (error) {
                    alert('Gagal membaca file Excel. Pastikan file sesuai format backup!');
                }
            };
            reader.readAsBinaryString(file);
        } else {
            alert('Format file salah! Hanya menerima ekstensi .xlsx, .xls atau .json');
        }
        input.value = '';
    }

    function validasiDanSimpanDataImport(data) {
        if (!Array.isArray(data) || data.length === 0) {
            alert('Struktur data kosong atau tidak valid!');
            return;
        }

        if (confirm(`Menemukan ${data.length} data. Apakah Anda ingin menimpa/menggabungkannya ke dalam aplikasi?`)) {
            const mapDataLama = new Map(debtData.map(item => [item.id, item]));
            data.forEach(item_baru => {
                if(item_baru.id) mapDataLama.set(item_baru.id, item_baru);
            });
            
            debtData = Array.from(mapDataLama.values());
            debtData.sort((a, b) => b.id - a.id);

            localStorage.setItem('debtLogs_v4', JSON.stringify(debtData));
            alert('Data berhasil di-import masuk ke sistem!');
            renderDebtList();
            toggleSyncMenu();
        }
    }

    function filterStatus(status) {
        currentFilter = status;
        document.querySelectorAll('.tab-btn').forEach(btn => btn.classList.remove('active'));
        if (status === 'Semua') document.getElementById('tab-all').classList.add('active');
        if (status === 'Hutang') document.getElementById('tab-debt').classList.add('active');
        if (status === 'Lunas') document.getElementById('tab-paid').classList.add('active');
        
        currentPage = 1;
        renderDebtList();
    }

    function hapusHutang(id) {
        if(confirm('Hapus data catatan ini?')) {
            debtData = debtData.filter(item => item.id !== id);
            localStorage.setItem('debtLogs_v4', JSON.stringify(debtData));
            renderDebtList();
        }
    }

    function changeLimit() {
        rowsPerPage = parseInt(document.getElementById('viewSelect').value);
        currentPage = 1;
        renderDebtList();
    }

    function prevPage() { if (currentPage > 1) { currentPage--; renderDebtList(); } }
    function nextPage() {
        const filtered = dapatkanDataFiltered();
        const totalPages = Math.ceil(filtered.length / rowsPerPage);
        if (currentPage < totalPages) { currentPage++; renderDebtList(); }
    }

    function dapatkanDataFiltered() {
        const kataKunci = document.getElementById('searchName').value.toLowerCase();
        return debtData.filter(item => {
            const cocokNama = item.name.toLowerCase().includes(kataKunci);
            if (currentFilter === 'Semua') return cocokNama;
            if (currentFilter === 'Hutang') return cocokNama && item.status !== 'Lunas';
            if (currentFilter === 'Lunas') return cocokNama && item.status === 'Lunas';
            return cocokNama;
        });
    }

    function renderDebtList() {
        const container = document.getElementById('debtContainer');
        const btnLunasiSemua = document.getElementById('btnLunasiSemua');
        const totalHutangBadge = document.getElementById('totalHutangBadge');
        const summaryTitleLabel = document.getElementById('summaryTitleLabel');
        const dashboardSummaryBox = document.querySelector('.dashboard-summary');
        
        container.innerHTML = '';
        const dataTerfilter = dapatkanDataFiltered();

        const kataKunciSekarang = document.getElementById('searchName').value.toLowerCase();
        const seluruhBelumLunasTersaring = debtData.filter(item => 
            item.name.toLowerCase().includes(kataKunciSekarang) && item.status !== 'Lunas'
        );
        
        let grandTotalHutang = seluruhBelumLunasTersaring.reduce((sum, item) => sum + item.remainingDebt, 0);
        totalHutangBadge.innerText = `Rp ${grandTotalHutang.toLocaleString()}`;

        if (currentFilter === 'Lunas') {
            summaryTitleLabel.innerText = "Total Riwayat Terbayar (Lunas)";
            let grandTotalLunas = dataTerfilter.reduce((sum, item) => sum + item.totalPrice, 0);
            totalHutangBadge.innerText = `Rp ${grandTotalLunas.toLocaleString()}`;
            totalHutangBadge.style.color = "var(--success)";
            dashboardSummaryBox.style.background = "#d1fae5";
            dashboardSummaryBox.style.borderColor = "#a7f3d0";
            summaryTitleLabel.style.color = "#065f46";
        } else {
            summaryTitleLabel.innerText = kataKunciSekarang ? `Sisa Hutang (${kataKunciSekarang})` : "Total Tagihan Belum Lunas";
            totalHutangBadge.style.color = "var(--danger)";
            dashboardSummaryBox.style.background = "#fee2e2";
            dashboardSummaryBox.style.borderColor = "#fecaca";
            summaryTitleLabel.style.color = "#991b1b";
        }

        if (currentFilter === 'Hutang' && dataTerfilter.length > 0) {
            btnLunasiSemua.classList.remove('hidden');
        } else {
            btnLunasiSemua.classList.add('hidden');
        }

        if(dataTerfilter.length === 0) {
            container.innerHTML = `<p style="text-align:center; color: var(--text-muted); padding:20px 0;">Data tidak ditemukan.</p>`;
            document.getElementById('pageInfo').innerText = `Halaman 1 dari 1`;
            document.getElementById('prevBtn').disabled = true;
            document.getElementById('nextBtn').disabled = true;
            return;
        }

        const totalPages = Math.ceil(dataTerfilter.length / rowsPerPage);
        if(currentPage > totalPages) currentPage = totalPages || 1;
        
        let start = (currentPage - 1) * rowsPerPage;
        let end = start + rowsPerPage;
        let paginatedItems = dataTerfilter.slice(start, end);

        paginatedItems.forEach(item => {
            let statusBadge = "";
            let actionButtons = "";

            if (item.status === 'Lunas') {
                statusBadge = `<span class="status-badge bg-success">Lunas (${item.paidDate})</span>`;
                actionButtons = `<button class="btn-sm btn-edit" onclick="siapkanEdit(${item.id})">Edit Data</button>`;
            } else {
                if (item.remainingDebt < item.totalPrice) {
                    statusBadge = `<span class="status-badge bg-warning">Dicicil (Sisa: Rp ${item.remainingDebt.toLocaleString()})</span>`;
                } else {
                    statusBadge = `<span class="status-badge bg-danger">Belum Lunas</span>`;
                }
                actionButtons = `
                    <button class="btn-sm btn-pay" onclick="bayarHutang(${item.id})">Bayar / Cicil</button>
                    <button class="btn-sm btn-edit" onclick="siapkanEdit(${item.id})">Edit</button>
                `;
            }

            container.innerHTML += `
                <div class="debt-list-item ${item.status === 'Lunas' ? 'lunas' : (item.remainingDebt < item.totalPrice ? 'cicil' : '')}">
                    <div class="debt-header">
                        <span>${item.name}</span>
                        <span style="color: var(--primary)">Total: Rp ${item.totalPrice.toLocaleString()}</span>
                    </div>
                    <div class="debt-details">
                        <div>Menu: ${item.menuName} (${item.qty} item x Rp ${item.unitPrice.toLocaleString()})</div>
                        <div style="margin-top: 2px;">Tgl Hutang: ${item.debtDate}</div>
                        <div>${statusBadge}</div>
                    </div>
                    <div class="debt-action">
                        ${actionButtons}
                        <button class="btn-sm btn-del" onclick="hapusHutang(${item.id})">Hapus</button>
                    </div>
                </div>`;
        });

        document.getElementById('pageInfo').innerText = `Halaman ${currentPage} dari ${totalPages}`;
        document.getElementById('prevBtn').disabled = (currentPage === 1);
        document.getElementById('nextBtn').disabled = (currentPage === totalPages);
    }

    renderMenuSelect();
    renderDebtList();
</script>

</body>
</html>
