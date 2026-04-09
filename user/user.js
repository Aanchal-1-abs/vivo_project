document.addEventListener('DOMContentLoaded', () => {

    // --- PERSISTENCE: Data now survives refreshes ---
    /*
    if (!sessionStorage.getItem('dashboard_strict_wipe_v1')) {
        localStorage.clear();
        console.warn('STRICT PURGE: Clearing LocalStorage and IndexedDB...');
        const deleteReq = indexedDB.deleteDatabase('FinancialDashboardDB');
        
        const forceReload = () => {
            sessionStorage.setItem('dashboard_strict_wipe_v1', 'true');
            location.reload();
        };

        deleteReq.onsuccess = forceReload;
        deleteReq.onerror = forceReload;
        deleteReq.onblocked = forceReload;
        
        // Safety timeout
        setTimeout(forceReload, 2000);
        return; 
    }
    */

    // --- Configuration: Set to true only when you want to learn retailers from Excel ---
    let AUTO_SYNC_MASTER = true; 

    // --- Mobile Sidebar & Backdrop logic ---
    const mobileMenuToggle = document.getElementById('mobileMenuToggle');
    const closeSidebar = document.getElementById('closeSidebar');
    const mainNav = document.getElementById('mainNav');
    const menuBackdrop = document.getElementById('menuBackdrop');

    const toggleMenu = (show) => {
        if (show) {
            mainNav.classList.add('active');
            menuBackdrop.classList.add('active');
            document.body.style.overflow = 'hidden';
        } else {
            mainNav.classList.remove('active');
            menuBackdrop.classList.remove('active');
            document.body.style.overflow = '';
            // Close all accordions when sidebar closes
            document.querySelectorAll('.mobile-accordion').forEach(acc => acc.classList.remove('open'));
        }
    };

    if (mobileMenuToggle) {
        mobileMenuToggle.addEventListener('click', () => toggleMenu(true));
    }

    if (closeSidebar) {
        closeSidebar.addEventListener('click', () => toggleMenu(false));
    }

    if (menuBackdrop) {
        menuBackdrop.addEventListener('click', () => toggleMenu(false));
    }

    // --- Mobile Accordion Logic ---
    const accordionTriggers = document.querySelectorAll('.accordion-trigger');
    accordionTriggers.forEach(trigger => {
        trigger.addEventListener('click', (e) => {
            // Only handle as accordion on mobile
            if (window.innerWidth <= 992) {
                e.stopPropagation();
                const container = trigger.closest('.mobile-accordion');
                container.classList.toggle('open');
            }
        });
    });

    // --- Top Navigation & Dropdown Switching (Hardened Delegated Logic) ---
    const sections = document.querySelectorAll('.content-section');
    const subSections = document.querySelectorAll('.sub-section');

    document.addEventListener('click', (e) => {
        const item = e.target.closest('.dropdown-item');
        if (!item) return;

        e.preventDefault();
        
        const parentId = item.getAttribute('data-parent');
        const targetId = item.getAttribute('data-target');

        if (!parentId || !targetId) return;

        // 1. Deactivate all sections first
        sections.forEach(sec => sec.classList.remove('active'));
        subSections.forEach(sub => sub.classList.remove('active'));

        // 2. Activate the selected ones
        const parentSection = document.getElementById(parentId);
        const targetSubSection = document.getElementById(targetId);

        if (parentSection) {
            parentSection.classList.add('active');
            // Scroll to top of section for better mobile UX
            window.scrollTo({ top: 0, behavior: 'smooth' });
        }
        if (targetSubSection) targetSubSection.classList.add('active');

        // 3. Close mobile sidebar on selection
        toggleMenu(false);
        
        // 4. Update Header Title to reflect current tab
        const panelTitle = document.querySelector('.nav-left h2');
        if (panelTitle && item.innerText.trim()) {
            panelTitle.innerText = item.innerText.trim();
        }
    });

    // Handle logout separately as it doesn't have data-target
    const logoutBtn = document.querySelector('.logout-btn-item');
    if (logoutBtn) {
        logoutBtn.addEventListener('click', (e) => {
            if (e.target.closest('.logout-btn-item')) {
                // Navigate as normal
            }
        });
    }

    // --- Toast Notifications ---
    function showToast(message, type = 'success') {
        const container = document.getElementById('toastContainer');
        const toast = document.createElement('div');
        toast.className = `toast ${type}`;
        
        const iconClass = type === 'success' ? 'fa-circle-check' : 'fa-circle-exclamation';
        
        toast.innerHTML = `
            <i class="fa-solid ${iconClass} toast-icon"></i>
            <div class="toast-content">
                <p>${message}</p>
            </div>
        `;
        
        container.appendChild(toast);
        setTimeout(() => toast.classList.add('show'), 10);
        setTimeout(() => {
            toast.classList.remove('show');
            setTimeout(() => toast.remove(), 300);
        }, 3000);
    }

    // --- Unified Modal Logic ---
    function getVisibleColumns() {
        const checkboxes = manageReportModal.querySelectorAll('.group-items input[type="checkbox"]');
        const visibleIndices = [];
        checkboxes.forEach((cb, idx) => {
            if (cb.checked) visibleIndices.push(idx);
        });
        return visibleIndices;
    }

    function handleExportExcel(data, fileName, restrictToVisible = false) {
        if (!data || data.length === 0) {
            showToast('No data available to export', 'error');
            return;
        }
        try {
            let exportData = data;
            
            if (restrictToVisible) {
                const visibleIndices = getVisibleColumns();
                if (visibleIndices) {
                    const allKeys = Object.keys(data[0]);
                    const visibleKeys = visibleIndices.map(idx => allKeys[idx]).filter(k => k !== undefined);
                    
                    exportData = data.map(row => {
                        const filtered = {};
                        visibleKeys.forEach(key => {
                            filtered[key] = row[key];
                        });
                        return filtered;
                    });
                }
            }

            const worksheet = XLSX.utils.json_to_sheet(exportData);
            const workbook = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(workbook, worksheet, "Report");
            XLSX.writeFile(workbook, fileName);
            showToast('Report exported successfully!', 'success');
        } catch (error) {
            console.error('Export failed:', error);
            showToast('Failed to export report', 'error');
        }
    }

    const exportSalesBtn = document.getElementById('exportSalesBtn');
    if (exportSalesBtn) {
        exportSalesBtn.addEventListener('click', () => {
            handleExportExcel(currentReportData, 'Sales_Report_Export.xlsx', true);
        });
    }

    if (exportReportBtn) {
        exportReportBtn.addEventListener('click', () => {
            const dataToExport = generateSummaryData(currentReportData);
            // Restricted as requested - now syncs with Manage Report filters
            handleExportExcel(dataToExport, 'Final_Report_Export.xlsx', true); 
        });
    }

    // Unified triggers handled above
    // --- Sales, Report & Expense State with IndexedDB Persistence ---
    let currentReportData = [];
    let expenseData = [];
    
    let rowsPerPage = 50;
    let currentPage = 1;

    let expenseRowsPerPage = 50;
    let expenseCurrentPage = 1;

    let retailerRowsPerPage = 50;
    let retailerCurrentPage = 1;

    let itemRowsPerPage = 50;
    let itemCurrentPage = 1;
    
    let reportRowsPerPage = 50;
    let reportCurrentPage = 1;

    // --- IndexedDB Configuration ---
    const DB_NAME = 'FinancialDashboardDB';
    const STORE_NAME = 'ReportStore';
    const EXPENSE_STORE = 'ExpenseStore';

    function initDB() {
        return new Promise((resolve, reject) => {
            const request = indexedDB.open(DB_NAME, 2); // Version 2
            request.onupgradeneeded = (e) => {
                const db = e.target.result;
                if (!db.objectStoreNames.contains(STORE_NAME)) db.createObjectStore(STORE_NAME);
                if (!db.objectStoreNames.contains(EXPENSE_STORE)) db.createObjectStore(EXPENSE_STORE);
            };
            request.onsuccess = (e) => resolve(e.target.result);
            request.onerror = (e) => reject('IndexedDB failed to open');
        });
    }

    async function saveToDB(storeName, key, data) {
        try {
            const db = await initDB();
            const tx = db.transaction(storeName, 'readwrite');
            const store = tx.objectStore(storeName);
            store.put(data, key);
            return new Promise((resolve) => {
                tx.oncomplete = () => resolve();
            });
        } catch (e) {
            console.error(`Failed to save to ${storeName}:`, e);
        }
    }

    async function loadFromDB(storeName, key) {
        try {
            const db = await initDB();
            const tx = db.transaction(storeName, 'readonly');
            const store = tx.objectStore(storeName);
            const request = store.get(key);
            return new Promise((resolve) => {
                request.onsuccess = () => resolve(request.result);
                request.onerror = () => resolve(null);
            });
        } catch (e) {
            console.error(`Failed to load from ${storeName}:`, e);
            return null;
        }
    }

    async function initializeAllData() {
        // --- SEED 10 DEMO RETAILERS IF EMPTY ---
        if (masterRetailers.length === 0) {
            console.log('Seeding 10 demo retailers...');
            masterRetailers = [
                { id: 1, name: 'Sharma Mobile Hub', code: 'RET-001', mdName: 'Rajesh Sharma', branch: 'North', subBranch: 'Zone 1', address: '12 MG Road, Delhi', mobile: '9876543210', email: 'sharma@mobhub.in' },
                { id: 2, name: 'Krishna Telecom', code: 'RET-002', mdName: 'Suresh Kumar', branch: 'South', subBranch: 'Zone 2', address: '45 Anna Nagar, Chennai', mobile: '9876543211', email: 'krishna@telecom.in' },
                { id: 3, name: 'Gupta Electronics', code: 'RET-003', mdName: 'Amit Gupta', branch: 'East', subBranch: 'Zone 3', address: '78 Park Street, Kolkata', mobile: '9876543212', email: 'gupta@electronics.in' },
                { id: 4, name: 'Patel Communications', code: 'RET-004', mdName: 'Nitin Patel', branch: 'West', subBranch: 'Zone 4', address: '23 CG Road, Ahmedabad', mobile: '9876543213', email: 'patel@comm.in' },
                { id: 5, name: 'Singh Digital Store', code: 'RET-005', mdName: 'Harpreet Singh', branch: 'North', subBranch: 'Zone 5', address: '56 Mall Road, Ludhiana', mobile: '9876543214', email: 'singh@digital.in' },
                { id: 6, name: 'Reddy Mobile World', code: 'RET-006', mdName: 'Venkat Reddy', branch: 'South', subBranch: 'Zone 6', address: '89 Jubilee Hills, Hyderabad', mobile: '9876543215', email: 'reddy@mobileworld.in' },
                { id: 7, name: 'Jain Phone Palace', code: 'RET-007', mdName: 'Sanjay Jain', branch: 'Central', subBranch: 'Zone 7', address: '34 Sadar Bazar, Indore', mobile: '9876543216', email: 'jain@phonepalace.in' },
                { id: 8, name: 'Mehta Gadgets', code: 'RET-008', mdName: 'Kiran Mehta', branch: 'West', subBranch: 'Zone 8', address: '67 FC Road, Pune', mobile: '9876543217', email: 'mehta@gadgets.in' },
                { id: 9, name: 'Agarwal Smart Shop', code: 'RET-009', mdName: 'Pradeep Agarwal', branch: 'East', subBranch: 'Zone 9', address: '12 Civil Lines, Lucknow', mobile: '9876543218', email: 'agarwal@smartshop.in' },
                { id: 10, name: 'Das Mobile Mart', code: 'RET-010', mdName: 'Bikash Das', branch: 'East', subBranch: 'Zone 10', address: '90 GS Road, Guwahati', mobile: '9876543219', email: 'das@mobilemart.in' }
            ];
            saveToStorage();
        }

        // Load Sales/Report Data
        const savedReports = await loadFromDB(STORE_NAME, 'currentReportData');
        if (savedReports && savedReports.length > 0) {
            currentReportData = savedReports;
            const savedPage = localStorage.getItem('currentReportPage');
            const savedSize = localStorage.getItem('currentReportSize');
            if (savedPage) currentPage = parseInt(savedPage);
            if (savedSize) rowsPerPage = parseInt(savedSize);
            
            // Sync UI
            ['sales', 'report'].forEach(p => {
                const el = document.getElementById(`${p}PageSize`);
                if (el) el.value = rowsPerPage;
            });
        } else {
            // --- SEED 10 DEMO SALES RECORDS IF EMPTY ---
            console.log('Seeding 10 demo sales records...');
            const today = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' });
            const demoSalesModels = [
                { model: 'Y19s 5G(4+64G)', imei: '860012345678901', mop: 'YES', mopSlab: '5%', nlp: 'Y', dp: 'N' },
                { model: 'Y19s 5G(4+128G)', imei: '860012345678902', mop: 'YES', mopSlab: '6%', nlp: 'Y', dp: 'Y' },
                { model: 'T4 Lite 5G(4+128G)', imei: '860012345678903', mop: 'NO', mopSlab: '-', nlp: 'N', dp: 'N' },
                { model: 'Y19e(4+64G)', imei: '860012345678904', mop: 'YES', mopSlab: '4%', nlp: 'Y', dp: 'N' },
                { model: 'Y400 Pro 5G(8+256G)', imei: '860012345678905', mop: 'YES', mopSlab: '8%', nlp: 'Y', dp: 'Y' },
                { model: 'Y31 5G(6+128G)', imei: '860012345678906', mop: 'NO', mopSlab: '-', nlp: 'N', dp: 'N' },
                { model: 'Y19s 5G(6+128G)', imei: '860012345678907', mop: 'YES', mopSlab: '5%', nlp: 'Y', dp: 'Y' },
                { model: 'T4 Lite 5G(6+128G)', imei: '860012345678908', mop: 'YES', mopSlab: '5%', nlp: 'N', dp: 'N' },
                { model: 'Y31 5G(8+128G)', imei: '860012345678909', mop: 'NO', mopSlab: '-', nlp: 'Y', dp: 'N' },
                { model: 'Y400 Pro 5G(12+256G)', imei: '860012345678910', mop: 'YES', mopSlab: '10%', nlp: 'Y', dp: 'Y' }
            ];
            const demoRetailerNames = ['Sharma Mobile Hub','Krishna Telecom','Gupta Electronics','Patel Communications','Singh Digital Store','Reddy Mobile World','Jain Phone Palace','Mehta Gadgets','Agarwal Smart Shop','Das Mobile Mart'];
            const demoRetailerCodes = ['RET-001','RET-002','RET-003','RET-004','RET-005','RET-006','RET-007','RET-008','RET-009','RET-010'];
            const demoMDNames = ['Rajesh Sharma','Suresh Kumar','Amit Gupta','Nitin Patel','Harpreet Singh','Venkat Reddy','Sanjay Jain','Kiran Mehta','Pradeep Agarwal','Bikash Das'];
            const demoBranches = ['North','South','East','West','North','South','Central','West','East','East'];
            const demoSubBranches = ['Zone 1','Zone 2','Zone 3','Zone 4','Zone 5','Zone 6','Zone 7','Zone 8','Zone 9','Zone 10'];
            const demoTLNames = ['Arjun TL','Vikram TL','Manoj TL','Deepak TL','Rahul TL','Ravi TL','Sunil TL','Akash TL','Ankit TL','Rohan TL'];
            const demoBSMNames = ['Meera BSM','Priya BSM','Nisha BSM','Kavita BSM','Pooja BSM','Sita BSM','Anita BSM','Rekha BSM','Geeta BSM','Swati BSM'];
            const demoClubs = ['Gold','Silver','Bronze','Gold','Platinum','Silver','Bronze','Gold','Silver','Platinum'];

            currentReportData = demoSalesModels.map((dm, idx) => ({
                'Upload Date': today,
                'IMEI': dm.imei,
                'MD Name': demoMDNames[idx],
                'Brand': 'vivo',
                'Sub-Brand': 'vivo',
                'Retailer Code': demoRetailerCodes[idx],
                'Retailer Name': demoRetailerNames[idx],
                'Updated Model': dm.model,
                'Quantity': 1,
                'MOP': dm.mop,
                'MOP Slab': dm.mopSlab,
                'TL Name': demoTLNames[idx],
                'BSM Name': demoBSMNames[idx],
                'Club': demoClubs[idx],
                'NLP': dm.nlp,
                'DP': dm.dp,
                'Purchase Date': today
            }));
            currentPage = 1;
            await saveToDB(STORE_NAME, 'currentReportData', currentReportData);
        }

        // Load Expense Data
        let savedExpenses = await loadFromDB(EXPENSE_STORE, 'currentExpenseData');
        
        // --- SEED 10 DEMO EXPENSES IF EMPTY ---
        if (!savedExpenses || savedExpenses.length === 0) {
            console.log('Seeding 10 demo expenses...');
            const today = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' });
            const demoHeadsArr = ['Marketing', 'Rent', 'Electricity', 'Internet', 'Advertising', 'Transport', 'Salary', 'Maintenance', 'Insurance', 'Miscellaneous'];
            const demoRetNamesExp = ['Sharma Mobile Hub','Krishna Telecom','Gupta Electronics','Patel Communications','Singh Digital Store','Reddy Mobile World','Jain Phone Palace','Mehta Gadgets','Agarwal Smart Shop','Das Mobile Mart'];
            const demoAmounts = [5000, 12000, 3500, 8000, 6500, 4200, 15000, 7500, 9000, 2800];
            const demoNarrations = [
                'Promotional activity for store launch',
                'Monthly store rent payment',
                'Electricity bill for showroom',
                'Broadband and WiFi charges',
                'Newspaper and digital ads',
                'Delivery vehicle fuel cost',
                'Staff salary advance',
                'Store AC servicing',
                'Annual insurance premium',
                'Stationery and office supplies'
            ];
            savedExpenses = demoHeadsArr.map((head, idx) => ({
                'vch No': `VCH-${201 + idx}`,
                'Date': today,
                'Head': head,
                'Ledger Name': demoRetNamesExp[idx],
                'Amount': demoAmounts[idx],
                'Narration': demoNarrations[idx]
            }));
            await saveToDB(EXPENSE_STORE, 'currentExpenseData', savedExpenses);
        }

        expenseData = savedExpenses;
        const savedExpPage = localStorage.getItem('currentExpensePage');
        const savedExpSize = localStorage.getItem('currentExpenseSize');
        if (savedExpPage) expenseCurrentPage = parseInt(savedExpPage);
        if (savedExpSize) expenseRowsPerPage = parseInt(savedExpSize);
        
        // Sync UI
        const expSizeEl = document.getElementById('expensePageSize');
        if (expSizeEl) expSizeEl.value = expenseRowsPerPage;
        
        renderExpenseTable(expenseData);

        // Load Master Pagination settings
        const retSize = localStorage.getItem('retailerRowsPerPage');
        const retPage = localStorage.getItem('retailerCurrentPage');
        if (retSize) retailerRowsPerPage = parseInt(retSize);
        if (retPage) retailerCurrentPage = parseInt(retPage);

        const itmSize = localStorage.getItem('itemRowsPerPage');
        const itmPage = localStorage.getItem('itemCurrentPage');
        if (itmSize) itemRowsPerPage = parseInt(itmSize);
        if (itmPage) itemCurrentPage = parseInt(itmPage);

        renderRetailerTable();
        renderItemTable();
        // Render final report LAST to ensure all data (Sales + Expenses) is ready
        renderFinalReport(currentReportData);
    }

    async function savePaginationOnly() {
        localStorage.setItem('currentReportPage', currentPage);
        localStorage.setItem('currentReportSize', rowsPerPage);
        localStorage.setItem('currentExpensePage', expenseCurrentPage);
        localStorage.setItem('currentExpenseSize', expenseRowsPerPage);
        localStorage.setItem('retailerRowsPerPage', retailerRowsPerPage);
        localStorage.setItem('retailerCurrentPage', retailerCurrentPage);
        localStorage.setItem('itemRowsPerPage', itemRowsPerPage);
        localStorage.setItem('itemCurrentPage', itemCurrentPage);
    }

    function generateSummaryData(rawData) {
        const summaryMap = {};
        
        // Helper to find column name by fuzzy matching
        const findCol = (keys, terms) => keys.find(k => terms.some(t => k.toLowerCase().includes(t.toLowerCase())));
        
        const allKeys = rawData.length > 0 ? Object.keys(rawData[0]) : [];
        const codeCol = findCol(allKeys, ['code', 'retailer code', 'id']);
        const qtyCol = findCol(allKeys, ['qty', 'quantity', 'sales qty']);
        const valCol = findCol(allKeys, ['value', 'amount', 'total sales', 'sale value']);
        const modelCol = findCol(allKeys, ['model', 'item', 'product', 'description', 'material', 'item name']);
        const profitColFallback = findCol(allKeys, ['profit', 'margin', 'calculated profit']);

        rawData.forEach(row => {
            const code = row[codeCol] || 'Unknown';
            if (!summaryMap[code]) {
                const master = masterRetailers.find(r => r.code == code) || {};
                summaryMap[code] = {
                    Area: master.branch || master.subBranch || '-',
                    'Retailer Name': master.name || row['Retailer Name'] || '-',
                    Code: code,
                    'Total Sales Qty': 0,
                    'Total Sales Value': 0,
                    'Profit Amount': 0,
                    'Exp Amount': 0,
                    'Asset Amount': '', 
                    'Net NP': 0
                };
            }
            
            const qty = parseFloat(row[qtyCol] || 0);
            const modelName = (row[modelCol] || '').toString().trim();
            const itemMaster = modelName ? masterItems.find(i => i.name.trim().toLowerCase() === modelName.toLowerCase()) : null;
            
            let calculatedProfit = 0;
            let rowSalesValue = 0;
            let foundInMaster = false;

            if (itemMaster) {
                const marginAmount = parseFloat((itemMaster.margin || '0').replace('₹ ', '').replace(/,/g, '')) || 0;
                calculatedProfit = qty * marginAmount;
                const masterPrice = parseFloat(itemMaster.price.replace('₹ ', '').replace(/,/g, '')) || 0;
                rowSalesValue = qty * masterPrice;
                foundInMaster = true;
            }

            if (!foundInMaster) {
                calculatedProfit = parseFloat(row[profitColFallback] || 0);
                rowSalesValue = parseFloat(row[valCol] || 0);
            }

            summaryMap[code]['Total Sales Qty'] += qty;
            summaryMap[code]['Total Sales Value'] += rowSalesValue;
            summaryMap[code]['Profit Amount'] += calculatedProfit;
        });

        // --- Incorporate Expense Data ---
        if (typeof expenseData !== 'undefined' && expenseData.length > 0) {
            const expKeys = Object.keys(expenseData[0]);
            const extLedgerCol = expKeys.find(k => k.toLowerCase().includes('ledger'));
            const extAmountCol = expKeys.find(k => k.toLowerCase().includes('amount'));

            expenseData.forEach(exp => {
                const ledger = (exp[extLedgerCol] || '').toString().trim();
                const amountRaw = exp[extAmountCol] || 0;
                // STRICT CLEANING: Strip ₹, commas, and other symbols
                const amount = parseFloat(amountRaw.toString().replace(/[^0-9.]/g, '')) || 0;
                
                // Find matching retailer in master by name OR code (Advanced Smart Matching)
                const master = masterRetailers.find(r => {
                    const rName = (r.name || '').trim().toLowerCase();
                    const rCode = (r.code || '').toString().trim().toLowerCase();
                    const lName = ledger.toLowerCase();
                    return rName === lName || rCode === lName || lName.includes(rName) || rName.includes(lName);
                });
                
                let targetCode = master ? master.code : null;

                if (targetCode) {
                    if (!summaryMap[targetCode]) {
                        summaryMap[targetCode] = {
                            Area: master.branch || master.subBranch || '-',
                            'Retailer Name': master.name || '-',
                            Code: targetCode,
                            'Total Sales Qty': 0,
                            'Total Sales Value': 0,
                            'Profit Amount': 0,
                            'Exp Amount': 0,
                            'Asset Amount': '',
                            'Net NP': 0
                        };
                    }
                    summaryMap[targetCode]['Exp Amount'] += amount;
                }
            });
        }

        // Final Calculation: Net NP
        Object.values(summaryMap).forEach(row => {
            row['Net NP'] = row['Profit Amount'] - row['Exp Amount'];
        });

        return Object.values(summaryMap);
    }

    function renderFinalReport(data) {
        const summaryData = generateSummaryData(data);
        
        const tables = [
            { 
                id: 'sales',
                data: data, // Raw
                table: document.getElementById('import-income').querySelector('table'), 
                rangeEl: document.getElementById('salesRange'),
                totalEl: document.getElementById('salesTotal'),
                prevBtn: document.getElementById('salesPrevBtn'),
                nextBtn: document.getElementById('salesNextBtn'),
                totalCounter: document.getElementById('salesTotalRecords')
            },
            { 
                id: 'report',
                data: summaryData, // Aggregated
                table: document.getElementById('report-section').querySelector('table'),
                rangeEl: document.getElementById('reportRange'),
                totalEl: document.getElementById('reportTotal'),
                prevBtn: document.getElementById('reportPrevBtn'),
                nextBtn: document.getElementById('reportNextBtn'),
                totalCounter: document.getElementById('finalTotalRecords')
            }
        ];
        
        tables.forEach(config => {
            const { table, data: tableData, rangeEl, totalEl, prevBtn, nextBtn, totalCounter, id } = config;
            if (!table) return;

            const thead = table.querySelector('thead');
            const tbody = table.querySelector('tbody');
            
            const totalRecords = tableData.length;
            const totalPages = Math.ceil(totalRecords / rowsPerPage);
            
            // Adjust page if needed (shared state might be tricky, but we'll try)
            const activePage = currentPage > totalPages ? Math.max(1, totalPages) : currentPage;

            if (totalCounter) totalCounter.innerText = totalRecords;
            if (totalEl) totalEl.innerText = totalRecords;

            if (!tableData || tableData.length === 0) {
                thead.innerHTML = '';
                tbody.innerHTML = '<tr><td colspan="100%" style="text-align:center; padding:2rem;">No data imported yet</td></tr>';
                if (rangeEl) rangeEl.innerText = 'Showing 0-0';
                return;
            }

            const startIdx = (activePage - 1) * rowsPerPage;
            const endIdx = Math.min(startIdx + rowsPerPage, totalRecords);
            const pageData = tableData.slice(startIdx, endIdx);

            if (rangeEl) rangeEl.innerText = `Showing ${startIdx + 1}-${endIdx}`;

            // Rebuild Header
            const allKeys = Object.keys(tableData[0]);
            let headerHtml = '<tr><th>S.NO</th>';
            allKeys.forEach(key => {
                headerHtml += `<th>${key.toUpperCase()}</th>`;
            });
            headerHtml += '</tr>';
            thead.innerHTML = headerHtml;

            // Rebuild Body
            let bodyHtml = '';
            pageData.forEach((row, idx) => {
                const sno = startIdx + idx + 1;
                bodyHtml += '<tr>';
                bodyHtml += `<td>${sno}</td>`;
                allKeys.forEach(key => {
                    const val = row[key];
                    const displayVal = (typeof val === 'number' && key.toLowerCase().includes('value')) 
                        ? '₹ ' + val.toLocaleString('en-IN') 
                        : (val !== undefined && val !== null ? val : '-');
                    bodyHtml += `<td>${displayVal}</td>`;
                });
                bodyHtml += '</tr>';
            });
            tbody.innerHTML = bodyHtml;

            if (prevBtn) prevBtn.disabled = activePage <= 1;
            if (nextBtn) nextBtn.disabled = activePage >= totalPages;
        });
    }

    // Pagination Listeners (Sales & Financial Reports)
    ['sales', 'report'].forEach(prefix => {
        const prevBtn = document.getElementById(`${prefix}PrevBtn`);
        const nextBtn = document.getElementById(`${prefix}NextBtn`);
        const sizeSelect = document.getElementById(`${prefix}PageSize`);

        if (prevBtn) {
            prevBtn.addEventListener('click', () => {
                if (currentPage > 1) {
                    currentPage--;
                    renderFinalReport(currentReportData);
                    savePaginationOnly();
                }
            });
        }
        if (nextBtn) {
            nextBtn.addEventListener('click', () => {
                const totalPages = Math.ceil(currentReportData.length / rowsPerPage);
                if (currentPage < totalPages) {
                    currentPage++;
                    renderFinalReport(currentReportData);
                    savePaginationOnly();
                }
            });
        }
        if (sizeSelect) {
            sizeSelect.addEventListener('change', (e) => {
                rowsPerPage = parseInt(e.target.value);
                currentPage = 1; 
                const otherPrefix = prefix === 'sales' ? 'report' : 'sales';
                const otherSelect = document.getElementById(`${otherPrefix}PageSize`);
                if (otherSelect) otherSelect.value = rowsPerPage;
                renderFinalReport(currentReportData);
                savePaginationOnly();
            });
        }
    });

    // Master Pagination Listeners (Retailer & Item)
    const masterPrefixes = ['retailer', 'item'];
    masterPrefixes.forEach(prefix => {
        const prevBtn = document.getElementById(`${prefix}PrevBtn`);
        const nextBtn = document.getElementById(`${prefix}NextBtn`);
        const sizeSelect = document.getElementById(`${prefix}PageSize`);

        if (prevBtn) {
            prevBtn.addEventListener('click', () => {
                if (prefix === 'retailer') {
                    if (retailerCurrentPage > 1) {
                        retailerCurrentPage--;
                        renderRetailerTable();
                    }
                } else {
                    if (itemCurrentPage > 1) {
                        itemCurrentPage--;
                        renderItemTable();
                    }
                }
                savePaginationOnly();
            });
        }

        if (nextBtn) {
            nextBtn.addEventListener('click', () => {
                if (prefix === 'retailer') {
                    const totalPages = Math.ceil(masterRetailers.length / retailerRowsPerPage);
                    if (retailerCurrentPage < totalPages) {
                        retailerCurrentPage++;
                        renderRetailerTable();
                    }
                } else {
                    const totalPages = Math.ceil(masterItems.length / itemRowsPerPage);
                    if (itemCurrentPage < totalPages) {
                        itemCurrentPage++;
                        renderItemTable();
                    }
                }
                savePaginationOnly();
            });
        }

        if (sizeSelect) {
            sizeSelect.addEventListener('change', (e) => {
                const newSize = parseInt(e.target.value);
                if (prefix === 'retailer') {
                    retailerRowsPerPage = newSize;
                    retailerCurrentPage = 1;
                    renderRetailerTable();
                } else {
                    itemRowsPerPage = newSize;
                    itemCurrentPage = 1;
                    renderItemTable();
                }
                savePaginationOnly();
            });
        }
    });

    if (importExcelBtn) {
        importExcelBtn.addEventListener('click', () => {
            const fileInput = document.createElement('input');
            fileInput.type = 'file';
            fileInput.accept = '.xlsx, .xls, .csv';
            
            fileInput.addEventListener('change', (e) => {
                const file = e.target.files[0];
                if (!file) return;

                importExcelBtn.innerHTML = 'Importing...';
                importExcelBtn.disabled = true;

                const reader = new FileReader();
                reader.onload = async function(e) {
                    try {
                        const data = new Uint8Array(e.target.result);
                        const workbook = XLSX.read(data, {type: 'array', cellDates: true});
                        const firstSheetName = workbook.SheetNames[0];
                        const worksheet = workbook.Sheets[firstSheetName];
                        const aoa = XLSX.utils.sheet_to_json(worksheet, { header: 1, raw: false, dateNF: "dd-mm-yyyy", defval: "" });
                        
                        let headerRowIdx = -1;
                        let headers = [];

                        for (let i = 0; i < Math.min(25, aoa.length); i++) {
                            const rowStr = aoa[i].join(' ').toUpperCase();
                            const keywords = ['IMEI', 'BRAND', 'RETAILER', 'MODEL', 'UPLOAD', 'PURCHASE'];
                            if (keywords.some(k => rowStr.includes(k))) {
                                headerRowIdx = i;
                                headers = aoa[i];
                                break;
                            }
                        }

                        let json = [];
                        if (headerRowIdx !== -1) {
                            for (let i = headerRowIdx + 1; i < aoa.length; i++) {
                                const rowData = aoa[i];
                                if(rowData.join('').trim() === '') continue;
                                let rowObj = {};
                                headers.forEach((h, idx) => {
                                    const propName = (h || `COL_${idx}`).toString().trim();
                                    rowObj[propName] = rowData[idx];
                                });
                                json.push(rowObj);
                            }
                        } else {
                            json = XLSX.utils.sheet_to_json(worksheet, { raw: false, dateNF: "dd-mm-yyyy" });
                        }

                        // Take exactly the first 10 rows for simulation as requested
                        const limitedJson = json.slice(0, 10);
                        currentReportData = limitedJson;
                        currentPage = 1; 

                        // --- Auto-Learn Retailers (Only if AUTO_SYNC_MASTER is true) ---
                        if (AUTO_SYNC_MASTER && limitedJson.length > 0) {
                            const keys = Object.keys(limitedJson[0]);
                            const find = (terms) => {
                                // Try exact match first
                                let match = keys.find(k => terms.some(t => k.toLowerCase() === t.toLowerCase()));
                                if (match) return match;
                                // Fallback to includes
                                return keys.find(k => terms.some(t => k.toLowerCase().includes(t.toLowerCase())));
                            };

                            limitedJson.forEach(row => {
                                const nameKey = find(['retailer name', 'name', 'shop name']);
                                const codeKey = find(['retailer code', 'code', 'ret code']);
                                const mdKey = find(['md name', 'md']);
                                const branchKey = find(['branch', 'area']);
                                const subBranchKey = find(['sub-branch', 'sub branch']);

                                const name = row[nameKey] || '-';
                                const code = row[codeKey] || '-';
                                const md = row[mdKey] || '-';
                                const branch = row[branchKey] || '-';
                                const subBranch = row[subBranchKey] || '-';

                                if (code && code !== '-') {
                                    let retailer = masterRetailers.find(r => r.code == code);
                                    if (!retailer) {
                                        retailer = { 
                                            id: Date.now() + Math.random(), 
                                            code: code,
                                            name: name && name !== '-' ? name : `Retailer - ${code}`,
                                            mdName: md,
                                            branch: branch,
                                            subBranch: subBranch,
                                            address: '-',
                                            mobile: '-',
                                            email: '-'
                                        };
                                        masterRetailers.push(retailer);
                                    } else {
                                        // Update existing with high-priority fields from sheet if they were empty
                                        if (name && name !== '-' && (!retailer.name || retailer.name.includes('Retailer -'))) retailer.name = name;
                                        if (md && md !== '-' && (!retailer.mdName || retailer.mdName === '-')) retailer.mdName = md;
                                        if (branch && branch !== '-' && (!retailer.branch || retailer.branch === '-')) retailer.branch = branch;
                                        if (subBranch && subBranch !== '-' && (!retailer.subBranch || retailer.subBranch === '-')) retailer.subBranch = subBranch;
                                    }
                                }
                            });
                            saveToStorage();
                            renderRetailerTable();
                        }
                        // ----------------------------------------------------------------
                        
                        // Save to IndexedDB immediately for full persistence
                        await saveToDB(STORE_NAME, 'currentReportData', currentReportData);
                        renderFinalReport(currentReportData);
                        
                        importExcelBtn.innerHTML = '<i class="fas fa-file-excel"></i> Import Excel';
                        importExcelBtn.disabled = false;
                        
                        // Show notification
                        showToast('Excel File Imported Successfully', 'success');
                        
                    } catch (error) {
                        console.error('Error parsing Excel:', error);
                        importExcelBtn.innerHTML = '<i class="fas fa-file-excel"></i> Import Excel';
                        importExcelBtn.disabled = false;
                        alert('Error importing Excel file. Please ensure it is a valid .xlsx or .csv format.');
                    }
                };
                reader.readAsArrayBuffer(file);
            });
            
            // Trigger the file browser
            fileInput.click();
        });
    }

    // --- Persistent Master List State ---
    let masterRetailers = JSON.parse(localStorage.getItem('masterRetailers') || '[]');
    let masterItems = JSON.parse(localStorage.getItem('masterItems') || '[]');
    let editingId = null; 
    let editingType = null; // 'retailer' or 'item'

    function saveToStorage() {
        localStorage.setItem('masterRetailers', JSON.stringify(masterRetailers));
        localStorage.setItem('masterItems', JSON.stringify(masterItems));
    }

    // Data Migration: Convert any remaining % margins to ₹ for existing data
    let migrated = false;
    masterItems = masterItems.map(item => {
        if (item.margin && item.margin.toString().includes('%')) {
            const val = item.margin.toString().replace('%', '').trim();
            item.margin = "₹ " + Number(val).toLocaleString('en-IN');
            migrated = true;
        }
        return item;
    });
    if (migrated) saveToStorage();
    
    // --- Seed Updated Models (Total 10 with Realistic Pricing) ---
    const updatedModels = [
        { n: "Y19s 5G(4+64G)", p: 16499, m: 850 },
        { n: "Y19s 5G(4+128G)", p: 18999, m: 950 },
        { n: "T4 Lite 5G(4+128G)", p: 14499, m: 700 },
        { n: "Y19e(4+64G)", p: 12999, m: 650 },
        { n: "Y400 Pro 5G(8+256G)", p: 38999, m: 1800 },
        { n: "Y31 5G(6+128G)", p: 21999, m: 1100 },
        { n: "Y19s 5G(6+128G)", p: 19999, m: 1050 },
        { n: "T4 Lite 5G(6+128G)", p: 15499, m: 750 },
        { n: "Y31 5G(8+128G)", p: 23999, m: 1250 },
        { n: "Y400 Pro 5G(12+256G)", p: 44999, m: 2200 }
    ];
    let itemsAdded = false;
    updatedModels.forEach(obj => {
        let item = masterItems.find(i => i.name === obj.n);
        if (!item) {
            masterItems.push({
                id: Date.now() + Math.random(),
                name: obj.n,
                price: "₹ " + obj.p.toLocaleString('en-IN'),
                margin: "₹ " + obj.m.toLocaleString('en-IN'),
                history: [`System Import: ${new Date().toLocaleDateString()}`]
            });
            itemsAdded = true;
        } else if (item.price === '₹ 0') {
            // Force update if it was previously 0
            item.price = "₹ " + obj.p.toLocaleString('en-IN');
            item.margin = "₹ " + obj.m.toLocaleString('en-IN');
            itemsAdded = true;
        }
    });
    if (itemsAdded) saveToStorage();

    renderRetailerTable();
    renderItemTable();

    function renderRetailerTable() {
        const tbody = document.getElementById('retailerTableBody');
        if (!tbody) return;
        tbody.innerHTML = '';

        // Pagination Logic
        const total = masterRetailers.length;
        const start = (retailerCurrentPage - 1) * retailerRowsPerPage;
        const end = Math.min(start + retailerRowsPerPage, total);
        const paginatedData = masterRetailers.slice(start, end);

        paginatedData.forEach((r, idx) => {
            const tr = document.createElement('tr');
            const sno = start + idx + 1;
            tr.innerHTML = `
                <td>${sno}</td>
                <td>${r.name}</td>
                <td>${r.code}</td>
                <td>${r.mdName || '-'}</td>
                <td>${r.branch || '-'}</td>
                <td>${r.subBranch || '-'}</td>
                <td>${r.address || '-'}</td>
                <td>${r.mobile || '-'}</td>
                <td>${r.email || '-'}</td>
                <td>
                    <div class="action-cell">
                        <button class="btn-action edit" data-type="retailer" data-id="${r.id}" title="Edit"><i class="fa-solid fa-pencil"></i></button>
                        <button class="btn-action delete" data-type="retailer" data-id="${r.id}" title="Delete"><i class="fa-solid fa-trash"></i></button>
                    </div>
                </td>
            `;
            tbody.appendChild(tr);
        });

        // Update Pagination UI
        document.getElementById('retailerTotal').textContent = total;
        document.getElementById('retailerRange').textContent = `${total > 0 ? start + 1 : 0}-${end}`;
        document.getElementById('retailerPrevBtn').disabled = retailerCurrentPage === 1;
        document.getElementById('retailerNextBtn').disabled = end >= total;
    }

    function renderItemTable() {
        const tbody = document.getElementById('itemTableBody');
        if (!tbody) return;
        tbody.innerHTML = '';

        // Pagination Logic
        const total = masterItems.length;
        const start = (itemCurrentPage - 1) * itemRowsPerPage;
        const end = Math.min(start + itemRowsPerPage, total);
        const paginatedData = masterItems.slice(start, end);

        paginatedData.forEach((i, idx) => {
            const tr = document.createElement('tr');
            const sno = start + idx + 1;
            
            // Show only the LEATEST history entry
            const latestHistory = Array.isArray(i.history) && i.history.length > 0 
                ? i.history[i.history.length - 1] 
                : (i.history || '-');

            // Format margin display: replace % with ₹ if it still exists
            let displayMargin = i.margin || '₹ 0';
            if (displayMargin.includes('%')) {
                displayMargin = '₹ ' + displayMargin.replace('%', '');
            }

            tr.innerHTML = `
                <td>${sno}</td>
                <td><span class="item-history-trigger" data-id="${i.id}" style="color:var(--primary-color); cursor:pointer; font-weight:600; text-decoration:underline;">${i.name}</span></td>
                <td>${i.price}</td>
                <td style="color:#059669; font-weight:600;">${displayMargin}</td>
                <td><div style="font-size:0.75rem;">${latestHistory}</div></td>
                <td>
                    <div class="action-cell">
                        <button class="btn-action edit" data-type="item" data-id="${i.id}" title="Edit"><i class="fa-solid fa-pencil"></i></button>
                        <button class="btn-action delete" data-type="item" data-id="${i.id}" title="Delete"><i class="fa-solid fa-trash"></i></button>
                    </div>
                </td>
            `;
            tbody.appendChild(tr);
        });

        // Update Pagination UI
        document.getElementById('itemTotal').textContent = total;
        document.getElementById('itemRange').textContent = `${total > 0 ? start + 1 : 0}-${end}`;
        document.getElementById('itemPrevBtn').disabled = itemCurrentPage === 1;
        document.getElementById('itemNextBtn').disabled = end >= total;
    }

    // Initial load
    renderRetailerTable();
    renderItemTable();


    // --- Filter & Manage Report Backend Logic ---
    const filterModal = document.getElementById('filterModal');
    const manageReportModal = document.getElementById('manageReportModal');
    const applyFilterBtn = document.getElementById('applyFilterBtn');
    const clearFilterBtn = document.getElementById('clearFilterBtn');
    const applyReportBtn = document.getElementById('applyReportBtn');
    const resetReportBtn = document.getElementById('resetReportBtn');

    // Unified Modal Triggers Engine
    const handleOpenManageReport = () => {
        const activeSection = document.querySelector('.content-section.active');
        const activeSubSection = activeSection?.querySelector('.sub-section.active') || activeSection;
        
        let dataToSync = null;
        if (activeSubSection?.id === 'import-income') dataToSync = currentReportData;
        else if (activeSubSection?.id === 'import-expense') dataToSync = expenseData;
        else if (activeSection?.id === 'report-section') dataToSync = generateSummaryData(currentReportData);

        if (dataToSync && dataToSync.length > 0) {
            syncDrawerHeaders(Object.keys(dataToSync[0]));
        }
        manageReportModal.classList.add('active');
    };

    const handleOpenFilter = () => filterModal.classList.add('active');

    ['openFilterBtn', 'openFilterBtnSales', 'openFilterBtnExpense', 'openFilterBtnReport'].forEach(id => {
        document.getElementById(id)?.addEventListener('click', handleOpenFilter);
    });

    ['openManageReportBtn', 'openManageReportBtnSales', 'openManageReportBtnExpense', 'openManageReportBtnReport'].forEach(id => {
        document.getElementById(id)?.addEventListener('click', handleOpenManageReport);
    });

    document.querySelectorAll('.close-modal').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const modalId = e.currentTarget.getAttribute('data-dismiss');
            document.getElementById(modalId).classList.remove('active');
        });
    });

    function syncDrawerHeaders(headers) {
        const container = manageReportModal.querySelector('.group-items');
        if (!container) return;
        
        container.innerHTML = '';
        headers.forEach(h => {
            const div = document.createElement('div');
            div.className = 'checkbox-group';
            div.innerHTML = `
                <input type="checkbox" id="col_${h}" checked>
                <label for="col_${h}">${h.toUpperCase()}</label>
                <i class="fa-solid fa-grip-vertical" style="margin-left:auto; color:#cbd5e1; cursor:grab;"></i>
            `;
            container.appendChild(div);
        });
    }

    let activeFilters = null;
    let filteredReportData = [];

    function runDataSort(data, sortOption) {
        if (!data || data.length === 0 || sortOption === '— No Sort —') return data;
        
        const sorted = [...data];
        const keys = Object.keys(data[0]);
        const findCol = (terms) => keys.find(k => terms.some(t => k.toLowerCase().includes(t.toLowerCase())));

        if (sortOption === 'Amount (High to Low)') {
            const amtKey = findCol(['amount', 'value', 'price', 'total']);
            if (amtKey) {
                sorted.sort((a, b) => parseFloat(b[amtKey] || 0) - parseFloat(a[amtKey] || 0));
            }
        } else if (sortOption === 'Order Date (Newest First)') {
            const dateKey = findCol(['date', 'timestamp', 'upload']);
            if (dateKey) {
                sorted.sort((a, b) => new Date(b[dateKey]) - new Date(a[dateKey]));
            }
        }
        return sorted;
    }

    function runAdvancedFilters(data, modal) {
        const grid = modal.querySelector('.filter-grid');
        const inputs = grid.querySelectorAll('input, select');
        const criteria = {};
        
        inputs.forEach(input => {
            const label = input.parentElement.querySelector('label')?.innerText.trim();
            const val = input.value.trim();
            if (val && val !== 'All') {
                criteria[label] = val;
            }
        });

        if (Object.keys(criteria).length === 0) return data;

        const keys = Object.keys(data[0]);
        return data.filter(row => {
            return Object.entries(criteria).every(([label, filterVal]) => {
                // Find column that matches label
                const colKey = keys.find(k => k.toLowerCase().includes(label.toLowerCase()) || label.toLowerCase().includes(k.toLowerCase()));
                if (!colKey) return true;
                const cellVal = (row[colKey] || '').toString().toLowerCase();
                return cellVal.includes(filterVal.toLowerCase());
            });
        });
    }

    if (applyFilterBtn) {
        applyFilterBtn.addEventListener('click', () => {
            const sortOption = filterModal.querySelector('.sort-group select').value;
            const currentSection = document.querySelector('.content-section.active')?.id;
            
            let sourceData = [];
            if (currentSection === 'import-income' || currentSection === 'report-section') {
                sourceData = currentReportData;
            } else if (currentSection === 'import-expense') {
                sourceData = expenseData;
            }

            // 1. Filter
            let result = runAdvancedFilters(sourceData, filterModal);
            
            // 2. Sort
            result = runDataSort(result, sortOption);

            // 3. UI Update
            if (currentSection === 'import-income' || currentSection === 'report-section') {
                renderFinalReport(result); 
                // Note: currentReportData stays full for "Clear All" logic
            } else if (currentSection === 'import-expense') {
                renderExpenseTable(result);
            }

            filterModal.classList.remove('active');
            showToast(`Filters Applied: Found ${result.length} matches`, 'success');
        });
    }

    if (clearFilterBtn) {
        clearFilterBtn.addEventListener('click', () => {
            const inputs = filterModal.querySelectorAll('input, select');
            inputs.forEach(input => {
                if(input.tagName === 'SELECT') input.selectedIndex = 0;
                else input.value = '';
            });

            const currentSection = document.querySelector('.content-section.active')?.id;
            if (currentSection === 'import-income' || currentSection === 'report-section') {
                renderFinalReport(currentReportData);
            } else if (currentSection === 'import-expense') {
                renderExpenseTable(expenseData);
            }

            showToast('All Filters Cleared', 'success');
        });
    }

    if (applyReportBtn) {
        applyReportBtn.addEventListener('click', () => {
            const checkboxes = manageReportModal.querySelectorAll('.group-items input[type="checkbox"]');
            
            const applyTo = (table) => {
                if (!table) return;
                const ths = table.querySelectorAll('th');
                const trs = table.querySelectorAll('tbody tr');
                checkboxes.forEach((cb, index) => {
                    const isVisible = cb.checked;
                    if(ths[index]) ths[index].style.display = isVisible ? '' : 'none';
                    trs.forEach(tr => {
                        if(tr.children[index]) tr.children[index].style.display = isVisible ? '' : 'none';
                    });
                });
            };

            // Apply to all primary tables
            const tables = [
                document.getElementById('reportTable'),
                document.getElementById('reportTableSummary'),
                document.getElementById('import-expense')?.querySelector('table')
            ];
            
            tables.forEach(table => {
                if (table) applyTo(table);
            });

            manageReportModal.classList.remove('active');
            showToast('Columns Updated Successfully', 'success');
        });
    }

    if (resetReportBtn) {
        resetReportBtn.addEventListener('click', () => {
            const checkboxes = manageReportModal.querySelectorAll('.group-items input[type="checkbox"]');
            checkboxes.forEach(cb => cb.checked = true);
            showToast('Reset to Default Columns', 'success');
        });
    }

    // --- Create Retailer & Item Modals Logic ---
    const openCreateRetailerBtn = document.getElementById('openCreateRetailerBtn');
    const createRetailerModal = document.getElementById('createRetailerModal');
    if (openCreateRetailerBtn && createRetailerModal) {
        openCreateRetailerBtn.addEventListener('click', () => {
            editingId = null;
            editingType = null;
            createRetailerModal.querySelectorAll('input').forEach(i => i.value = '');
            createRetailerModal.querySelector('.modal-header h3').innerHTML = '<i class="fa-solid fa-store" style="color:var(--primary-color);"></i> Create Retailer';
            document.getElementById('saveRetailerBtn').innerText = 'Save Retailer';
            createRetailerModal.classList.add('active');
        });
    }

    const openCreateItemBtn = document.getElementById('openCreateItemBtn');
    const createItemModal = document.getElementById('createItemModal');
    if (openCreateItemBtn && createItemModal) {
        openCreateItemBtn.addEventListener('click', () => {
            editingId = null;
            editingType = null;
            createItemModal.querySelectorAll('input').forEach(i => i.value = '');
            createItemModal.querySelector('.modal-header h3').innerHTML = '<i class="fa-solid fa-box" style="color:var(--primary-color);"></i> Create Item';
            document.getElementById('saveItemBtn').innerText = 'Save Item';
            createItemModal.classList.add('active');
        });
    }

    const saveRetailerBtn = document.getElementById('saveRetailerBtn');
    if (saveRetailerBtn) {
        saveRetailerBtn.addEventListener('click', () => {
            const name = document.getElementById('newRetName').value || '-';
            const code = document.getElementById('newRetCode').value || '-';
            const mobile = document.getElementById('newRetMobile').value || '-';
            const email = document.getElementById('newRetEmail').value || '-';
            const address = document.getElementById('newRetAddress').value || '-';
            const mdName = document.getElementById('newRetMD').value || '-';
            const branch = document.getElementById('newRetBranch').value || '-';
            const subBranch = document.getElementById('newRetSubBranch').value || '-';

            const payload = { id: editingId || Date.now(), name, code, mobile, email, address, mdName, branch, subBranch };

            if (editingId) {
                const idx = masterRetailers.findIndex(r => r.id == editingId);
                if(idx !== -1) masterRetailers[idx] = payload;
                showToast('Retailer Updated Successfully', 'success');
            } else {
                masterRetailers.unshift(payload);
                showToast('Retailer Created Successfully', 'success');
            }
            
            saveToStorage();
            renderRetailerTable();
            createRetailerModal.classList.remove('active');
            editingId = null;
        });
    }

    const saveItemBtn = document.getElementById('saveItemBtn');
    if (saveItemBtn) {
        saveItemBtn.addEventListener('click', () => {
            const name = document.getElementById('newItemName').value || '-';
            let price = document.getElementById('newItemPrice').value || '0';
            const margin = document.getElementById('newItemMargin').value || '0';
            
            const dispPrice = price.toString().includes('₹') ? price : "₹ " + Number(price).toLocaleString('en-IN');
            const dispMargin = margin.toString().includes('₹') ? margin : "₹ " + Number(margin).toLocaleString('en-IN');
            
            const today = new Date();
            const dateStr = today.toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' });
            const timeStr = today.toLocaleTimeString([], {hour: '2-digit', minute:'2-digit'});
            const fullStamp = `${dateStr} at ${timeStr}`;
            
            if (editingId) {
                const idx = masterItems.findIndex(i => i.id == editingId);
                if (idx !== -1) {
                    const oldPrice = masterItems[idx].price;
                    const oldMargin = masterItems[idx].margin || '₹ 0';
                    
                    const priceChanged = oldPrice !== dispPrice;
                    const marginChanged = oldMargin !== dispMargin;
                    
                    let changes = [];
                    if (priceChanged) changes.push(`Price shifted from ${oldPrice} to ${dispPrice}`);
                    if (marginChanged) changes.push(`Margin shifted from ${oldMargin} to ${dispMargin}`);
                    
                    const changeLog = changes.length > 0 ? changes.join(' & ') : 'Details updated';
                    const editEntry = `<span style='color:#3B82F6; font-weight:600;'>UPDATED</span>: ${changeLog} on ${fullStamp}`;
                    
                    masterItems[idx].name = name;
                    masterItems[idx].price = dispPrice;
                    masterItems[idx].margin = dispMargin;
                    
                    if (!Array.isArray(masterItems[idx].history)) {
                        masterItems[idx].history = [masterItems[idx].history];
                    }
                    masterItems[idx].history.push(editEntry);
                }
                showToast('Item Updated Successfully', 'success');
            } else {
                const newEntry = `<span style='color:#10B981; font-weight:600;'>NEW</span>: Created by Admin on ${fullStamp}`;
                masterItems.unshift({ 
                    id: Date.now(), 
                    name, 
                    price: dispPrice,
                    margin: dispMargin,
                    history: [newEntry] 
                });
                showToast('Item Created Successfully', 'success');
            }
            
            saveToStorage();
            renderItemTable();
            createItemModal.classList.remove('active');
            editingId = null;
        });
    }

    // --- Expense Management Logic ---
    const importExpenseExcelBtn = document.getElementById('importExpenseExcelBtn');
    const expenseExcelInput = document.getElementById('expenseExcelInput');
    const exportExpenseBtn = document.getElementById('exportExpenseBtn');

    if (importExpenseExcelBtn && expenseExcelInput) {
        importExpenseExcelBtn.addEventListener('click', () => expenseExcelInput.click());
        expenseExcelInput.addEventListener('change', (e) => {
            const file = e.target.files[0];
            if (!file) return;

            const reader = new FileReader();
            reader.onload = async (evt) => {
                try {
                    const data = new Uint8Array(evt.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const sheetName = workbook.SheetNames[0];
                    const sheet = workbook.Sheets[sheetName];
                    const json = XLSX.utils.sheet_to_json(sheet);

                    if (json.length === 0) {
                        showToast('Excel file is empty', 'error');
                        return;
                    }

                    expenseData = json;
                    expenseCurrentPage = 1;
                    await saveToDB(EXPENSE_STORE, 'currentExpenseData', expenseData);
                    renderExpenseTable(expenseData);
                    renderFinalReport(currentReportData); 
                    showToast(`${json.length} Vouchers imported successfully!`, 'success');
                } catch (err) {
                    console.error('Import failed:', err);
                    showToast('Failed to parse Excel file', 'error');
                }
            };
            reader.readAsArrayBuffer(file);
        });
    }

    if (exportExpenseBtn) {
        exportExpenseBtn.addEventListener('click', () => {
            handleExportExcel(expenseData, 'Expense_Report_Export.xlsx');
        });
    }

    function renderExpenseTable(data) {
        const table = document.getElementById('import-expense').querySelector('table');
        const tbody = document.getElementById('expenseTableBody');
        const rangeEl = document.getElementById('expenseRange');
        const totalEl = document.getElementById('expenseTotal');
        const totalCounter = document.getElementById('expenseTotalRecords');
        const prevBtn = document.getElementById('expensePrevBtn');
        const nextBtn = document.getElementById('expenseNextBtn');

        if (!table || !tbody) return;

        const totalRecords = data.length;
        const totalPages = Math.ceil(totalRecords / expenseRowsPerPage);
        
        if (expenseCurrentPage > totalPages && totalPages > 0) expenseCurrentPage = totalPages;
        if (expenseCurrentPage < 1) expenseCurrentPage = 1;

        if (totalCounter) totalCounter.innerText = totalRecords;
        if (totalEl) totalEl.innerText = totalRecords;

        if (totalRecords === 0) {
            tbody.innerHTML = '<tr><td colspan="6" style="text-align:center; padding:2rem;">No expenses imported</td></tr>';
            if (rangeEl) rangeEl.innerText = '0-0';
            return;
        }

        const startIdx = (expenseCurrentPage - 1) * expenseRowsPerPage;
        const endIdx = Math.min(startIdx + expenseRowsPerPage, totalRecords);
        const pageData = data.slice(startIdx, endIdx);

        if (rangeEl) rangeEl.innerText = `${startIdx + 1}-${endIdx}`;

        // Define expected keys from user image
        const keys = ['vch No', 'Date', 'Head', 'Ledger Name', 'Amount', 'Narration'];
        
        // Use keys actually present in the data if they match fuzzy, otherwise use specific ones
        const dataKeys = Object.keys(data[0]);
        const findCol = (terms) => dataKeys.find(k => terms.some(t => k.toLowerCase().includes(t.toLowerCase())));
        
        const mappedKeys = {
            vchNo: findCol(['vch', 'voucher', 'no']),
            date: findCol(['date']),
            head: findCol(['head']),
            ledger: findCol(['ledger']),
            amount: findCol(['amount']),
            narration: findCol(['narration'])
        };

        let bodyHtml = '';
        pageData.forEach((row, idx) => {
            const sno = startIdx + idx + 1;
            bodyHtml += '<tr>';
            bodyHtml += `<td>${sno}</td>`;
            bodyHtml += `<td>${row[mappedKeys.vchNo] || '-'}</td>`;
            bodyHtml += `<td>${row[mappedKeys.date] || '-'}</td>`;
            bodyHtml += `<td><span class='badge' style='background:#f1f5f9; color:#475569; padding: 2px 8px; border-radius:4px;'>${row[mappedKeys.head] || '-'}</span></td>`;
            bodyHtml += `<td><strong>${row[mappedKeys.ledger] || '-'}</strong></td>`;
            
            const amt = parseFloat(row[mappedKeys.amount] || 0);
            bodyHtml += `<td style='color:#DC2626; font-weight:600;'>₹ ${amt.toLocaleString('en-IN')}</td>`;
            bodyHtml += `<td style='font-size:0.85rem; color:#6b7280;'>${row[mappedKeys.narration] || '-'}</td>`;
            bodyHtml += '</tr>';
        });
        tbody.innerHTML = bodyHtml;

        if (prevBtn) prevBtn.disabled = expenseCurrentPage <= 1;
        if (nextBtn) nextBtn.disabled = expenseCurrentPage >= totalPages;
    }

    // Pagination Listeners for Expense
    document.getElementById('expensePrevBtn')?.addEventListener('click', () => {
        if (expenseCurrentPage > 1) {
            expenseCurrentPage--;
            savePaginationOnly();
            renderExpenseTable(expenseData);
        }
    });

    document.getElementById('expenseNextBtn')?.addEventListener('click', () => {
        if (expenseCurrentPage < Math.ceil(expenseData.length / expenseRowsPerPage)) {
            expenseCurrentPage++;
            savePaginationOnly();
            renderExpenseTable(expenseData);
        }
    });

    document.getElementById('expensePageSize')?.addEventListener('change', (e) => {
        expenseRowsPerPage = parseInt(e.target.value);
        expenseCurrentPage = 1;
        savePaginationOnly();
        renderExpenseTable(expenseData);
    });

    // Seed Demo Data Listener
    document.getElementById('seedExpenseBtn')?.addEventListener('click', async () => {
        if (masterRetailers.length === 0) {
            showToast('No retailers found to seed data', 'error');
            return;
        }

        const today = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: '2-digit', year: 'numeric' });
        const demoHeads = ['Adverting', 'Rent', 'Electricity', 'Internet', 'Marketing'];
        const demoExpenses = [];

        // Take up to 5 retailers
        const count = Math.min(5, masterRetailers.length);
        for (let i = 0; i < count; i++) {
            demoExpenses.push({
                'vch No': `DEMO-${100 + i}`,
                'Date': today,
                'Head': demoHeads[i % demoHeads.length],
                'Ledger Name': masterRetailers[i].name,
                'Amount': (Math.floor(Math.random() * 50) + 10) * 100, // 1000 - 6000
                'Narration': `Demo expense entry for ${masterRetailers[i].name}`
            });
        }

        expenseData = demoExpenses;
        expenseCurrentPage = 1;
        await saveToDB(EXPENSE_STORE, 'currentExpenseData', expenseData);
        renderExpenseTable(expenseData);
        renderFinalReport(currentReportData); 
        showToast(`Seeded ${demoExpenses.length} demo records successfully!`, 'success');
    });

    // --- Action Button Delegates ---
    document.addEventListener('click', (e) => {
        const editBtn = e.target.closest('.btn-action.edit');
        const deleteBtn = e.target.closest('.btn-action.delete');

        if (editBtn) {
            const type = editBtn.dataset.type;
            const id = editBtn.dataset.id;
            editingId = id;
            editingType = type;

            if (type === 'retailer') {
                const data = masterRetailers.find(r => r.id == id);
                if (data) {
                    document.getElementById('newRetName').value = data.name;
                    document.getElementById('newRetCode').value = data.code;
                    document.getElementById('newRetAddress').value = data.address;
                    document.getElementById('newRetMobile').value = data.mobile;
                    document.getElementById('newRetEmail').value = data.email;
                    document.getElementById('newRetMD').value = data.mdName === '-' ? '' : (data.mdName || '');
                    document.getElementById('newRetBranch').value = data.branch === '-' ? '' : (data.branch || '');
                    document.getElementById('newRetSubBranch').value = data.subBranch === '-' ? '' : (data.subBranch || '');
                    
                    createRetailerModal.querySelector('.modal-header h3').innerHTML = '<i class="fa-solid fa-pencil" style="color:var(--primary-color);"></i> Edit Retailer';
                    document.getElementById('saveRetailerBtn').innerText = 'Update Retailer';
                    createRetailerModal.classList.add('active');
                }
            } else {
                const data = masterItems.find(i => i.id == id);
                if (data) {
                    document.getElementById('newItemName').value = data.name;
                    document.getElementById('newItemPrice').value = data.price.replace('₹ ', '').replace(/,/g, '');
                    document.getElementById('newItemMargin').value = (data.margin || '').replace('₹ ', '').replace(/,/g, '');
                    
                    createItemModal.querySelector('.modal-header h3').innerHTML = '<i class="fa-solid fa-pencil" style="color:var(--primary-color);"></i> Edit Item';
                    document.getElementById('saveItemBtn').innerText = 'Update Item';
                    createItemModal.classList.add('active');
                }
            }
        }

        if (deleteBtn) {
            if (confirm('Are you sure you want to delete this master record?')) {
                const type = deleteBtn.dataset.type;
                const id = deleteBtn.dataset.id;
                if (type === 'retailer') {
                    masterRetailers = masterRetailers.filter(r => r.id != id);
                    renderRetailerTable();
                } else {
                    masterItems = masterItems.filter(i => i.id != id);
                    renderItemTable();
                }
                saveToStorage();
                showToast('Record deleted successfully', 'success');
            }
        }

        // New Item History Click Delegate
        const historyTrigger = e.target.closest('.item-history-trigger');
        if (historyTrigger) {
            const id = historyTrigger.dataset.id;
            const item = masterItems.find(i => i.id == id);
            if (item) {
                document.getElementById('historyItemName').innerText = item.name;
                const container = document.getElementById('itemHistoryBody');
                container.innerHTML = '';
                
                // History is usually an array, show in reverse chronological order (latest first)
                const historyArr = Array.isArray(item.history) ? [...item.history].reverse() : [item.history];
                historyArr.forEach(entry => {
                    const div = document.createElement('div');
                    div.style.padding = '10px';
                    div.style.background = '#f8fafc';
                    div.style.borderRadius = '6px';
                    div.style.borderLeft = '4px solid var(--primary-color)';
                    div.style.fontSize = '0.9rem';
                    div.innerHTML = entry;
                    container.appendChild(div);
                });
                
                document.getElementById('itemHistoryModal').classList.add('active');
            }
        }
    });

    // --- System Data Reset Logic ---
    const systemResetBtn = document.getElementById('systemResetBtn');
    if (systemResetBtn) {
        systemResetBtn.addEventListener('click', () => {
            if (confirm('⚠️ DANGER: Are you sure you want to PERMANENTLY delete all Sales, Expenses, Retailers, and Items? This cannot be undone.')) {
                // 1. Clear LocalStorage (Retailer, Items, pagination)
                localStorage.clear();

                // 2. Delete IndexedDB
                const deleteRequest = indexedDB.deleteDatabase('FinancialDashboardDB');
                
                deleteRequest.onsuccess = () => {
                    alert('System Reset Complete. All data has been cleared.');
                    location.reload();
                };

                deleteRequest.onerror = (err) => {
                    console.error('Error deleting Database:', err);
                    alert('Partial Reset Complete. Reloading...');
                    location.reload();
                };

                // Fallback reload if DB deletion hangs
                setTimeout(() => location.reload(), 2000);
            }
        });
    }

    // Final Initialization
    initializeAllData();

});
