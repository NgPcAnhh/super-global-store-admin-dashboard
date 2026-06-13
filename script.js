let globalRawData = null;
let productCharts = {};
let chartsInstance = {};
let marketCharts = {};
let operationsCharts = {};

// Global registry for tables that support expansion to full data
const tableRegistry = {};
let modalState = {
    tableId: null,
    fullData: [],
    filteredData: [],
    currentPage: 1,
    pageSize: 20,
    searchQuery: ''
};

function renderModalTable() {
    if (!modalState.tableId || !tableRegistry[modalState.tableId]) return;

    // Filter based on search query
    const query = modalState.searchQuery.toLowerCase();
    modalState.filteredData = modalState.fullData.filter(row => {
        // Simple heuristic: search in all object values
        return Object.values(row).some(val => 
            String(val).toLowerCase().includes(query)
        );
    });

    const total = modalState.filteredData.length;
    const totalPages = Math.ceil(total / modalState.pageSize);
    
    // Ensure current page is valid
    if (modalState.currentPage > totalPages) modalState.currentPage = totalPages || 1;
    
    const start = (modalState.currentPage - 1) * modalState.pageSize;
    const end = Math.min(start + modalState.pageSize, total);
    const pageData = modalState.filteredData.slice(start, end);

    // Call the original render function with page data
    tableRegistry[modalState.tableId].renderFunc(pageData);

    // Update Pagination UI
    const paginationTotal = document.getElementById('pagination-total');
    const paginationRange = document.getElementById('pagination-range');
    if (paginationTotal) paginationTotal.textContent = total;
    if (paginationRange) paginationRange.textContent = total > 0 ? `${start + 1}-${end}` : '0-0';
    
    renderPaginationBtns(totalPages);
}

function renderPaginationBtns(totalPages) {
    const paginationBtns = document.getElementById('pagination-btns');
    if (!paginationBtns) return;
    
    paginationBtns.innerHTML = '';
    if (totalPages <= 1) return;

    const createBtn = (page, label, disabled = false, active = false) => {
        const btn = document.createElement('button');
        btn.className = `page-btn ${active ? 'active' : ''}`;
        btn.innerHTML = label;
        btn.disabled = disabled;
        btn.onclick = () => {
            modalState.currentPage = page;
            renderModalTable();
            const modalBody = document.getElementById('table-modal-body');
            if (modalBody) modalBody.scrollTop = 0;
        };
        return btn;
    };

    // Prev
    paginationBtns.appendChild(createBtn(modalState.currentPage - 1, '<i class="ph ph-caret-left"></i>', modalState.currentPage === 1));

    // Pages
    let startPage = Math.max(1, modalState.currentPage - 2);
    let endPage = Math.min(totalPages, startPage + 4);
    if (endPage - startPage < 4) startPage = Math.max(1, endPage - 4);

    for (let i = startPage; i <= endPage; i++) {
        paginationBtns.appendChild(createBtn(i, i, false, i === modalState.currentPage));
    }

    // Next
    paginationBtns.appendChild(createBtn(modalState.currentPage + 1, '<i class="ph ph-caret-right"></i>', modalState.currentPage === totalPages));
}

// Search Input Listener
const modalSearchInput = document.getElementById('modal-table-search');
if (modalSearchInput) {
    modalSearchInput.addEventListener('input', (e) => {
        modalState.searchQuery = e.target.value;
        modalState.currentPage = 1;
        renderModalTable();
    });
}

// Helper for safe Excel date parsing
function parseExcelDate(val) {
    if (!val) return null;
    if (val instanceof Date) return val;
    if (typeof val === 'number') {
        // Excel date serial number. Excel epoch is Dec 30 1899
        const date = new Date((val - 25569) * 86400 * 1000);
        return date;
    }
    const date = new Date(val);
    if (!isNaN(date.getTime())) return date;
    return null;
}

// Helper for formatting currency with negative profit support
const formatCurrency = (val) => {
    if (val < 0) {
        return `-$${Math.abs(Math.round(val)).toLocaleString()}`;
    }
    return `$${Math.round(val).toLocaleString()}`;
};

// Helper for Lead Time calculation
function calcLeadTime(r) {
    const orderDate = parseExcelDate(r['Orders_Order Date']);
    const shipDate = parseExcelDate(r['Orders_Ship Date']);
    if (orderDate && shipDate) {
        const diff = Math.round((shipDate - orderDate) / (1000 * 60 * 60 * 24));
        return diff >= 0 ? diff : null;
    }
    return null;
}

async function loadExcelData() {
    if (globalRawData) return globalRawData;
    if (window.globalRawExcelData) {
        globalRawData = window.globalRawExcelData;
        return globalRawData;
    }
    try {
        const response = await fetch('data/cleaned_data.xlsx');
        const arrayBuffer = await response.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        globalRawData = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);
        return globalRawData;
    } catch (e) { console.error(e); return []; }
}

document.addEventListener('DOMContentLoaded', () => {
    // State trackers to prevent re-initialization
    let isRealtimeInit = false;
    let isHieuQuaInit = false;
    let isRuiRoInit = false;
    let isChanDungInit = false;

    // --- 1. Global DOM Elements ---
    const navItems = document.querySelectorAll('.nav-item');
    const tabPanes = document.querySelectorAll('.tab-pane');
    const menuLinks = document.querySelectorAll('.nav-link'); // Menu cards in Overview
    const logoHome = document.getElementById('logo-home');
    const sidebar = document.getElementById('sidebar');
    const sidebarToggle = document.getElementById('sidebarToggle');
    const previewContainer = document.getElementById('menu-preview');

    // --- 2. Tab Switching Logic ---
    function switchTab(targetId) {
        // Remove active from all nav items
        navItems.forEach(nav => nav.classList.remove('active'));
        // Find and add active to the matching nav item
        const activeNav = Array.from(navItems).find(nav => nav.getAttribute('data-tab') === targetId);
        if (activeNav) activeNav.classList.add('active');

        // Hide all tabs
        tabPanes.forEach(tab => tab.classList.remove('active'));

        // Show targeted tab
        const targetPane = document.getElementById(targetId);
        if (targetPane) {
            targetPane.classList.add('active');

            // Wait for display rendering to complete before loading charts/dimensions
            setTimeout(() => {
                if (targetId === 'tab-realtime') {
                    if (!isRealtimeInit) {
                        initRealTimeTab();
                        isRealtimeInit = true;
                    }
                    if (productCharts) {
                        Object.values(productCharts).forEach(c => {
                            if (c && typeof c.resize === 'function') c.resize();
                        });
                    }
                }
                if (targetId === 'tab-hieuqua') {
                    if (!isHieuQuaInit) {
                        initHieuQuaTab();
                        isHieuQuaInit = true;
                    }
                    if (chartsInstance) {
                        Object.values(chartsInstance).forEach(c => {
                            if (c && typeof c.resize === 'function') c.resize();
                        });
                    }
                }
                if (targetId === 'tab-ruiro') {
                    if (!isRuiRoInit) {
                        initRuiRoTab();
                        isRuiRoInit = true;
                    }
                    if (marketCharts) {
                        Object.values(marketCharts).forEach(c => {
                            if (c && typeof c.resize === 'function') c.resize();
                        });
                    }
                }
                if (targetId === 'tab-chandung') {
                    if (!isChanDungInit) {
                        initOperationsTab();
                        isChanDungInit = true;
                    }
                    if (operationsCharts) {
                        Object.values(operationsCharts).forEach(c => {
                            if (c && typeof c.resize === 'function') c.resize();
                        });
                    }
                }
            }, 80);
        }
    }

    navItems.forEach(item => {
        item.addEventListener('click', () => {
            const targetId = item.getAttribute('data-tab');
            if (targetId) switchTab(targetId);
        });
    });

    // Handle menu cards in Overview tab
    menuLinks.forEach(link => {
        link.addEventListener('click', () => {
            const targetId = link.getAttribute('data-tab');
            if (targetId) switchTab(targetId);
        });
    });

    // Handle Logo click
    if (logoHome) {
        logoHome.addEventListener('click', () => {
            switchTab('tab-tongquan');
        });
    }

    // --- 4. Sidebar Toggle Logic ---
    const mobileMenuBtn = document.getElementById('mobileMenuBtn');

    // --- 4.1 Preview Hover Logic ---
    function initPreviewHover() {
        const previewPlaceholder = document.getElementById('preview-placeholder');
        const previewItems = document.querySelectorAll('.preview-item');
        const previewTitle = document.getElementById('preview-title');

        function showPreview(tabId) {
            if (!previewContainer) return;

            // Hide placeholder
            if (previewPlaceholder) previewPlaceholder.style.display = 'none';

            // Show correct preview item
            let found = false;
            previewItems.forEach(item => {
                if (item.getAttribute('data-preview') === tabId) {
                    item.classList.add('active');
                    found = true;
                } else {
                    item.classList.remove('active');
                }
            });

            // Update title
            if (found) {
                const navItem = Array.from(navItems).find(n => n.getAttribute('data-tab') === tabId);
                if (navItem) {
                    previewTitle.textContent = "Xem trước: " + navItem.querySelector('span').textContent;
                }
            } else {
                if (previewPlaceholder) previewPlaceholder.style.display = 'flex';
                previewTitle.textContent = "Dashboard Preview";
            }
        }

        function hidePreview() {
            if (!previewContainer) return;
            previewItems.forEach(item => item.classList.remove('active'));
            if (previewPlaceholder) previewPlaceholder.style.display = 'flex';
            previewTitle.textContent = "Dashboard Preview";
        }

        // Hover on menu cards
        menuLinks.forEach(link => {
            link.addEventListener('mouseenter', () => {
                const tabId = link.getAttribute('data-tab');
                showPreview(tabId);
            });
            link.addEventListener('mouseleave', hidePreview);
        });

        // Hover on sidebar items (only when in overview tab)
        navItems.forEach(item => {
            item.addEventListener('mouseenter', () => {
                // Check if current active tab is overview
                const activeTab = document.querySelector('.tab-pane.active');
                if (activeTab && activeTab.id === 'tab-tongquan') {
                    const tabId = item.getAttribute('data-tab');
                    if (tabId !== 'tab-tongquan') showPreview(tabId);
                }
            });
            item.addEventListener('mouseleave', hidePreview);
        });
    }

    initPreviewHover();

    if (mobileMenuBtn && sidebar) {
        mobileMenuBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            sidebar.classList.toggle('mobile-open');
        });
    }

    if (sidebar && sidebarToggle) {
        sidebarToggle.addEventListener('click', (e) => {
            e.stopPropagation();
            if (window.innerWidth > 1200) {
                sidebar.classList.toggle('sidebar-collapsed');
                if (sidebar.classList.contains('sidebar-collapsed')) {
                    sidebarToggle.textContent = '›';
                    sidebarToggle.setAttribute('aria-label', 'Mở rộng sidebar');
                } else {
                    sidebarToggle.textContent = '‹';
                    sidebarToggle.setAttribute('aria-label', 'Thu gọn sidebar');
                }
            } else {
                sidebar.classList.toggle('mobile-open');
            }
        });
    }

    // Close sidebar when clicking outside on mobile/tablet
    document.addEventListener('click', (e) => {
        if (window.innerWidth <= 1200 &&
            sidebar && sidebar.classList.contains('mobile-open') &&
            !sidebar.contains(e.target) &&
            (!mobileMenuBtn || !mobileMenuBtn.contains(e.target))) {
            sidebar.classList.remove('mobile-open');
        }
    });

    // --- 5. Real-time Clock ---
    function updateClock() {
        const timeEl = document.getElementById('current-time');
        const dateEl = document.getElementById('current-date');
        if (!timeEl || !dateEl) return;

        const now = new Date();
        timeEl.textContent = now.toLocaleTimeString('vi-VN', {
            hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false
        });
        dateEl.textContent = now.toLocaleDateString('vi-VN', {
            day: '2-digit', month: '2-digit', year: 'numeric'
        });
    }
    setInterval(updateClock, 1000);
    updateClock();

    // --- 6. Charts Initialization ---
    // Global resize listener for Leaflet maps
    window.addEventListener('resize', () => {
        const maps = document.querySelectorAll('.leaflet-container');
        maps.forEach(m => {
            if (m._leaflet_map) m._leaflet_map.invalidateSize();
        });
    });

    // Register ChartDataLabels plugin
    if (typeof ChartDataLabels !== 'undefined') {
        Chart.register(ChartDataLabels);
    }
});

async function initRealTimeTab() {
    const rawData = await loadExcelData();
    if (!rawData || rawData.length === 0) return;

    // DOM Elements for Filters
    const filterYear = document.getElementById('prod-filter-year');
    const filterMonth = document.getElementById('prod-filter-month');
    const filterCategory = document.getElementById('prod-filter-category');
    const filterReturn = document.getElementById('prod-filter-return');
    const marketTrigger = document.getElementById('prod-market-trigger');
    const marketContent = document.getElementById('prod-market-content');
    const marketSelectedText = document.getElementById('prod-market-selected-text');

    // 1. Populate Year Filter
    const yearsSet = new Set();
    rawData.forEach(r => {
        const d = parseExcelDate(r['Orders_Order Date']);
        if (d) yearsSet.add(d.getFullYear());
    });
    const years = [...yearsSet].sort((a, b) => b - a); // descending order
    years.forEach(y => {
        const opt = document.createElement('option');
        opt.value = y; opt.textContent = y;
        filterYear.appendChild(opt);
    });

    // 2. Populate Month Filter
    for (let m = 1; m <= 12; m++) {
        const opt = document.createElement('option');
        opt.value = m; opt.textContent = `Tháng ${m}`;
        filterMonth.appendChild(opt);
    }

    // 3. Populate Category Filter
    const categories = [...new Set(rawData.map(r => r['Orders_Category']).filter(Boolean))].sort();
    categories.forEach(c => {
        const opt = document.createElement('option');
        opt.value = c; opt.textContent = c;
        filterCategory.appendChild(opt);
    });

    // 4. Setup Market Multi-Select Dropdown
    const markets = [...new Set(rawData.map(r => r['Orders_Market']).filter(Boolean))].sort();
    marketContent.innerHTML = markets.map(m => `
        <div class="dropdown-multi-option">
            <input type="checkbox" id="prod-mkt-${m.replace(/\s+/g, '_')}" value="${m}" checked />
            <label for="prod-mkt-${m.replace(/\s+/g, '_')}">${m}</label>
        </div>
    `).join('');

    // Toggle multi-select visibility
    marketTrigger.addEventListener('click', (e) => {
        e.stopPropagation();
        marketContent.classList.toggle('show');
    });

    document.addEventListener('click', (e) => {
        if (!marketContent.contains(e.target) && e.target !== marketTrigger && !marketTrigger.contains(e.target)) {
            marketContent.classList.remove('show');
        }
    });

    function getSelectedMarkets() {
        const checked = marketContent.querySelectorAll('input[type="checkbox"]:checked');
        return Array.from(checked).map(cb => cb.value);
    }

    function updateMarketTriggerText() {
        const selected = getSelectedMarkets();
        if (selected.length === 0) {
            marketSelectedText.textContent = 'Chọn thị trường';
        } else if (selected.length === markets.length) {
            marketSelectedText.textContent = 'Tất cả';
        } else {
            marketSelectedText.textContent = selected.join(', ');
        }
    }

    // Initial trigger text
    updateMarketTriggerText();

    // Bind change listener to checkboxes
    marketContent.querySelectorAll('input[type="checkbox"]').forEach(cb => {
        cb.addEventListener('change', () => {
            updateMarketTriggerText();
            applyFilters();
        });
    });

    // BCG & Return Risk Toggles State
    let currentBcgType = 'product'; // default to Product level
    let currentRiskType = 'subcat'; // default to Sub-Category level

    // State placeholders for aggregated data to be shared with renderers
    let currentAggregated = null;

    // Charts references for resizing and disposing
    productCharts = {};

    function renderProductDashboard(aggregated) {
        currentAggregated = aggregated;

        // Extract KPIs
        const totalRevenue = aggregated.totalRevenue;
        const totalProfit = aggregated.totalProfit;
        const avgMargin = (totalProfit / (totalRevenue || 1)) * 100;
        const totalReturns = aggregated.returnCount;
        const returnRate = (totalReturns / (aggregated.totalCount || 1)) * 100;
        const avgDiscount = (aggregated.discountSum / (aggregated.totalCount || 1)) * 100;

        document.getElementById('prod-kpi-revenue').textContent = formatCurrency(totalRevenue);
        const profitEl = document.getElementById('prod-kpi-profit');
        profitEl.textContent = formatCurrency(totalProfit);
        profitEl.style.color = totalProfit < 0 ? '#e11d48' : ''; // deep red if negative

        document.getElementById('prod-kpi-margin').textContent = avgMargin.toFixed(1) + '%';
        document.getElementById('prod-kpi-return').textContent = returnRate.toFixed(1) + '%';
        document.getElementById('prod-kpi-discount').textContent = avgDiscount.toFixed(1) + '%';

        // Render Charts
        renderSubCatChart();
        renderCategoryDonut();
        renderBCGScatter();
        renderReturnRiskChart();
        renderTrendChart();
        renderRedLightTable();
    }

    function renderSubCatChart() {
        if (!currentAggregated) return;
        const { subCatMap } = currentAggregated;

        const sorted = Array.from(subCatMap.values()).sort((a, b) => b.sales - a.sales);
        const labels = sorted.map(x => x.name);
        const salesData = sorted.map(x => Math.round(x.sales));
        const marginData = sorted.map(x => ((x.profit / (x.sales || 1)) * 100).toFixed(1));

        const chartDom = document.getElementById('prod-chart-subcat');
        if (!chartDom) return;
        if (productCharts.subcat) productCharts.subcat.dispose();
        const myChart = echarts.init(chartDom);
        productCharts.subcat = myChart;

        myChart.setOption({
            tooltip: {
                trigger: 'axis',
                axisPointer: { type: 'cross' },
                formatter: function (params) {
                    if (!params || params.length === 0) return '';
                    const subCat = params[0].name;
                    const dataObj = subCatMap.get(subCat);
                    if (!dataObj) return '';
                    const profitStr = dataObj.profit < 0
                        ? `<span style="color:#f43f5e;font-weight:600">-$${Math.abs(Math.round(dataObj.profit)).toLocaleString()}</span>`
                        : `<span style="color:#10b981;font-weight:600">$${Math.round(dataObj.profit).toLocaleString()}</span>`;
                    const margin = ((dataObj.profit / (dataObj.sales || 1)) * 100).toFixed(1);
                    return `<div style="font-weight:600;margin-bottom:4px;">${subCat}</div>
                            Doanh thu: <strong>$${Math.round(dataObj.sales).toLocaleString()}</strong><br/>
                            Lợi nhuận: ${profitStr}<br/>
                            Biên LN: <strong>${margin}%</strong><br/>
                            Số lượng bán: <strong>${dataObj.qty.toLocaleString()}</strong>`;
                }
            },
            legend: { data: ['Doanh thu', 'Biên lợi nhuận'], top: 0, textStyle: { fontSize: 10 } },
            grid: { top: '15%', bottom: '2%', left: '8%', right: '8%', containLabel: true },
            xAxis: {
                type: 'category',
                data: labels,
                axisLabel: { interval: 0, rotate: 30, fontSize: 9 }
            },
            yAxis: [
                {
                    type: 'value',
                    name: 'Doanh thu',
                    splitNumber: 3,
                    axisLabel: { formatter: (val) => '$' + val.toLocaleString() }
                },
                {
                    type: 'value',
                    name: 'Biên LN (%)',
                    splitNumber: 3,
                    axisLabel: { formatter: '{value}%' }
                }
            ],
            series: [
                {
                    name: 'Doanh thu',
                    type: 'bar',
                    data: salesData,
                    itemStyle: {
                        color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [
                            { offset: 0, color: '#3b82f6' },
                            { offset: 1, color: '#1d4ed8' }
                        ]),
                        borderRadius: [4, 4, 0, 0]
                    }
                },
                {
                    name: 'Biên lợi nhuận',
                    type: 'line',
                    yAxisIndex: 1,
                    data: marginData,
                    itemStyle: { color: '#f97316' },
                    lineStyle: { width: 3 }
                }
            ]
        });
    }

    function renderCategoryDonut() {
        if (!currentAggregated) return;
        const { catMap } = currentAggregated;

        const chartDom = document.getElementById('prod-chart-cat');
        if (!chartDom) return;
        if (productCharts.cat) productCharts.cat.dispose();
        const myChart = echarts.init(chartDom);
        productCharts.cat = myChart;

        myChart.setOption({
            tooltip: {
                trigger: 'item',
                formatter: function (params) {
                    const cat = params.name;
                    const sales = params.value;
                    const percent = params.percent;
                    return `<div style="font-weight:600;margin-bottom:4px;">${cat}</div>
                            Doanh thu: <strong>$${Math.round(sales).toLocaleString()}</strong><br/>
                            Tỷ trọng: <strong>${percent.toFixed(1)}%</strong>`;
                }
            },
            legend: { orient: 'vertical', right: '0', top: 'center', textStyle: { fontSize: 10 } },
            series: [{
                type: 'pie',
                radius: ['40%', '70%'],
                center: ['40%', '50%'],
                data: Object.entries(Object.fromEntries(catMap)).map(([name, value]) => ({ name, value: Math.round(value) })),
                itemStyle: { borderRadius: 8, borderColor: '#fff', borderWidth: 2 },
                label: { show: false },
                color: ['#3b82f6', '#f97316', '#10b981']
            }]
        });
    }

    function renderBCGScatter() {
        if (!currentAggregated) return;
        const { productMap, subCatMap } = currentAggregated;

        let dataPoints = [];
        if (currentBcgType === 'product') {
            dataPoints = Array.from(productMap.values()).filter(p => p.sales > 0);
        } else {
            dataPoints = Array.from(subCatMap.values());
        }

        const maxQty = Math.max(...dataPoints.map(d => d.qty || 1));

        const chartDom = document.getElementById('prod-chart-bcg');
        if (!chartDom) return;
        if (productCharts.bcg) productCharts.bcg.dispose();
        const myChart = echarts.init(chartDom);
        productCharts.bcg = myChart;

        myChart.setOption({
            tooltip: {
                trigger: 'item',
                formatter: function (params) {
                    const name = params.data[3];
                    const sales = params.data[1];
                    const profit = params.data[0];
                    const qty = params.data[2];
                    const profitStr = profit < 0
                        ? `<span style="color:#f43f5e;font-weight:600">-$${Math.abs(Math.round(profit)).toLocaleString()}</span>`
                        : `<span style="color:#10b981;font-weight:600">$${Math.round(profit).toLocaleString()}</span>`;
                    return `<div style="font-weight:600;margin-bottom:4px;max-width:250px;white-space:normal;">${name}</div>
                            Doanh thu: <strong>$${Math.round(sales).toLocaleString()}</strong><br/>
                            Lợi nhuận: ${profitStr}<br/>
                            Số lượng: <strong>${qty.toLocaleString()}</strong>`;
                }
            },
            grid: { top: '15%', bottom: '15%', left: '10%', right: '5%', containLabel: true },
            xAxis: {
                name: 'Lợi nhuận',
                nameLocation: 'middle',
                nameGap: 25,
                splitLine: { lineStyle: { type: 'dashed' } },
                axisLabel: { formatter: (val) => '$' + val.toLocaleString() }
            },
            yAxis: {
                name: 'Doanh thu',
                splitNumber: 3,
                splitLine: { lineStyle: { type: 'dashed' } },
                axisLabel: { formatter: (val) => '$' + val.toLocaleString() }
            },
            series: [{
                type: 'scatter',
                data: dataPoints.map(v => [Math.round(v.profit), Math.round(v.sales), v.qty, v.name]),
                symbolSize: function (val) {
                    const qty = val[2];
                    // bubble scale between 6 and 40
                    return 6 + (qty / (maxQty || 1)) * 34;
                },
                itemStyle: {
                    color: function (p) {
                        return p.data[0] < 0 ? 'rgba(244, 63, 94, 0.6)' : 'rgba(16, 185, 129, 0.6)';
                    },
                    borderColor: '#fff',
                    borderWidth: 0.5
                },
                markLine: {
                    silent: true,
                    symbol: 'none',
                    label: { show: false },
                    data: [{ xAxis: 0, lineStyle: { color: '#ef4444', type: 'dashed', width: 1.5 } }]
                }
            }]
        });
    }

    function renderReturnRiskChart() {
        if (!currentAggregated) return;
        const { subCatMap, productMap } = currentAggregated;

        let sorted = [];
        if (currentRiskType === 'subcat') {
            sorted = Array.from(subCatMap.values())
                .map(v => ({ name: v.name, rate: (v.returned / (v.total || 1)) * 100, total: v.total, returned: v.returned }))
                .sort((a, b) => b.rate - a.rate)
                .slice(0, 10);
        } else {
            // Filter products with at least 5 orders for statistical relevance
            sorted = Array.from(productMap.values())
                .filter(p => p.total >= 5)
                .map(v => ({ name: v.name, rate: (v.returned / (v.total || 1)) * 100, total: v.total, returned: v.returned }))
                .sort((a, b) => b.rate - a.rate)
                .slice(0, 10);
        }

        // Reverse for rendering bottom-up in ECharts horizontal bar
        sorted.reverse();

        const chartDom = document.getElementById('prod-chart-return-risk');
        if (!chartDom) return;
        if (productCharts.risk) productCharts.risk.dispose();
        const myChart = echarts.init(chartDom);
        productCharts.risk = myChart;

        myChart.setOption({
            tooltip: {
                trigger: 'axis',
                formatter: function (params) {
                    if (!params || params.length === 0) return '';
                    const idx = params[0].dataIndex;
                    const name = sorted[idx].name;
                    const total = sorted[idx].total;
                    const returned = sorted[idx].returned;
                    const rate = sorted[idx].rate;
                    return `<div style="font-weight:600;margin-bottom:4px;max-width:250px;white-space:normal;">${name}</div>
                            Tổng đơn hàng: <strong>${total.toLocaleString()}</strong><br/>
                            Số đơn bị trả: <strong>${returned.toLocaleString()}</strong><br/>
                            Tỷ lệ trả hàng: <strong style="color:#f43f5e">${rate.toFixed(1)}%</strong>`;
                }
            },
            grid: { left: '4%', right: '8%', bottom: '5%', top: '5%', containLabel: true },
            xAxis: {
                type: 'value',
                axisLabel: { formatter: '{value}%' },
                max: 100
            },
            yAxis: {
                type: 'category',
                data: sorted.map(x => x.name),
                axisLabel: {
                    formatter: function (value) {
                        return value.length > 20 ? value.substring(0, 18) + '...' : value;
                    },
                    fontSize: 9
                }
            },
            series: [{
                type: 'bar',
                data: sorted.map(x => x.rate.toFixed(1)),
                itemStyle: {
                    color: '#f43f5e',
                    borderRadius: [0, 4, 4, 0]
                }
            }]
        });
    }

    function renderTrendChart() {
        if (!currentAggregated) return;
        const { trendMap } = currentAggregated;

        const months = Object.keys(Object.fromEntries(trendMap)).sort();
        const cats = ['Technology', 'Furniture', 'Office Supplies'];

        const chartDom = document.getElementById('prod-chart-trend');
        if (!chartDom) return;
        if (productCharts.trend) productCharts.trend.dispose();
        const myChart = echarts.init(chartDom);
        productCharts.trend = myChart;

        myChart.setOption({
            tooltip: {
                trigger: 'axis',
                formatter: function (params) {
                    if (!params || params.length === 0) return '';
                    const month = params[0].name;
                    let html = `<div style="font-weight:600;margin-bottom:6px;">Tháng: ${month}</div>`;
                    params.forEach(p => {
                        const cat = p.seriesName;
                        const sales = p.value;
                        const tObj = trendMap.get(month);
                        const profit = tObj && tObj[cat + '_profit'] !== undefined ? tObj[cat + '_profit'] : 0;
                        const profitStr = profit < 0
                            ? `<span style="color:#f43f5e;font-weight:600">-$${Math.abs(Math.round(profit)).toLocaleString()}</span>`
                            : `<span style="color:#10b981;font-weight:600">$${Math.round(profit).toLocaleString()}</span>`;

                        html += `<div style="display:flex;align-items:center;justify-content:space-between;gap:12px;font-size:12px;margin-bottom:3px;">
                                    <span>
                                        <span style="display:inline-block;margin-right:6px;border-radius:50%;width:8px;height:8px;background-color:${p.color};"></span>
                                        ${cat}:
                                    </span>
                                    <span>
                                        Sales: <strong>$${Math.round(sales).toLocaleString()}</strong> | Profit: ${profitStr}
                                    </span>
                                 </div>`;
                    });
                    return html;
                }
            },
            legend: { data: cats, bottom: 0, textStyle: { fontSize: 10 } },
            grid: { top: '15%', bottom: '15%', left: '8%', right: '5%', containLabel: true },
            xAxis: {
                type: 'category',
                data: months,
                axisLabel: { rotate: 30, fontSize: 9 }
            },
            yAxis: {
                type: 'value',
                splitNumber: 3,
                axisLabel: { formatter: (val) => '$' + val.toLocaleString() }
            },
            series: cats.map(cat => ({
                name: cat,
                type: 'line',
                smooth: true,
                data: months.map(m => Math.round(trendMap.get(m)[cat] || 0)),
                lineStyle: { width: 2.5 },
                symbol: 'circle',
                symbolSize: 6
            })),
            color: ['#3b82f6', '#f97316', '#10b981']
        });
    }

    function renderRedLightTable() {
        if (!currentAggregated) return;
        const { productMap } = currentAggregated;

        const tableId = 'prod-table-redlight';
        const redLight = Array.from(productMap.values())
            .filter(p => p.profit < 0 || (p.returned / (p.total || 1)) > 0.15)
            .sort((a, b) => a.profit - b.profit);

        const render = (displayData) => {
            const tbody = document.getElementById('prod-table-redlight-body');
            if (!tbody) return;

            tbody.innerHTML = displayData.map(p => {
                const avgDisc = (p.discountSum / (p.total || 1)) * 100;
                const isLoss = p.profit < 0;
                const profitCellClass = isLoss ? 'profit-negative-highlight' : '';
                return `
                    <tr>
                        <td style="max-width: 240px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${p.name}"><strong>${p.name}</strong></td>
                        <td>${p.cat || ''}</td>
                        <td>$${Math.round(p.sales).toLocaleString()}</td>
                        <td class="${profitCellClass}">${formatCurrency(p.profit)}</td>
                        <td>${avgDisc.toFixed(1)}%</td>
                    </tr>
                `;
            }).join('');
        };

        tableRegistry[tableId] = { renderFunc: render, fullData: redLight };
        render(redLight.slice(0, 10));
    }

    function applyFilters() {
        const selectedYear = filterYear.value;
        const selectedMonth = filterMonth.value;
        const selectedMarkets = getSelectedMarkets();
        const selectedCategory = filterCategory.value;
        const selectedReturn = filterReturn.value;

        // Linear filter traversal O(N)
        const filtered = rawData.filter(r => {
            // Market multi-select filter
            const mkt = r['Orders_Market'];
            if (mkt && !selectedMarkets.includes(mkt)) return false;

            // Category filter
            const cat = r['Orders_Category'];
            if (selectedCategory !== 'All' && cat !== selectedCategory) return false;

            // Return filter
            const ret = r['Returns_Returned'];
            if (selectedReturn !== 'All') {
                if (selectedReturn === 'Yes' && ret !== 'Yes') return false;
                if (selectedReturn === 'No' && ret === 'Yes') return false;
            }

            // Date Filters
            const dateVal = parseExcelDate(r['Orders_Order Date']);
            if (!dateVal) return false;

            if (selectedYear !== 'All' && dateVal.getFullYear().toString() !== selectedYear) return false;

            if (selectedMonth !== 'All' && (dateVal.getMonth() + 1).toString() !== selectedMonth) return false;

            return true;
        });

        // Aggregator O(N) single loop
        let totalRevenue = 0;
        let totalProfit = 0;
        let returnCount = 0;
        let discountSum = 0;
        const totalCount = filtered.length;

        const subCatMap = new Map();
        const catMap = new Map();
        const trendMap = new Map();
        const productMap = new Map();

        for (let i = 0; i < totalCount; i++) {
            const r = filtered[i];
            const sales = r['Orders_Sales'] || 0;
            const profit = r['Orders_Profit'] || 0;
            const qty = r['Orders_Quantity'] || 0;
            const discount = r['Orders_Discount'] || 0;
            const isReturned = r['Returns_Returned'] === 'Yes';
            const subCat = r['Orders_Sub-Category'];
            const cat = r['Orders_Category'];
            const prodName = r['Orders_Product Name'];
            const dateVal = parseExcelDate(r['Orders_Order Date']);

            totalRevenue += sales;
            totalProfit += profit;
            if (isReturned) returnCount++;
            discountSum += discount;

            // SubCat
            if (subCat) {
                let sObj = subCatMap.get(subCat);
                if (!sObj) {
                    sObj = { name: subCat, sales: 0, profit: 0, returned: 0, total: 0, qty: 0 };
                    subCatMap.set(subCat, sObj);
                }
                sObj.sales += sales;
                sObj.profit += profit;
                sObj.qty += qty;
                sObj.total++;
                if (isReturned) sObj.returned++;
            }

            // Category
            if (cat) {
                catMap.set(cat, (catMap.get(cat) || 0) + sales);
            }

            // Monthly Trend
            if (dateVal) {
                const y = dateVal.getFullYear();
                const m = dateVal.getMonth() + 1;
                const mStr = String(m).padStart(2, '0');
                const key = `${y}-${mStr}`;
                let tObj = trendMap.get(key);
                if (!tObj) {
                    tObj = {};
                    trendMap.set(key, tObj);
                }
                tObj[cat] = (tObj[cat] || 0) + sales;
                tObj[cat + '_profit'] = (tObj[cat + '_profit'] || 0) + profit;
            }

            // Product details
            if (prodName) {
                let pObj = productMap.get(prodName);
                if (!pObj) {
                    pObj = { name: prodName, cat: cat, sales: 0, profit: 0, qty: 0, returned: 0, total: 0, discountSum: 0 };
                    productMap.set(prodName, pObj);
                }
                pObj.sales += sales;
                pObj.profit += profit;
                pObj.qty += qty;
                pObj.total++;
                pObj.discountSum += discount;
                if (isReturned) pObj.returned++;
            }
        }

        renderProductDashboard({
            totalRevenue,
            totalProfit,
            returnCount,
            discountSum,
            totalCount,
            subCatMap,
            catMap,
            trendMap,
            productMap
        });
    }

    // Attach granularity toggles click listeners
    const bcgBtns = document.querySelectorAll('#prod-bcg-toggle-group .toggle-btn');
    bcgBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            bcgBtns.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            currentBcgType = btn.getAttribute('data-type');
            renderBCGScatter();
        });
    });

    const riskBtns = document.querySelectorAll('#prod-return-risk-toggle-group .toggle-btn');
    riskBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            riskBtns.forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            currentRiskType = btn.getAttribute('data-type');
            renderReturnRiskChart();
        });
    });

    // Attach filters change listeners
    [filterYear, filterMonth, filterCategory, filterReturn].forEach(el => {
        el.addEventListener('change', applyFilters);
    });

    // Initial load
    applyFilters();

    // Resize listener for active charts
    window.addEventListener('resize', () => {
        Object.values(productCharts).forEach(c => {
            if (c && typeof c.resize === 'function') c.resize();
        });
    });
}
async function initHieuQuaTab() {
    const rawData = await loadExcelData();
    if (!rawData || rawData.length === 0) return;

    // DOM Elements for Filters
    const filterSegment = document.getElementById('cust-filter-segment');
    const filterMarket = document.getElementById('cust-filter-market');
    const filterProfit = document.getElementById('cust-filter-profit');
    const filterYear = document.getElementById('cust-filter-year');
    const filterMonth = document.getElementById('cust-filter-month');

    // Populate Market Filter
    const markets = [...new Set(rawData.map(r => r['Orders_Market']))].sort();
    markets.forEach(m => {
        const opt = document.createElement('option');
        opt.value = m;
        opt.textContent = m;
        filterMarket.appendChild(opt);
    });

    // Populate Year Filter
    const yearsSet = new Set();
    rawData.forEach(r => {
        const d = parseExcelDate(r['Orders_Order Date']);
        if (d) yearsSet.add(d.getFullYear());
    });
    const years = [...yearsSet].sort((a, b) => b - a); // descending order
    years.forEach(y => {
        const opt = document.createElement('option');
        opt.value = y; opt.textContent = y;
        filterYear.appendChild(opt);
    });

    // Populate Month Filter
    for (let m = 1; m <= 12; m++) {
        const opt = document.createElement('option');
        opt.value = m; opt.textContent = `Tháng ${m}`;
        filterMonth.appendChild(opt);
    }

    // --- Core Rendering Logic ---
    function renderCustomerDashboard(filteredData) {
        // 1. Data Aggregation (O(n))
        const customerMap = filteredData.reduce((acc, row) => {
            const cid = row['Orders_Customer ID'];
            if (!acc[cid]) {
                acc[cid] = {
                    id: cid,
                    name: row['Orders_Customer Name'],
                    segment: row['Orders_Segment'],
                    country: row['Orders_Country'],
                    orderIds: new Set(),
                    sales: 0,
                    profit: 0,
                    returns: 0,
                    discounts: [],
                    market: row['Orders_Market']
                };
            }
            acc[cid].orderIds.add(row['Order ID']);
            acc[cid].sales += row['Orders_Sales'] || 0;
            acc[cid].profit += row['Orders_Profit'] || 0;
            if (row['Returns_Returned'] === 'Yes') acc[cid].returns++;
            acc[cid].discounts.push(row['Orders_Discount'] || 0);
            return acc;
        }, {});

        const customers = Object.values(customerMap);

        // 2. Filter by Profit Category (if needed)
        let finalCustomers = customers;
        const profitVal = filterProfit.value;
        if (profitVal === 'Profitable') finalCustomers = customers.filter(c => c.profit > 0);
        else if (profitVal === 'Loss') finalCustomers = customers.filter(c => c.profit <= 0);

        // 3. Calculate KPIs
        const totalCustomers = finalCustomers.length;
        const totalSales = finalCustomers.reduce((s, c) => s + c.sales, 0);
        const totalOrders = finalCustomers.reduce((s, c) => s + c.orderIds.size, 0);
        const profitableCount = finalCustomers.filter(c => c.profit > 0).length;
        const repeatCount = finalCustomers.filter(c => c.orderIds.size > 1).length;

        document.getElementById('cust-kpi-total').textContent = totalCustomers.toLocaleString();
        document.getElementById('cust-kpi-aov').textContent = formatCurrency(totalSales / (totalOrders || 1));
        document.getElementById('cust-kpi-arpu').textContent = formatCurrency(totalSales / (totalCustomers || 1));
        document.getElementById('cust-kpi-repeat').textContent = repeatCount.toLocaleString();
        document.getElementById('cust-kpi-profit-rate').textContent = ((profitableCount / (totalCustomers || 1)) * 100).toFixed(1) + '%';

        // 4. Charts
        renderSegmentChart(finalCustomers);
        renderGeoChart(finalCustomers);
        renderScatterChart(finalCustomers);
        renderFreqChart(finalCustomers);

        // 5. Tables
        renderVipTable(finalCustomers);
        renderRiskTable(finalCustomers);
    }

    // --- Sub-renderers ---
    chartsInstance = {};

    function renderSegmentChart(customers) {
        const segmentDataMap = customers.reduce((acc, c) => {
            if (!acc[c.segment]) {
                acc[c.segment] = { sales: 0, count: 0 };
            }
            acc[c.segment].sales += c.sales;
            acc[c.segment].count += 1;
            return acc;
        }, {});

        const chartDom = document.getElementById('cust-chart-segment');
        if (!chartDom) return;
        if (chartsInstance.segment) chartsInstance.segment.dispose();
        const myChart = echarts.init(chartDom);
        chartsInstance.segment = myChart;

        const option = {
            tooltip: {
                trigger: 'item',
                formatter: function (params) {
                    const name = params.name;
                    const sales = params.value;
                    const percent = params.percent;
                    const custCount = params.data.customerCount;
                    return `<div style="font-weight:600;margin-bottom:4px;">${name}</div>
                            Doanh thu: <strong>$${Math.round(sales).toLocaleString()}</strong><br/>
                            Tỷ trọng: <strong>${percent.toFixed(1)}%</strong><br/>
                            Số lượng khách: <strong>${custCount.toLocaleString()}</strong>`;
                }
            },
            legend: {
                orient: 'vertical',
                right: '5%',
                top: 'middle',
                itemWidth: 10,
                textStyle: { fontSize: 11 },
                itemGap: 15
            },
            series: [{
                type: 'pie',
                radius: ['45%', '75%'],
                center: ['35%', '50%'],
                avoidLabelOverlap: false,
                itemStyle: { borderRadius: 10, borderColor: '#fff', borderWidth: 2 },
                label: { show: false },
                data: Object.entries(segmentDataMap).map(([name, val]) => ({
                    name: name,
                    value: Math.round(val.sales),
                    customerCount: val.count
                })),
                color: ['#005a32', '#f97316', '#0ea5e9']
            }]
        };
        myChart.setOption(option);
    }

    function renderGeoChart(customers) {
        const geoMap = customers.reduce((acc, c) => {
            const country = c.country || 'Unknown';
            if (!acc[country]) {
                acc[country] = {
                    totalSales: 0,
                    totalProfit: 0,
                    Consumer: 0,
                    Corporate: 0,
                    'Home Office': 0,
                    ConsumerProfit: 0,
                    CorporateProfit: 0,
                    'Home OfficeProfit': 0
                };
            }
            acc[country].totalSales += c.sales;
            acc[country].totalProfit += c.profit;
            if (acc[country][c.segment] !== undefined) {
                acc[country][c.segment] += c.sales;
                acc[country][c.segment + 'Profit'] += c.profit;
            }
            return acc;
        }, {});

        const sortedCountries = Object.entries(geoMap)
            .sort((a, b) => b[1].totalSales - a[1].totalSales)
            .slice(0, 10);

        const chartDom = document.getElementById('cust-chart-geo');
        if (!chartDom) return;
        if (chartsInstance.geo) chartsInstance.geo.dispose();
        const myChart = echarts.init(chartDom);
        chartsInstance.geo = myChart;

        const option = {
            tooltip: {
                trigger: 'axis',
                axisPointer: { type: 'shadow' },
                formatter: function (params) {
                    if (!params || params.length === 0) return '';
                    const country = params[0].name;
                    const countryData = geoMap[country];
                    if (!countryData) return '';

                    let html = `<div style="font-weight:600;margin-bottom:6px;">Quốc gia: ${country}</div>`;
                    params.forEach(p => {
                        const segName = p.seriesName;
                        const sales = p.value;
                        const profit = countryData[segName + 'Profit'] || 0;
                        const profitStr = profit < 0
                            ? `<span style="color:#f43f5e;font-weight:600">-$${Math.abs(Math.round(profit)).toLocaleString()}</span>`
                            : `<span style="color:#10b981;font-weight:600">$${Math.round(profit).toLocaleString()}</span>`;

                        html += `<div style="display:flex;justify-content:space-between;gap:15px;font-size:12px;margin-bottom:3px;">
                                    <span>
                                        <span style="display:inline-block;margin-right:6px;border-radius:50%;width:8px;height:8px;background-color:${p.color};"></span>
                                        ${segName}:
                                    </span>
                                    <span>
                                        Sales: <strong>$${Math.round(sales).toLocaleString()}</strong> | Profit: ${profitStr}
                                    </span>
                                 </div>`;
                    });

                    const totalProfitStr = countryData.totalProfit < 0
                        ? `<span style="color:#f43f5e;font-weight:600">-$${Math.abs(Math.round(countryData.totalProfit)).toLocaleString()}</span>`
                        : `<span style="color:#10b981;font-weight:600">$${Math.round(countryData.totalProfit).toLocaleString()}</span>`;

                    html += `<div style="margin-top:6px;border-top:1px solid #e2e8f0;padding-top:6px;font-weight:600;display:flex;justify-content:space-between;">
                                <span>Tổng cộng:</span>
                                <span>Sales: $${Math.round(countryData.totalSales).toLocaleString()} | Profit: ${totalProfitStr}</span>
                             </div>`;
                    return html;
                }
            },
            legend: { top: '0', itemWidth: 10, textStyle: { fontSize: 10 } },
            grid: { top: '5%', left: '3%', right: '4%', bottom: '2%', containLabel: true },
            xAxis: {
                type: 'category',
                data: sortedCountries.map(x => x[0]),
                axisLabel: { interval: 0, rotate: 30, fontSize: 9 }
            },
            yAxis: {
                type: 'value',
                splitNumber: 3,
                axisLabel: { formatter: (val) => '$' + val.toLocaleString(), fontSize: 9 }
            },
            series: ['Consumer', 'Corporate', 'Home Office'].map(seg => ({
                name: seg,
                type: 'bar',
                stack: 'total',
                data: sortedCountries.map(x => Math.round(x[1][seg]))
            })),
            color: ['#005a32', '#f97316', '#0ea5e9']
        };
        myChart.setOption(option);
    }

    function renderScatterChart(customers) {
        const chartDom = document.getElementById('cust-chart-scatter');
        if (!chartDom) return;
        if (chartsInstance.scatter) chartsInstance.scatter.dispose();
        const myChart = echarts.init(chartDom);
        chartsInstance.scatter = myChart;

        const option = {
            tooltip: {
                trigger: 'item',
                formatter: function (params) {
                    const name = params.data[3];
                    const sales = params.data[0];
                    const profit = params.data[1];
                    const orders = params.data[2];
                    const profitStr = profit < 0
                        ? `<span style="color:#f43f5e;font-weight:600">-$${Math.abs(Math.round(profit)).toLocaleString()}</span>`
                        : `<span style="color:#10b981;font-weight:600">$${Math.round(profit).toLocaleString()}</span>`;
                    return `<div style="font-weight:600;margin-bottom:4px;max-width:250px;white-space:normal;">${name}</div>
                            Tổng tiền đã chi: <strong>$${sales.toLocaleString()}</strong><br/>
                            Lợi nhuận mang lại: ${profitStr}<br/>
                            Số đơn đã đặt: <strong>${orders}</strong>`;
                }
            },
            grid: { top: '15%', bottom: '17%', left: '5%', right: '5%' },
            xAxis: {
                name: 'Doanh thu',
                nameLocation: 'middle',
                nameGap: 25,
                axisLabel: { formatter: (val) => '$' + val.toLocaleString(), fontSize: 9 }
            },
            yAxis: {
                name: 'Lợi nhuận',
                splitNumber: 3,
                axisLabel: { formatter: (val) => '$' + val.toLocaleString(), fontSize: 9 }
            },
            series: [{
                symbolSize: 8,
                data: customers.map(c => [Math.round(c.sales), Math.round(c.profit), c.orderIds.size, c.name]),
                type: 'scatter',
                itemStyle: {
                    color: (p) => p.data[1] < 0 ? '#f43f5e' : '#10b981',
                    opacity: 0.6
                },
                markLine: {
                    silent: true,
                    symbol: 'none',
                    label: { show: false },
                    data: [{ yAxis: 0, lineStyle: { color: '#f43f5e', type: 'dashed', width: 1.5 } }]
                },
                large: true
            }],
            visualMap: {
                show: false,
                dimension: 1,
                pieces: [{ gt: 0, color: '#10b981' }, { lte: 0, color: '#f43f5e' }]
            }
        };
        myChart.setOption(option);
    }

    function renderFreqChart(customers) {
        const bins = {
            '1 đơn': { count: 0, sales: 0 },
            '2-3 đơn': { count: 0, sales: 0 },
            '4-5 đơn': { count: 0, sales: 0 },
            'Trên 5 đơn': { count: 0, sales: 0 }
        };
        customers.forEach(c => {
            const count = c.orderIds.size;
            let binKey = 'Trên 5 đơn';
            if (count === 1) binKey = '1 đơn';
            else if (count <= 3) binKey = '2-3 đơn';
            else if (count <= 5) binKey = '4-5 đơn';

            bins[binKey].count++;
            bins[binKey].sales += c.sales;
        });

        const chartDom = document.getElementById('cust-chart-freq');
        if (!chartDom) return;
        if (chartsInstance.freq) chartsInstance.freq.dispose();
        const myChart = echarts.init(chartDom);
        chartsInstance.freq = myChart;

        const option = {
            tooltip: {
                trigger: 'item',
                formatter: function (params) {
                    const binKey = params.name;
                    const count = params.value;
                    const sales = params.data.sales;
                    const percent = ((count / (customers.length || 1)) * 100).toFixed(1);
                    return `<div style="font-weight:600;margin-bottom:4px;">Nhóm tần suất: ${binKey}</div>
                            Số lượng khách hàng: <strong>${count.toLocaleString()} (${percent}%)</strong><br/>
                            Tổng doanh thu nhóm: <strong>$${Math.round(sales).toLocaleString()}</strong>`;
                }
            },
            grid: { top: '10%', bottom: '5%', left: '5%', right: '5%', containLabel: true },
            xAxis: { type: 'category', data: Object.keys(bins), axisLabel: { fontSize: 10 } },
            yAxis: { type: 'value', splitNumber: 3, axisLabel: { fontSize: 9 } },
            series: [{
                data: Object.entries(bins).map(([key, val]) => ({
                    name: key,
                    value: val.count,
                    sales: val.sales
                })),
                type: 'bar',
                itemStyle: { color: '#005a32', borderRadius: [5, 5, 0, 0] }
            }]
        };
        myChart.setOption(option);
    }

    function renderVipTable(customers) {
        const tableId = 'cust-table-vip';
        const vip = [...customers].sort((a, b) => {
            if (b.profit !== a.profit) return b.profit - a.profit;
            return b.sales - a.sales;
        });

        const render = (displayData) => {
            const tbody = document.getElementById('cust-table-vip-body');
            if (!tbody) return;
            tbody.innerHTML = displayData.map(c => `
                <tr>
                    <td><strong>${c.name}</strong></td>
                    <td>${c.country}</td>
                    <td>${c.orderIds.size}</td>
                    <td>$${Math.round(c.sales).toLocaleString()}</td>
                    <td class="profit-positive">$${Math.round(c.profit).toLocaleString()}</td>
                    <td>${((c.profit / (c.sales || 1)) * 100).toFixed(1)}%</td>
                </tr>
            `).join('');
        };

        tableRegistry[tableId] = { renderFunc: render, fullData: vip };
        render(vip.slice(0, 10));
    }

    function renderRiskTable(customers) {
        const tableId = 'cust-table-risk';
        const riskPool = customers.filter(c => c.profit < 0 || c.returns > 0);
        const risk = [...riskPool].sort((a, b) => {
            if (a.profit < 0 && b.profit < 0) {
                return a.profit - b.profit; // lower profit (higher loss) comes first
            }
            if (a.profit < 0 && b.profit >= 0) return -1;
            if (a.profit >= 0 && b.profit < 0) return 1;
            return b.returns - a.returns;
        });

        const render = (displayData) => {
            const tbody = document.getElementById('cust-table-risk-body');
            if (!tbody) return;
            tbody.innerHTML = displayData.map(c => {
                const avgDiscount = c.discounts.reduce((a, b) => a + b, 0) / (c.discounts.length || 1);
                const isLoss = c.profit < 0;
                const profitCellClass = isLoss ? 'profit-negative-highlight' : 'profit-positive';
                return `
                    <tr>
                        <td><strong>${c.name}</strong></td>
                        <td class="text-rose">${c.returns}</td>
                        <td class="${profitCellClass}">${formatCurrency(c.profit)}</td>
                        <td>${(avgDiscount * 100).toFixed(1)}%</td>
                    </tr>
                `;
            }).join('');
        };

        tableRegistry[tableId] = { renderFunc: render, fullData: risk };
        render(risk.slice(0, 10));
    }

    // --- Filter Handlers ---
    function applyFilters() {
        const seg = filterSegment.value;
        const mkt = filterMarket.value;
        const year = filterYear.value;
        const month = filterMonth.value;

        const filtered = rawData.filter(r => {
            const matchSeg = seg === 'All' || r['Orders_Segment'] === seg;
            const matchMkt = mkt === 'All' || r['Orders_Market'] === mkt;

            // Date filters
            const dateVal = parseExcelDate(r['Orders_Order Date']);
            if (!dateVal) return false;

            if (year !== 'All' && dateVal.getFullYear().toString() !== year) return false;
            if (month !== 'All' && (dateVal.getMonth() + 1).toString() !== month) return false;

            return matchSeg && matchMkt;
        });

        renderCustomerDashboard(filtered);
    }

    [filterSegment, filterMarket, filterProfit, filterYear, filterMonth].forEach(el => {
        if (el) el.addEventListener('change', applyFilters);
    });

    // Initial Render
    applyFilters();

    // Resize handling
    window.addEventListener('resize', () => {
        Object.values(chartsInstance).forEach(c => {
            if (c && typeof c.resize === 'function') c.resize();
        });
    });
}

function initRuiRoTab() {
    loadExcelData().then(rawData => {
        if (!rawData || rawData.length === 0) return;

        // DOM Elements for Filters
        const filterYear = document.getElementById('mkt-filter-year');
        const filterMonth = document.getElementById('mkt-filter-month');
        const filterMarket = document.getElementById('mkt-filter-market');
        const filterShipMode = document.getElementById('mkt-filter-shipmode');
        const filterCategory = document.getElementById('mkt-filter-category');

        // Clear existing options except 'Tất cả'
        [filterYear, filterMonth, filterMarket, filterShipMode, filterCategory].forEach(el => {
            if (el) el.innerHTML = '<option value="All">Tất cả</option>';
        });

        // Populate Year Filter
        const yearsSet = new Set();
        rawData.forEach(r => {
            const d = parseExcelDate(r['Orders_Order Date']);
            if (d) yearsSet.add(d.getFullYear());
        });
        const years = [...yearsSet].sort((a, b) => b - a); // descending order
        years.forEach(y => {
            const opt = document.createElement('option');
            opt.value = y; opt.textContent = y;
            filterYear.appendChild(opt);
        });

        // Populate Month Filter
        for (let m = 1; m <= 12; m++) {
            const opt = document.createElement('option');
            opt.value = m; opt.textContent = `Tháng ${m}`;
            filterMonth.appendChild(opt);
        }

        // Populate Market Filter
        const markets = [...new Set(rawData.map(r => r['Orders_Market']).filter(Boolean))].sort();
        markets.forEach(m => {
            const opt = document.createElement('option');
            opt.value = m; opt.textContent = m;
            filterMarket.appendChild(opt);
        });

        // Populate Ship Mode Filter
        const shipModes = [...new Set(rawData.map(r => r['Orders_Ship Mode']).filter(Boolean))].sort();
        shipModes.forEach(s => {
            const opt = document.createElement('option');
            opt.value = s; opt.textContent = s;
            filterShipMode.appendChild(opt);
        });

        // Populate Category Filter
        const categories = [...new Set(rawData.map(r => r['Orders_Category']).filter(Boolean))].sort();
        categories.forEach(c => {
            const opt = document.createElement('option');
            opt.value = c; opt.textContent = c;
            filterCategory.appendChild(opt);
        });

        function renderMarketDashboard(filteredData) {
            // 1. Calculations for KPIs
            const countriesSet = new Set();
            let totalSales = 0;
            let totalShipCost = 0;
            const marketSalesMap = {};

            filteredData.forEach(r => {
                const country = r['Orders_Country'];
                if (country) countriesSet.add(country);

                const sales = r['Orders_Sales'] || 0;
                const shipCost = r['Orders_Shipping Cost'] || 0;
                const market = r['Orders_Market'];

                totalSales += sales;
                totalShipCost += shipCost;

                if (market) {
                    marketSalesMap[market] = (marketSalesMap[market] || 0) + sales;
                }
            });

            // Market Reach (Unique countries count)
            const marketReach = countriesSet.size;

            // Top Market by Sales
            let topMarketName = 'N/A';
            let topMarketSales = 0;
            Object.entries(marketSalesMap).forEach(([mName, mSales]) => {
                if (mSales > topMarketSales) {
                    topMarketSales = mSales;
                    topMarketName = mName;
                }
            });
            const topMarketText = topMarketName !== 'N/A'
                ? `${topMarketName} (${formatCurrency(topMarketSales)})`
                : 'N/A';

            // Shipping to Sales Ratio
            const shipRatio = totalSales > 0 ? (totalShipCost / totalSales) * 100 : 0;

            // Bind KPIs to DOM
            document.getElementById('mkt-kpi-reach').textContent = marketReach.toLocaleString();
            document.getElementById('mkt-kpi-sales').textContent = formatCurrency(totalSales);
            document.getElementById('mkt-kpi-top').textContent = topMarketText;
            document.getElementById('mkt-kpi-shipcost').textContent = formatCurrency(totalShipCost);
            document.getElementById('mkt-kpi-shipratio').textContent = shipRatio.toFixed(1) + '%';

            // 2. Render Charts & Tables
            renderCountryAnalysisChart(filteredData); // Refactored with tabs & datazoom
            renderMarketScatterChart(filteredData); // Now full width row
            renderShipModeDonutChart(filteredData);
            renderGoldSwampTables(filteredData);
        }

        let currentMarketAnalysisType = 'profit'; // default

        function renderCountryAnalysisChart(filteredData) {
            // Aggregate Sales and Profit by Country
            const countryMap = filteredData.reduce((acc, r) => {
                const c = r['Orders_Country'] || 'Unknown';
                if (!acc[c]) {
                    acc[c] = { sales: 0, profit: 0 };
                }
                acc[c].sales += r['Orders_Sales'] || 0;
                acc[c].profit += r['Orders_Profit'] || 0;
                return acc;
            }, {});

            const sortedCountries = Object.entries(countryMap)
                .sort((a, b) => b[1].sales - a[1].sales); // Always sort by sales for consistent x-axis

            const labels = sortedCountries.map(x => x[0]);
            const salesData = sortedCountries.map(x => Math.round(x[1].sales));
            const profitData = sortedCountries.map(x => Math.round(x[1].profit));

            const chartDom = document.getElementById('mkt-chart-region');
            if (!chartDom) return;
            if (marketCharts.region) marketCharts.region.dispose();
            const myChart = echarts.init(chartDom);
            marketCharts.region = myChart;

            const isProfit = currentMarketAnalysisType === 'profit';
            const displayData = isProfit ? profitData : salesData;
            const name = isProfit ? 'Lợi nhuận' : 'Doanh thu';

            const option = {
                tooltip: {
                    trigger: 'axis',
                    backgroundColor: 'rgba(255, 255, 255, 0.95)',
                    borderColor: '#e2e8f0',
                    borderWidth: 1,
                    textStyle: { color: '#1e293b', fontSize: 12 },
                    axisPointer: { type: 'shadow' },
                    formatter: function(params) {
                        const tar = params[0];
                        const country = tar.name;
                        const cData = countryMap[country];
                        const profitColor = cData.profit >= 0 ? '#079455' : '#e63946';
                        return `<div style="padding: 4px; min-width: 140px;">
                                    <div style="font-weight: 700; color: #0f172a; margin-bottom: 8px; border-bottom: 1px solid #f1f5f9; padding-bottom: 4px;">${country}</div>
                                    <div style="display: flex; justify-content: space-between; margin-bottom: 4px;">
                                        <span style="color: #64748b;">Doanh thu:</span>
                                        <span style="font-weight: 600;">$${Math.round(cData.sales).toLocaleString()}</span>
                                    </div>
                                    <div style="display: flex; justify-content: space-between;">
                                        <span style="color: #64748b;">Lợi nhuận:</span>
                                        <span style="font-weight: 600; color: ${profitColor}">${formatCurrency(cData.profit)}</span>
                                    </div>
                                </div>`;
                    }
                },
                grid: { top: '10', bottom: '10', left: '30', right: '40', containLabel: true },
                xAxis: {
                    type: 'value',
                    axisLabel: { 
                        formatter: (val) => val >= 1000 ? (val/1000).toFixed(0) + 'k' : val,
                        fontSize: 10,
                        color: '#64748b'
                    },
                    splitLine: { lineStyle: { color: '#f1f5f9', type: 'dashed' } }
                },
                yAxis: {
                    type: 'category',
                    data: labels.reverse(), // Top sales first at top
                    axisLine: { show: false },
                    axisTick: { show: false },
                    axisLabel: { fontSize: 10, color: '#334155' }
                },
                dataZoom: [
                    {
                        type: 'slider',
                        show: true,
                        yAxisIndex: [0], // Vertical zoom
                        start: 90, // Show last 10% (top countries)
                        end: 100,
                        width: 12,
                        right: 15,
                        borderColor: 'transparent',
                        backgroundColor: '#f8fafc',
                        fillerColor: 'rgba(0, 82, 47, 0.1)',
                        handleIcon: 'path://M10.7,11.9v-1.3H9.3v1.3c-4.9,0.3-8.8,4.4-8.8,9.4c0,5,3.9,9.1,8.8,9.4v1.3h1.3v-1.3c4.9-0.3,8.8-4.4,8.8-9.4C19.5,16.3,15.6,12.2,10.7,11.9z M13.3,24.4H6.7V23h6.6V24.4z M13.3,19.6H6.7v-1.4h6.6V19.6z',
                        handleSize: '80%',
                        handleStyle: { color: '#00522f', shadowBlur: 3, shadowColor: 'rgba(0, 0, 0, 0.2)' }
                    },
                    { type: 'inside', yAxisIndex: [0], start: 90, end: 100 }
                ],
                series: [{
                    name: name,
                    type: 'bar',
                    barWidth: '60%',
                    data: displayData.reverse().map(val => ({
                        value: val,
                        itemStyle: {
                            color: isProfit 
                                ? (val >= 0 ? new echarts.graphic.LinearGradient(0, 0, 1, 0, [{offset: 0, color: '#00522f'}, {offset: 1, color: '#079455'}]) : '#e63946')
                                : new echarts.graphic.LinearGradient(0, 0, 1, 0, [{offset: 0, color: '#00522f'}, {offset: 1, color: '#079455'}]),
                            borderRadius: 0
                        }
                    }))
                }]
            };

            myChart.setOption(option);

            // Add Tab Listeners (One-time)
            const tabBtns = document.querySelectorAll('#mkt-analysis-tabs .tab-btn');
            tabBtns.forEach(btn => {
                btn.onclick = () => {
                    tabBtns.forEach(b => b.classList.remove('active'));
                    btn.classList.add('active');
                    currentMarketAnalysisType = btn.getAttribute('data-type');
                    renderCountryAnalysisChart(filteredData);
                };
            });
        }

        // Group by Country
        function renderMarketScatterChart(filteredData) {
            const countryStats = filteredData.reduce((acc, r) => {
                const country = r['Orders_Country'] || 'Unknown';
                if (!acc[country]) {
                    acc[country] = { name: country, totalSales: 0, totalProfit: 0, totalShipCost: 0, count: 0, orderIds: new Set() };
                }
                acc[country].totalSales += r['Orders_Sales'] || 0;
                acc[country].totalProfit += r['Orders_Profit'] || 0;
                acc[country].totalShipCost += r['Orders_Shipping Cost'] || 0;
                acc[country].count++;
                acc[country].orderIds.add(r['Order ID']);
                return acc;
            }, {});

            const dataPoints = Object.values(countryStats).filter(c => c.totalSales > 0);
            const maxOrders = Math.max(...dataPoints.map(d => d.orderIds.size || 1));

            const chartDom = document.getElementById('mkt-chart-scatter');
            if (!chartDom) return;
            if (marketCharts.scatter) marketCharts.scatter.dispose();
            const myChart = echarts.init(chartDom);
            marketCharts.scatter = myChart;

            myChart.setOption({
                tooltip: {
                    trigger: 'item',
                    formatter: function (params) {
                        const name = params.data[3];
                        const avgShip = params.data[0];
                        const margin = params.data[1];
                        const ordersCount = params.data[2];
                        return `<div style="font-weight:600;margin-bottom:4px;">${name}</div>
                                Chi phí ship TB: <strong>$${avgShip.toFixed(1)}</strong><br/>
                                Biên lợi nhuận: <strong style="color:${margin >= 0 ? '#10b981' : '#f43f5e'}">${margin.toFixed(1)}%</strong><br/>
                                Số lượng đơn hàng: <strong>${ordersCount.toLocaleString()}</strong>`;
                    }
                },
                grid: { top: '10%', bottom: '15%', left: '8%', right: '5%' },
                xAxis: {
                    name: 'Phí ship trung bình',
                    nameLocation: 'middle',
                    nameGap: 25,
                    axisLabel: { formatter: (val) => '$' + val, fontSize: 9 }
                },
                yAxis: {
                    name: 'Biên lợi nhuận (%)',
                    splitNumber: 3,
                    axisLabel: { formatter: '{value}%', fontSize: 9 }
                },
                series: [{
                    type: 'scatter',
                    data: dataPoints.map(v => [
                        v.totalShipCost / (v.orderIds.size || 1),
                        (v.totalProfit / (v.totalSales || 1)) * 100,
                        v.orderIds.size,
                        v.name
                    ]),
                    symbolSize: function (val) {
                        const orders = val[2];
                        return 6 + (orders / (maxOrders || 1)) * 34; // scale size
                    },
                    itemStyle: {
                        color: function (p) {
                            return p.data[1] < 0 ? 'rgba(244, 63, 94, 0.6)' : 'rgba(16, 185, 129, 0.6)';
                        },
                        borderColor: '#fff',
                        borderWidth: 0.5
                    },
                    markLine: {
                        silent: true,
                        symbol: 'none',
                        label: { show: false },
                        data: [{ yAxis: 0, lineStyle: { color: '#f43f5e', type: 'dashed', width: 1.5 } }]
                    },
                    large: true
                }]
            });
        }

        function renderShipModeDonutChart(filteredData) {
            // Aggregate Sales and ShipCost by Ship Mode
            const shipModeMap = filteredData.reduce((acc, r) => {
                const mode = r['Orders_Ship Mode'] || 'Unknown';
                if (!acc[mode]) {
                    acc[mode] = { sales: 0, shipCost: 0, count: 0 };
                }
                acc[mode].sales += r['Orders_Sales'] || 0;
                acc[mode].shipCost += r['Orders_Shipping Cost'] || 0;
                acc[mode].count++;
                return acc;
            }, {});

            const chartDom = document.getElementById('mkt-chart-donut');
            if (!chartDom) return;
            if (marketCharts.donut) marketCharts.donut.dispose();
            const myChart = echarts.init(chartDom);
            marketCharts.donut = myChart;

            myChart.setOption({
                tooltip: {
                    trigger: 'item',
                    formatter: function (params) {
                        const mode = params.name;
                        const sales = params.value;
                        const percent = params.percent;
                        const dataObj = shipModeMap[mode];
                        const avgShip = dataObj ? dataObj.shipCost / (dataObj.count || 1) : 0;
                        return `<div style="font-weight:600;margin-bottom:4px;">Hình thức: ${mode}</div>
                                Doanh thu: <strong>$${Math.round(sales).toLocaleString()}</strong><br/>
                                Tỷ trọng: <strong>${percent.toFixed(1)}%</strong><br/>
                                Phí ship TB: <strong>$${avgShip.toFixed(2)}</strong>`;
                    }
                },
                legend: { bottom: '0', left: 'center', itemWidth: 10, textStyle: { fontSize: 10 } },
                series: [{
                    type: 'pie',
                    radius: ['40%', '70%'],
                    avoidLabelOverlap: false,
                    itemStyle: { borderRadius: 10, borderColor: '#fff', borderWidth: 2 },
                    label: { show: false },
                    data: Object.entries(shipModeMap).map(([name, val]) => ({
                        name: name,
                        value: Math.round(val.sales)
                    })),
                    color: ['#005a32', '#f97316', '#0ea5e9', '#f59e0b']
                }]
            });
        }

        function renderGoldSwampTables(filteredData) {
            // Group by City + Country
            const cityMap = filteredData.reduce((acc, r) => {
                const city = r['Orders_City'] || 'Unknown';
                const country = r['Orders_Country'] || 'Unknown';
                const key = `${city}, ${country}`;
                if (!acc[key]) {
                    acc[key] = { city: city, country: country, sales: 0, profit: 0, shipCost: 0, orderCount: 0, returnsCount: 0 };
                }
                acc[key].sales += r['Orders_Sales'] || 0;
                acc[key].profit += r['Orders_Profit'] || 0;
                acc[key].shipCost += r['Orders_Shipping Cost'] || 0;
                acc[key].orderCount++;
                if (r['Returns_Returned'] === 'Yes') acc[key].returnsCount++;
                return acc;
            }, {});

            const cities = Object.values(cityMap);

            // Table 4.1: Bảng "Mỏ Vàng"
            const goldTableId = 'mkt-table-gold';
            const goldCities = cities
                .filter(c => (c.returnsCount / (c.orderCount || 1)) < 0.05)
                .sort((a, b) => b.profit - a.profit);

            const renderGold = (displayData) => {
                const tbody = document.getElementById('mkt-table-gold-body');
                if (tbody) {
                    tbody.innerHTML = displayData.map(c => {
                        const retRate = (c.returnsCount / (c.orderCount || 1)) * 100;
                        return `
                            <tr>
                                <td><strong>${c.city}</strong></td>
                                <td>${c.country}</td>
                                <td>$${Math.round(c.sales).toLocaleString()}</td>
                                <td class="profit-positive">$${Math.round(c.profit).toLocaleString()}</td>
                                <td>${retRate.toFixed(1)}%</td>
                            </tr>
                        `;
                    }).join('');
                }
            };
            tableRegistry[goldTableId] = { renderFunc: renderGold, fullData: goldCities };
            renderGold(goldCities.slice(0, 10));

            // Table 4.2: Bảng "Vùng Lầy"
            const swampTableId = 'mkt-table-swamp';
            const swampCities = cities
                .filter(c => c.profit < 0)
                .sort((a, b) => a.profit - b.profit);

            const renderSwamp = (displayData) => {
                const tbody = document.getElementById('mkt-table-swamp-body');
                if (tbody) {
                    tbody.innerHTML = displayData.map(c => {
                        const profitPerOrder = c.profit / (c.orderCount || 1);
                        return `
                            <tr>
                                <td><strong>${c.city}</strong></td>
                                <td>${c.country}</td>
                                <td class="profit-negative-highlight">${formatCurrency(c.profit)}</td>
                                <td>$${Math.round(c.shipCost).toLocaleString()}</td>
                                <td class="profit-negative">${formatCurrency(profitPerOrder)}</td>
                            </tr>
                        `;
                    }).join('');
                }
            };
            tableRegistry[swampTableId] = { renderFunc: renderSwamp, fullData: swampCities };
            renderSwamp(swampCities.slice(0, 10));
        }

        function applyFilters() {
            const seg = filterCategory.value; // Category
            const mkt = filterMarket.value; // Market
            const year = filterYear.value;
            const month = filterMonth.value;
            const ship = filterShipMode.value; // Ship Mode

            const filtered = rawData.filter(r => {
                // Category filter
                if (seg !== 'All' && r['Orders_Category'] !== seg) return false;
                // Market filter
                if (mkt !== 'All' && r['Orders_Market'] !== mkt) return false;
                // Ship mode filter
                if (ship !== 'All' && r['Orders_Ship Mode'] !== ship) return false;

                // Date filters
                const dateVal = parseExcelDate(r['Orders_Order Date']);
                if (!dateVal) return false;

                if (year !== 'All' && dateVal.getFullYear().toString() !== year) return false;
                if (month !== 'All' && (dateVal.getMonth() + 1).toString() !== month) return false;

                return true;
            });

            renderMarketDashboard(filtered);
        }

        // Bind change events
        [filterYear, filterMonth, filterMarket, filterShipMode, filterCategory].forEach(el => {
            if (el) el.addEventListener('change', applyFilters);
        });

        // Initial load
        applyFilters();
    });

    // Global resize listener for market charts
    window.addEventListener('resize', () => {
        Object.values(marketCharts).forEach(c => {
            if (c && typeof c.resize === 'function') c.resize();
        });
    });
}
function initOperationsTab() {
    loadExcelData().then(rawData => {
        if (!rawData || rawData.length === 0) return;

        // DOM Elements for Filters
        const filterYear = document.getElementById('op-filter-year');
        const filterMonth = document.getElementById('op-filter-month');
        const filterRegion = document.getElementById('op-filter-region');

        // Clear existing dynamic options except 'Tất cả'
        [filterYear, filterMonth, filterRegion].forEach(el => {
            if (el) el.innerHTML = '<option value="All">Tất cả</option>';
        });

        // Populate Year Filter
        const yearsSet = new Set();
        rawData.forEach(r => {
            const d = parseExcelDate(r['Orders_Order Date']);
            if (d) yearsSet.add(d.getFullYear());
        });
        const years = [...yearsSet].sort((a, b) => b - a);
        years.forEach(y => {
            const opt = document.createElement('option');
            opt.value = y; opt.textContent = y;
            if (filterYear) filterYear.appendChild(opt);
        });

        // Populate Month Filter
        for (let m = 1; m <= 12; m++) {
            const opt = document.createElement('option');
            opt.value = m; opt.textContent = `Tháng ${m}`;
            if (filterMonth) filterMonth.appendChild(opt);
        }

        // Populate Region Filter
        const regions = [...new Set(rawData.map(r => r['Region']).filter(Boolean))].sort();
        regions.forEach(reg => {
            const opt = document.createElement('option');
            opt.value = reg; opt.textContent = reg;
            if (filterRegion) filterRegion.appendChild(opt);
        });

        function renderOperationsDashboard(filteredData) {
            if (!filteredData || filteredData.length === 0) return;

            // --- 1. Data Aggregation & KPI Calculations ---
            let totalSales = 0;
            let totalProfit = 0;
            let totalCost = 0;
            const orderMap = new Map();
            const productMap = new Map();

            filteredData.forEach(r => {
                const sales = r['Orders_Sales'] || 0;
                const profit = r['Orders_Profit'] || 0;
                const cost = sales - profit;

                totalSales += sales;
                totalProfit += profit;
                totalCost += cost;

                const oid = r['Order ID'];
                if (!orderMap.has(oid)) {
                    const orderDate = parseExcelDate(r['Orders_Order Date']);
                    const shipDate = parseExcelDate(r['Orders_Ship Date']);
                    let shippingDays = null;
                    if (orderDate && shipDate) {
                        const days = Math.round((shipDate - orderDate) / (1000 * 60 * 60 * 24));
                        shippingDays = days >= 0 ? days : 0;
                    }
                    orderMap.set(oid, {
                        id: oid,
                        customerName: r['Orders_Customer Name'] || 'Unknown',
                        sales: 0,
                        profit: 0,
                        shipCost: 0,
                        shippingDays: shippingDays,
                        orderDate: orderDate
                    });
                }
                const o = orderMap.get(oid);
                o.sales += sales;
                o.profit += profit;
                o.shipCost += r['Orders_Shipping Cost'] || 0;

                const pName = r['Orders_Product Name'];
                if (pName) {
                    if (!productMap.has(pName)) {
                        productMap.set(pName, { name: pName, sales: 0, cost: 0, profit: 0 });
                    }
                    const p = productMap.get(pName);
                    p.sales += sales;
                    p.profit += profit;
                    p.cost += cost;
                }
            });

            const orders = Array.from(orderMap.values());
            const totalOrders = orders.length;

            let totalShippingDays = 0;
            let ordersWithShippingDays = 0;

            orders.forEach(o => {
                if (o.shippingDays !== null) {
                    totalShippingDays += o.shippingDays;
                    ordersWithShippingDays++;
                }
            });

            const margin = totalSales > 0 ? (totalProfit / totalSales) * 100 : 0;
            const avgShippingDays = ordersWithShippingDays > 0 ? (totalShippingDays / ordersWithShippingDays) : 0;

            // Bind KPIs
            const eSales = document.getElementById('op-kpi-sales');
            const eCost = document.getElementById('op-kpi-cost');
            const eProfit = document.getElementById('op-kpi-profit');
            const eMargin = document.getElementById('op-kpi-margin');
            const eOrders = document.getElementById('op-kpi-orders');
            const eShipping = document.getElementById('op-kpi-shipping');

            if (eSales) eSales.textContent = formatCurrency(totalSales);
            if (eCost) eCost.textContent = formatCurrency(totalCost);
            if (eProfit) {
                eProfit.textContent = formatCurrency(totalProfit);
                eProfit.style.color = totalProfit < 0 ? '#e11d48' : '';
            }
            if (eMargin) {
                eMargin.textContent = margin.toFixed(1) + '%';
                eMargin.style.color = margin < 0 ? '#e11d48' : '';
            }
            if (eOrders) eOrders.textContent = totalOrders.toLocaleString();
            if (eShipping) eShipping.textContent = avgShippingDays.toFixed(1);

            // --- 2. Render Charts ---
            renderFinanceTrendCombo(filteredData);
            renderOpsTrendCombo(orders);
            renderShipModeDonut(filteredData);
            renderTopShipSubCat(filteredData);
            renderSegmentPerf(filteredData);

            // --- 3. Render Tables ---
            renderWorstOrders(orders);
            renderWorstProducts(Array.from(productMap.values()));
        }

        function renderFinanceTrendCombo(filteredData) {
            const monthlyData = filteredData.reduce((acc, r) => {
                const d = parseExcelDate(r['Orders_Order Date']);
                if (!d) return acc;
                const key = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
                if (!acc[key]) acc[key] = { sales: 0, cost: 0, profit: 0 };
                
                const sales = r['Orders_Sales'] || 0;
                const profit = r['Orders_Profit'] || 0;
                acc[key].sales += sales;
                acc[key].profit += profit;
                acc[key].cost += (sales - profit);
                return acc;
            }, {});

            const sortedMonths = Object.keys(monthlyData).sort();
            const salesData = sortedMonths.map(m => monthlyData[m].sales);
            const costData = sortedMonths.map(m => monthlyData[m].cost);
            const profitData = sortedMonths.map(m => monthlyData[m].profit);

            const chartDom = document.getElementById('op-chart-finance-trend');
            if (!chartDom) return;
            if (operationsCharts.financeTrend) operationsCharts.financeTrend.dispose();
            const myChart = echarts.init(chartDom);
            operationsCharts.financeTrend = myChart;

            myChart.setOption({
                tooltip: { trigger: 'axis', axisPointer: { type: 'cross' } },
                legend: { data: ['Doanh Thu', 'Chi Phí', 'Lợi Nhuận Ròng'], bottom: 0, textStyle: { fontSize: 10 } },
                grid: { top: '15%', bottom: '15%', left: '8%', right: '8%', containLabel: true },
                xAxis: { type: 'category', data: sortedMonths, axisLabel: { fontSize: 9, rotate: 30 } },
                yAxis: [
                    { type: 'value', name: 'USD', splitLine: { lineStyle: { type: 'dashed' } } }
                ],
                series: [
                    { name: 'Doanh Thu', type: 'bar', data: salesData, itemStyle: { color: '#3b82f6', borderRadius: [4, 4, 0, 0] } },
                    { name: 'Chi Phí', type: 'bar', data: costData, itemStyle: { color: '#f97316', borderRadius: [4, 4, 0, 0] } },
                    { name: 'Lợi Nhuận Ròng', type: 'line', data: profitData, itemStyle: { color: '#10b981' }, lineStyle: { width: 3 }, symbol: 'circle' }
                ]
            });
        }

        function renderOpsTrendCombo(orders) {
            const monthlyData = orders.reduce((acc, o) => {
                if (!o.orderDate) return acc;
                const key = `${o.orderDate.getFullYear()}-${String(o.orderDate.getMonth() + 1).padStart(2, '0')}`;
                if (!acc[key]) acc[key] = { count: 0, totalDays: 0, daysCount: 0 };
                acc[key].count++;
                if (o.shippingDays !== null) {
                    acc[key].totalDays += o.shippingDays;
                    acc[key].daysCount++;
                }
                return acc;
            }, {});

            const sortedMonths = Object.keys(monthlyData).sort();
            const counts = sortedMonths.map(m => monthlyData[m].count);
            const avgs = sortedMonths.map(m => (monthlyData[m].totalDays / (monthlyData[m].daysCount || 1)).toFixed(1));

            const chartDom = document.getElementById('op-chart-ops-trend');
            if (!chartDom) return;
            if (operationsCharts.opsTrend) operationsCharts.opsTrend.dispose();
            const myChart = echarts.init(chartDom);
            operationsCharts.opsTrend = myChart;

            myChart.setOption({
                tooltip: { trigger: 'axis', axisPointer: { type: 'cross' } },
                legend: { data: ['Số Đơn Hàng', 'TG Giao TB'], bottom: 0, textStyle: { fontSize: 10 } },
                grid: { top: '15%', bottom: '15%', left: '8%', right: '8%', containLabel: true },
                xAxis: { type: 'category', data: sortedMonths, axisLabel: { fontSize: 9, rotate: 30 } },
                yAxis: [
                    { type: 'value', name: 'Đơn hàng', splitLine: { show: false } },
                    { type: 'value', name: 'Ngày', splitLine: { lineStyle: { type: 'dashed' } } }
                ],
                series: [
                    { name: 'Số Đơn Hàng', type: 'bar', data: counts, itemStyle: { color: '#0ea5e9', borderRadius: [4, 4, 0, 0] } },
                    { name: 'TG Giao TB', type: 'line', yAxisIndex: 1, data: avgs, itemStyle: { color: '#8b5cf6' }, lineStyle: { width: 3 }, symbol: 'circle' }
                ]
            });
        }

        function renderShipModeDonut(filteredData) {
            const orderShipModes = new Map();
            filteredData.forEach(r => {
                const oid = r['Order ID'];
                if (!orderShipModes.has(oid)) {
                    orderShipModes.set(oid, r['Orders_Ship Mode'] || 'Unknown');
                }
            });

            const modeCounts = {};
            Array.from(orderShipModes.values()).forEach(mode => {
                modeCounts[mode] = (modeCounts[mode] || 0) + 1;
            });

            const chartDom = document.getElementById('op-chart-shipmode');
            if (!chartDom) return;
            if (operationsCharts.shipMode) operationsCharts.shipMode.dispose();
            const myChart = echarts.init(chartDom);
            operationsCharts.shipMode = myChart;

            myChart.setOption({
                tooltip: { trigger: 'item' },
                legend: { bottom: '0', left: 'center', itemWidth: 8, textStyle: { fontSize: 9 } },
                series: [{
                    type: 'pie',
                    radius: ['40%', '70%'],
                    center: ['50%', '45%'],
                    avoidLabelOverlap: false,
                    itemStyle: { borderRadius: 10, borderColor: '#fff', borderWidth: 2 },
                    label: { show: false },
                    data: Object.entries(modeCounts).map(([name, value]) => ({ name, value })),
                    color: ['#005a32', '#f97316', '#0ea5e9', '#f59e0b']
                }]
            });
        }

        function renderTopShipSubCat(filteredData) {
            const subCatMap = filteredData.reduce((acc, r) => {
                const sub = r['Orders_Sub-Category'];
                if (sub) acc[sub] = (acc[sub] || 0) + (r['Orders_Shipping Cost'] || 0);
                return acc;
            }, {});

            const sorted = Object.entries(subCatMap).sort((a, b) => b[1] - a[1]).slice(0, 7).reverse();

            const chartDom = document.getElementById('op-chart-top-ship');
            if (!chartDom) return;
            if (operationsCharts.topShip) operationsCharts.topShip.dispose();
            const myChart = echarts.init(chartDom);
            operationsCharts.topShip = myChart;

            myChart.setOption({
                tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
                grid: { left: '3%', right: '8%', bottom: '3%', top: '5%', containLabel: true },
                xAxis: { type: 'value', axisLabel: { formatter: (val) => '$' + val.toLocaleString(), fontSize: 9 } },
                yAxis: { type: 'category', data: sorted.map(x => x[0]), axisLabel: { fontSize: 9 } },
                series: [{
                    type: 'bar',
                    data: sorted.map(x => Math.round(x[1])),
                    itemStyle: { color: '#f97316', borderRadius: [0, 4, 4, 0] }
                }]
            });
        }

        function renderSegmentPerf(filteredData) {
            const segmentMap = filteredData.reduce((acc, r) => {
                const seg = r['Orders_Segment'] || 'Unknown';
                if (!acc[seg]) acc[seg] = { sales: 0, profit: 0 };
                acc[seg].sales += r['Orders_Sales'] || 0;
                acc[seg].profit += r['Orders_Profit'] || 0;
                return acc;
            }, {});

            const labels = Object.keys(segmentMap);
            const salesData = labels.map(seg => segmentMap[seg].sales);
            const profitData = labels.map(seg => segmentMap[seg].profit);

            const chartDom = document.getElementById('op-chart-segment-perf');
            if (!chartDom) return;
            if (operationsCharts.segmentPerf) operationsCharts.segmentPerf.dispose();
            const myChart = echarts.init(chartDom);
            operationsCharts.segmentPerf = myChart;

            myChart.setOption({
                tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
                legend: { data: ['Doanh Thu', 'Lợi Nhuận'], bottom: 0, textStyle: { fontSize: 10 } },
                grid: { top: '10%', bottom: '15%', left: '5%', right: '5%', containLabel: true },
                xAxis: { type: 'category', data: labels, axisLabel: { fontSize: 10 } },
                yAxis: { type: 'value', axisLabel: { formatter: (val) => '$' + val.toLocaleString(), fontSize: 9 } },
                series: [
                    { name: 'Doanh Thu', type: 'bar', data: salesData.map(Math.round), itemStyle: { color: '#3b82f6', borderRadius: [4, 4, 0, 0] } },
                    { 
                        name: 'Lợi Nhuận', 
                        type: 'bar', 
                        data: profitData.map(Math.round), 
                        itemStyle: { 
                            color: (params) => params.value >= 0 ? '#10b981' : '#e11d48', 
                            borderRadius: [4, 4, 0, 0] 
                        } 
                    }
                ]
            });
        }

        function renderWorstOrders(orders) {
            const tableId = 'op-table-worst-orders';
            const worst = orders.filter(o => o.profit < 0).sort((a, b) => a.profit - b.profit);

            const render = (displayData) => {
                const tbody = document.getElementById('op-table-worst-orders-body');
                if (!tbody) return;
                tbody.innerHTML = displayData.map(o => `
                    <tr>
                        <td><strong>${o.id}</strong></td>
                        <td>${o.customerName}</td>
                        <td>$${Math.round(o.sales).toLocaleString()}</td>
                        <td>$${Math.round(o.shipCost).toLocaleString()}</td>
                        <td class="text-rose" style="font-weight: 700;">${formatCurrency(o.profit)}</td>
                    </tr>
                `).join('');
            };

            tableRegistry[tableId] = { renderFunc: render, fullData: worst };
            render(worst.slice(0, 10));
        }

        function renderWorstProducts(products) {
            const tableId = 'op-table-worst-products';
            const worst = products.filter(p => p.profit < 0).sort((a, b) => a.profit - b.profit);

            const render = (displayData) => {
                const tbody = document.getElementById('op-table-worst-products-body');
                if (!tbody) return;
                tbody.innerHTML = displayData.map(p => `
                    <tr>
                        <td style="max-width: 250px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${p.name}"><strong>${p.name}</strong></td>
                        <td>$${Math.round(p.sales).toLocaleString()}</td>
                        <td>$${Math.round(p.cost).toLocaleString()}</td>
                        <td class="text-rose" style="font-weight: 700;">${formatCurrency(p.profit)}</td>
                    </tr>
                `).join('');
            };

            tableRegistry[tableId] = { renderFunc: render, fullData: worst };
            render(worst.slice(0, 10));
        }

        function applyFilters() {
            const year = filterYear ? filterYear.value : 'All';
            const month = filterMonth ? filterMonth.value : 'All';
            const reg = filterRegion ? filterRegion.value : 'All';

            const filtered = rawData.filter(r => {
                if (reg !== 'All' && r['Region'] !== reg) return false;
                
                const d = parseExcelDate(r['Orders_Order Date']);
                if (!d) return false;
                if (year !== 'All' && d.getFullYear().toString() !== year) return false;
                if (month !== 'All' && (d.getMonth() + 1).toString() !== month) return false;

                return true;
            });

            renderOperationsDashboard(filtered);
        }

        [filterYear, filterMonth, filterRegion].forEach(el => {    
            if (el) el.addEventListener('change', applyFilters);
        });

        applyFilters();
    });

    window.addEventListener('resize', () => {
        if (typeof operationsCharts !== 'undefined') {
            Object.values(operationsCharts).forEach(c => {
                if (c && typeof c.resize === 'function') c.resize();
            });
        }
    });
}
document.addEventListener('DOMContentLoaded', () => {
    // --- Expand Table Logic ---
    const modal = document.getElementById('table-modal');
    const modalBody = document.getElementById('table-modal-body');
    const modalTitle = document.getElementById('table-modal-title');
    const modalClose = document.getElementById('table-modal-close');
    let currentOriginalParent = null;
    let currentTableContainer = null;

    document.querySelectorAll('.expand-table-btn').forEach(btn => {
        btn.addEventListener('click', (e) => {
            const card = e.target.closest('.table-card');
            const titleHtml = card.querySelector('.card-title span').innerHTML;
            currentTableContainer = card.querySelector('.table-container');
            currentOriginalParent = currentTableContainer.parentElement;

            const table = currentTableContainer.querySelector('table');
            const tableId = table ? table.id : null;

            if (tableId && tableRegistry[tableId]) {
                // Initialize Modal State
                modalState = {
                    tableId: tableId,
                    fullData: tableRegistry[tableId].fullData,
                    filteredData: [],
                    currentPage: 1,
                    pageSize: 20,
                    searchQuery: ''
                };
                if (modalSearchInput) modalSearchInput.value = '';
                
                // Set Title
                modalTitle.innerHTML = titleHtml;

                // Move table container to modal
                modalBody.appendChild(currentTableContainer);

                // Initial Render
                renderModalTable();

                // Show Modal
                modal.classList.add('active');
            }
        });
    });

    function closeTableModal() {
        if (currentTableContainer && currentOriginalParent) {
            const table = currentTableContainer.querySelector('table');
            if (table && table.id && tableRegistry[table.id]) {
                // Re-render with Top 10 limit
                tableRegistry[table.id].renderFunc(tableRegistry[table.id].fullData.slice(0, 10));
            }

            // Move table back to its original parent
            currentOriginalParent.appendChild(currentTableContainer);
            currentTableContainer = null;
            currentOriginalParent = null;
        }
        modal.classList.remove('active');
    }

    if (modalClose) {
        modalClose.addEventListener('click', closeTableModal);
    }

    if (modal) {
        modal.addEventListener('click', (e) => {
            if (e.target === modal) {
                closeTableModal();
            }
        });
    }
});