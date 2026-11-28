const BASE_URL = 'https://docs.google.com/spreadsheets/d/e/2PACX-1vSL_mRAf-5YAR9vnzSkhOYhhY1eXsq-E-QAoHi1Gapdektd0gdAjJnAoG_6pIa5HA/pub?output=csv';

const SHEET_GIDS = {
    '2026': '1909984551',
    '2025': '2051125391',
    '2024': '893886517'
};

const EXCHANGE_RATE = 32.5;
const CACHE_TTL_MS = 15 * 60 * 1000; // sessionStorage 快取有效期：15 分鐘
const CACHE_KEY_PREFIX = 'asset_stats_csv_v1_';
const MONTHS = ['1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月'];
const US_KEYWORDS = ['波克夏', 'BRK', 'VTI', 'QQQ', 'SPY', 'VOO', 'NVDA', 'TSLA', 'AAPL', 'MSFT', 'GOOG', 'AMZN', 'META', 'AMD', 'NFLX'];

// 全域狀態
const state = {
    market: 'tw', // 'tw' | 'us'
    year: '2026',
    isAnimating: false,
    requestId: 0
};

// 記憶體快取：{ [year]: { rows: Array, fetchedAt: number, source: 'network' | 'cache' } }
const memoryCache = new Map();
// 進行中的抓取 Promise，避免同一年度重複發起請求
const inflightFetches = new Map();

// 圖表實例
let myChart = null;
let divChart = null;

// 初始化
document.addEventListener('DOMContentLoaded', () => {
    initYearSelect();
    initMarketFromURL();
    bindEvents();
    loadAllAndRender(false);
});

/**
 * 依據 SHEET_GIDS 動態產生年份選單（由新到舊）
 */
function initYearSelect() {
    const yearSelect = document.getElementById('yearSelect');
    if (!yearSelect) return;

    const years = getSortedYears();
    yearSelect.innerHTML = '';
    years.forEach((year) => {
        const option = document.createElement('option');
        option.value = year;
        option.textContent = `${year} 年度`;
        yearSelect.appendChild(option);
    });

    if (years.length > 0) {
        state.year = years[0];
        yearSelect.value = state.year;
    }
}

/**
 * 支援透過 ?market=us 網址參數直接開啟美股模式
 */
function initMarketFromURL() {
    const params = new URLSearchParams(window.location.search);
    const marketParam = params.get('market');
    if (marketParam === 'us' || marketParam === 'tw') {
        state.market = marketParam;
    }
    syncMarketUI();
}

function getSortedYears() {
    return Object.keys(SHEET_GIDS).sort((a, b) => Number(b) - Number(a));
}

function bindEvents() {
    const yearSelect = document.getElementById('yearSelect');
    const marketSwitch = document.getElementById('marketSwitch');
    const refreshBtn = document.getElementById('refreshBtn');
    const settingsBtn = document.getElementById('settingsBtn');

    if (yearSelect) {
        yearSelect.addEventListener('change', (e) => {
            state.year = e.target.value;
            renderCurrentView(false);
        });
    }

    if (marketSwitch) {
        marketSwitch.addEventListener('click', (e) => {
            const btn = e.target.closest('.market-btn');
            if (!btn) return;
            const nextMarket = btn.dataset.market;
            if (!nextMarket || nextMarket === state.market) return;

            state.market = nextMarket;
            syncMarketUI();
            // 同步網址參數但不重新整理頁面
            const url = new URL(window.location.href);
            url.searchParams.set('market', state.market);
            window.history.replaceState({}, '', url);

            // 使用快取瞬間重繪當前年度與歷年已實現報酬
            renderCurrentView(false);
            renderAnnualRealizedSummary();
        });
    }

    if (refreshBtn) {
        refreshBtn.addEventListener('click', () => {
            refreshBtn.classList.remove('spinning');
            void refreshBtn.offsetWidth; // 觸發重繪以重播動畫
            refreshBtn.classList.add('spinning');
            loadAllAndRender(true);
        });
    }

    if (settingsBtn) {
        settingsBtn.addEventListener('click', () => {
            forceUpdateApp();
        });
    }

    initSwipeNavigation();
}

/**
 * 同步台股 / 美股模式的 Header 與標題樣式
 */
function syncMarketUI() {
    const isUS = state.market === 'us';
    document.body.classList.toggle('us-dashboard', isUS);

    const pageTitle = document.getElementById('pageTitle');
    const summaryTitle = document.getElementById('summaryTitle');
    const assetChartTitle = document.getElementById('assetChartTitle');
    const summaryIcon = document.getElementById('summaryIcon');

    if (pageTitle) pageTitle.textContent = isUS ? '美股資產統計' : '台股資產統計';
    if (summaryTitle) summaryTitle.textContent = isUS ? '美股總現值 (USD)' : '台股總現值 (TWD)';
    if (assetChartTitle) assetChartTitle.textContent = isUS ? '資產趨勢 (USD)' : '資產趨勢 (TWD)';
    if (summaryIcon) {
        summaryIcon.innerHTML = isUS
            ? '<i class="ri-money-dollar-circle-line"></i>'
            : '<i class="ri-wallet-3-line"></i>';
    }

    document.querySelectorAll('.market-btn').forEach((btn) => {
        const isActive = btn.dataset.market === state.market;
        btn.classList.toggle('active', isActive);
        btn.setAttribute('aria-selected', String(isActive));
    });
}

/**
 * 觸控左右滑動切換年度（排除圖表、表格與表單元件，避免誤觸）
 */
function initSwipeNavigation() {
    let startX = 0;
    let startY = 0;
    let shouldIgnore = false;
    const minSwipeDistance = 60;

    document.addEventListener('touchstart', (e) => {
        if (e.touches.length !== 1) {
            shouldIgnore = true;
            return;
        }
        const target = e.target;
        shouldIgnore = Boolean(target.closest('canvas, select, button, .table-container'));
        startX = e.changedTouches[0].screenX;
        startY = e.changedTouches[0].screenY;
    }, { passive: true });

    document.addEventListener('touchend', (e) => {
        if (shouldIgnore || state.isAnimating) return;
        const endX = e.changedTouches[0].screenX;
        const endY = e.changedTouches[0].screenY;
        const diffX = endX - startX;
        const diffY = endY - startY;

        // 僅在明顯為水平滑動時才切換年度
        if (Math.abs(diffX) < minSwipeDistance || Math.abs(diffX) < Math.abs(diffY) * 1.4) {
            return;
        }

        if (diffX < 0) {
            changeYearByDirection('newer');
        } else {
            changeYearByDirection('older');
        }
    }, { passive: true });
}

function changeYearByDirection(direction) {
    const yearSelect = document.getElementById('yearSelect');
    const dashboard = document.getElementById('dashboardMain');
    if (!yearSelect || !dashboard || state.isAnimating) return;

    const currentIndex = yearSelect.selectedIndex;
    let newIndex = currentIndex;

    if (direction === 'newer' && currentIndex > 0) {
        newIndex--;
    } else if (direction === 'older' && currentIndex < yearSelect.options.length - 1) {
        newIndex++;
    }

    if (newIndex === currentIndex) return;

    state.isAnimating = true;
    const exitClass = direction === 'newer' ? 'anim-slide-out-left' : 'anim-slide-out-right';
    const enterClass = direction === 'newer' ? 'anim-slide-in-right' : 'anim-slide-in-left';

    dashboard.classList.add(exitClass);
    setTimeout(() => {
        yearSelect.selectedIndex = newIndex;
        state.year = yearSelect.value;
        renderCurrentView(false);

        dashboard.classList.remove(exitClass);
        dashboard.classList.add(enterClass);

        setTimeout(() => {
            dashboard.classList.remove(enterClass);
            state.isAnimating = false;
        }, 220);
    }, 200);
}

/**
 * 清除所有快取並強制更新 PWA
 */
async function forceUpdateApp() {
    const statusEl = document.getElementById('totalAssetValue');
    if (statusEl) statusEl.textContent = '版本更新中...';

    try {
        clearAllDataCache();
        if ('serviceWorker' in navigator) {
            const registrations = await navigator.serviceWorker.getRegistrations();
            for (const registration of registrations) {
                await registration.unregister();
            }
        }
        if ('caches' in window) {
            const cacheNames = await caches.keys();
            await Promise.all(cacheNames.map((name) => caches.delete(name)));
        }
        window.location.reload();
    } catch (error) {
        console.error('Force update failed:', error);
        if (statusEl) statusEl.textContent = '更新失敗';
    }
}

function clearAllDataCache() {
    memoryCache.clear();
    try {
        Object.keys(sessionStorage).forEach((key) => {
            if (key.startsWith(CACHE_KEY_PREFIX)) {
                sessionStorage.removeItem(key);
            }
        });
    } catch (err) {
        console.warn('清理 sessionStorage 失敗:', err);
    }
}

/**
 * 讀取或抓取指定年度 CSV 資料（Memory -> sessionStorage -> Network）
 */
async function getYearRows(year, forceRefresh = false) {
    if (!SHEET_GIDS[year]) {
        throw new Error(`找不到 ${year} 年度的 GID 設定`);
    }

    if (!forceRefresh) {
        // 1. 檢查記憶體快取
        const memEntry = memoryCache.get(year);
        if (memEntry && Date.now() - memEntry.fetchedAt < CACHE_TTL_MS) {
            return { rows: memEntry.rows, source: 'cache', fetchedAt: memEntry.fetchedAt };
        }

        // 2. 檢查 sessionStorage 快取
        try {
            const raw = sessionStorage.getItem(CACHE_KEY_PREFIX + year);
            if (raw) {
                const parsed = JSON.parse(raw);
                if (parsed && Array.isArray(parsed.rows) && Date.now() - parsed.fetchedAt < CACHE_TTL_MS) {
                    memoryCache.set(year, { rows: parsed.rows, fetchedAt: parsed.fetchedAt });
                    return { rows: parsed.rows, source: 'cache', fetchedAt: parsed.fetchedAt };
                }
            }
        } catch (err) {
            console.warn('讀取 sessionStorage 失敗:', err);
        }
    }

    // 3. 合併同一年度的並發請求
    if (!forceRefresh && inflightFetches.has(year)) {
        return inflightFetches.get(year);
    }

    const gid = SHEET_GIDS[year];
    const url = `${BASE_URL}&gid=${gid}&t=${Date.now()}`;

    const fetchPromise = new Promise((resolve, reject) => {
        Papa.parse(url, {
            download: true,
            complete: (results) => {
                const now = Date.now();
                const rows = results.data || [];
                memoryCache.set(year, { rows, fetchedAt: now });
                try {
                    sessionStorage.setItem(
                        CACHE_KEY_PREFIX + year,
                        JSON.stringify({ rows, fetchedAt: now })
                    );
                } catch (err) {
                    console.warn('寫入 sessionStorage 失敗（可能超出容量）:', err);
                }
                resolve({ rows, source: 'network', fetchedAt: now });
            },
            error: (err) => reject(err)
        });
    }).finally(() => {
        inflightFetches.delete(year);
    });

    inflightFetches.set(year, fetchPromise);
    return fetchPromise;
}

/**
 * 載入當前年度並背景預載所有年度，以計算各年度目前已實現報酬
 */
async function loadAllAndRender(forceRefresh = false) {
    if (forceRefresh) {
        clearAllDataCache();
    }

    // 優先載入並渲染目前選擇的年度
    await renderCurrentView(forceRefresh);

    // 平行預載其餘年度以更新「各年度目前已實現報酬」
    const years = getSortedYears();
    renderAnnualRealizedSummary();

    await Promise.allSettled(
        years.map((year) => getYearRows(year, forceRefresh))
    );

    renderAnnualRealizedSummary();
}

/**
 * 渲染當前選擇年度與市場的儀表板
 */
async function renderCurrentView(forceRefresh = false) {
    const reqId = ++state.requestId;
    const statusEl = document.getElementById('totalAssetValue');
    const cacheStatusEl = document.getElementById('cacheStatus');

    const hasCached = !forceRefresh && memoryCache.has(state.year);
    if (!hasCached && statusEl) {
        statusEl.innerHTML = '<span style="font-size:1rem; opacity:0.7;">更新中...</span>';
    }

    try {
        const { rows, source, fetchedAt } = await getYearRows(state.year, forceRefresh);
        // 若期間使用者已切換到其他年度/市場，捨棄過期回應
        if (reqId !== state.requestId) return;

        const isUS = state.market === 'us';
        const parsed = parseSheetForMarket(rows, isUS);
        renderDashboard(parsed, isUS);
        renderAnnualRealizedSummary();

        if (cacheStatusEl) {
            const timeStr = new Date(fetchedAt).toLocaleTimeString('zh-TW', {
                hour: '2-digit',
                minute: '2-digit'
            });
            cacheStatusEl.textContent = source === 'cache' ? `快取資料 (${timeStr})` : `已同步 (${timeStr})`;
        }
    } catch (err) {
        if (reqId !== state.requestId) return;
        console.error('Error fetching CSV:', err);
        clearUI();
        if (statusEl) statusEl.textContent = '讀取失敗';
        if (cacheStatusEl) cacheStatusEl.textContent = '請檢查網路連線';
    }
}

/**
 * 渲染「各年度目前已實現報酬」卡片網格與累計總和
 */
function renderAnnualRealizedSummary() {
    const gridEl = document.getElementById('annualRealizedGrid');
    const totalBadge = document.getElementById('allYearsRealizedTotal');
    if (!gridEl || !totalBadge) return;

    const isUS = state.market === 'us';
    const formatter = isUS ? formatUSD : formatCurrency;
    const years = getSortedYears();

    let allYearsSum = 0;
    let loadedCount = 0;

    gridEl.innerHTML = '';

    years.forEach((year) => {
        const itemBtn = document.createElement('button');
        itemBtn.type = 'button';
        itemBtn.className = `annual-item${year === state.year ? ' active' : ''}`;

        const topRow = document.createElement('div');
        topRow.className = 'annual-item-top';

        const yearTag = document.createElement('span');
        yearTag.className = 'annual-year-tag';
        yearTag.textContent = `${year} 年度`;

        const statusTag = document.createElement('span');
        statusTag.textContent = year === state.year ? '檢視中' : '切換';

        topRow.appendChild(yearTag);
        topRow.appendChild(statusTag);

        const valEl = document.createElement('div');
        const detailEl = document.createElement('div');
        detailEl.className = 'annual-breakdown';

        const memEntry = memoryCache.get(year);
        if (memEntry) {
            const summary = parseSheetForMarket(memEntry.rows, isUS);
            const net = summary.netProfit;
            allYearsSum += net;
            loadedCount++;

            valEl.className = `annual-net-value ${net > 0 ? 'gain' : net < 0 ? 'loss' : 'neutral'}`;
            valEl.textContent = formatter(net);
            detailEl.textContent = `已實現 ${formatter(summary.realized)} · 息 ${formatter(summary.dividends)}`;
        } else {
            valEl.className = 'annual-net-value neutral';
            valEl.textContent = '載入中...';
            detailEl.textContent = '讀取年度資料中';
        }

        itemBtn.appendChild(topRow);
        itemBtn.appendChild(valEl);
        itemBtn.appendChild(detailEl);

        itemBtn.addEventListener('click', () => {
            if (state.year === year) return;
            state.year = year;
            const yearSelect = document.getElementById('yearSelect');
            if (yearSelect) yearSelect.value = year;
            renderCurrentView(false);
        });

        gridEl.appendChild(itemBtn);
    });

    if (loadedCount > 0) {
        totalBadge.textContent = `累計 ${formatter(allYearsSum)}`;
        totalBadge.className = `total-badge ${allYearsSum > 0 ? 'gain' : allYearsSum < 0 ? 'loss' : ''}`;
    } else {
        totalBadge.textContent = '累計 --';
        totalBadge.className = 'total-badge';
    }
}

/**
 * 判斷股票名稱是否屬於美股
 */
function isUSStockName(stockName) {
    if (!stockName) return false;
    if (US_KEYWORDS.some((kw) => stockName.toUpperCase().includes(kw))) {
        return true;
    }
    const hasChinese = /[\u4e00-\u9fa5]/.test(stockName);
    return !hasChinese && /[A-Za-z]/.test(stockName);
}

/**
 * 將原始 CSV rows 解析為指定市場的結構化數據
 */
function parseSheetForMarket(rows, isUSPage) {
    const emptyResult = {
        hasData: false,
        lastValidValue: 0,
        trendPct: null,
        labels: [],
        dataPoints: [],
        unrealized: 0,
        realized: 0,
        dividends: 0,
        fees: 0,
        totalProfit: 0,
        totalCost: 0,
        netProfit: 0,
        dividendLabels: MONTHS,
        stockDividends: {},
        stocks: []
    };

    if (!rows || rows.length === 0) return emptyResult;

    // 1. 尋找月份標題列
    let headerRowIndex = -1;
    for (let i = 0; i < Math.min(20, rows.length); i++) {
        if (rows[i] && rows[i].includes('1月')) {
            headerRowIndex = i;
            break;
        }
    }
    if (headerRowIndex === -1) return emptyResult;

    const headerRow = rows[headerRowIndex];
    const monthIndices = [];
    MONTHS.forEach((month) => {
        const idx = headerRow.indexOf(month);
        if (idx !== -1) monthIndices.push(idx);
    });

    // 2. 尋找「總現值」列
    const assetRows = rows.filter((r) => {
        if (!r) return false;
        for (let i = 0; i < 5; i++) {
            const cell = r[i] ? r[i].toString().trim() : '';
            if (cell === '總現值') return true;
        }
        return false;
    });

    const aggregatedPoints = new Array(monthIndices.length).fill(0);
    let hasData = false;

    assetRows.forEach((row) => {
        const rowStr = row.join('');
        let isTW = rowStr.includes('台股');
        const isUS = rowStr.includes('美股');
        if (!isTW && !isUS) isTW = true;

        if (isUSPage && isTW) return;
        if (!isUSPage && isUS) return;

        let rowHasMonthData = false;
        const addVal = (val, monthIdx) => {
            if (val > 0) {
                aggregatedPoints[monthIdx] += val;
                rowHasMonthData = true;
                hasData = true;
            }
        };

        monthIndices.forEach((colIdx, monthIdx) => {
            addVal(parseCurrency(row[colIdx]), monthIdx);
        });

        // 單一數值列 fallback
        if (!rowHasMonthData) {
            for (let k = 4; k < row.length && k <= 20; k++) {
                const val = parseCurrency(row[k]);
                if (val > 0) {
                    const targetIdx = aggregatedPoints.length > 0 ? aggregatedPoints.length - 1 : 0;
                    addVal(val, targetIdx);
                    break;
                }
            }
        }
    });

    const dataPoints = aggregatedPoints.filter((p) => p > 0);
    const lastValidValue = dataPoints.length > 0 ? dataPoints[dataPoints.length - 1] : 0;

    // 找出最新有數據的月份索引
    let lastDataIndex = -1;
    for (let i = aggregatedPoints.length - 1; i >= 0; i--) {
        if (aggregatedPoints[i] > 0) {
            lastDataIndex = i;
            break;
        }
    }

    if (lastDataIndex === -1) {
        for (let j = monthIndices.length - 1; j >= 0; j--) {
            const colIdx = monthIndices[j];
            const monthHasVal = rows.some((r) => r && parseCurrency(r[colIdx]) > 0);
            if (monthHasVal) {
                lastDataIndex = j;
                break;
            }
        }
    }

    const labels = [];
    aggregatedPoints.forEach((val, i) => {
        if (val > 0) labels.push(`${i + 1}月`);
    });

    let trendPct = null;
    if (dataPoints.length >= 2) {
        const current = dataPoints[dataPoints.length - 1];
        const prev = dataPoints[dataPoints.length - 2];
        if (prev > 0) {
            trendPct = ((current - prev) / prev) * 100;
        }
    }

    // 3. 尋找年度總計欄位索引
    let totalColIdx = headerRow.indexOf('年度總計');
    if (totalColIdx === -1) {
        for (let i = 0; i < Math.min(5, rows.length); i++) {
            if (rows[i]) {
                const found = rows[i].indexOf('年度總計');
                if (found !== -1) {
                    totalColIdx = found;
                    break;
                }
            }
        }
    }
    if (totalColIdx === -1) totalColIdx = 14;

    const getMetric = (keyword) => {
        const candidates = rows.filter((r) => {
            if (!r) return false;
            for (let i = 0; i < 5; i++) {
                if (r[i] && r[i].toString().trim().includes(keyword)) return true;
            }
            return false;
        });

        const targetRow = isUSPage
            ? candidates.find((r) => r.join('').includes('美股'))
            : candidates[0];

        if (!targetRow) return 0;

        let val = parseCurrency(targetRow[totalColIdx]);
        if (val === 0 && lastDataIndex !== -1 && monthIndices[lastDataIndex] !== undefined) {
            val = parseCurrency(targetRow[monthIndices[lastDataIndex]]);
        }
        if (val === 0) {
            for (let k = 4; k < targetRow.length && k <= 20; k++) {
                const v = parseCurrency(targetRow[k]);
                if (v !== 0) {
                    val = v;
                    break;
                }
            }
        }
        return val;
    };

    const unrealized = getMetric('未實現損益總計');
    const realized = getMetric('已實現損益總計');
    const dividends = getMetric('股息總計');
    const fees = getMetric('交易成本總計');
    const totalProfit = realized + dividends;
    const netProfit = realized + dividends - fees;

    // 4. 總投入成本
    let totalCost = 0;
    const costRows = rows.filter((r) => {
        if (!r) return false;
        for (let i = 0; i < 5; i++) {
            const cell = r[i] ? r[i].toString().trim() : '';
            if (cell.includes('總付出成本')) return true;
        }
        return false;
    });

    costRows.forEach((row) => {
        const rowStr = row.join('');
        let isTW = rowStr.includes('台股');
        const isUS = rowStr.includes('美股');
        if (!isTW && !isUS) isTW = true;

        if (isUSPage && isTW) return;
        if (!isUSPage && isUS) return;

        let rowCost = parseCurrency(row[totalColIdx]);
        if (rowCost <= 0 && lastDataIndex !== -1 && monthIndices[lastDataIndex] !== undefined) {
            rowCost = parseCurrency(row[monthIndices[lastDataIndex]]);
        }
        if (rowCost === 0) {
            for (let k = 4; k < row.length && k <= 20; k++) {
                const v = parseCurrency(row[k]);
                if (v > 0) {
                    rowCost = v;
                    break;
                }
            }
        }

        if (isUSPage) {
            totalCost += rowCost;
        } else {
            totalCost += isUS ? rowCost * EXCHANGE_RATE : rowCost;
        }
    });

    // 5. 股息月曆萃取
    let inDividendSection = false;
    const dividendRows = [];
    let dividendJanIndex = -1;

    rows.forEach((row) => {
        if (!row) return;
        const rowStr = row.join('');

        if (!inDividendSection) {
            if (
                (rowStr.includes('股息') && rowStr.includes('通知書')) ||
                (rowStr.includes('現金股利') && (rowStr.includes('元大') || rowStr.includes('國泰')))
            ) {
                inDividendSection = true;
            }
        }

        if (inDividendSection) {
            dividendRows.push(row);
            if (rowStr.includes('股息總計')) {
                inDividendSection = false;
                const totalLabelIdx = row.findIndex((cell) => cell && cell.includes('股息總計'));
                if (totalLabelIdx !== -1) {
                    for (let k = totalLabelIdx + 1; k < row.length; k++) {
                        const cellContent = (row[k] || '').trim();
                        const val = parseCurrency(row[k]);
                        if (cellContent !== '' && !isNaN(val) && val > 0) {
                            dividendJanIndex = k;
                            break;
                        }
                    }
                }
            }
        }
    });

    const stockDividends = {};
    if (dividendRows.length > 0) {
        const janIdx = dividendJanIndex !== -1
            ? dividendJanIndex
            : (monthIndices.length > 0 ? monthIndices[0] : 3);

        const invalidNames = ['(依通知書填入)', '標的備註', '(寫個大概就好)', '報酬金額', '報酬率', '標的'];

        dividendRows.forEach((row) => {
            const rowStr = row.join('');
            if (rowStr.includes('股息總計')) return;

            let name = (row[4] || row[2] || row[1] || '').toString().trim().replace(/\s+/g, '');
            if (!name) return;
            if (name === '股息' || name === '現金股利' || name === '股票股利') return;
            if (invalidNames.some((inv) => name.includes(inv))) return;

            let isUS = isUSStockName(name) || rowStr.includes('美股');
            if (name.includes('00') && !rowStr.includes('美股')) isUS = false;

            if (isUSPage && !isUS) return;
            if (!isUSPage && isUS) return;

            if (!stockDividends[name]) {
                stockDividends[name] = new Array(12).fill(0);
            }

            for (let m = 0; m < 12; m++) {
                const colIdx = janIdx + m;
                if (colIdx < row.length) {
                    const val = parseCurrency(row[colIdx]);
                    if (val > 0) {
                        stockDividends[name][m] += val;
                    }
                }
            }
        });
    }

    // 6. 持股清單萃取
    const stocks = [];
    const excludedKeywords = [
        '總現值', '總付出成本', '損益試算', '獲利率%', '標的備註',
        '總賣出金額', '總買進金額', '已實現損益', '未實現損益', '股息總計', '交易成本總計',
        '由高而低', '占比', '持股庫存'
    ];

    for (let i = headerRowIndex + 1; i < rows.length; i++) {
        const row = rows[i];
        if (!row) continue;

        const typeCol = row[4] ? row[4].toString().trim() : '';
        const nameColD = row[3] ? row[3].toString().trim() : '';
        const nameColC = row[2] ? row[2].toString().trim() : '';
        const colB = row[1] ? row[1].toString().trim() : '';

        let isStock = false;
        let stockName = '';

        if (typeCol === '股票' && nameColD) {
            isStock = true;
            stockName = nameColD;
        } else if (!colB && nameColC) {
            if (!excludedKeywords.some((kw) => nameColC.includes(kw)) && nameColC.length > 1) {
                isStock = true;
                stockName = nameColC;
            }
        }

        if (!isStock || !stockName) continue;

        const isUSStock = isUSStockName(stockName);
        if (isUSPage && !isUSStock) continue;
        if (!isUSPage && isUSStock) continue;

        let currentValue = 0;
        if (lastDataIndex >= 0 && lastDataIndex < monthIndices.length) {
            currentValue = parseCurrency(row[monthIndices[lastDataIndex]]);
        } else {
            for (let j = monthIndices.length - 1; j >= 0; j--) {
                const val = parseCurrency(row[monthIndices[j]]);
                if (val > 0) {
                    currentValue = val;
                    break;
                }
            }
        }

        if (currentValue > 0) {
            stocks.push({ name: stockName, value: currentValue, isUS: isUSStock });
        }
    }

    stocks.sort((a, b) => b.value - a.value);

    return {
        hasData,
        lastValidValue,
        trendPct,
        labels,
        dataPoints,
        unrealized,
        realized,
        dividends,
        fees,
        totalProfit,
        totalCost,
        netProfit,
        dividendLabels: MONTHS,
        stockDividends,
        stocks
    };
}

/**
 * 將解析後的結構化資料渲染至畫面
 */
function renderDashboard(data, isUSPage) {
    clearUI();

    const formatter = isUSPage ? formatUSD : formatCurrency;
    const totalEl = document.getElementById('totalAssetValue');
    if (totalEl) {
        totalEl.textContent = data.hasData ? formatter(data.lastValidValue) : (isUSPage ? '$0.00' : '$0');
    }

    // 月增減趨勢
    const trendEl = document.getElementById('assetTrend');
    if (trendEl) {
        if (data.trendPct !== null) {
            const pctText = `${Math.abs(data.trendPct).toFixed(1)}%`;
            const isUp = data.trendPct >= 0;
            trendEl.className = `trend ${isUp ? 'positive' : 'negative'}`;
            trendEl.innerHTML = `<i class="ri-arrow-${isUp ? 'up' : 'down'}-line"></i> <span id="trendValue">${pctText}</span>`;
        } else {
            trendEl.className = 'trend';
            trendEl.innerHTML = '<span id="trendValue">--%</span>';
        }
    }

    // 核心與詳細指標
    updateMetric('unrealizedValue', data.unrealized, false, false, formatter);
    updateMetric('realizedValue', data.realized, false, false, formatter);
    updateMetric('dividendValue', data.dividends, true, false, formatter);
    updateMetric('feeValue', data.fees, false, true, formatter);
    updateMetric('totalProfitValue', data.totalProfit, true, false, formatter);
    updateMetric('totalCostValue', data.totalCost, false, false, formatter);
    updateMetric('netProfitValue', data.netProfit, true, false, formatter);

    // 未實現報酬率 %
    const roiEl = document.getElementById('unrealizedRoi');
    if (roiEl) {
        if (data.totalCost > 0) {
            const roi = (data.unrealized / data.totalCost) * 100;
            const sign = roi > 0 ? '+' : '';
            roiEl.textContent = `${sign}${roi.toFixed(1)}%`;
            roiEl.className = `roi-badge ${roi > 0 ? 'gain' : roi < 0 ? 'loss' : ''}`;
        } else {
            roiEl.textContent = '--%';
            roiEl.className = 'roi-badge';
        }
    }

    renderChart(data.labels, data.dataPoints, isUSPage);
    renderDividendChart(data.dividendLabels, data.stockDividends, formatter);
    renderStockList(data.stocks);
}

/**
 * 繪製股息月曆堆疊長條圖（固定深色模式高對比配色）
 */
function renderDividendChart(labels, stockDividends, formatter) {
    const ctx = document.getElementById('dividendChart');
    if (!ctx) return;

    if (divChart) {
        divChart.destroy();
        divChart = null;
    }

    const colors = [
        'rgba(255, 99, 132, 0.85)',
        'rgba(54, 162, 235, 0.85)',
        'rgba(255, 206, 86, 0.85)',
        'rgba(75, 192, 192, 0.85)',
        'rgba(153, 102, 255, 0.85)',
        'rgba(255, 159, 64, 0.85)',
        'rgba(199, 199, 199, 0.85)',
        'rgba(233, 30, 99, 0.85)',
        'rgba(0, 188, 212, 0.85)',
        'rgba(139, 195, 74, 0.85)'
    ];

    const datasets = [];
    let colorIdx = 0;

    for (const [stockName, monthlyData] of Object.entries(stockDividends)) {
        if (monthlyData.some((v) => v > 0)) {
            const bg = colors[colorIdx % colors.length];
            datasets.push({
                label: stockName,
                data: monthlyData,
                backgroundColor: bg,
                borderColor: bg.replace('0.85', '1'),
                borderWidth: 1,
                borderRadius: 4,
                stack: 'Stack 0'
            });
            colorIdx++;
        }
    }

    divChart = new Chart(ctx, {
        type: 'bar',
        data: { labels, datasets },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: datasets.length > 0,
                    position: 'bottom',
                    labels: {
                        color: '#94a3b8',
                        boxWidth: 12,
                        padding: 12
                    }
                },
                tooltip: {
                    backgroundColor: 'rgba(15, 23, 42, 0.95)',
                    callbacks: {
                        label: (context) => `${context.dataset.label}: ${formatter(context.raw)}`,
                        footer: (tooltipItems) => {
                            const sum = tooltipItems.reduce((acc, item) => acc + item.raw, 0);
                            return `當月總計: ${formatter(sum)}`;
                        }
                    }
                },
                datalabels: {
                    color: '#fff',
                    display: (context) => context.dataset.data[context.dataIndex] > 0,
                    font: { weight: 'bold', size: 10 },
                    formatter: (value) => (value >= 1000 ? `${(value / 1000).toFixed(1)}k` : value),
                    anchor: 'center',
                    align: 'center'
                }
            },
            scales: {
                y: {
                    stacked: true,
                    beginAtZero: true,
                    grid: { color: 'rgba(255, 255, 255, 0.08)' },
                    ticks: {
                        color: '#94a3b8',
                        callback: (value) => {
                            if (value >= 1000000) return `${(value / 1000000).toFixed(1)}M`;
                            if (value >= 1000) return `${(value / 1000).toFixed(0)}k`;
                            return value;
                        }
                    }
                },
                x: {
                    stacked: true,
                    grid: { display: false },
                    ticks: { color: '#94a3b8' }
                }
            }
        }
    });
}

/**
 * 繪製資產趨勢折線圖（明確關閉 datalabels 避免文字重疊）
 */
function renderChart(labels, data, isUSPage) {
    const canvas = document.getElementById('assetChart');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (myChart) myChart.destroy();

    const accent = isUSPage ? '#a78bfa' : '#38bdf8';
    const gradient = ctx.createLinearGradient(0, 0, 0, 260);
    gradient.addColorStop(0, isUSPage ? 'rgba(167, 139, 250, 0.45)' : 'rgba(56, 189, 248, 0.45)');
    gradient.addColorStop(1, 'rgba(56, 189, 248, 0.0)');

    const formatter = isUSPage ? formatUSD : formatCurrency;

    myChart = new Chart(ctx, {
        type: 'line',
        data: {
            labels,
            datasets: [{
                label: isUSPage ? '總資產 (USD)' : '總資產 (TWD)',
                data,
                borderColor: accent,
                backgroundColor: gradient,
                borderWidth: 3,
                pointBackgroundColor: '#fff',
                pointBorderColor: accent,
                pointRadius: 3.5,
                fill: true,
                tension: 0.35
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                datalabels: { display: false },
                tooltip: {
                    mode: 'index',
                    intersect: false,
                    backgroundColor: 'rgba(15, 23, 42, 0.95)',
                    callbacks: {
                        label: (context) => formatter(context.parsed.y)
                    }
                }
            },
            scales: {
                x: {
                    grid: { display: false },
                    ticks: { color: '#94a3b8' }
                },
                y: {
                    beginAtZero: false,
                    grid: { color: 'rgba(255, 255, 255, 0.06)' },
                    ticks: {
                        color: '#94a3b8',
                        maxTicksLimit: 5,
                        callback: (value) => {
                            if (value >= 1000000) return `${(value / 1000000).toFixed(1)}M`;
                            if (value >= 1000) return `${(value / 1000).toFixed(0)}k`;
                            return value;
                        }
                    }
                }
            },
            interaction: { mode: 'nearest', axis: 'x', intersect: false }
        }
    });
}

/**
 * 安全渲染持股清單（顯示持有股數，避免 innerHTML XSS）
 */
function renderStockList(stocks) {
    const stockListBody = document.getElementById('stockListBody');
    const countBadge = document.getElementById('stockCountBadge');
    if (!stockListBody) return;

    stockListBody.innerHTML = '';
    if (countBadge) countBadge.textContent = `${stocks.length} 檔`;

    if (stocks.length === 0) {
        const tr = document.createElement('tr');
        const td = document.createElement('td');
        td.colSpan = 2;
        td.className = 'empty-state';
        td.textContent = '目前尚無持股資料';
        tr.appendChild(td);
        stockListBody.appendChild(tr);
        return;
    }

    stocks.forEach((stock) => {
        const tr = document.createElement('tr');
        const [displayName, code] = stock.name.split('-');

        // 左欄：名稱 + 代號
        const nameTd = document.createElement('td');
        const nameRow = document.createElement('div');
        nameRow.className = 'stock-name-row';

        const nameSpan = document.createElement('span');
        nameSpan.textContent = displayName || stock.name;
        nameRow.appendChild(nameSpan);

        if (code) {
            const codeSpan = document.createElement('span');
            codeSpan.className = 'stock-code';
            codeSpan.textContent = code;
            nameRow.appendChild(codeSpan);
        }

        nameTd.appendChild(nameRow);

        // 右欄：持有股數
        const valTd = document.createElement('td');
        valTd.className = 'text-right';
        const valDiv = document.createElement('div');
        valDiv.className = 'asset-value';
        valDiv.textContent = formatShares(stock.value);
        valTd.appendChild(valDiv);

        tr.appendChild(nameTd);
        tr.appendChild(valTd);
        stockListBody.appendChild(tr);
    });
}

function formatShares(num) {
    const formatted = new Intl.NumberFormat('zh-TW', {
        maximumFractionDigits: 4
    }).format(num);
    return `${formatted} 股`;
}

function clearUI() {
    [
        'unrealizedValue',
        'realizedValue',
        'dividendValue',
        'feeValue',
        'totalProfitValue',
        'totalCostValue',
        'netProfitValue'
    ].forEach((id) => {
        const el = document.getElementById(id);
        if (el) {
            el.textContent = '--';
            el.className = 'metric-value neutral';
        }
    });

    const roiEl = document.getElementById('unrealizedRoi');
    if (roiEl) {
        roiEl.textContent = '--%';
        roiEl.className = 'roi-badge';
    }

    const stockListBody = document.getElementById('stockListBody');
    if (stockListBody) stockListBody.innerHTML = '';

    const countBadge = document.getElementById('stockCountBadge');
    if (countBadge) countBadge.textContent = '0 檔';

    if (myChart) {
        myChart.destroy();
        myChart = null;
    }
    if (divChart) {
        divChart.destroy();
        divChart = null;
    }

    const trendEl = document.getElementById('assetTrend');
    if (trendEl) {
        trendEl.innerHTML = '<span id="trendValue">--%</span>';
        trendEl.className = 'trend';
    }
}

function parseCurrency(str) {
    if (!str) return 0;
    const clean = parseFloat(str.toString().replace(/,/g, '').trim());
    return isNaN(clean) ? 0 : clean;
}

function updateMetric(elementId, value, forcePositive = false, isExpense = false, formatter = formatCurrency) {
    const el = document.getElementById(elementId);
    if (!el) return;

    el.textContent = formatter(value);
    el.className = 'metric-value';

    if (isExpense) {
        el.classList.add('loss');
    } else if (value > 0 || forcePositive) {
        el.classList.add('gain');
    } else if (value < 0) {
        el.classList.add('loss');
    } else {
        el.classList.add('neutral');
    }
}

function formatCurrency(num) {
    return new Intl.NumberFormat('zh-TW', {
        style: 'currency',
        currency: 'TWD',
        maximumFractionDigits: 0
    }).format(num);
}

function formatUSD(num) {
    return new Intl.NumberFormat('en-US', {
        style: 'currency',
        currency: 'USD',
        maximumFractionDigits: 2
    }).format(num);
}
