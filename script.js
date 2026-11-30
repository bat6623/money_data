const BASE_URL = 'https://docs.google.com/spreadsheets/d/e/2PACX-1vSL_mRAf-5YAR9vnzSkhOYhhY1eXsq-E-QAoHi1Gapdektd0gdAjJnAoG_6pIa5HA/pub?output=csv';

const SHEET_GIDS = {
    '2026': '1909984551',
    '2025': '2051125391',
    '2024': '893886517'
};

const CACHE_TTL_MS = 15 * 60 * 1000; // sessionStorage 快取有效期：15 分鐘
const CACHE_KEY_PREFIX = 'asset_stats_csv_v1_';
const MONTHS = ['1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月'];
const US_KEYWORDS = ['波克夏', 'BRK', 'VTI', 'QQQ', 'SPY', 'VOO', 'NVDA', 'TSLA', 'AAPL', 'MSFT', 'GOOG', 'AMZN', 'META', 'AMD', 'NFLX'];

// 註冊長條圖數值標籤外掛（UMD 版不會自動註冊）
if (window.Chart && window.ChartDataLabels) {
    Chart.register(ChartDataLabels);
}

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
    const hasChinese = /[一-龥]/.test(stockName);
    return !hasChinese && /[A-Za-z]/.test(stockName);
}

/**
 * 將原始 CSV rows 解析為指定市場的結構化數據
 *
 * 各年度工作表的欄位位置不同（2024 比 2025/2026 少兩欄），但相對位置固定：
 *   「1月」欄往左 1 欄 = 項目（總現值、損益試算、股票…）
 *   往左 2 欄 = 券商／股名（含「美股」字樣即為美股）
 *   往左 3 欄 = 區塊（持股庫存、未實現損益、已實現損益、交易成本、股息）
 * 依此逐列判斷所屬區塊與市場，只累加該市場的數字，避免台幣與美金混算。
 * 表格中的「…總計」列是台股＋美股直接相加（幣別混算），因此一律略過、自行加總。
 */
function parseSheetForMarket(rows, isUSPage) {
    const market = isUSPage ? 'us' : 'tw';
    const zeros = () => new Array(12).fill(0);
    const emptyResult = {
        hasData: false,
        lastValidValue: 0,
        trendPct: null,
        trendRefLabel: '',
        labels: [],
        dataPoints: [],
        costPoints: [],
        unrealized: 0,
        realized: 0,
        dividends: 0,
        fees: 0,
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
        if (Array.isArray(rows[i]) && rows[i].includes('1月')) {
            headerRowIndex = i;
            break;
        }
    }
    if (headerRowIndex === -1) return emptyResult;

    const headerRow = rows[headerRowIndex];
    const monthCols = MONTHS.map((month) => headerRow.indexOf(month));
    const firstMonthCol = monthCols[0];
    if (firstMonthCol < 3) return emptyResult;

    const labelCol = firstMonthCol - 1;
    const brokerCol = firstMonthCol - 2;
    const sectionCol = firstMonthCol - 3;

    const rawCell = (row, idx) => (row[idx] != null ? String(row[idx]).trim() : '');
    const cell = (row, idx) => rawCell(row, idx).replace(/\s+/g, '');
    const monthValues = (row) => monthCols.map((col) => (col === -1 ? 0 : parseCurrency(row[col])));
    const addInto = (target, values, sign = 1) => {
        values.forEach((v, i) => {
            target[i] += v * sign;
        });
    };
    const marketOfName = (name) => (isUSStockName(name) ? 'us' : 'tw');

    const value = zeros();
    const cost = zeros();
    const realizedByMonth = zeros();
    const feesByMonth = zeros();
    const stockDividends = {};
    const holdings = [];

    let section = '';
    let rowMarket = 'tw';
    let isStockDividend = false; // 股票股利（配股）不計入現金股息，與表格「股息總計」一致

    for (let i = headerRowIndex + 1; i < rows.length; i++) {
        const row = rows[i];
        if (!Array.isArray(row)) continue;

        // 區塊切換
        const sectionCell = cell(row, sectionCol);
        if (sectionCell) {
            if (sectionCell.includes('持股庫存')) section = 'holdings';
            else if (sectionCell.includes('未實現')) section = 'unrealized';
            else if (sectionCell.includes('已實現')) section = 'realized';
            else if (sectionCell.includes('交易成本')) section = 'fees';
            else if (sectionCell.includes('股息')) section = 'dividends';
            rowMarket = 'tw';
        }

        const broker = cell(row, brokerCol);
        const label = cell(row, labelCol);

        // 略過混算幣別的總計列
        if (broker.includes('總計') || broker.includes('報酬率')) continue;

        // 券商欄有值時更新目前市場（持股與股息區的這一欄是股名／股利類型，不是券商）
        if (broker && section !== 'holdings' && section !== 'dividends') {
            rowMarket = broker.includes('美股') ? 'us' : 'tw';
        }
        if (section === 'dividends' && broker) {
            isStockDividend = broker.includes('股票股利');
        }

        switch (section) {
            case 'holdings': {
                const name = rawCell(row, brokerCol);
                if (label === '股票' && name && marketOfName(name) === market) {
                    holdings.push({ name, shares: monthValues(row) });
                }
                break;
            }
            case 'unrealized':
                if (rowMarket !== market) break;
                if (label === '總現值') addInto(value, monthValues(row));
                else if (label.startsWith('總付出成本')) addInto(cost, monthValues(row));
                break;
            case 'realized':
                if (rowMarket === market && label === '損益試算') {
                    addInto(realizedByMonth, monthValues(row));
                }
                break;
            case 'fees':
                if (rowMarket !== market) break;
                if (label.includes('手續費') || label.includes('證交稅')) {
                    addInto(feesByMonth, monthValues(row));
                } else if (label.includes('折讓')) {
                    addInto(feesByMonth, monthValues(row), -1);
                }
                break;
            case 'dividends': {
                if (!label || isStockDividend || marketOfName(label) !== market) break;
                const values = monthValues(row);
                if (!values.some((v) => v > 0)) break;
                if (!stockDividends[label]) stockDividends[label] = zeros();
                addInto(stockDividends[label], values.map((v) => Math.max(v, 0)));
                break;
            }
            default:
                break;
        }
    }

    // 2. 資產趨勢與最新月份
    const monthsWithData = [];
    value.forEach((v, i) => {
        if (v > 0) monthsWithData.push(i);
    });
    if (monthsWithData.length === 0) {
        return { ...emptyResult, stockDividends, dividends: sumDividends(stockDividends) };
    }

    const lastIdx = monthsWithData[monthsWithData.length - 1];
    const prevIdx = monthsWithData.length >= 2 ? monthsWithData[monthsWithData.length - 2] : -1;

    let trendPct = null;
    let trendRefLabel = '';
    if (prevIdx !== -1 && value[prevIdx] > 0) {
        trendPct = ((value[lastIdx] - value[prevIdx]) / value[prevIdx]) * 100;
        trendRefLabel = prevIdx === lastIdx - 1 ? '較上月' : `較${MONTHS[prevIdx]}`;
    }

    const totalCost = cost[lastIdx];
    const unrealized = totalCost > 0 ? value[lastIdx] - totalCost : 0;
    const realized = sum(realizedByMonth);
    const fees = sum(feesByMonth);
    const dividends = sumDividends(stockDividends);

    // 3. 持股清單（最新月份仍有股數者）
    const stocks = holdings
        .map((h) => ({ name: h.name, value: h.shares[lastIdx] }))
        .filter((s) => s.value > 0)
        .sort((a, b) => b.value - a.value);

    return {
        hasData: true,
        lastValidValue: value[lastIdx],
        trendPct,
        trendRefLabel,
        labels: monthsWithData.map((i) => MONTHS[i]),
        dataPoints: monthsWithData.map((i) => value[i]),
        costPoints: monthsWithData.map((i) => (cost[i] > 0 ? cost[i] : null)),
        unrealized,
        realized,
        dividends,
        fees,
        totalCost,
        // 已實現金額依對帳單淨收付填寫，已含手續費與稅，不再重複扣除
        netProfit: realized + dividends,
        dividendLabels: MONTHS,
        stockDividends,
        stocks
    };
}

function sum(values) {
    return values.reduce((acc, v) => acc + v, 0);
}

function sumDividends(stockDividends) {
    return Object.values(stockDividends).reduce((acc, months) => acc + sum(months), 0);
}

/**
 * 將解析後的結構化資料渲染至畫面
 */
function renderDashboard(data, isUSPage) {
    clearUI();

    const formatter = isUSPage ? formatUSD : formatCurrency;
    const totalEl = document.getElementById('totalAssetValue');
    if (totalEl) {
        totalEl.textContent = data.hasData ? formatter(data.lastValidValue) : formatter(0);
    }

    // 月增減趨勢（註明比較基準）
    const trendEl = document.getElementById('assetTrend');
    if (trendEl && data.trendPct !== null) {
        const isUp = data.trendPct >= 0;
        trendEl.className = `trend ${isUp ? 'positive' : 'negative'}`;
        trendEl.textContent = '';
        const ref = document.createElement('span');
        ref.className = 'trend-ref';
        ref.textContent = data.trendRefLabel;
        const icon = document.createElement('i');
        icon.className = `ri-arrow-${isUp ? 'up' : 'down'}-line`;
        const pct = document.createElement('span');
        pct.textContent = `${Math.abs(data.trendPct).toFixed(1)}%`;
        trendEl.append(ref, icon, pct);
    }

    // 持股現況：成本是中性數字，不套用賺賠色
    setValue('totalCostValue', formatter(data.totalCost), 'neutral');
    setValue('unrealizedValue', formatter(data.unrealized), toneOf(data.unrealized));

    const roiEl = document.getElementById('unrealizedRoi');
    if (roiEl && data.totalCost > 0) {
        const roi = (data.unrealized / data.totalCost) * 100;
        roiEl.textContent = `${roi > 0 ? '+' : ''}${roi.toFixed(1)}%`;
        roiEl.className = `roi-badge ${toneOf(roi)}`;
    }

    // 當年度實際總賺賠 = 已實現 + 股息（交易成本已含在已實現內，僅顯示）
    const netTitle = document.getElementById('netProfitTitle');
    if (netTitle) netTitle.textContent = `${state.year} 實際總賺賠`;
    setValue('netProfitValue', formatter(data.netProfit), toneOf(data.netProfit));
    setValue('realizedValue', formatter(data.realized), toneOf(data.realized));
    setValue('dividendValue', formatter(data.dividends), toneOf(data.dividends));
    setValue('feeValue', formatter(data.fees), 'muted');

    renderChart(data.labels, data.dataPoints, data.costPoints, isUSPage);
    renderDividendChart(data.dividendLabels, data.stockDividends, formatter, isUSPage);
    renderStockList(data.stocks);
}

function toneOf(value) {
    if (value > 0) return 'gain';
    if (value < 0) return 'loss';
    return 'neutral';
}

function setValue(elementId, text, tone) {
    const el = document.getElementById(elementId);
    if (!el) return;
    el.textContent = text;
    el.classList.remove('gain', 'loss', 'neutral', 'muted');
    el.classList.add(tone);
}

function formatAxisValue(value) {
    const abs = Math.abs(value);
    if (abs >= 1000000) return `${(value / 1000000).toFixed(1)}M`;
    if (abs >= 1000) return `${(value / 1000).toFixed(0)}k`;
    return value;
}

const AXIS_TICK = { color: '#94a3b8', font: { size: 10 } };

/**
 * 股息月曆：每月一根總額長條，點擊／滑過時列出各檔明細
 */
function renderDividendChart(labels, stockDividends, formatter, isUSPage) {
    const ctx = document.getElementById('dividendChart');
    if (!ctx) return;

    if (divChart) {
        divChart.destroy();
        divChart = null;
    }

    const entries = Object.entries(stockDividends);
    const monthlyTotals = labels.map((_, m) => entries.reduce((acc, [, months]) => acc + months[m], 0));
    const yearTotal = sum(monthlyTotals);

    const badge = document.getElementById('dividendTotalBadge');
    if (badge) badge.textContent = yearTotal > 0 ? `全年 ${formatter(yearTotal)}` : '尚無配息';

    // 沒有配息時不畫空座標軸，改顯示文字
    const container = ctx.parentElement;
    if (container) container.classList.toggle('is-empty', yearTotal === 0);
    if (yearTotal === 0) return;

    const accent = isUSPage ? '#a78bfa' : '#38bdf8';

    divChart = new Chart(ctx, {
        type: 'bar',
        data: {
            labels,
            datasets: [{
                label: '股息',
                data: monthlyTotals,
                backgroundColor: isUSPage ? 'rgba(167, 139, 250, 0.75)' : 'rgba(56, 189, 248, 0.75)',
                hoverBackgroundColor: accent,
                borderRadius: 6,
                maxBarThickness: 28
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            layout: { padding: { top: 18 } },
            plugins: {
                legend: { display: false },
                tooltip: {
                    backgroundColor: 'rgba(15, 23, 42, 0.95)',
                    filter: (item) => item.raw > 0,
                    callbacks: {
                        label: (context) => entries
                            .filter(([, months]) => months[context.dataIndex] > 0)
                            .sort((a, b) => b[1][context.dataIndex] - a[1][context.dataIndex])
                            .map(([name, months]) => `${name}  ${formatter(months[context.dataIndex])}`),
                        footer: (items) => (items.length ? `當月合計 ${formatter(items[0].raw)}` : '')
                    }
                },
                datalabels: {
                    display: (context) => context.dataset.data[context.dataIndex] > 0,
                    color: '#cbd5e1',
                    anchor: 'end',
                    align: 'end',
                    offset: 2,
                    font: { size: 10, weight: '600' },
                    formatter: (value) => (value >= 1000 ? `${(value / 1000).toFixed(value >= 10000 ? 0 : 1)}k` : Math.round(value))
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    grid: { color: 'rgba(255, 255, 255, 0.06)' },
                    ticks: { ...AXIS_TICK, maxTicksLimit: 5, callback: formatAxisValue }
                },
                x: {
                    grid: { display: false },
                    ticks: { ...AXIS_TICK, autoSkip: false, maxRotation: 0, callback: (_, i) => `${i + 1}` }
                }
            }
        }
    });
}

/**
 * 資產趨勢：總現值與投入成本兩條線，兩線距離即未實現損益
 */
function renderChart(labels, data, costData, isUSPage) {
    const canvas = document.getElementById('assetChart');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (myChart) myChart.destroy();

    const accent = isUSPage ? '#a78bfa' : '#38bdf8';
    const gradient = ctx.createLinearGradient(0, 0, 0, 260);
    gradient.addColorStop(0, isUSPage ? 'rgba(167, 139, 250, 0.35)' : 'rgba(56, 189, 248, 0.35)');
    gradient.addColorStop(1, 'rgba(56, 189, 248, 0.0)');

    const formatter = isUSPage ? formatUSD : formatCurrency;
    const hasCost = costData.some((v) => v !== null);

    const datasets = [{
        label: '總現值',
        data,
        borderColor: accent,
        backgroundColor: gradient,
        borderWidth: 2.5,
        pointBackgroundColor: '#fff',
        pointBorderColor: accent,
        pointRadius: 3,
        fill: true,
        tension: 0.35
    }];

    if (hasCost) {
        datasets.push({
            label: '投入成本',
            data: costData,
            borderColor: 'rgba(148, 163, 184, 0.8)',
            borderDash: [5, 4],
            borderWidth: 1.5,
            pointRadius: 0,
            fill: false,
            tension: 0.35,
            spanGaps: true
        });
    }

    myChart = new Chart(ctx, {
        type: 'line',
        data: { labels, datasets },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    display: hasCost,
                    position: 'bottom',
                    labels: { color: '#94a3b8', boxWidth: 14, boxHeight: 2, padding: 14, font: { size: 11 } }
                },
                datalabels: { display: false },
                tooltip: {
                    mode: 'index',
                    intersect: false,
                    backgroundColor: 'rgba(15, 23, 42, 0.95)',
                    callbacks: {
                        label: (context) => `${context.dataset.label}  ${formatter(context.parsed.y)}`,
                        footer: (items) => {
                            const valueItem = items.find((it) => it.datasetIndex === 0);
                            const costItem = items.find((it) => it.datasetIndex === 1);
                            if (!valueItem || !costItem || costItem.parsed.y == null) return '';
                            return `未實現損益  ${formatter(valueItem.parsed.y - costItem.parsed.y)}`;
                        }
                    }
                }
            },
            scales: {
                x: {
                    grid: { display: false },
                    ticks: {
                        ...AXIS_TICK,
                        autoSkip: false,
                        maxRotation: 0,
                        callback: (_, i) => labels[i].replace('月', '')
                    }
                },
                y: {
                    beginAtZero: false,
                    grid: { color: 'rgba(255, 255, 255, 0.06)' },
                    ticks: { ...AXIS_TICK, maxTicksLimit: 5, callback: formatAxisValue }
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
        const dashIdx = stock.name.lastIndexOf('-');
        const displayName = dashIdx > 0 ? stock.name.slice(0, dashIdx) : stock.name;
        const code = dashIdx > 0 ? stock.name.slice(dashIdx + 1) : '';

        // 左欄：名稱 + 代號
        const nameTd = document.createElement('td');
        const nameRow = document.createElement('div');
        nameRow.className = 'stock-name-row';

        const nameSpan = document.createElement('span');
        nameSpan.textContent = displayName;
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
    ['unrealizedValue', 'realizedValue', 'dividendValue', 'feeValue', 'totalCostValue', 'netProfitValue']
        .forEach((id) => setValue(id, '--', 'neutral'));

    const roiEl = document.getElementById('unrealizedRoi');
    if (roiEl) {
        roiEl.textContent = '--%';
        roiEl.className = 'roi-badge';
    }

    const stockListBody = document.getElementById('stockListBody');
    if (stockListBody) stockListBody.innerHTML = '';

    const countBadge = document.getElementById('stockCountBadge');
    if (countBadge) countBadge.textContent = '0 檔';

    const divBadge = document.getElementById('dividendTotalBadge');
    if (divBadge) divBadge.textContent = '--';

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
        trendEl.textContent = '--%';
        trendEl.className = 'trend';
    }
}

function parseCurrency(str) {
    if (!str) return 0;
    const clean = parseFloat(str.toString().replace(/,/g, '').trim());
    return isNaN(clean) ? 0 : clean;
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
