const BASE_URL = 'https://docs.google.com/spreadsheets/d/e/2PACX-1vSL_mRAf-5YAR9vnzSkhOYhhY1eXsq-E-QAoHi1Gapdektd0gdAjJnAoG_6pIa5HA/pub?output=csv';

// 預設年度工作表；試算表「設定」分頁讀得到時會以它為準（新增年度不必改程式）
const DEFAULT_SHEET_GIDS = {
    '2026': '1909984551',
    '2025': '2051125391',
    '2024': '893886517'
};
let SHEET_GIDS = { ...DEFAULT_SHEET_GIDS };
const SETTINGS_GID = '101'; // 「設定」分頁：年度、工作表編號、年度目標
const LIVE_GID = '100'; // 「即時持股」分頁：現價 × 股數
const PRIVACY_KEY = 'asset_stats_privacy';
const PRIVATE_SOURCE_KEY = 'asset_stats_private_source'; // { url, key }，只存在這台裝置
const ANOMALY_THRESHOLD = 0.5; // 與前後月份差超過 50% 視為疑似填錯
const MASK = '••••';

const CACHE_TTL_MS = 15 * 60 * 1000; // sessionStorage 快取有效期：15 分鐘
const CACHE_KEY_PREFIX = 'asset_stats_csv_v1_';
const MONTHS = ['1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月'];
const US_KEYWORDS = ['波克夏', 'BRK', 'VTI', 'QQQ', 'SPY', 'VOO', 'NVDA', 'TSLA', 'AAPL', 'MSFT', 'GOOG', 'AMZN', 'META', 'AMD', 'NFLX'];

// 註冊長條圖數值標籤外掛（UMD 版不會自動註冊）
if (window.Chart && window.ChartDataLabels) {
    Chart.register(ChartDataLabels);
}

// 系統設定「減少動態效果」時，圖表不播放進場動畫
if (window.Chart && window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
    Chart.defaults.animation = false;
}

// 全域狀態
const state = {
    market: 'tw', // 'tw' | 'us'
    year: '2026',
    isAnimating: false,
    requestId: 0,
    privacy: false,
    userPickedYear: false,
    trendTab: 'year', // 'year' | 'all' // 使用者自己選過年度後，不再自動跳到最新有資料的年度
    goals: {} // { [year]: { tw: number, us: number } }
};

// 即時持股（最新年度才使用）：{ rate, holdings: [{ name, market, shares, price, valueOrig, valueTwd }] }
let liveData = null;

// 記憶體快取：{ [year]: { rows: Array, fetchedAt: number, source: 'network' | 'cache' } }
const memoryCache = new Map();
// 進行中的抓取 Promise，避免同一年度重複發起請求
const inflightFetches = new Map();

// 圖表實例
let myChart = null;
let divChart = null;
let longTermChart = null;

// 初始化
document.addEventListener('DOMContentLoaded', () => {
    initPrivacy();
    initYearSelect();
    initMarketFromURL();
    bindEvents();
    boot(false);
});

/**
 * 先讀「設定」分頁（年度清單與目標），再載入資料；即時持股平行讀取
 */
async function boot(forceRefresh) {
    syncConnectUI();
    // 切換資料來源時，先清掉上一個來源留下的年度、目標與即時持股
    SHEET_GIDS = { ...DEFAULT_SHEET_GIDS };
    state.goals = {};
    liveData = null;
    await loadSettings();
    initYearSelect(state.year);
    loadLive().then(() => renderCurrentView(false));
    await loadAllAndRender(forceRefresh);

    // 新年度剛建立還沒填資料時，預設顯示最新「有資料」的年度
    const dataYear = latestDataYear();
    if (!state.userPickedYear && dataYear && dataYear !== state.year) {
        state.year = dataYear;
        const yearSelect = document.getElementById('yearSelect');
        if (yearSelect) yearSelect.value = dataYear;
        renderCurrentView(false);
        renderAnnualRealizedSummary();
    }
}

/** 資產趨勢分頁：今年／歷年 */
function setTrendTab(tab) {
    state.trendTab = tab;
    [['year', 'trendTabYear', 'assetChartCard'], ['all', 'trendTabAll', 'longTermCard']].forEach(([key, tabId, panelId]) => {
        const btn = document.getElementById(tabId);
        const panel = document.getElementById(panelId);
        const on = key === tab;
        if (btn) {
            btn.classList.toggle('active', on);
            btn.setAttribute('aria-selected', String(on));
        }
        if (panel) panel.hidden = !on;
    });
    // 圖表在隱藏時量不到尺寸，切回來時重新算一次
    const chart = tab === 'all' ? longTermChart : myChart;
    if (chart) chart.resize();
}

/** 已載入的年度中，最新一個有總現值資料的年度 */
function latestDataYear() {
    return getSortedYears().find((year) => {
        const mem = memoryCache.get(year);
        return mem && (parseSheetForMarket(mem.rows, false).hasData || parseSheetForMarket(mem.rows, true).hasData);
    }) || null;
}

/* ---------- 資料來源：私人（Apps Script）或公開（發佈的 CSV） ---------- */

function getPrivateSource() {
    try {
        const raw = localStorage.getItem(PRIVATE_SOURCE_KEY);
        const cfg = raw ? JSON.parse(raw) : null;
        return cfg && cfg.url && cfg.key ? cfg : null;
    } catch (err) {
        return null;
    }
}

async function fetchPrivateSheets(cfg, gids) {
    // text/plain 屬於簡單請求，瀏覽器不會先送預檢；密碼放在內文，不放網址
    const res = await fetch(cfg.url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ key: cfg.key, gids: gids.map(String) })
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (data.error) throw new Error(data.error);
    return data.sheets || {};
}

async function fetchRows(gid) {
    const cfg = getPrivateSource();
    if (cfg) {
        const sheets = await fetchPrivateSheets(cfg, [gid]);
        if (!sheets[String(gid)]) throw new Error('not_found');
        return sheets[String(gid)];
    }
    return fetchCsv(gid);
}

function cacheKey(year) {
    return CACHE_KEY_PREFIX + (getPrivateSource() ? 'private_' : '') + year;
}

function describeError(err) {
    const msg = String((err && err.message) || err);
    if (msg.includes('unauthorized')) return '密碼不對';
    if (msg.includes('not_found')) return '試算表裡找不到這個分頁';
    if (msg.includes('Failed to fetch') || msg.includes('NetworkError') || msg.includes('HTTP')) return '網址不對或網路斷線';
    return '讀取失敗';
}

/* ---------- 私人連線設定 ---------- */

function syncConnectUI(errorText) {
    const btn = document.getElementById('connectBtn');
    const status = document.getElementById('connectStatus');
    const clearBtn = document.getElementById('connectClear');
    const cfg = getPrivateSource();
    if (btn) {
        btn.innerHTML = cfg ? '<i class="ri-lock-line"></i>' : '<i class="ri-lock-unlock-line"></i>';
        btn.title = cfg ? '私人連線：已連線' : '私人連線：未設定';
        btn.setAttribute('aria-label', btn.title);
    }
    if (clearBtn) clearBtn.hidden = !cfg;
    if (status) {
        status.className = `connect-status ${errorText ? 'is-error' : cfg ? 'is-on' : ''}`;
        status.textContent = errorText || (cfg ? '已連線私人試算表' : '目前讀取公開資料');
    }
}

function toggleConnectPanel(forceOpen) {
    const panel = document.getElementById('connectPanel');
    if (!panel) return;
    const open = forceOpen === undefined ? panel.hidden : forceOpen;
    panel.hidden = !open;
    if (open) {
        const cfg = getPrivateSource();
        const urlInput = document.getElementById('connectUrl');
        if (urlInput && cfg && !urlInput.value) urlInput.value = cfg.url;
        (urlInput && !urlInput.value ? urlInput : document.getElementById('connectKey'))?.focus();
    }
}

async function saveConnection(event) {
    event.preventDefault();
    const urlInput = document.getElementById('connectUrl');
    const keyInput = document.getElementById('connectKey');
    const saveBtn = document.getElementById('connectSave');
    const url = urlInput.value.trim();
    const key = keyInput.value.trim();

    if (!/^https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec$/.test(url)) {
        syncConnectUI('網址格式不對：應該是 https://script.google.com/macros/s/…/exec');
        return;
    }
    if (!key) {
        syncConnectUI('請輸入密碼');
        return;
    }

    saveBtn.disabled = true;
    saveBtn.textContent = '連線中…';
    try {
        await fetchPrivateSheets({ url, key }, [SETTINGS_GID]);
        localStorage.setItem(PRIVATE_SOURCE_KEY, JSON.stringify({ url, key }));
        keyInput.value = '';
        clearAllDataCache();
        syncConnectUI();
        toggleConnectPanel(false);
        boot(true);
    } catch (err) {
        syncConnectUI(`連不上：${describeError(err)}`);
    } finally {
        saveBtn.disabled = false;
        saveBtn.textContent = '連線';
    }
}

function clearConnection() {
    try {
        localStorage.removeItem(PRIVATE_SOURCE_KEY);
    } catch (err) {
        // 存不了就算了，下次重新整理仍會讀到舊設定
    }
    clearAllDataCache();
    syncConnectUI();
    toggleConnectPanel(false);
    boot(true);
}

function fetchCsv(gid) {
    return new Promise((resolve, reject) => {
        Papa.parse(`${BASE_URL}&gid=${gid}&t=${Date.now()}`, {
            download: true,
            complete: (results) => resolve(results.data || []),
            error: (err) => reject(err)
        });
    });
}

async function loadSettings() {
    try {
        const rows = await fetchRows(SETTINGS_GID);
        const headerIdx = rows.findIndex((r) => Array.isArray(r) && r.includes('年度') && r.includes('工作表編號'));
        if (headerIdx === -1) return;
        const header = rows[headerIdx];
        const col = (name) => header.findIndex((h) => String(h).includes(name));
        const yearCol = col('年度');
        const gidCol = col('工作表編號');
        const twGoalCol = col('台股');
        const usGoalCol = col('美股');

        const gids = {};
        const goals = {};
        rows.slice(headerIdx + 1).forEach((r) => {
            const year = String(r[yearCol] || '').trim();
            const gid = String(r[gidCol] || '').trim();
            if (!/^\d{4}$/.test(year) || !/^\d+$/.test(gid)) return;
            gids[year] = gid;
            goals[year] = {
                tw: twGoalCol !== -1 ? parseCurrency(r[twGoalCol]) : 0,
                us: usGoalCol !== -1 ? parseCurrency(r[usGoalCol]) : 0
            };
        });
        if (Object.keys(gids).length > 0) {
            SHEET_GIDS = gids;
            state.goals = goals;
        }
    } catch (err) {
        console.warn('讀取設定分頁失敗，使用預設年度:', err);
    }
}

async function loadLive() {
    try {
        const rows = await fetchRows(LIVE_GID);
        const headerIdx = rows.findIndex((r) => Array.isArray(r) && r.includes('名稱') && r.includes('股數'));
        if (headerIdx === -1) return;
        const header = rows[headerIdx];
        const idx = (name) => header.findIndex((h) => String(h).startsWith(name));
        const c = {
            name: idx('名稱'), market: idx('市場'), shares: idx('股數'), price: idx('現價'),
            orig: idx('市值（原幣）'), twd: idx('市值（台幣）')
        };

        let rate = 0;
        rows.slice(0, headerIdx).forEach((r) => {
            const k = r.findIndex((v) => String(v).includes('美元匯率'));
            if (k !== -1) rate = parseCurrency(r[k + 1]);
        });

        const holdings = [];
        for (const r of rows.slice(headerIdx + 1)) {
            const name = String(r[c.name] || '').trim();
            if (!name) break; // 持股表格到空白列為止
            const market = String(r[c.market] || '').includes('美') ? 'us' : 'tw';
            const price = parseCurrency(r[c.price]);
            holdings.push({
                name,
                market,
                shares: parseCurrency(r[c.shares]),
                price: price > 0 ? price : null,
                valueOrig: price > 0 ? parseCurrency(r[c.orig]) : null,
                valueTwd: price > 0 ? parseCurrency(r[c.twd]) : null
            });
        }
        liveData = { rate, holdings };
    } catch (err) {
        console.warn('讀取即時持股失敗，持股清單只顯示股數:', err);
    }
}

/**
 * 隱藏金額：只遮金額與股數，百分比照常顯示
 */
function initPrivacy() {
    try {
        state.privacy = localStorage.getItem(PRIVACY_KEY) === '1';
    } catch (err) {
        state.privacy = false;
    }
    syncPrivacyUI();
}

function togglePrivacy() {
    state.privacy = !state.privacy;
    try {
        localStorage.setItem(PRIVACY_KEY, state.privacy ? '1' : '0');
    } catch (err) {
        // 無痕模式等情況存不了，不影響本次使用
    }
    syncPrivacyUI();
    renderCurrentView(false);
    renderAnnualRealizedSummary();
}

function syncPrivacyUI() {
    const btn = document.getElementById('privacyBtn');
    if (!btn) return;
    btn.innerHTML = state.privacy ? '<i class="ri-eye-off-line"></i>' : '<i class="ri-eye-line"></i>';
    const label = state.privacy ? '顯示金額' : '隱藏金額';
    btn.title = label;
    btn.setAttribute('aria-label', label);
    btn.setAttribute('aria-pressed', String(state.privacy));
}

/**
 * 依據 SHEET_GIDS 動態產生年份選單（由新到舊）
 */
function initYearSelect(preferredYear) {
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
        state.year = years.includes(preferredYear) ? preferredYear : years[0];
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
    const privacyBtn = document.getElementById('privacyBtn');

    if (privacyBtn) {
        privacyBtn.addEventListener('click', togglePrivacy);
    }

    const yearTab = document.getElementById('trendTabYear');
    const allTab = document.getElementById('trendTabAll');
    if (yearTab) yearTab.addEventListener('click', () => setTrendTab('year'));
    if (allTab) allTab.addEventListener('click', () => setTrendTab('all'));

    const connectBtn = document.getElementById('connectBtn');
    const connectForm = document.getElementById('connectForm');
    const connectClear = document.getElementById('connectClear');
    const connectClose = document.getElementById('connectClose');
    if (connectBtn) connectBtn.addEventListener('click', () => toggleConnectPanel());
    if (connectForm) connectForm.addEventListener('submit', saveConnection);
    if (connectClear) connectClear.addEventListener('click', clearConnection);
    if (connectClose) connectClose.addEventListener('click', () => toggleConnectPanel(false));

    if (yearSelect) {
        yearSelect.addEventListener('change', (e) => {
            state.year = e.target.value;
            state.userPickedYear = true;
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
            boot(true);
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
    if (summaryTitle) summaryTitle.textContent = isUS ? '美股總現值（美金）' : '台股總現值';
    if (assetChartTitle) assetChartTitle.textContent = isUS ? '資產趨勢（美金）' : '資產趨勢';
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
        state.userPickedYear = true;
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
            const raw = sessionStorage.getItem(cacheKey(year));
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

    const fetchPromise = fetchRows(gid).then((rows) => {
        const now = Date.now();
        memoryCache.set(year, { rows, fetchedAt: now });
        try {
            sessionStorage.setItem(cacheKey(year), JSON.stringify({ rows, fetchedAt: now }));
        } catch (err) {
            console.warn('寫入 sessionStorage 失敗（可能超出容量）:', err);
        }
        return { rows, source: 'network', fetchedAt: now };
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
        setValue('totalAssetValue', '更新中', 'muted');
    }

    try {
        const { rows, source, fetchedAt } = await getYearRows(state.year, forceRefresh);
        // 若期間使用者已切換到其他年度/市場，捨棄過期回應
        if (reqId !== state.requestId) return;

        const isUS = state.market === 'us';
        const parsed = parseSheetForMarket(rows, isUS);
        const other = parseSheetForMarket(rows, !isUS);
        renderDashboard(parsed, isUS, other);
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
        console.error('讀取資料失敗:', err);
        clearUI();
        if (statusEl) statusEl.textContent = '讀取失敗';
        if (getPrivateSource()) {
            const reason = describeError(err);
            if (cacheStatusEl) cacheStatusEl.textContent = `私人連線：${reason}`;
            syncConnectUI(`連不上：${reason}`);
            toggleConnectPanel(true);
        } else if (cacheStatusEl) {
            cacheStatusEl.textContent = '請檢查網路連線';
        }
    }
}

/**
 * 渲染「各年度目前已實現報酬」卡片網格與累計總和
 */
function renderAnnualRealizedSummary() {
    const listEl = document.getElementById('annualRealizedGrid');
    const totalBadge = document.getElementById('allYearsRealizedTotal');
    if (!listEl || !totalBadge) return;

    const isUS = state.market === 'us';
    const formatter = isUS ? formatUSD : formatCurrency;

    let allYearsSum = 0;
    let loadedCount = 0;
    listEl.innerHTML = '';

    const thisYear = new Date().getFullYear();
    getSortedYears().forEach((year) => {
        // 還沒開始的年度、也還沒有資料時，不放進列表
        const mem = memoryCache.get(year);
        if (Number(year) > thisYear && (!mem || !parseSheetForMarket(mem.rows, isUS).hasData)) return;

        const row = document.createElement('button');
        row.type = 'button';
        row.className = `annual-row${year === state.year ? ' active' : ''}`;
        row.setAttribute('aria-pressed', String(year === state.year));

        const yearEl = document.createElement('span');
        yearEl.className = 'annual-year';
        yearEl.textContent = year;

        const detailEl = document.createElement('span');
        detailEl.className = 'annual-detail';

        const netEl = document.createElement('span');
        netEl.className = 'annual-net';

        const memEntry = memoryCache.get(year);
        if (!memEntry) {
            detailEl.textContent = '讀取中';
            netEl.textContent = '--';
            netEl.classList.add('muted');
        } else {
            const summary = parseSheetForMarket(memEntry.rows, isUS);
            const hasAny = summary.hasData || summary.realized !== 0 || summary.dividends !== 0;
            if (!hasAny) {
                detailEl.textContent = '尚無資料';
                netEl.textContent = '--';
                netEl.classList.add('muted');
            } else {
                allYearsSum += summary.netProfit;
                loadedCount++;
                detailEl.textContent = `已實現 ${formatter(summary.realized)} · 息 ${formatter(summary.dividends)}`;
                netEl.textContent = formatter(summary.netProfit);
                netEl.classList.add(toneOf(summary.netProfit));
            }
        }

        row.append(yearEl, detailEl, netEl);
        row.addEventListener('click', () => {
            if (state.year === year) return;
            state.year = year;
            state.userPickedYear = true;
            const yearSelect = document.getElementById('yearSelect');
            if (yearSelect) yearSelect.value = year;
            renderCurrentView(false);
        });
        listEl.appendChild(row);
    });

    renderLongTermChart();

    totalBadge.textContent = loadedCount > 0 ? `累計 ${formatter(allYearsSum)}` : '累計 --';
    totalBadge.className = `badge num ${loadedCount > 0 ? toneOf(allYearsSum) : ''}`;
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
        anomalies: [],
        anomalyMonths: [],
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

    // 4. 疑似填錯：某月與前後兩個月都差超過 50%（例：少打一位數）
    const anomalies = [];
    const checkSeries = (series, label) => {
        for (let k = 1; k < monthsWithData.length - 1; k++) {
            const prev = series[monthsWithData[k - 1]];
            const cur = series[monthsWithData[k]];
            const next = series[monthsWithData[k + 1]];
            if (prev > 0 && cur > 0 && next > 0
                && Math.abs(cur / prev - 1) > ANOMALY_THRESHOLD
                && Math.abs(cur / next - 1) > ANOMALY_THRESHOLD) {
                anomalies.push({ monthIdx: monthsWithData[k], label, value: cur });
            }
        }
    };
    checkSeries(value, '總現值');
    checkSeries(cost, '總付出成本');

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
        anomalies,
        anomalyMonths: monthsWithData.map((i) => anomalies.some((a) => a.monthIdx === i && a.label === '總現值')),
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
function renderDashboard(data, isUSPage, otherData) {
    clearUI();

    const formatter = isUSPage ? formatUSD : formatCurrency;
    setValue('totalAssetValue', data.hasData ? formatter(data.lastValidValue) : '尚無資料', data.hasData ? 'neutral' : 'muted');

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

    renderCombinedTotal(data, otherData, isUSPage);
    renderTotalAssets();
    renderWarnings(data.anomalies, formatter);
    renderGoal(data.netProfit, formatter, isUSPage);

    renderChart(data.labels, data.dataPoints, data.costPoints, isUSPage, data.anomalyMonths);
    renderDividendChart(data.dividendLabels, data.stockDividends, formatter, isUSPage, data.totalCost);
    renderHoldings(data.stocks, isUSPage, formatter);
}

/**
 * 台股＋美股合計（以台幣計，美金依即時匯率換算）
 */
function renderCombinedTotal(data, otherData, isUSPage) {
    const rateEl = document.getElementById('combinedRate');
    const rate = liveData && liveData.rate;
    const tw = isUSPage ? otherData : data;
    const us = isUSPage ? data : otherData;
    if (!rate || !tw || !us || !tw.hasData || !us.hasData) {
        setValue('combinedTotal', '--', 'muted');
        if (rateEl) rateEl.textContent = '需要即時持股資料';
        return;
    }
    const total = tw.lastValidValue + us.lastValidValue * rate;
    setValue('combinedTotal', formatCurrency(total), 'neutral');
    if (rateEl) rateEl.textContent = `台幣計 · 匯率 ${rate.toFixed(2)}`;
}

/**
 * 目前總資產：即時持股的台股＋美股市值（台幣計），和選哪個年度、哪個市場無關
 */
function renderTotalAssets() {
    const note = document.getElementById('totalAssetsNote');
    const twBar = document.getElementById('splitTw');
    const usBar = document.getElementById('splitUs');
    const twText = document.getElementById('splitTwText');
    const usText = document.getElementById('splitUsText');
    const priced = liveData ? liveData.holdings.filter((h) => h.shares > 0 && h.valueTwd) : [];

    if (priced.length === 0) {
        setValue('totalAssetsValue', '--', 'muted');
        if (note) note.textContent = '需要即時持股資料';
        if (twBar) twBar.style.width = '0';
        if (usBar) usBar.style.width = '0';
        if (twText) twText.textContent = '--';
        if (usText) usText.textContent = '--';
        return;
    }

    const twTwd = sum(priced.filter((h) => h.market === 'tw').map((h) => h.valueTwd));
    const usTwd = sum(priced.filter((h) => h.market === 'us').map((h) => h.valueTwd));
    const usUsd = sum(priced.filter((h) => h.market === 'us').map((h) => h.valueOrig || 0));
    const total = twTwd + usTwd;
    const twPct = total > 0 ? (twTwd / total) * 100 : 0;
    const usPct = total > 0 ? 100 - twPct : 0;

    setValue('totalAssetsValue', formatCurrency(total), 'neutral');
    if (note) note.textContent = liveData.rate ? `即時報價 · 匯率 ${liveData.rate.toFixed(2)}` : '即時報價';
    if (twBar) twBar.style.width = `${twPct}%`;
    if (usBar) usBar.style.width = `${usPct}%`;
    if (twText) twText.textContent = `${formatCurrency(twTwd)}（${twPct.toFixed(0)}%）`;
    // 和台幣並列時要標明幣別
    const usdText = formatUSD(usUsd);
    if (usText) usText.textContent = `${usdText.startsWith('US') ? usdText : `US${usdText}`}（${usPct.toFixed(0)}%）`;
}

function renderWarnings(anomalies, formatter) {
    const card = document.getElementById('dataWarning');
    const list = document.getElementById('dataWarningList');
    if (!card || !list) return;
    list.innerHTML = '';
    if (!anomalies || anomalies.length === 0) {
        card.hidden = true;
        return;
    }
    anomalies.forEach((a) => {
        const li = document.createElement('li');
        li.textContent = `${state.year} 年 ${MONTHS[a.monthIdx]}「${a.label}」${formatter(a.value)}，與前後月份差超過 ${ANOMALY_THRESHOLD * 100}%`;
        list.appendChild(li);
    });
    card.hidden = false;
}

function renderGoal(netProfit, formatter, isUSPage) {
    const block = document.getElementById('goalBlock');
    const fill = document.getElementById('goalFill');
    const text = document.getElementById('goalText');
    if (!block || !fill || !text) return;
    const goal = state.goals[state.year] && state.goals[state.year][isUSPage ? 'us' : 'tw'];
    if (!goal || goal <= 0) {
        block.hidden = true;
        return;
    }
    const pct = (netProfit / goal) * 100;
    fill.style.width = `${Math.max(0, Math.min(pct, 100))}%`;
    text.textContent = '';
    const goalAmount = document.createElement('span');
    goalAmount.className = 'num';
    goalAmount.textContent = formatter(goal);
    text.append('年度目標 ', goalAmount, ` · 已達成 ${pct.toFixed(1)}%`);
    block.hidden = false;
}

function toneOf(value) {
    if (value > 0) return 'gain';
    if (value < 0) return 'loss';
    return 'neutral';
}

function setValue(elementId, text, tone) {
    const el = document.getElementById(elementId);
    if (!el) return;
    el.classList.remove('gain', 'loss', 'neutral', 'muted');
    el.classList.add(tone);
    if ('flip' in el.dataset) {
        flipTo(el, text);
    } else {
        el.textContent = text;
    }
}

/**
 * 看板翻牌：只有和上一次不同的位數會翻上來，逐位錯開一點時間
 * （系統設定減少動態時，CSS 會把動畫縮成瞬間）
 */
function flipTo(el, text) {
    const prev = el.dataset.value || '';
    el.dataset.value = text;
    el.setAttribute('aria-label', text);
    if (prev === text) return;
    if (prev === '' || text === '--' || prev === '--') {
        el.textContent = text;
        return;
    }
    el.textContent = '';
    const offset = text.length - prev.length; // 右對齊比較，位數變動時也只翻變了的那幾位
    let order = 0;
    [...text].forEach((ch, i) => {
        const span = document.createElement('span');
        span.textContent = ch;
        span.setAttribute('aria-hidden', 'true');
        if (prev[i - offset] !== ch) {
            span.className = 'flip-char';
            span.style.setProperty('--i', String(order++));
        }
        el.appendChild(span);
    });
}

function formatAxisValue(value) {
    if (state.privacy) return '';
    const abs = Math.abs(value);
    if (abs >= 1000000) return `${(value / 1000000).toFixed(1)}M`;
    if (abs >= 1000) return `${(value / 1000).toFixed(0)}k`;
    return value;
}

const AXIS_TICK = { color: '#8f8d83', font: { size: 10, family: "'Martian Mono', monospace" } };
const GRID_COLOR = 'rgba(237, 235, 227, 0.07)';
const COST_COLOR = 'rgba(185, 182, 170, 0.7)';
const TOOLTIP_STYLE = {
    backgroundColor: '#0d0e0b',
    borderColor: '#2e2f29',
    borderWidth: 1,
    titleColor: '#ecd88c',
    bodyColor: '#edebe3',
    footerColor: '#b9b6aa',
    padding: 10,
    cornerRadius: 0
};

function seriesColor(alpha = 1) {
    const hex = getComputedStyle(document.body).getPropertyValue('--series').trim() || '#ecd88c';
    const n = parseInt(hex.slice(1), 16);
    return `rgba(${(n >> 16) & 255}, ${(n >> 8) & 255}, ${n & 255}, ${alpha})`;
}

/**
 * 股息月曆：每月一根總額長條，點擊／滑過時列出各檔明細
 */
function renderDividendChart(labels, stockDividends, formatter, isUSPage, totalCost) {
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
    if (badge) {
        // 殖利率 = 全年股息 ÷ 最新投入成本
        const yieldText = yearTotal > 0 && totalCost > 0 ? ` · 殖利率 ${((yearTotal / totalCost) * 100).toFixed(1)}%` : '';
        badge.textContent = yearTotal > 0 ? `全年 ${formatter(yearTotal)}${yieldText}` : '尚無配息';
    }

    // 沒有配息時不畫空座標軸，改顯示文字
    const container = ctx.parentElement;
    if (container) container.classList.toggle('is-empty', yearTotal === 0);
    if (yearTotal === 0) return;

    divChart = new Chart(ctx, {
        type: 'bar',
        data: {
            labels,
            datasets: [{
                label: '股息',
                data: monthlyTotals,
                backgroundColor: seriesColor(0.8),
                hoverBackgroundColor: seriesColor(1),
                borderRadius: 0,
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
                    ...TOOLTIP_STYLE,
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
                    display: (context) => !state.privacy && context.dataset.data[context.dataIndex] > 0,
                    color: '#b9b6aa',
                    anchor: 'end',
                    align: 'end',
                    offset: 2,
                    font: { size: 10, weight: '500', family: "'Martian Mono', monospace" },
                    formatter: (value) => (value >= 1000 ? `${(value / 1000).toFixed(value >= 10000 ? 0 : 1)}k` : Math.round(value))
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    grid: { color: GRID_COLOR },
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
function renderChart(labels, data, costData, isUSPage, anomalyMonths = []) {
    const canvas = document.getElementById('assetChart');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (myChart) myChart.destroy();

    const accent = seriesColor(1);

    const formatter = isUSPage ? formatUSD : formatCurrency;
    const hasCost = costData.some((v) => v !== null);

    const datasets = [{
        label: '總現值',
        data,
        borderColor: accent,
        backgroundColor: seriesColor(0.1),
        borderWidth: 2,
        pointBackgroundColor: anomalyMonths.map((bad) => (bad ? '#121310' : accent)),
        pointBorderColor: anomalyMonths.map((bad) => (bad ? '#ecd88c' : accent)),
        pointBorderWidth: anomalyMonths.map((bad) => (bad ? 2.5 : 0)),
        pointRadius: anomalyMonths.map((bad) => (bad ? 6 : 3)),
        fill: true,
        cubicInterpolationMode: 'monotone'
    }];

    if (hasCost) {
        datasets.push({
            label: '投入成本',
            data: costData,
            borderColor: COST_COLOR,
            borderDash: [5, 4],
            borderWidth: 1.5,
            pointRadius: 0,
            fill: false,
            cubicInterpolationMode: 'monotone',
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
                    labels: { color: '#8f8d83', boxWidth: 14, boxHeight: 2, padding: 14, font: { size: 11, family: "'Noto Sans TC', sans-serif" } }
                },
                datalabels: { display: false },
                tooltip: {
                    mode: 'index',
                    intersect: false,
                    ...TOOLTIP_STYLE,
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
                    grid: { color: GRID_COLOR },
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
    if (state.privacy) return `${MASK} 股`;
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
    if (state.privacy) return `$${MASK}`;
    return new Intl.NumberFormat('zh-TW', {
        style: 'currency',
        currency: 'TWD',
        maximumFractionDigits: 0
    }).format(num);
}

function formatUSD(num) {
    if (state.privacy) return `US$${MASK}`;
    return new Intl.NumberFormat('en-US', {
        style: 'currency',
        currency: 'USD',
        maximumFractionDigits: 2
    }).format(num);
}

// 持股配色：避開紅綠（留給漲跌），用看板上沉穩的幾個色
const PALETTE = ['#ecd88c', '#cfcbbe', '#6fa8a0', '#7f9cc4', '#b5785c', '#97a05e', '#9d84ad', '#77756d', '#c2b280', '#5f8f8a'];

function splitStockName(name) {
    const dashIdx = name.lastIndexOf('-');
    return dashIdx > 0
        ? { displayName: name.slice(0, dashIdx), code: name.slice(dashIdx + 1) }
        : { displayName: name, code: '' };
}

/**
 * 持股清單：最新年度且讀得到「即時持股」時顯示市值與佔比，否則只顯示股數
 */
function renderHoldings(stocks, isUSPage, formatter) {
    const header = document.getElementById('stockValueHeader');
    const wrap = document.getElementById('allocationWrap');
    const countBadge = document.getElementById('stockCountBadge');
    const body = document.getElementById('stockListBody');
    const market = isUSPage ? 'us' : 'tw';
    const isLatestYear = state.year === (latestDataYear() || getSortedYears()[0]);
    const items = liveData && isLatestYear
        ? liveData.holdings.filter((h) => h.market === market && h.shares > 0)
        : [];

    if (items.length === 0) {
        if (header) header.textContent = '持有股數';
        if (wrap) wrap.hidden = true;
        renderStockList(stocks);
        return;
    }

    const valueOf = (h) => (isUSPage ? h.valueOrig : h.valueTwd);
    items.sort((a, b) => (valueOf(b) || 0) - (valueOf(a) || 0));
    const total = sum(items.map((h) => valueOf(h) || 0));

    if (header) header.textContent = '即時市值';
    if (countBadge) countBadge.textContent = `${items.length} 檔 · 即時報價`;
    body.innerHTML = '';

    items.forEach((h, i) => {
        const { displayName, code } = splitStockName(h.name);
        const value = valueOf(h);
        const pct = value && total > 0 ? (value / total) * 100 : null;
        const color = PALETTE[i % PALETTE.length];

        const tr = document.createElement('tr');

        const nameTd = document.createElement('td');
        const nameRow = document.createElement('div');
        nameRow.className = 'stock-name-row';
        const dot = document.createElement('span');
        dot.className = 'legend-dot';
        dot.style.background = color;
        const nameSpan = document.createElement('span');
        nameSpan.textContent = displayName;
        nameRow.append(dot, nameSpan);
        if (code) {
            const codeSpan = document.createElement('span');
            codeSpan.className = 'stock-code';
            codeSpan.textContent = code;
            nameRow.appendChild(codeSpan);
        }
        const sharesLine = document.createElement('div');
        sharesLine.className = 'stock-sub';
        sharesLine.textContent = h.price
            ? `${formatShares(h.shares)} × ${state.privacy ? MASK : h.price.toLocaleString('zh-TW')}`
            : formatShares(h.shares);
        nameTd.append(nameRow, sharesLine);

        const valTd = document.createElement('td');
        valTd.className = 'text-right';
        const valDiv = document.createElement('div');
        valDiv.className = 'asset-value';
        valDiv.textContent = value ? formatter(value) : '無報價';
        valTd.appendChild(valDiv);
        if (pct !== null) {
            const shareRow = document.createElement('div');
            shareRow.className = 'stock-share-row';
            const pctSpan = document.createElement('span');
            pctSpan.className = 'share-pct';
            pctSpan.textContent = `${pct.toFixed(1)}%`;
            shareRow.appendChild(pctSpan);
            valTd.appendChild(shareRow);
        }

        tr.append(nameTd, valTd);
        body.appendChild(tr);
    });

    // 資產配置：一條分段橫條，顏色對應清單左邊的方塊
    const bar = document.getElementById('allocationBar');
    const totalEl = document.getElementById('allocationTotal');
    const priced = items.filter((h) => valueOf(h));
    if (!wrap || !bar || priced.length === 0) return;
    wrap.hidden = false;
    if (totalEl) totalEl.textContent = formatter(total);
    bar.innerHTML = '';
    priced.forEach((h) => {
        const seg = document.createElement('span');
        seg.style.width = `${(valueOf(h) / total) * 100}%`;
        seg.style.background = PALETTE[items.indexOf(h) % PALETTE.length];
        seg.title = `${splitStockName(h.name).displayName} ${((valueOf(h) / total) * 100).toFixed(1)}%`;
        bar.appendChild(seg);
    });
    bar.setAttribute('aria-label', `持股配置：${priced.map((h) => `${splitStockName(h.name).displayName} ${((valueOf(h) / total) * 100).toFixed(1)}%`).join('、')}`);
}

/**
 * 歷年資產趨勢：把所有已載入年度的月資料接成一條線
 */
function renderLongTermChart() {
    const card = document.getElementById('longTermCard');
    const canvas = document.getElementById('longTermChart');
    if (!card || !canvas) return;

    const isUS = state.market === 'us';
    const labels = [];
    const values = [];
    const costs = [];
    let yearsWithData = 0;

    [...getSortedYears()].reverse().forEach((year) => {
        const mem = memoryCache.get(year);
        if (!mem) return;
        const d = parseSheetForMarket(mem.rows, isUS);
        if (!d.hasData) return;
        yearsWithData++;
        d.labels.forEach((label, i) => {
            labels.push(`${year.slice(2)}/${label.replace('月', '')}`);
            values.push(d.dataPoints[i]);
            costs.push(d.costPoints[i]);
        });
    });

    if (longTermChart) {
        longTermChart.destroy();
        longTermChart = null;
    }
    const allTab = document.getElementById('trendTabAll');
    if (allTab) allTab.hidden = yearsWithData < 2;
    if (yearsWithData < 2) {
        if (state.trendTab === 'all') setTrendTab('year');
        return;
    }

    const accent = seriesColor(1);
    const formatter = isUS ? formatUSD : formatCurrency;
    longTermChart = new Chart(canvas, {
        type: 'line',
        data: {
            labels,
            datasets: [
                {
                    label: '總現值',
                    data: values,
                    borderColor: accent,
                    backgroundColor: seriesColor(0.1),
                    borderWidth: 2,
                    pointRadius: 0,
                    pointHoverRadius: 4,
                    fill: true,
                    tension: 0.3
                },
                {
                    label: '投入成本',
                    data: costs,
                    borderColor: COST_COLOR,
                    borderDash: [5, 4],
                    borderWidth: 1.5,
                    pointRadius: 0,
                    fill: false,
                    cubicInterpolationMode: 'monotone',
                    spanGaps: true
                }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'bottom',
                    labels: { color: '#8f8d83', boxWidth: 14, boxHeight: 2, padding: 14, font: { size: 11, family: "'Noto Sans TC', sans-serif" } }
                },
                datalabels: { display: false },
                tooltip: {
                    mode: 'index',
                    intersect: false,
                    ...TOOLTIP_STYLE,
                    callbacks: {
                        title: (items) => `20${items[0].label.replace('/', ' 年 ')} 月`,
                        label: (context) => `${context.dataset.label}  ${formatter(context.parsed.y)}`
                    }
                }
            },
            scales: {
                x: {
                    grid: { display: false },
                    ticks: { ...AXIS_TICK, autoSkip: true, maxTicksLimit: 8, maxRotation: 0 }
                },
                y: {
                    grid: { color: GRID_COLOR },
                    ticks: { ...AXIS_TICK, maxTicksLimit: 5, callback: formatAxisValue }
                }
            },
            interaction: { mode: 'index', intersect: false }
        }
    });
}
