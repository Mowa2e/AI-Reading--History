/**
 * 設定您的 Google API 憑證與試算表資訊
 * ⚠️ 注意：請將下面的值替換為您真實的 Client ID 以及 Spreadsheet ID。
 */
const CLIENT_ID = '1097837073531-mm3eg5jdroq1n53dhfv1mji28c0tspon.apps.googleusercontent.com';
const SPREADSHEET_ID = '1_rj-prib5HzoA71YEo0NOebDwymhjN0ZjOMkEqlodzA';
const RANGE = 'Books!A:D'; // 抓取 "Books" 工作表的 A 到 D 欄 (預期為：讀者, 日期, 書名, 作者)

// 應用程式狀態管理
const appState = {
    records: [],           // 存放從試算表拉回來的原始紀錄
    allReaders: new Set(), // 存放所有不重複的讀者名單
    selectedReaders: new Set(), // 使用者目前勾選的讀者
    searchKeyword: '',     // 使用者輸入的搜尋關鍵字
    forceShowAll: false    // 是否強制顯示所有選擇結果 (針對「顯示所有書籍」按鈕)
};

// 全域的 Token Client 變數
let tokenClient;

/**
 * 網頁載入後，初始化 GSI 與 GAPI
 */
window.onload = function () {
    // 預先載入 GAPI Client
    gapi.load('client', () => {
        console.log("GAPI client library loaded.");
    });

    // 初始化 Token Client (Google Identity Services)
    tokenClient = google.accounts.oauth2.initTokenClient({
        client_id: CLIENT_ID,
        scope: 'https://www.googleapis.com/auth/spreadsheets.readonly',
        callback: (tokenResponse) => {
            if (tokenResponse && tokenResponse.access_token) {
                // 成功取得 Token，開始初始化 GAPI 客戶端並撈取資料
                initGapiClient();
            }
        },
    });

    // 綁定搜尋輸入框的監聽事件 (即時過濾)
    const searchInput = document.getElementById('search-input');
    const btnClearInput = document.getElementById('btn-clear-input');

    if (searchInput) {
        searchInput.addEventListener('input', (e) => {
            appState.searchKeyword = e.target.value.trim().toLowerCase();
            // 當開始輸入文字時，確保取消強制顯示所有的狀態
            appState.forceShowAll = false; 
            
            // 根據輸入內容決定是否顯示清空按鈕
            if (btnClearInput) {
                btnClearInput.style.display = appState.searchKeyword.length > 0 ? 'block' : 'none';
            }
            
            renderRecords();
        });
    }

    // 綁定「清除輸入框」內部小叉叉按鈕
    if (btnClearInput) {
        btnClearInput.addEventListener('click', () => {
            if (searchInput) searchInput.value = '';
            appState.searchKeyword = '';
            btnClearInput.style.display = 'none';
            renderRecords();
        });
    }

    // 綁定「清除搜尋/返回統計」大按鈕
    const btnBackStats = document.getElementById('btn-back-stats');
    if (btnBackStats) {
        btnBackStats.addEventListener('click', () => {
            if (searchInput) searchInput.value = '';
            appState.searchKeyword = '';
            appState.forceShowAll = false;
            if (btnClearInput) btnClearInput.style.display = 'none';
            renderRecords();
        });
    }

    // 綁定「顯示所有書籍」按鈕
    const btnShowAll = document.getElementById('btn-show-all');
    if (btnShowAll) {
        btnShowAll.addEventListener('click', () => {
            appState.forceShowAll = true;
            renderRecords();
        });
    }
};

/**
 * 當使用者點擊「Google 授權登入」時觸發
 */
function handleAuthClick() {
    try {
        // 確認 GAPI Client 已經載入，並檢查是否有 Token
        const hasToken = gapi.client && gapi.client.getToken && gapi.client.getToken() !== null;
        
        if (!hasToken) {
            // 要求使用者登入並授權
            tokenClient.requestAccessToken({ prompt: 'consent' });
        } else {
            // 若已經有 Token，直接跳過授權重新請求一次
            tokenClient.requestAccessToken({ prompt: '' });
        }
    } catch (err) {
        console.error("登入初始化錯誤，可能 API 尚未載入完成: ", err);
        tokenClient.requestAccessToken({ prompt: 'consent' });
    }
}

/**
 * （選用）當使用者點擊「登出系統」時觸發
 */
function handleSignoutClick() {
    if (gapi.client && gapi.client.getToken) {
        const token = gapi.client.getToken();
        if (token !== null) {
            google.accounts.oauth2.revoke(token.access_token, () => {
                gapi.client.setToken('');
                
                // 切換畫面 UI 回未登入狀態
                document.getElementById('auth-section').style.display = 'block';
                document.getElementById('main-content').style.display = 'none';
                document.getElementById('authorize_button').style.display = 'inline-flex';
                document.getElementById('signout_button').style.display = 'none';
                
                // 清空狀態
                appState.records = [];
                document.getElementById('results-container').innerHTML = '';
                document.getElementById('readers-checkboxes').innerHTML = '';
            });
            return;
        }
    }
}

/**
 * 初始化 Google API Client Library，並載入 Sheets 的 Discovery Docs
 */
function initGapiClient() {
    showStatus('載入 Google API 設定中...');
    
    // 確保這裡的 gapi.client 是存在的
    if (!gapi.client) {
        gapi.load('client', doInitClient);
    } else {
        doInitClient();
    }
    
    function doInitClient() {
        gapi.client.init({
            discoveryDocs: ["https://sheets.googleapis.com/$discovery/rest?version=v4"],
        }).then(() => {
            // API 載入成功，切換 UI 顯示狀態
            document.getElementById('auth-section').style.display = 'none';
            document.getElementById('main-content').style.display = 'block';
            document.getElementById('authorize_button').style.display = 'none';
            document.getElementById('signout_button').style.display = 'inline-flex';

            // 開始抓資料
            fetchSpreadsheetData();
        }).catch(error => {
            console.error('GAPI 初始化失敗', error);
            showStatus('初始化失敗，請檢查主控台資訊。');
        });
    }
}

/**
 * 透過 Google Sheets API 抓取試算表內容
 */
function fetchSpreadsheetData() {
    showStatus('正在讀取試算表紀錄...');
    gapi.client.sheets.spreadsheets.values.get({
        spreadsheetId: SPREADSHEET_ID,
        range: RANGE,
    }).then((response) => {
        const result = response.result;
        if (result.values && result.values.length > 0) {
            processData(result.values); // 處理傳回的二維陣列
            hideStatus();
        } else {
            showStatus('無法找到資料，請確認試算表是否有內容。');
        }
    }).catch(err => {
        console.error('抓取資料時發生錯誤', err);
        showStatus('讀取資料失敗，請確認 Spreadsheet ID 與授權是否正確。');
    });
}

/**
 * 處理抓下來的原始資料：跳過標題列、格式化為物件陣列，並提取讀者清單
 */
function processData(values) {
    appState.records = [];
    appState.allReaders.clear();
    appState.selectedReaders.clear();

    // 假設 values[0] 是標題列 (讀者, 日期, 書名, 作者)
    // 從索引 1 開始抓真實數值 (若您沒有標題列，請改從 0 開始)
    for (let i = 1; i < values.length; i++) {
        const row = values[i];
        // 確保列內資料充足（避免空白列導致報錯）
        if (row.length === 0) continue;

        const record = {
            reader: row[0] || '未具名',
            date: row[1] || '---',
            title: row[2] || '無書名',
            author: row[3] || '無作者'
        };

        appState.records.push(record);
        appState.allReaders.add(record.reader); // 蒐集所有出現過的單獨讀者以便動態產生 Checkbox
    }

    renderReaderCheckboxes(); // 在畫面上產生複選框
    renderStatistics();       // 計算並渲染統計畫面
    renderRecords();          // 渲染清單
}

/**
 * 計算各個讀者的閱讀統計 (本月/上月, 本年度/去年度)
 */
function calculateStatistics() {
    const now = new Date();
    const currentYear = now.getFullYear();
    const currentMonth = now.getMonth(); // 0-11
    
    let lastMonth = currentMonth - 1;
    let lastMonthYear = currentYear;
    if (lastMonth < 0) {
        lastMonth = 11;
        lastMonthYear = currentYear - 1;
    }
    const lastYear = currentYear - 1;

    // 初始化統計物件
    const stats = {};
    appState.allReaders.forEach(reader => {
        stats[reader] = {
            thisMonth: 0,
            lastMonth: 0,
            thisYear: 0,
            lastYear: 0,
            total: 0
        };
    });

    appState.records.forEach(record => {
        if (!record.date || record.date === '---') return;
        
        // 假設日期為 YYYY-MM-DD
        const parts = record.date.split('-');
        if (parts.length >= 2) {
            const y = parseInt(parts[0], 10);
            const m = parseInt(parts[1], 10) - 1; // 轉為 0-11 對齊 Date 物件
            const r = record.reader;
            
            if(!stats[r]) return; // 防呆

            stats[r].total++;

            if (y === currentYear) {
                stats[r].thisYear++;
                if (m === currentMonth) {
                    stats[r].thisMonth++;
                }
            } else if (y === lastYear) {
                stats[r].lastYear++;
            }

            // 特殊檢查：如果這筆紀錄的年月剛好等於上個月的年月
            if (y === lastMonthYear && m === lastMonth) {
                stats[r].lastMonth++;
            }
        }
    });

    return stats;
}

/**
 * 將統計結果繪製為卡片
 */
function renderStatistics() {
    const statsSection = document.getElementById('stats-section');
    if (!statsSection) return;

    // 判斷是否需要摺疊：如果目前在「顯示全部」或是「有搜尋文字」，則隱藏統計
    const shouldShowData = appState.searchKeyword.length > 0 || appState.forceShowAll;
    if (shouldShowData) {
        statsSection.style.display = 'none';
        return;
    } else {
        // 如果有讀者才顯示
        if (appState.allReaders.size > 0) {
            statsSection.style.display = 'flex';
        } else {
            statsSection.style.display = 'none';
        }
    }

    const container = document.getElementById('stats-grid');
    if(!container) return;
    container.innerHTML = '';

    const stats = calculateStatistics();
    const readers = Array.from(appState.allReaders).sort();
    
    readers.forEach((reader, index) => {
        const s = stats[reader];
        
        // 1. 本月增幅計算
        const monthDiff = s.thisMonth - s.lastMonth;
        let monthTrendStr = monthDiff >= 0 ? `+${monthDiff}` : `${monthDiff}`;
        let monthTrendClass = monthDiff > 0 ? 'trend-up' : (monthDiff < 0 ? 'trend-down' : 'trend-neutral');
        
        if (s.lastMonth > 0) {
            const pct = Math.round((monthDiff / s.lastMonth) * 100);
            monthTrendStr += monthDiff >= 0 ? ` (+${pct}%)` : ` (${pct}%)`;
        } else if (monthDiff > 0) {
            monthTrendStr += ` (新高)`; // 無基數但有成長時的視覺回饋
        } else if (monthDiff === 0) {
            monthTrendStr = `持平`;
        }

        // 2. 今年增幅計算
        const yearDiff = s.thisYear - s.lastYear;
        let yearTrendStr = yearDiff >= 0 ? `+${yearDiff}` : `${yearDiff}`;
        let yearTrendClass = yearDiff > 0 ? 'trend-up' : (yearDiff < 0 ? 'trend-down' : 'trend-neutral');
        
        if (s.lastYear > 0) {
            const pct = Math.round((yearDiff / s.lastYear) * 100);
            yearTrendStr += yearDiff >= 0 ? ` (+${pct}%)` : ` (${pct}%)`;
        } else if (yearDiff > 0) {
            yearTrendStr += ` (新高)`;
        } else if (yearDiff === 0) {
            yearTrendStr = `持平`;
        }

        const card = document.createElement('div');
        card.className = 'stat-card fade-in';
        card.style.animationDelay = `${index * 0.1}s`;
        
        card.innerHTML = `
            <div class="stat-header">
                <span class="stat-reader">${reader}</span>
                <span class="badge reader-badge" style="background:#a59587;">總累積: ${s.total} 本</span>
            </div>
            <div class="stat-row">
                <span class="stat-label">
                    <span class="text-this-period">本月 <b>${s.thisMonth}</b></span> / 
                    <span class="text-last-period">上月 ${s.lastMonth}</span> 本
                </span>
                <span class="stat-trend ${monthTrendClass}">${monthTrendStr}</span>
            </div>
            <div class="stat-row">
                <span class="stat-label">
                    <span class="text-this-period">今年 <b>${s.thisYear}</b></span> / 
                    <span class="text-last-period">去年 ${s.lastYear}</span> 本
                </span>
                <span class="stat-trend ${yearTrendClass}">${yearTrendStr}</span>
            </div>
        `;
        
        container.appendChild(card);
    });
}

/**
 * 動態在 UI 上產生所有的「讀者」複選框
 */
function renderReaderCheckboxes() {
    const container = document.getElementById('readers-checkboxes');
    container.innerHTML = '';

    // 將 Set 轉為 Array，並可視需求做個排序
    const readersArray = Array.from(appState.allReaders).sort();

    readersArray.forEach((reader, index) => {
        // 建立外層 <label>
        const label = document.createElement('label');
        label.className = 'checkbox-label';
        // 利用 CSS animation 延遲，讓 checkbox 產生漸次出現的視覺效果
        label.style.animationDelay = `${index * 0.05}s`;

        // 建立內層 <input type="checkbox">
        const checkbox = document.createElement('input');
        checkbox.type = 'checkbox';
        checkbox.value = reader;

        // 當使用者勾選/取消時更動 State 並重新繪製畫面
        checkbox.addEventListener('change', (e) => {
            if (e.target.checked) {
                appState.selectedReaders.add(reader);
            } else {
                appState.selectedReaders.delete(reader);
            }
            renderRecords(); // 重新過濾並渲染
        });

        label.appendChild(checkbox);
        label.appendChild(document.createTextNode(reader));
        container.appendChild(label);
    });
}

/**
 * 將應用程式當前的狀態 (輸入關鍵字、已選擇的讀者) 套用於紀錄，過濾後印出卡片
 */
function renderRecords() {
    const container = document.getElementById('results-container');
    container.innerHTML = ''; // 清空原本內容

    // 重新呼叫統計層：藉以決定其是否應該因 SearchKeyword 等條件而被收起 (摺疊)
    renderStatistics();

    // 判斷是否需要顯示資料：(有輸入關鍵字) 或 (點擊了顯示所有書籍) 才顯示
    const shouldShowData = appState.searchKeyword.length > 0 || appState.forceShowAll;
    
    // 同步更新「清除搜尋/返回統計」按鈕
    const btnBackStats = document.getElementById('btn-back-stats');
    if (btnBackStats) {
        btnBackStats.style.display = shouldShowData ? 'inline-flex' : 'none';
    }

    if (!shouldShowData) {
        container.innerHTML = '<div class="status-message visible">請輸入書名關鍵字，或點擊上方「顯示所有書籍」來查看資料。</div>';
        return;
    }

    // 第一階段：過濾資料
    const filteredRecords = appState.records.filter(record => {
        // 1. 書名模糊搜尋檢核
        const matchKeyword = appState.searchKeyword === '' || record.title.toLowerCase().includes(appState.searchKeyword);

        // 2. 讀者勾選檢核 (若沒勾選任何讀者，視為**全選**顯示全部)
        let matchReader = true;
        if (appState.selectedReaders.size > 0) {
            matchReader = appState.selectedReaders.has(record.reader);
        }

        return matchKeyword && matchReader;
    });

    // 檢查是否有結果
    if (filteredRecords.length === 0) {
        container.innerHTML = '<div class="status-message visible">找不到符合條件的紀錄... 😅</div>';
        return;
    }

    // 第二階段：將資料轉為 Table DOM
    // 增加共 N 筆提示
    const countDiv = document.createElement('div');
    countDiv.className = 'results-count';
    countDiv.textContent = `共有 ${filteredRecords.length} 筆紀錄`;
    container.appendChild(countDiv);

    // 建立表格外框與標題
    const tableWrapper = document.createElement('div');
    tableWrapper.className = 'table-wrapper';

    const table = document.createElement('table');
    table.className = 'records-table';
    
    const thead = document.createElement('thead');
    thead.innerHTML = `
        <tr>
            <th>讀者</th>
            <th>日期</th>
            <th>書名</th>
            <th>作者</th>
        </tr>
    `;
    
    const tbody = document.createElement('tbody');

    filteredRecords.forEach((record, index) => {
        const tr = document.createElement('tr');
        tr.style.animationDelay = `${index * 0.03}s`; // 套用動畫延遲效果

        // 讀者欄位 (加上 badge 樣式以保有一致性視覺)
        const tdReader = document.createElement('td');
        const badge = document.createElement('span');
        badge.className = 'badge reader-badge';
        badge.textContent = record.reader;
        tdReader.appendChild(badge);

        // 日期欄位
        const tdDate = document.createElement('td');
        tdDate.textContent = record.date;

        // 書名欄位
        const tdTitle = document.createElement('td');
        tdTitle.textContent = record.title;

        // 作者欄位
        const tdAuthor = document.createElement('td');
        tdAuthor.textContent = record.author;

        tr.appendChild(tdReader);
        tr.appendChild(tdDate);
        tr.appendChild(tdTitle);
        tr.appendChild(tdAuthor);

        tbody.appendChild(tr);
    });

    table.appendChild(thead);
    table.appendChild(tbody);
    tableWrapper.appendChild(table);
    container.appendChild(tableWrapper);
}

/** 
 * 輔助函數：顯示與隱藏讀取中的狀態文字
 */
function showStatus(text) {
    const msg = document.getElementById('status-message');
    msg.textContent = text;
    msg.classList.add('visible');
}

function hideStatus() {
    const msg = document.getElementById('status-message');
    msg.classList.remove('visible');
}
