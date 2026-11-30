---
version: 1
slug: "index-html"
primary_target: "index.html"
related_targets: []
---

# 資產統計首頁（index.html）

Mode: Operate。單一使用者，月底記完帳後檢查。

- 任務：幾秒內知道今年實際賺多少、離目標多遠、這個月變化；發現填錯。
- 成功：第一個畫面不用捲就看到重點。
- 失敗：太花俏。
- 限制：紅漲綠跌；台股／美股分開；私人資料不可出現在公開檔案。

## Direction contract

THESIS: 今年的成績是看板上最大的一格數字。拒絕「一張張圓角玻璃卡片平均排列」的儀表板預設。

OWN-WORLD: 號子行情看板。暖黑石墨底、1px 格線把版面切成看板格、粉筆白數字、鵝黃色標籤；紅漲綠跌只用在有漲跌的數字。數字用等寬看板字，中文用 Noto Sans TC。沒有玻璃、沒有漸層、沒有圓角卡片。

STORY: 打開先看到今年賺多少與目標進度，接著看總現值與本月變化、未實現損益；往下看趨勢、股息、持股與各年度比較。有疑似填錯時，看板下方亮鵝黃色提示。

FIRST VIEWPORT: 頂部列：標題、年度選單、台股／美股切換、四個圖示按鈕。下面是一整塊看板：手機上最上面一整列是「目前總資產」（即時，台股＋美股，雙色比例條），下一格滿寬放「實際總賺賠」大數字＋目標進度細條＋已實現／股息；下方 2×2 格放總現值（含較上月）、未實現損益、投入成本、台美合計。375×812 不捲動即全部可見。桌機上看板橫跨全寬，大格佔兩欄。

FORM: 號子行情看板，grounded list 第 7 名（抽籤指定）。seed:39ca988009a3a08f。簽名動作：切換年度、市場或重新整理時，看板數字逐位翻牌到新值（約 400ms，減少動態時直接顯示）。

FINISH: unreviewed and undocumented is unfinished; this build ends with the finish review, the verdict, DESIGN.md, and every shipping raster carrying its provenance
