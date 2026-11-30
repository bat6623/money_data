---
name: 資產統計看板
description: 號子行情看板語言的個人台股／美股資產總覽
colors:
  glass-bg: "rgba(255, 255, 255, 0.045)"
  glass-bg-strong: "rgba(255, 255, 255, 0.07)"
  glass-active: "rgba(255, 255, 255, 0.1)"
  glass-border: "rgba(255, 255, 255, 0.09)"
  glass-highlight: "rgba(255, 255, 255, 0.07)"
  ink-0: "#0d0e0b"
  ink-1: "#121310"
  ink-2: "#191a16"
  ink-3: "#22231e"
  ink-4: "#2e2f29"
  ink-5: "#44453d"
  ink-6: "#8f8d83"
  ink-7: "#b9b6aa"
  chalk: "#edebe3"
  goose: "#ecd88c"
  goose-dim: "rgba(236, 216, 140, 0.14)"
  goose-bright: "#f4e4a8"
  goose-deep: "#d6c06f"
  up: "#ef5350"
  up-dim: "rgba(239, 83, 80, 0.12)"
  down: "#3dae6f"
  down-dim: "rgba(61, 174, 111, 0.12)"
  series-us: "#8fb0d6"
  chart-grid: "rgba(237, 235, 227, 0.07)"
  chart-cost: "rgba(185, 182, 170, 0.7)"
typography:
  hero-figure:
    fontFamily: "'Martian Mono', 'SFMono-Regular', ui-monospace, monospace"
    fontSize: "clamp(2.1rem, 11vw, 3.4rem)"
    fontWeight: 500
    lineHeight: 1.05
    letterSpacing: "-0.02em"
    fontFeature: "tnum"
  cell-figure:
    fontFamily: "'Martian Mono', 'SFMono-Regular', ui-monospace, monospace"
    fontSize: "clamp(0.98rem, 4.6vw, 1.3rem)"
    fontWeight: 500
    lineHeight: 1.2
    letterSpacing: "-0.02em"
    fontFeature: "tnum"
  headline:
    fontFamily: "'Noto Sans TC', 'PingFang TC', 'Microsoft JhengHei', sans-serif"
    fontSize: "1.25rem"
    fontWeight: 700
    letterSpacing: "0.02em"
  title:
    fontFamily: "'Noto Sans TC', 'PingFang TC', 'Microsoft JhengHei', sans-serif"
    fontSize: "0.9rem"
    fontWeight: 700
    letterSpacing: "0.02em"
  body:
    fontFamily: "'Noto Sans TC', 'PingFang TC', 'Microsoft JhengHei', sans-serif"
    fontSize: "0.86rem"
    fontWeight: 400
    lineHeight: 1.5
  label:
    fontFamily: "'Noto Sans TC', 'PingFang TC', 'Microsoft JhengHei', sans-serif"
    fontSize: "0.76rem"
    fontWeight: 500
    letterSpacing: "0.04em"
  caption:
    fontFamily: "'Noto Sans TC', 'PingFang TC', 'Microsoft JhengHei', sans-serif"
    fontSize: "0.72rem"
    fontWeight: 400
  total-figure:
    fontFamily: "'Martian Mono', 'SFMono-Regular', ui-monospace, monospace"
    fontSize: "1.75rem"
    fontWeight: 500
    lineHeight: 1.1
  hero-figure-tablet:
    fontFamily: "'Martian Mono', 'SFMono-Regular', ui-monospace, monospace"
    fontSize: "3rem"
    fontWeight: 500
    lineHeight: 1.05
  hero-figure-desktop:
    fontFamily: "'Martian Mono', 'SFMono-Regular', ui-monospace, monospace"
    fontSize: "3.4rem"
    fontWeight: 500
    lineHeight: 1.05
  cell-figure-tablet:
    fontFamily: "'Martian Mono', 'SFMono-Regular', ui-monospace, monospace"
    fontSize: "1.1rem"
    fontWeight: 500
    lineHeight: 1.2
  cell-figure-desktop:
    fontFamily: "'Martian Mono', 'SFMono-Regular', ui-monospace, monospace"
    fontSize: "1.35rem"
    fontWeight: 500
    lineHeight: 1.2
  headline-desktop:
    fontFamily: "'Noto Sans TC', 'PingFang TC', 'Microsoft JhengHei', sans-serif"
    fontSize: "1.35rem"
    fontWeight: 700
rounded:
  none: "0px"
  bar: "2px"
  chip: "3px"
  pill: "7px"
  control: "10px"
  card: "18px"
spacing:
  rule: "1px"
  gap: "12px"
  board-gap: "10px"
  cell: "14px 16px 16px"
  panel: "16px"
  gutter-mobile: "16px"
  gutter-tablet: "24px"
components:
  board-cell:
    backgroundColor: "{colors.glass-bg}"
    textColor: "{colors.chalk}"
    rounded: "{rounded.card}"
    padding: "14px 16px 16px"
  cell-label:
    textColor: "{colors.goose}"
    typography: "{typography.label}"
  button-primary:
    backgroundColor: "{colors.goose}"
    textColor: "{colors.ink-0}"
    rounded: "{rounded.control}"
    padding: "8px 20px"
    height: "40px"
  button-primary-hover:
    backgroundColor: "{colors.goose-bright}"
  button-primary-active:
    backgroundColor: "{colors.goose-deep}"
  button-primary-disabled:
    backgroundColor: "{colors.ink-5}"
    textColor: "{colors.ink-7}"
  button-ghost:
    backgroundColor: "transparent"
    textColor: "{colors.chalk}"
    rounded: "{rounded.control}"
    padding: "8px 16px"
    height: "40px"
  button-ghost-hover:
    backgroundColor: "{colors.ink-3}"
  icon-button:
    backgroundColor: "transparent"
    textColor: "{colors.ink-7}"
    rounded: "{rounded.control}"
    size: "40px"
  icon-button-pressed:
    textColor: "{colors.goose}"
  segment:
    backgroundColor: "transparent"
    textColor: "{colors.ink-6}"
    padding: "6px 16px"
    height: "34px"
  segment-active:
    backgroundColor: "{colors.ink-3}"
    textColor: "{colors.goose}"
  input:
    backgroundColor: "{colors.ink-1}"
    textColor: "{colors.chalk}"
    rounded: "{rounded.control}"
    padding: "8px 12px"
    height: "42px"
  trend-chip-up:
    backgroundColor: "{colors.up-dim}"
    textColor: "{colors.up}"
    rounded: "{rounded.chip}"
    padding: "1px 6px"
  trend-chip-down:
    backgroundColor: "{colors.down-dim}"
    textColor: "{colors.down}"
    rounded: "{rounded.chip}"
    padding: "1px 6px"
  warning:
    backgroundColor: "{colors.goose-dim}"
    textColor: "{colors.chalk}"
    rounded: "{rounded.card}"
    padding: "12px 16px"
---

# Design System: 資產統計看板

## Overview

**Creative North Star: "號子行情看板"**

整個畫面是一面台灣券商號子裡的行情看板，做成深色毛玻璃：暖黑石墨底上有幾片淡淡的鵝黃與鋼藍光暈，每一格是半透明毛玻璃卡片，數字用粉筆白的等寬看板字，標籤用鵝黃色。今年實際賺多少是看板上最大的一格，其他格都為它服務。

使用情境是月底在家記完帳的晚上，打開來核對數字，所以選了暗色底，而且只有暗色一套，沒有亮色模式。資訊直接攤開；玻璃是唯一的材質，光暈只在背景、不放在內容上。唯一的動態「表演」是數字換值時逐位翻牌。

拒絕的預設：每張卡片一樣大、一樣重要的儀表板。玻璃卡片的大小仍照重要性排：總資產、今年賺多少最大。

**Key Characteristics:**
- 一條固定的暖灰階（ink-0 到 ink-7 加 chalk），沒有臨時灰色。
- 鵝黃色是看板的標籤與狀態色；紅漲綠跌只出現在會漲跌的數字上。
- 所有數字用 Martian Mono 等寬數字，中文介面用 Noto Sans TC。
- 看板與下方區塊都是分開的毛玻璃卡片：半透明底、背景模糊、1px 亮邊、上緣高光、柔和陰影，卡片之間留 10–12px。
- 簽名動作：數字翻牌，只翻有變的那幾位。

## Colors

暖黑石墨與粉筆白構成全部底子，鵝黃是唯一的介面強調色，紅與綠只負責漲跌。

### Primary
- **看板鵝黃** (`--goose`)：看板格標籤、選中的分頁／市場、按下狀態的圖示按鈕、年度目標進度條、焦點外框、疑似填錯提示的框線與標題、圖表提示框標題、主要按鈕底色、台股的圖表主色。
- **鵝黃淡底** (`--goose-dim`)：只用在疑似填錯提示的底色。
- **鵝黃亮／鵝黃深** (goose-bright、goose-deep)：只用在主要按鈕的懸停與按下狀態。

### Secondary
- **美股鋼藍** (series-us，透過 `body.us-dashboard` 改寫 `--series`)：美股頁的圖表主色，取代鵝黃。圖表一律讀 `--series`，不直接寫死市場色。

### Tertiary
- **漲紅** (`--up`) 與 **漲紅淡底** (`--up-dim`)：賺錢、上升。也用於連線失敗的狀態文字。
- **跌綠** (`--down`) 與 **跌綠淡底** (`--down-dim`)：賠錢、下降。

### Neutral
- **墨 0** (ink-0)：最深，用在按鈕上的深色字、圖表提示框底、選取文字的字色。
- **墨 1** (ink-1)：頁面底色、輸入框底色。
- **墨 2** (ink-2)：看板格與區塊的底色。
- **墨 3** (ink-3)：懸停、選中項的底色。
- **墨 4** (ink-4)：進度條與比例條的底軌。
- **玻璃** (glass-bg、glass-bg-strong、glass-active、glass-border、glass-highlight)：全部是白色取透明度，疊在深色底上。glass-bg 是卡片底，glass-bg-strong 是年度選單與懸停，glass-active 是分段按鈕的選中塊，glass-border 是卡片與表格分隔線，glass-highlight 是卡片上緣的內高光。
- **墨 5** (ink-5)：強調格線、選中年度列的內框、輸入框提示字、停用按鈕底。
- **墨 6** (ink-6)：次要文字、說明、未選中分頁、座標軸文字。
- **墨 7** (ink-7)：一般文字。
- **粉筆白** (chalk)：主要數字與標題。
- **圖表格線** (chart-grid)、**投入成本線** (chart-cost)：都是由 chalk／ink-7 取透明度而來，不是新灰色。

### Named Rules
**The One Ramp Rule.** 灰色只能從 ink-0 到 ink-7 與 chalk 這條灰階挑，不臨時調灰。圖表需要更淡的線時，從這條灰階取透明度。

**The Red-Is-Gain Rule.** 依台股慣例，紅＝賺、綠＝賠，不可對調。紅綠只上在會漲跌的數字與它的漲跌小標上，標籤、按鈕、裝飾都不用紅綠。

**The Amber Is The Board Rule.** 鵝黃是看板的聲音：標籤、選中、焦點、目標、警示。一般文字與數字不用鵝黃。

**The No Red-Green In Holdings Rule.** 持股配置的色盤（鵝黃、石白、灰青、灰藍、赭、橄欖、灰紫…）刻意避開紅與綠，免得被讀成漲跌。

## Typography

**Display Font:** Martian Mono（備援 SFMono-Regular、ui-monospace、monospace）
**Body Font:** Noto Sans TC（備援 PingFang TC、Microsoft JhengHei、sans-serif）

**Character:** 等寬看板字負責所有數字，像行情看板上的燈號；Noto Sans TC 負責所有中文介面，安靜、不搶數字。

### Hierarchy
- **Hero Figure**（500，手機 clamp(2.1rem, 11vw, 3.4rem)、平板 3rem、桌機 3.4rem，行高 1.05）：只給「今年實際總賺賠」。
- **Cell Figure**（500，手機 clamp(0.98rem, 4.6vw, 1.3rem)、平板 1.1rem、桌機 1.35rem，行高 1.2）：其他看板格的數字，不換行。
- **Headline**（700，1.25rem，桌機 1.35rem）：頁面標題。
- **Title**（700，0.9rem，字距 0.02em）：下方區塊標題。
- **Body**（400–500，0.84–0.9rem，行高 1.5）：表格、清單、提示內容。
- **Label**（500，0.76rem，字距 0.04em，鵝黃色）：看板格標籤。
- **Caption**（400，0.72rem，ink-6）：說明、子資訊、表頭、漲跌小標。

### Named Rules
**The Tabular Figures Rule.** 每一個數字（金額、百分比、年份、股數、座標軸）都用 Martian Mono 並開啟 tabular-nums、字距 -0.02em，讓數字逐位對齊，翻牌時不會左右跳。

## Layout

一整塊看板＋下方同框的區塊，最大寬度 1180px，左右邊距手機 16px、768px 以上 24px。

- **看板**：格子之間 10px 間距，每格是一張毛玻璃卡片。
- **手機（< 768px）**：大格滿寬，下面 2×2 四格；375×812 不捲動就能看到整塊看板。頁首分兩列（標題＋圖示按鈕／年度＋市場切換）。
- **平板（768–1023px）**：大格仍滿寬，四個小格排成一列；頁首合成一列。
- **桌機（≥ 1024px）**：大格在左、跨兩列（欄寬 2fr），右側兩欄各兩格。下方區塊分兩欄（1.25fr / 1fr）。
- **下方區塊**：疑似填錯提示、趨勢、股息、持股、各年度都是毛玻璃卡片，彼此間距 12px。

### Named Rules
**The One Material Rule.** 所有內容容器都用同一種毛玻璃（`.cell`／`.panel`／`.warning` 共用規則），不混用實色卡片。新區塊直接套用這組玻璃規則。

**The Glow Behind Rule.** 光暈只畫在 `body::before` 的固定背景層，玻璃卡片才有東西可以透；內容本身不發光、不加霓虹邊。

## Elevation & Depth

三層深度：背景光暈 → 毛玻璃卡片 → 卡片上的文字與控制項。卡片陰影 `0 10px 30px rgba(0,0,0,0.28)`（有位移、柔和模糊），加上 `inset 0 1px 0` glass-highlight 的上緣高光；背景模糊 22px、飽和度 140%。不支援背景模糊的瀏覽器改用不透明的 `rgba(30,31,27,0.94)` 底，維持文字對比。

### Named Rules
**The Soft Depth Rule.** 陰影只有卡片那一組；卡片上的反光是 150° 由白 7% 到透明的極淡漸層，不另外加彩色漸層或發光。

## Shapes

玻璃卡片用大圓角，控制項用中圓角。

- 看板格、區塊、提示條：18px（`--radius-card`）。
- 控制項（按鈕、年度選單、分頁、市場切換、輸入框）：10px（`--radius`）；分段按鈕內的選中塊 7px（`--radius-pill`）。
- 小標（漲跌小標、徽章）：3px。
- 細條（目標進度、持股配置條）：2px；圖例色點 1px。

## Components

### Buttons
- **Shape:** 圓角 10px，高 40px。
- **Primary:** 鵝黃底、ink-0 字、700 字重、內距 8px 20px。懸停 goose-bright，按下 goose-deep，停用 ink-5 底＋ink-7 字。
- **Ghost:** 透明底、1px ink-4 框、chalk 字，懸停 ink-3 底。
- **Icon Button:** 40×40（≤ 360px 時 36×36），ink-7 圖示，懸停 ink-3 底＋chalk，按下 ink-4 底，開啟中（aria-pressed）改鵝黃。重新整理時圖示轉一圈（0.6s）。
- **Text Button:** 無框無底，ink-6 字，懸停 chalk。
- **Focus:** 所有可操作元素都是 2px 鵝黃外框、外推 2px。

### Chips
- **漲跌小標:** Martian Mono 0.72rem，圓角 3px，內距 1px 6px。漲是 up 字＋up-dim 底，跌是 down 字＋down-dim 底，持平是 ink-6 字＋ink-3 底。
- **徽章:** 1px ink-4 框、圓角 3px；帶漲跌時去框改淡底。

### Cards / Containers
- **Corner Style:** 18px。
- **Background:** 150° 極淡反光漸層疊在 glass-bg 上，背景模糊 22px。
- **Shadow Strategy:** 見 Elevation & Depth。
- **Border:** 1px glass-border。
- **Internal Padding:** 看板格手機 14px 16px 16px、平板 14px 16px、桌機 16px 18px；大格 16px 到 20px；區塊 16px。

### Inputs / Fields
- **Style:** ink-1 底、1px glass-border 框、圓角 10px、高 42px、chalk 字；提示字 ink-5。
- **Year Select:** ink-2 底、Martian Mono 0.82rem、右側 ink-7 細箭頭，懸停框線變 ink-5。
- **Focus:** 2px 鵝黃外框。

### Navigation
- **市場切換／分頁:** 玻璃膠囊外框（glass-bg、1px glass-border、圓角 10px、內距 3px），選中的那一段是 glass-active 底＋上緣高光＋鵝黃字、圓角 7px；未選中 ink-6 字，懸停 chalk。
- **各年度清單:** 每列以 1px ink-4 分隔，懸停 ink-3 底；選中加 ink-5 內框，年份變鵝黃。

### 看板翻牌（簽名元件）
切換年度、市場或重新整理時，看板數字只翻「和上次不同的那幾位」（右對齊比對，位數改變時也只翻變動處）。每位從上方 0.55em 落下並淡入，0.38s、`cubic-bezier(0.16, 1, 0.3, 1)`，每位錯開 22ms。第一次顯示或值為「--」時直接換字不翻。減少動態偏好下動畫縮成瞬間。隱藏金額時顯示「••••」。

### 年度目標進度條
高 4px、ink-4 底、鵝黃填色、圓角 2px，寬度變化 0.5s 同一條緩動曲線。

### 目前總資產列
看板最上面一整列，和選哪個年度、哪個市場無關：即時持股的台股＋美股市值，以台幣計（total-figure，Martian Mono 1.75rem）。下方一條 6px 雙色橫條，台股用 `--series-tw`（鵝黃）、美股用 `--series-us`（鋼藍），圖例寫出台股台幣金額、美股 `US$` 金額與各自百分比。沒有即時持股資料時顯示「--」與「需要即時持股資料」。桌機改成橫向：左邊標籤＋金額，右邊橫條撐滿。

旁邊格子裡的「台美合計（記帳）」是月底記帳數字換算的合計，和即時的「目前總資產」刻意分開命名。

### 疑似填錯提示
接在看板下緣（無上框）的鵝黃 1px 框、goose-dim 底，標題鵝黃 700，內容 chalk。趨勢圖上對應月份的點改成 ink-1 實心＋鵝黃 2.5px 外圈、半徑 6。

### 圖表
- 主線 2px `--series`，下方填 10% 透明的同色，不用漸層；投入成本是 chart-cost 的 5/4 虛線。
- 格線 chart-grid，座標軸文字 ink-6、Martian Mono 10px。
- 提示框 ink-0 底、1px ink-4 框、標題鵝黃、內容 chalk、頁尾 ink-7、直角。
- 股息長條用 `--series` 80%，懸停 100%，直角。
- 減少動態偏好下關閉圖表進場動畫。

## Do's and Don'ts

### Do:
- **Do** 只從 ink-0…ink-7 與 chalk 取灰色。
- **Do** 所有數字用 Martian Mono＋tabular-nums，中文用 Noto Sans TC。
- **Do** 紅（`--up`）＝賺、綠（`--down`）＝賠，只上在會漲跌的數字。
- **Do** 用鵝黃表示標籤、選中、焦點、目標進度與警示。
- **Do** 圖表主色讀 `--series`：台股鵝黃、美股鋼藍。
- **Do** 新區塊直接套用毛玻璃卡片規則，間距 12px。
- **Do** 數字換值時用翻牌，並在減少動態偏好下移除動畫。

### Don't:
- **Don't** 在卡片內容上加發光、霓虹邊或彩色漸層；光暈只能在背景層。
- **Don't** 讓玻璃卡片的半透明壓低文字對比；不支援模糊時要有不透明備援。
- **Don't** 把紅綠用在標籤、按鈕、裝飾或持股配置色上。
- **Don't** 對調紅綠，或改用歐美的綠漲紅跌。
- **Don't** 混用圓角尺寸：卡片 18px、控制項 10px、選中塊 7px、小標 3px、細條 2px。
- **Don't** 讓數字用比例字型，造成翻牌時左右抖動。
