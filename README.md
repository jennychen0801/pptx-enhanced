# 📊 pptx-beautify

> **通用 PPTX 簡報美化工具** — 一行指令自動套用紋理背景、統一字體、圖片/圖形特效與表格樣式，原始檔零修改。

不需要安裝 PowerPoint，不需要網路。程式直接讀寫 `.pptx`（本質是 ZIP），輸出全新檔案。

---

## ✨ 功能概覽

| 處理項目 | 說明 | 預設啟用 |
|---------|------|:-------:|
| 🎨 紋理背景 | 米白地形紋理底（底色 / 紋路色可自訂 RGB） | ✅ |
| 🔤 字體統一 | 依替換表批次替換字體（中文→微軟正黑體、英數→Arial） | ✅ |
| 🖼️ 照片效果 | 每頁輪換套用圖片格式（白框 / 斜角霧面 / 延伸引影） | ✅ |
| 🔷 圖形陰影 | 每頁輪換套用陰影預設（位移 / 柔和 / 斜角立體） | ✅ |
| 📋 表格樣式 | 全簡報統一套用指定表格樣式 GUID | ✅ |
| 🏷️ 標題色彩 | 偵測標題區文字並強制改為主色 | ✅ |
| 📑 章節頁重做 | 深色面板 + 大字 + 金色細線 + 白標題 + 滿版照片 | 🔧 需設定 |
| 📖 大綱頁重做 | SmartArt 清單 → 白底圓角卡片 + 縮圖 | 🔧 需設定 |
| 🍩 甜甜圈圖 | 圓餅圖 → 甜甜圈（需 matplotlib） | 🔧 需設定 |
| 🚫 色帶移除 | 偵測並移除特定漸層色帶與橫線 | 🔧 需設定 |

---

## 🛠️ 安裝

### 前置需求

- **Python 3.12+**
- [**uv**](https://docs.astral.sh/uv/) — 現代 Python 套件管理工具

### 安裝步驟

```bash
# 1. 複製專案
git clone <repository-url>
cd pptx-enhanced

# 2. 使用 uv 同步依賴（自動建立虛擬環境）
uv sync
```

完成。所有依賴會自動安裝到 `.venv` 中。

---

## 🚀 使用說明

### 基本用法

```bash
# 最簡用法 — 自動產生 <檔名>-美化版.pptx
uv run python pptx_beautify.py 簡報.pptx

# 指定輸出檔名
uv run python pptx_beautify.py 簡報.pptx -o 美化後.pptx
```

### 自訂色彩

```bash
# 深藍主色 + 金色強調
uv run python pptx_beautify.py 簡報.pptx --primary 2B4C7E --accent D4A843
```

### 使用 JSON 設定檔（完整控制）

```bash
# 產生預設設定檔模板
uv run python pptx_beautify.py --dump-config > my-config.json

# 編輯 my-config.json 後使用
uv run python pptx_beautify.py 簡報.pptx --config my-config.json
```

### 停用特定功能

```bash
# 不強制標題色彩
uv run python pptx_beautify.py 簡報.pptx --no-title-color

# 指定封面/結束頁（這些頁只換背景，不處理內容）
uv run python pptx_beautify.py 簡報.pptx --cover 1 --closing 30

# 指定大綱頁為第 2 頁（SmartArt 清單），或 0 關閉
uv run python pptx_beautify.py 簡報.pptx --toc 2
```

---

## ⌨️ CLI 參數一覽

| 參數 | 類型 | 說明 |
|------|------|------|
| `input` | positional | 來源 `.pptx` 檔案路徑 |
| `-o`, `--output` | string | 輸出檔案路徑（預設: `<來源>-美化版.pptx`） |
| `-c`, `--config` | string | JSON 設定檔路徑（覆蓋所有預設值） |
| `--primary` | hex | 主色（6 碼 hex，如 `1E4D2B`） |
| `--accent` | hex | 強調色（6 碼 hex，如 `C9A24B`） |
| `--cover` | int... | 封面頁碼（空格分隔） |
| `--closing` | int... | 結束頁碼（空格分隔） |
| `--toc` | int | 大綱頁碼（SmartArt），`0` = 關閉 |
| `--no-texture` | flag | 不套用紋理背景 |
| `--no-title-color` | flag | 不強制標題色彩 |
| `--dump-config` | flag | 輸出預設 JSON 設定至 stdout |

> **優先序**：CLI 參數 > JSON 設定檔 > 程式內建預設值

---

## 📄 JSON 設定檔

使用 `--dump-config` 產生完整模板，以下為各欄位說明：

```jsonc
{
  // ── 色彩 ──────────────────────────────────────
  "primary_color": "1E4D2B",          // 主色（標題、章節面板）
  "accent_color": "C9A24B",           // 強調色（數字、細線）
  "light_accent": "AEC9A4",           // 淡色裝飾

  // ── 背景紋理 ──────────────────────────────────
  "bg_base_rgb": [238, 228, 206],     // 底色 [R, G, B]
  "bg_line_rgba": [205, 185, 150],    // 紋路線色 [R, G, B]

  // ── 框架頁（只換背景，不處理內容） ──────────
  "cover_slides": [1],                // 封面頁碼
  "closing_slides": [],               // 結束頁碼

  // ── 章節頁 ────────────────────────────────────
  // 格式: { "頁碼": ["大字", "標題", ["子標題1", ...]] }
  "dividers": {},

  // ── 大綱頁 ────────────────────────────────────
  "toc_slide": null,                  // SmartArt 頁碼，null = 不處理

  // ── 圓餅→甜甜圈 ──────────────────────────────
  // 格式: { "頁碼": ["圖檔名", [數值], ["色碼"], 起始角度] }
  "donuts": {},

  // ── 色帶移除 ──────────────────────────────────
  "strip_band_colors": [],            // 漸層色帶的色碼
  "strip_line_color": "",             // 細橫線色碼

  // ── 標題偵測 ──────────────────────────────────
  "title_max_y": 1150000,             // 標題區域 Y 上限（EMU）
  "title_min_font_size": 2400,        // 標題最小字號（百分之一 pt）
  "force_title_color": true,          // 是否強制標題改為 primary_color

  // ── 字體替換 ──────────────────────────────────
  "font_map": {
    "新細明體": "微軟正黑體",
    "Times New Roman": "Arial"
  },

  // ── 表格 ──────────────────────────────────────
  "table_style": "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}",

  // ── 字體（章節頁/大綱頁重做用） ───────────────
  "cjk_font": "微軟正黑體",
  "latin_font": "Arial",

  // ── 章節頁中文數字排序 ────────────────────────
  "cjk_number_order": "壹貳參肆伍陸柒捌玖拾"
}
```

> 專案內附 [`beautify-sample.json`](beautify-sample.json) 為完整範例，對應原始金檔獎腳本的設定。

---

## 📂 專案結構

```
pptx-enhanced/
├── pptx_beautify.py        # 主程式（CLI + 美化邏輯）
├── main.py                 # 入口點（delegates to pptx_beautify.main）
├── beautify-sample.json    # 範例設定檔（金檔獎原始設定）
├── pyproject.toml          # uv 專案設定與依賴宣告
├── uv.lock                 # uv 鎖定檔
├── .python-version         # Python 版本鎖定（3.12）
├── README.md               # 本文件
├── 金檔簡報美化.py          # 原始腳本（僅供參考）
└── 使用說明.md              # 原始腳本使用說明（僅供參考）
```

---

## 🧩 Tech Stack

| 類別 | 技術 | 用途 |
|------|------|------|
| 語言 | **Python 3.12+** | 核心邏輯 |
| 套件管理 | [**uv**](https://docs.astral.sh/uv/) | 依賴管理、虛擬環境、腳本執行 |
| 影像處理 | [**Pillow**](https://python-pillow.org/) | 紋理背景生成、照片偵測（判斷是否為真實照片） |
| 圖表繪製 | [**Matplotlib**](https://matplotlib.org/) | 圓餅圖 → 甜甜圈圖轉換 |
| PPTX 操作 | **zipfile** + **regex** (stdlib) | 直接讀寫 OOXML（不依賴 python-pptx） |
| CLI | **argparse** (stdlib) | 命令列參數解析 |
| 設定格式 | **JSON** | 進階設定檔 |

### 設計決策

- **不使用 python-pptx**：本工具需要精確操控 OOXML 底層 XML（效果片段注入、slide 整頁重寫），python-pptx 的高階 API 反而限制操作靈活度。因此直接以 `zipfile` 讀取 `.pptx`，用 `re` 操作 XML 字串。
- **零外部服務依賴**：不需要 PowerPoint、不需要網路，全程離線處理。
- **原始檔不變**：永遠輸出新檔，原始簡報零修改。

---

## ⚠️ 注意事項

- 程式以 regex 操作 XML，適用於絕大多數標準 `.pptx`。若遇到極端複雜的巢狀結構，可能需要手動微調輸出。
- 章節頁照片會自動挑選「JPG 真實照片」並裁成直幅滿版；若挑錯，可在 PowerPoint 手動換圖。
- 處理後若某頁有標題重疊/溢字，通常是原檔該頁版面較特殊，於 PowerPoint 手動微調即可。
- **建議保留原始檔**；每次執行都輸出新檔，可反覆嘗試。

---

## 📜 License

MIT
