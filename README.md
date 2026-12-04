# 懂得越多，就越相信科學嗎？— 第16組 結案分析程式

資料：Wellcome Global Monitor 2026 Public Data Set（官網下載的 ZIP 裡的 `Wellcome_022026_NEW_CHINA_PUBLIC_RELEASE.sav`）

## 檔案

| 檔案 | 用途 |
|---|---|
| `analysis.py` | 主分析：描述統計、Spearman、卡方獨立性、兩比例差 z 檢定、區域區間估計＋卡方同質性、順序邏輯斯迴歸、比例勝算檢查。輸出 `results.json` |
| `extra.py` | 年齡補充分析：加權兩比例差檢定（Kish 有效樣本數）、各所得組的樣本組成、各國內部年輕 vs 高齡比較。寫回 `results.json` |
| `build_deck.js` | 讀 `results.json` 產生結案投影片（pptxgenjs），投影片上的數字全部由程式帶入 |
| `results.json` | 本組跑出的完整結果，可直接核對投影片數字 |

## 執行

```bash
pip install pandas numpy scipy statsmodels pyreadstat
python analysis.py Wellcome_022026_NEW_CHINA_PUBLIC_RELEASE.sav ./out   # 約 1 分鐘（迴歸最久）
python extra.py    Wellcome_022026_NEW_CHINA_PUBLIC_RELEASE.sav ./out/results.json
```

測試環境：Python 3、pandas 3.0.5、numpy 2.5.3、scipy 1.18.1、statsmodels 0.15.0、pyreadstat 1.3.8。

投影片（選用）：需要 Node.js 與 `pptxgenjs react react-dom react-icons sharp`。
`build_deck.js` 的第一個參數是 Claude pptx 工具的路徑（用到其中的 `apply_theme.js`），自己重跑時可把 `applyTheme` 那兩行刪掉，其餘不受影響：

```bash
node build_deck.js <pptx-skill-dir> ./out/results.json deck.pptx
```

## 變數與編碼決策

- 科學信任 `WP19996`：1 A lot … 4 Not at all → 反轉成 1–4（4 = 非常信任）；二元「信任」= 非常或有些信任。
- 自評科學知識 `WP19976`：1 A lot … 4 Nothing at all → 反轉成 1–4（4 = 知道很多）。
- 教育 `WP3117`（1–3）、年齡 `AGE_COHORT`（5 組）、區域 `Global_Region`（18 區）。
- 「不知道／拒答」（98、99）視為遺漏值；每項分析各自採完整個案。
- 統計檢定使用未加權樣本；描述性百分比與區域 95% 信賴區間使用人口權重 `PROJWT`，標準誤以 Kish 有效樣本數計算。
- 順序邏輯斯迴歸參照組：完全不知道、小學以下、15–24 歲、北歐。
