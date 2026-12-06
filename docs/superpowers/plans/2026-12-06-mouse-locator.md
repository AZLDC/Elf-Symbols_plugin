# Mouse Locator Implementation Plan

> **For agentic workers:** Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** 加入不阻擋滑鼠的四向半透明定位插件。

**Architecture:** 獨立 moduel/mouseLocator.py 自動啟動；Win32 layered/noactivate/transparent 視窗由單一背景執行緒管理，keyboard hook 僅將切換命令送入佇列。

**Tech Stack:** Python 3.9、ctypes、既有 keyboard、unittest。

**Spec:** docs/superpowers/specs/2026-12-06-mouse-locator-design.md

## Global Constraints

- 四個標記；中央空白 64 像素；點擊穿透且不取得焦點。
- Scroll Lock → Scroll Lock → Ctrl，整段 0.5 秒；預設隱藏。
- 不變更使用者已移動至 moduel/off 的 ShareMouse 插件。
- 沿用自動載入；不增加依賴。

## Review Focus

- 按鍵長按、左右 Ctrl、非預期按鍵、超時不得誤觸。
- 負座標與多螢幕 DPI 不得使標記偏離滑鼠。
- 顯示與隱藏不更換前景視窗；標記與中央皆可正常使用滑鼠。
- 啟動失敗與正常結束必須回收資源，不影響主程式。
- 打包必須保留 moduel 插件可移除的行為。

## Task 1: Plugin and regression checks

Files: moduel/mouseLocator.py; tests/test_mouse_locator.py.

- [x] 寫入快捷鍵有效、超時、長按、其他鍵打斷、左右 Ctrl 測試；幾何測試含負座標與中央空白。
- [x] 執行 unittest，確認插件尚不存在時失敗。
- [x] 實作 Sequence.feed(name, event_type, scan_code, now) -> bool、marker_rects(x, y) 與 MouseLocator.start/stop/toggle。
- [x] 執行單元與 Win32 視窗整合檢查，檢查穿透樣式、初始隱藏、切換、位置、焦點與資源清理。

## Task 2: Distribution and usage

Files: build_release.bat; README.md.

- [x] 在 exe 與 script ZIP 帶入 moduel 內檔案，排除 __pycache__。
- [x] 說明快捷鍵、預設隱藏、調整常數與移到 off 停用的方式。
- [x] 驗證 ZIP 內容、Python 語法、git diff --check，執行完整測試並交由獨立 reviewer 審查。

## Execution ledger

### Follow-up: 跟隨模式與螢幕中心模式

- [x] 依使用者完整規則直接實作；先寫Alt序列、8種模式/顯示狀態組合、連續命令與跨負座標螢幕測試，確認舊版失敗。
- [x] Sequence.feed輸出模式，toggle(mode=None)僅入列，視窗執行緒按序套用「同模式toggle、異模式保持visible」。
- [x] 分開游標座標與繪圖anchor快取；中心模式在同螢幕移動不重繪，跨螢幕選取新中心；保留顯示變更失效與既有置頂維護。
- [x] 原生測試以keyboard事件物件驗證Alt/Ctrl切模式、顯隱、真實視窗中心位置與零重傳；不注入系統按鍵或移動實體滑鼠。
- [x] 完整25項回歸通過；獨立審查確認一般Ctrl/Alt流程無功能回歸，提交codex/plugins。
- 審查記錄：AltGr鍵盤配置可能先送合成Ctrl，未納入這次一般Alt快捷鍵驗證，不擴充鍵盤hook處理。

### Follow-up: 紅線透明度與外側淺藍區塊

- [x] 逐像素測試先確認原3px不符合新圖樣。
- [x] 改為藍藍紅藍紅藍藍，共7px，紅alpha115、藍alpha96。

### Follow-up: 提示線置頂失效

- [x] 追出游標靜止時提早返回、無法恢復z-order的缺口；單元及真實置頂視窗測試先重現失敗。
- [x] 新增0.5秒節流的置頂維護，不移動、不調尺寸、不取得焦點、不改顯示狀態；隱藏時略過。
- [x] 針對性測試確認游標靜止時恢復置頂，並確認不重畫、不重傳像素。
- [x] 完整19項回歸通過；獨立審查未發現需修正問題；提交範圍限定本次變更，分支codex/plugins。

### Follow-up: 延伸至目前螢幕邊緣

使用者已明確更正原圖含意與效能要求，直接執行修正。

- [x] 新增到邊緣、負座標、角落與極小螢幕裁切測試，先確認原固定臂長實作失敗。
- [x] `marker_rects(x, y, bounds)` 計算可見四臂，`marker_canvases` 固定圖層尺寸；`monitor_bounds` 優先目前螢幕、失敗才虛擬桌面。
- [x] `stripe_pixels` 預乘 BGRA；`upload_stripes` 每種螢幕尺寸只建立兩個來源 DIB；`_render` 移動時只改裁切與位置。
- [x] 新增像素 alpha/週期、同尺寸螢幕快取重用、原生 window region 與4K/8K各240次不重新上傳的測試。隱藏原生圖層測量不含實際顯示時的GPU合成與呈現延遲。
- [x] 更新 README 和設計；獨立 reviewer 已檢查 layered pixels、region 所有權、跨螢幕重用與清理，未發現具體問題。

- 使用者已確認設計並要求直接執行。以目前資料夾新增插件，使用獨立功能分支；不建立需另行確認的 worktree，不提交使用者既有變更。
- 初始測試以缺少插件失敗，新增插件後通過。獨立審查指出左右 Ctrl 相同 scan code；新增測試重現後，改以 (scan_code, name) 區分實體按鍵。
- 審查者確認 Ctrl 修正，並重現視窗整合測試在座標更新前讀取的競態；測試改等候四個視窗與游標的一致快照，不更動產品行為。
- 驗證涵蓋實際 64 位元 Win32 視窗、keyboard 事件處理、獨立程序自動載入／停止、發布 ZIP 指令及 frozen 外部搜尋路徑。未重新打包完整 exe，也未以實際硬體跨螢幕操作或點擊驗收。
