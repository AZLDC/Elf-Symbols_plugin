# 滑鼠定位玩具

配色更新：四條標記整塊淺藍 RGB(90,175,240)，使用者要求更透明後 alpha 由 160 降至 96（約62%透明）；紅色 RGB(255,51,51)、alpha 190 以 source-over 疊在底色上。中央空白仍透過 window region 排除。取代原本約45%透明度且斜線之間全透明的配色；保留圖層快取與裁切方式。

使用者已確認：以現有小插件方式啟動，Scroll Lock → Scroll Lock → Ctrl 在 0.5 秒內切換顯示與隱藏，預設隱藏。

四向半透明紅色斜線隨滑鼠移動，中央至少保留 64 像素距離，不遮擋游標；標記點擊穿透、不取得焦點、不出現在工作列或 Alt+Tab。

## Approaches

採用既有專案使用的 Win32 ctypes：獨立 daemon 執行緒管理四個 layered popup，無新增依賴。Tkinter 也能顯示透明元件，但仍需要 Win32 設定穿透且增加 GUI 執行環境需求，因此不採用。

使用者後續更正：附圖的標記延伸到畫面邊緣，實際標記必須極長，優先僅顯示於目前螢幕，重視繪製效能。移除固定臂長，使用 MonitorFromPoint / GetMonitorInfo 的 rcMonitor；失敗才退回虛擬桌面。

實作選擇：寬 28、透明度約 45%，16ms 計時器。四個細長固定大小的 UpdateLayeredWindow 圖層，像素預乘 alpha，兩方向各建立一次來源 DIB 並上傳。移動只更新 SetWindowRgn 裁切與 SetWindowPos 位置，避免每幀重新繪圖及調整 backing bitmap 大小。同尺寸螢幕切換重用像素；螢幕尺寸改變或 WM_DISPLAYCHANGE 才重建。保留中央空白並裁切於目前螢幕；角落空臂使用空 region。記憶體與寬高之和成比例，不是螢幕面積。

各值放在插件頂端供調整；多螢幕使用實體座標，不變更主程式的 DPI 模式。隱藏時不追蹤游標。快捷鍵不攔截原鍵盤功能，忽略長按重複並於其他鍵打斷時重設。

插件放入 moduel 即自動載入；移到 moduel/off 後重新啟動即可停用。程式結束清理視窗、GDI 資源與鍵盤 hook。同步修正發布壓縮檔未帶入 moduel 的缺口，保持可移除插件的方式。
