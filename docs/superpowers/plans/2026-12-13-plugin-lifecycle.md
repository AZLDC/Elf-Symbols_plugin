# Plugin Lifecycle Implementation Plan

> **For agentic workers:** Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** 關閉插件時完整釋放，下次啟用讀取磁碟新版，主程式不必反覆重啟。
**Architecture:** 主程式管理快捷鍵及模式，每個啟用插件以獨立worker程序執行。stdin/stdout傳遞啟動／模式／停止訊息；關閉等待程序、管線與讀取緒回收。
**Tech Stack:** Python 3.9標準庫subprocess/threading/queue/runpy/json、既有keyboard及Win32。
**Spec:** docs/superpowers/specs/2026-12-13-plugin-lifecycle-design.md

## Global Constraints

- 工作及提交於codex/plugins；不提交使用者原有ShareMouse搬移與預覽圖。
- 每次顯示全新程序、每次隱藏結束程序；同模式toggle、異模式只換模式。
- 不新增套件；frozen與原始碼皆可使用，插件在exe旁。
- 保留120ms與四線批次更新；關閉後無繪圖資源。

## Review Focus

- 舊程序、stdout讀取緒、pipe或hook是否殘留。
- 快速連按、啟動失敗與壞來源是否錯用舊版或啟動兩份。
- 主程式意外離開與非合作舊插件是否可回收。
- frozen worker是否在單實例檢查前分流，是否打包描述與runtime。
- 是否保留跟隨／中心與切模式不切顯隱的規則。

## Task 1: Independent plugin runtime

Files: plugin_runtime.py; tests/test_plugin_runtime.py.

- [x] 寫真實子程序生命週期／新版讀取／雙插件／模式／錯誤／EOF測試，執行確認失敗。
- [x] 實作ShortcutSequence、PluginManager、worker_main，提供start/close/toggle/items/is_running介面。
- [x] 跑runtime測試確認新程序讀新版、關閉無殘留。

## Task 2: Mouse plugin and host integration

Files: moduel/mouseLocator.py; moduel/mouseLocator.plugin.json; Elf-Symbols_plugin.pyw; tests/test_plugin_distribution.py; native tests.

- [x] 提供managed控制器與不含keyboard hook的啟動；原腳本提示由主程式管理。
- [x] 主程式worker早期分流、管理器與原托盤啟停選項、退出清理。
- [x] 原生managed開關及來源更新測試，保留所有既有回歸。

## Task 3: Distribution and final review

Files: build_release.bat; README.md; AGENTS.md.

- [x] 發布ZIP帶入runtime與JSON描述，測試實際壓縮指令與worker入口。
- [x] 更新插件開發／啟停規則與首次升級說明。
- [x] 完整50項測試通過；獨立審查及管線修正複驗通過，提交codex/plugins。

## Ledger

### Follow-up: 右鍵暫時置中

- [x] Ctrl保留顯示開關；JSON及插件舊鍵盤辨識皆取消Alt綁定。
- [x] 主程式只對啟用worker讀取右鍵高位，80ms檢查；永久模式與已套用暫時模式分開，按住時Ctrl仍可關閉。
- [x] worker鎖住首次置中的螢幕，放開回follow；沿用固定T字、追隨留白與快取。
- [x] metadata每秒掃描，取消舊模式時復原永久選擇；審查發現移除hold設定時暫時center不復原，新增測試重現後修正。
- [x] 完整58項回歸、語法與差異檢查通過；審查確認設定移除的復原問題已解決，提交codex/plugins。

- 使用者已確認每次顯示讀新版、隱藏即關閉且釋放乾淨。採用獨立程序以兼容沒有stop的舊插件。
- 本輪先完成120ms與批次移動，已通過24 unit、5 native；審查未發現具體問題，未量測實際GPU百分比降幅。
- 獨立審查重現legacy啟外部程序繼承stdout造成reader不退出；新增測試先FAIL，再隔離OS標準handle／Python fileno為NUL並保留print代理。預設繼承及顯式stdout=sys.stdout皆驗證回收成功，外部應用程式保持存活。
- Pythonw缺少sys streams已實測重建成功。環境未安裝PyInstaller，本次不宣稱已產出或實測完整windowed exe；已測主程式worker早期分流與實際ZIP內容，frozen命令沿用同exe的worker入口設計。
- 完整回歸50項通過、AST語法及git diff --check通過；測試後確認沒有殘留的python/pythonw測試程序。首次入口分流測試曾在未接好入口時逾時，其特定測試子程序已核對命令列後回收，測試另加finally清理避免重現。
