# 插件獨立程序與重新載入

使用者明確要求：每次從關閉轉為顯示都讀取新版；隱藏就是關閉，必須釋放乾淨，不要求重啟主程式。保留既有兩組模式快捷鍵及「異模式只切模式、同模式切顯隱」規則。

使用者再次澄清：所有控制調度、快捷鍵、啟停選單統一歸主程式；只沿用主程式原本的托盤圖示。獨立程序僅為內部資源隔離手段，worker不得另建托盤或獨立管理入口。

## 方式

採用每個啟用插件一個獨立程序。單純 importlib.reload 不能保證終止舊插件的執行緒、回呼或卸載原生資源，且舊背景插件沒有 stop；因此採用程序邊界，關閉時先要求合作停止，再於逾時時結束該插件程序並等待回收。主程式不 import 插件程式碼，也不保留插件物件。

## 主程式

- 根目錄 plugin_runtime.py 提供 PluginManager、worker入口及通用快捷鍵序列辨識。
- 主程式只保留插件路徑、啟動描述、快捷鍵、目前模式及啟用程序參照。關閉後移除程序及管線／讀取緒，保留再次啟用所需的模式與快捷鍵。
- 所有啟停命令由單一管理緒按序執行，避免快速連按時產生重複程序。keyboard回呼只入列，不等待啟停。
- 掃描moduel第一層.py，略過__init__與底線開頭輔助檔。每秒重新掃描描述及新增／移除插件，僅讀資料，不執行插件。moduel/off保持不掃描。
- 托盤選單為每個插件加入獨立啟用／關閉項目，補足沒有快捷鍵的舊背景插件。
- 管理器關閉時解除自己的keyboard hook並關閉全部插件。父程序管線EOF會使worker退出，避免主程式不正常離開後殘留。
- 自動啟動僅在首次發現時執行，關閉／崩潰後不因定期掃描自動復活。每個worker各自持有輸出讀取緒與事件佇列，舊worker訊息不得改動新實例狀態；確認舊程序退出後才能重開。

## 描述與程序通訊

- 可選的同名 .plugin.json 包含 name、managed、auto_start、default_mode、hotkeys。
- mouseLocator.plugin.json 指定managed協定、初始關閉、follow預設模式及兩組快捷鍵。每次啟用重新讀取描述與.py來源。
- 無描述的舊插件維持自動啟動，但也隔離至獨立程序；相容既有長迴圈，關閉由程序邊界回收。
- managed插件提供 start_plugin(mode)，回傳有set_mode(mode)與stop()的控制器；worker透過stdin接收JSON命令，stdout使用有前綴的ready/error訊息。插件的一般print不混入協定。
- worker從磁碟以runpy執行來源，不使用主程式sys.modules或舊.pyc；啟動失敗維持關閉，不回退舊版。
- ready等待上限5秒；停止先送stop並關閉stdin，等待4秒，逾時終止程序並等待回收。所有失敗皆關閉pipe、等待讀取緒結束。Popen(close_fds=True)，不繼承無關handle。
- worker在執行插件前啟動管線監看；即使來源頂層或stop卡住，EOF／stop監看超時仍可終止worker。Pythonw及windowed exe須從Windows標準handle重建缺少的sys.stdin/stdout/stderr，協定輸出保留獨立串流。
- 審查實測發現legacy以close_fds=False啟外部程式會延長stdout EOF，導致reader不能回收。修正：worker私有控制／協定handle設為不可繼承，OS標準handle改為NUL；Python輸出代理仍可print診斷，但fileno也是NUL，避免預設繼承或顯式stdout=sys.stdout傳出協定pipe。外部應用程式不因關閉插件而被終止。
- 模式切換且目前開啟時，向同一worker發送mode，不關閉重啟；目前關閉時只更新主程式的模式。相同模式且開啟時關閉worker；相同模式且關閉時建立全新worker。

## 滑鼠插件

- managed啟動時建立MouseLocator、指定mode與visible=True，但不安裝自己的keyboard hook；快捷鍵由主程式管理器保留。
- set_mode使用只切模式命令，避免管理器已決定的動作再次被插件解讀為顯隱toggle。
- stop結束訊息迴圈、視窗與GDI資源，程序退出後OS回收其餘記憶體與DLL。
- mouseLocator.py不提供另一個獨立管理器或托盤；只由主程式啟用，直接執行時提示使用主程式。亦不使用舊的import自動啟動模式。
- 保留120ms更新與四線批次移動；關閉時不存在繪圖程序／timer／圖層。

## 打包

主程式最前方在Mutex、IME、托盤初始化前處理 --plugin-worker；frozen版以同一exe啟動worker，不依賴額外Python。原始碼ZIP包含plugin_runtime.py，兩種ZIP包含moduel內.py及.plugin.json。外部插件仍放在exe旁。

第一次更新主程式管理機制仍須重啟一次；之後關閉插件、修改.py、再啟用即可讀新版。

## 驗證

以真實子程序驗證：開／關／重開PID變更；相同mtime及大小的來源修改讀到新版；stop確認與程序／讀取緒回收；兩插件互不影響；模式切換不重啟且維持開啟；隱藏時換模式不啟動；快速命令按序；壞來源不使用舊版；EOF停止及主程式worker入口避開Mutex。既有Win32圖像、位置、置頂與快捷鍵測試持續通過。
