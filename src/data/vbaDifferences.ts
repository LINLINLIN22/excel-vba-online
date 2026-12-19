export type DiffStatus = 'behavior' | 'partial' | 'unsupported';

export interface VbaDiffItem {
  id: string;
  feature: string;
  status: DiffStatus;
  simulator: string;
  realExcel: string;
}

export interface VbaDiffCategory {
  id: string;
  title: string;
  summary: string;
  items: VbaDiffItem[];
}

export const DIFF_STATUS_META: Record<
  DiffStatus,
  { label: string; className: string }
> = {
  partial: {
    label: '部分支援',
    className:
      'border-[#BAE6FD] dark:border-[#1E4B63] bg-[#F0F9FF] dark:bg-[#0E2836] text-[#0369A1] dark:text-[#7DD3FC]',
  },
  behavior: {
    label: '行為差異',
    className:
      'border-[#F5D08A] dark:border-[#634818] bg-[#FFFBEB] dark:bg-[#2E220D] text-[#B45309] dark:text-[#FCD34D]',
  },
  unsupported: {
    label: '尚未支援',
    className:
      'border-[#F1C5C5] dark:border-[#5C2929] bg-[#FEF2F2] dark:bg-[#2B1515] text-[#B91C1C] dark:text-[#FCA5A5]',
  },
};

export const VBA_DIFF_CATEGORIES: VbaDiffCategory[] = [
  {
    id: 'runtime',
    title: '1. 執行環境、錯誤處理與安全性',
    summary: '網站於瀏覽器內以自製直譯器模擬，不會存取本機 Office 或檔案系統。',
    items: [
      {
        id: 'env-browser',
        feature: '執行引擎與本機存取',
        status: 'behavior',
        simulator: '純瀏覽器端直譯執行，不支援讀寫本機檔案、剪貼簿、Workbooks.Open/Save、FileSystemObject 或呼叫外部軟體。',
        realExcel: '原生 VBA/COM 引擎，可完整存取本機檔案系統、其他 Office 應用程式與 Windows API。',
      },
      {
        id: 'max-steps',
        feature: '防無窮迴圈上限',
        status: 'behavior',
        simulator: '單次執行超過 50,000 步會強制中斷並顯示錯誤，避免網頁當機。',
        realExcel: '無固定步數上限；若發生無窮迴圈需手動按 Esc 或 Ctrl + Break 中斷。',
      },
      {
        id: 'error-rollback',
        feature: '執行期錯誤的回復行為',
        status: 'behavior',
        simulator: '發生錯誤時工作表會回復到「執行前」狀態，不保留錯誤發生前已寫入的變更。',
        realExcel: '錯誤發生前已執行的儲存格修改會保留在工作表上（除非自行寫入回復邏輯）。',
      },
      {
        id: 'multi-sub',
        feature: '單一模組多 Sub 啟動方式',
        status: 'behavior',
        simulator: '同一 .bas 有 2 個以上 Sub 時，會直接執行「游標所在」的 Sub；游標在區塊外則跳出提醒，且不執行。',
        realExcel: '按 F5 會依游標位置執行；按巨集清單（Alt + F8）則可選擇欲執行的 Sub。',
      },
      {
        id: 'sub-entry',
        feature: '僅有 Function 的模組',
        status: 'behavior',
        simulator: '必須至少包含一個 Sub 作為執行入口，否則按下 Run macro 會顯示找不到可執行的 Sub。',
        realExcel: '模組內可只有 Function（供工作表公式或其他模組呼叫），無需一定有 Sub。',
      },
      {
        id: 'on-error',
        feature: 'On Error / Err 物件 / GoTo',
        status: 'partial',
        simulator: '已支援 On Error Resume Next、On Error GoTo <標籤>、On Error GoTo 0 / -1、Resume / Resume Next / Resume <標籤>，以及 Err.Number、.Description、.Source、.Clear、.Raise（與 vbObjectError）。尚未支援一般 GoTo / GoSub 流程跳轉、Err.HelpFile / HelpContext / LastDllError，且於巢狀迴圈內觸發錯誤後執行 Resume 會以頂層陳述邊界計算。',
        realExcel: '完整支援 On Error、一般 GoTo/GoSub 標籤跳轉、巢狀內精確 Resume 與完整 Err 屬性。',
      },
    ],
  },
  {
    id: 'procedures',
    title: '2. 程序與自定義 Function（UDF）',
    summary: '可在 VBA 內互相呼叫自定義 Function，但無法當成 Excel 儲存格公式使用。',
    items: [
      {
        id: 'udf-formula',
        feature: '將自定義 Function 當儲存格公式',
        status: 'unsupported',
        simulator: '公式引擎僅辨識固定內建函式清單；儲存格寫入 =MyFunc(A1) 會顯示 #NAME?。',
        realExcel: '只要寫在一般模組內的 Public Function，皆可直接作為儲存格公式（UDF）即時計算。',
      },
      {
        id: 'func-in-vba',
        feature: '在 Sub 內呼叫自定義 Function',
        status: 'partial',
        simulator: '支援 Function 名稱(參數) ... End Function、FuncName = 回傳值與 Exit Function（也可傳入 Range）。',
        realExcel: '完整支援，並可跨模組或跨活頁簿呼叫。',
      },
      {
        id: 'byval-byref',
        feature: 'ByVal / ByRef 參數傳遞',
        status: 'behavior',
        simulator: '語法可寫 ByVal 或 ByRef，但執行期會忽略這兩個關鍵字，所有純量參數皆以「傳值」運作。',
        realExcel: '預設為 ByRef（傳址），在子程序內修改參數會直接回寫呼叫端變數；ByVal 才是傳值。',
      },
      {
        id: 'optional-named',
        feature: 'Optional / ParamArray / 具名參數',
        status: 'unsupported',
        simulator: '不支援可選參數、不定長度參數，也不支援一般函式具名參數（僅 .Merge Across:=True 有特例處理）。',
        realExcel: '完整支援預設值、IsMissing()、ParamArray 與任意順序具名參數。',
      },
      {
        id: 'class-userform',
        feature: 'Class Module / UserForm / Event',
        status: 'unsupported',
        simulator: '不支援類別模組、Property Get/Let/Set、Static、UserForm 表單與 Workbook_Open / Worksheet_Change 等事件。',
        realExcel: '支援物件導向類別、自訂對話表單以及活頁簿／工作表事件驅動程式。',
      },
      {
        id: 'cross-module',
        feature: '跨模組呼叫與 Public 全域變數',
        status: 'partial',
        simulator: '已支援跨所有 .bas 分頁呼叫 Public Sub / Function（可省略或加上模組名如 Module2.MySub），以及 Public / Global 全域變數與常數（支援 Module1.gVar 限定存取與 Private 存取控制）。單次執行結束後不會保留記憶體變數狀態，每次按 Run macro 都會重新初始化。',
        realExcel: '完整支援跨模組呼叫與全域變數，且在活頁簿開啟或未按 Reset 前會跨次保留全域變數值。',
      },
    ],
  },
  {
    id: 'io-debug',
    title: '3. 互動視窗與除錯工具（MsgBox / Debug）',
    summary: '目前以精簡訊息列模擬輸出，尚未提供真正可點擊的對話框或逐步偵錯功能。',
    items: [
      {
        id: 'msgbox-ui',
        feature: 'MsgBox 對話框顯示',
        status: 'partial',
        simulator: '不會跳出互動式視窗；僅將「第一個訊息參數」列在編輯器下方的 MsgBox 訊息列，且會忽略按鈕樣式與視窗標題。若巨集途中報錯，訊息列也不會顯示。',
        realExcel: '立即暫停程式並跳出系統對話框，顯示自訂標題、圖示與按鈕組合。',
      },
      {
        id: 'msgbox-return',
        feature: 'MsgBox 回傳值與按鈕常數',
        status: 'behavior',
        simulator: '函式寫法 ans = MsgBox(...) 一律回傳 1；且未實作 vbOK、vbCancel、vbYes、vbNo、vbYesNo 等常數（比較時會變成 null，結果為 False）。',
        realExcel: '依使用者點擊的按鈕回傳對應整數常數（如 vbOK = 1、vbCancel = 2、vbYes = 6、vbNo = 7）。',
      },
      {
        id: 'inputbox',
        feature: 'InputBox 輸入視窗',
        status: 'unsupported',
        simulator: '雖有語法高亮標記，但直譯器未實作 InputBox(...)，呼叫會回報未定義錯誤。',
        realExcel: '跳出文字輸入框並回傳使用者輸入的字串。',
      },
      {
        id: 'debug-print',
        feature: 'Debug.Print 多參數分隔',
        status: 'partial',
        simulator: '僅支援單一運算式輸出（需自行用 & 串接），不支援逗號「,」或分號「;」分隔多個欄位。',
        realExcel: '支援以「,」（Tab 對齊）或「;」（緊接）輸出多個運算式至即時運算視窗。',
      },
      {
        id: 'debugger-tools',
        feature: '中斷點 / 逐步執行（F8）/ Watch',
        status: 'unsupported',
        simulator: '不支援設定中斷點、單步執行（F8）、即時運算視窗與變數監看視窗。',
        realExcel: 'VBE 內建完整中斷點、F8 逐步追蹤、Locals 與 Watch 視窗。',
      },
    ],
  },
  {
    id: 'types-vars',
    title: '4. 資料型別、變數宣告與陣列',
    summary: '採用動態弱型別直譯器，寬容處理型別宣告但缺少嚴格型別與陣列功能。',
    items: [
      {
        id: 'dynamic-types',
        feature: 'Dim ... As 型別檢查',
        status: 'behavior',
        simulator: 'As Integer / Long / Double / String / Boolean 僅作初始化（預設 null），不會強制轉型、不會截斷小數，也不會出現 Type Mismatch 或溢位錯誤。',
        realExcel: '強型別變數（Variant 除外）：Integer 會四捨五入、超過範圍會溢位（Overflow），型別不符會報錯。',
      },
      {
        id: 'option-explicit',
        feature: 'Option Explicit',
        status: 'behavior',
        simulator: '撰寫不會報錯，但直譯器會直接略過；未宣告的變數仍可直接使用（未賦值時讀為 null）。',
        realExcel: '強制要求所有變數必須先用 Dim 宣告，否則編譯失敗。',
      },
      {
        id: 'multi-dim',
        feature: '單行宣告多個變數與作用域',
        status: 'partial',
        simulator: '已支援單行逗號宣告多個變數（如 Dim a As Integer, b As Integer、Public x, y As Double），以及程序層級、模組層級（Dim / Private）與全域層級（Public / Global）變數與 Const 唯讀保護；尚未支援 Static 變數。',
        realExcel: '支援單行宣告多個變數、程序／模組／全域作用域與 Static 靜態變數。',
      },
      {
        id: 'arrays-collections',
        feature: '陣列、ReDim、Collection、Dictionary',
        status: 'unsupported',
        simulator: '不支援 Dim arr(1 To 10)、ReDim Preserve、LBound/UBound、二維陣列、Collection 或 Dictionary。僅能讀取 Split(...) 回傳的 0-based 一維陣列。',
        realExcel: '完整支援靜態／動態多維陣列、Range 一次讀寫二維陣列以及集合物件。',
      },
      {
        id: 'constants-values',
        feature: '內建常數的底層數值',
        status: 'behavior',
        simulator: 'vbRed、xlCenter、xlUp 等常數內部為小寫字串而非整數；僅少數方法（如對齊與 End）同時相容數字代碼字串。部分高亮常數（如 vbInformation、vbOKOnly）執行期會回傳 null。',
        realExcel: '所有 vb*/xl* 常數皆為精確的數值型常數（例如 vbRed = 255、xlUp = -4162）。',
      },
    ],
  },
  {
    id: 'syntax-logic',
    title: '5. 運算子、流程控制與內建函式',
    summary: '支援核心迴圈、條件與字串／數學函式，但部分進階語法尚未補齊。',
    items: [
      {
        id: 'operators-missing',
        feature: '邏輯與比較運算子',
        status: 'partial',
        simulator: '支援 =、<>、<、<=、>、>=、And、Or、Not、Mod、&、\\、^。未實作 Xor（僅高亮）、Eqv、Imp、Is、Like；且 And/Or 為布林判斷，無位元運算功能。',
        realExcel: '完整支援 Xor、Eqv、Imp、Is、Like（萬用字元比對）以及整數位元邏輯運算。',
      },
      {
        id: 'select-case',
        feature: 'Select Case 條件寫法',
        status: 'partial',
        simulator: '支援等值、逗號列舉與 Case Else（文字比較不分大小寫）；不支援 Case 1 To 5 與 Case Is >= 10。',
        realExcel: '支援範圍比對（To）、關係運算（Is >）與多種混合條件。',
      },
      {
        id: 'loops-diff',
        feature: '迴圈與續行語法',
        status: 'partial',
        simulator: '支援 For...Next（含 Step、Exit For）、For Each（限 Range 與陣列）、Do While/Until...Loop。不支援 Next i, j、While...Wend 以及行尾底線「 _」續行。',
        realExcel: '支援所有上述迴圈簡寫以及行尾底線多行續接。',
      },
      {
        id: 'format-date',
        feature: 'Format / Now / Date 函式',
        status: 'partial',
        simulator: 'Format 僅簡化支援含 %（一位小數百分比）與 $（千分位）的數字格式；Date / Now 依瀏覽器地區格式回傳字串。',
        realExcel: '支援完整日期、時間、自訂數值格式字串與真正的 Date 序列值運算。',
      },
      {
        id: 'missing-builtins',
        feature: '尚未支援的常見 VBA 函式',
        status: 'unsupported',
        simulator: '未支援 IsDate、IsArray、IsError、CBool、CDate、DateAdd、DateDiff、StrConv、Space、String、Chr、Asc、Hex、Oct 等。',
        realExcel: '內建完整的 VBA 型別檢查、日期計算、字元編碼與格式轉換函式庫。',
      },
    ],
  },
  {
    id: 'excel-model',
    title: '6. Excel 物件模型、儲存格與公式引擎',
    summary: '已涵蓋 Range、Cells、合併儲存格與常用樣式，但不包含進階 Excel 功能物件。',
    items: [
      {
        id: 'range-value-array',
        feature: '多格 Range 的讀取行為',
        status: 'behavior',
        simulator: '讀取 Range("A1:B2").Value 時只會回傳左上角 A1 的值；.Text 亦直接回傳底層值而不套用 NumberFormat 格式。',
        realExcel: '多格 .Value 會回傳二維 Variant 陣列；.Text 會回傳儲存格實際顯示的格式化文字。',
      },
      {
        id: 'borders-size',
        feature: '框線、字型大小與欄寬',
        status: 'partial',
        simulator: '.Borders 僅支援 LineStyle（none／thin）與 Color，無單邊框或 Weight；Font.Size 限制 6～48；ColumnWidth 換算為 48px～320px。',
        realExcel: '可細緻設定四邊框與內部框線樣式、粗細、顏色，並支援更大字級與精確字元欄寬。',
      },
      {
        id: 'sheets-add',
        feature: 'Sheets.Add 參數',
        status: 'partial',
        simulator: '支援 Sheets.Add（自動命名並切換）、.Count 與 .Name；不支援 Before:=、After:=、Count:= 等參數。',
        realExcel: '支援指定插入位置、數量與工作表類型。',
      },
      {
        id: 'missing-objects',
        feature: '尚未支援的常見 Excel 物件／方法',
        status: 'unsupported',
        simulator: '未支援 Copy/Paste/PasteSpecial、Find、Sort、AutoFilter、Insert/Delete、EntireRow/Column、UsedRange、CurrentRegion、SpecialCells、Union、Intersect、RowHeight、AutoFit、Charts、PivotTables、Shapes、Application.ScreenUpdating / Calculation / DisplayAlerts 等。',
        realExcel: '提供完整 Excel 物件模型，可自動化圖表、樞紐分析表、篩選排序與畫面效能控制。',
      },
      {
        id: 'sheet-bounds',
        feature: '工作表尺寸上限與手動編輯',
        status: 'behavior',
        simulator: '預設空白表格為 15 列 × 7 欄，寫入超出時會自動擴展，上限為 200 列 × 52 欄（A～AZ）。左側表格為唯讀（僅保留 VBA 上一步／下一步），所有修改皆靠 VBA 完成。',
        realExcel: '工作表上限為 1,048,576 列 × 16,384 欄（XFD），且可隨時手動輸入與執行巨集並存。',
      },
      {
        id: 'formula-engine',
        feature: 'Excel 公式引擎函式庫',
        status: 'partial',
        simulator: '僅支援 18 個常用函式（SUM、AVERAGE/AVG、COUNT、COUNTA、MIN、MAX、ROUND、ABS、INT、IF、AND、OR、LEN、UPPER、LOWER、CONCAT/CONCATENATE、SUMIF、COUNTIF），每次固定重算 2 輪；不支援 VLOOKUP、XLOOKUP、INDEX/MATCH、動態溢位。',
        realExcel: '支援數百種內建函式、自動相依拓撲重算與動態陣列溢位。',
      },
      {
        id: 'persistence',
        feature: '資料儲存與載入行為',
        status: 'behavior',
        simulator: '程式碼與介面偏好僅存於瀏覽器 localStorage；重新載入或切換範例時，左側 Excel 一律重設為空白，按下 Run macro 才會匯入內容。無法匯出 .xlsm。',
        realExcel: '程式碼與工作表資料共同儲存於 .xlsm / .xlsb 活頁簿檔案中。',
      },
    ],
  },
];
