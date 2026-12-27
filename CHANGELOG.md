# Changelog

## v3.7.0 (2026-12-27)

### New Features

- 新增公式診斷。`SpreadsheetDocument.SetFormulaDiagnosticsEnabled` 啟用後，匯出時會將沒有計算結果或結果為錯誤值的公式儲存格列在 `FormulaDiagnostics`，每筆含工作表、欄列索引、狀態與錯誤值。自訂 renderer 可實作 `ISpreadsheetFormulaDiagnosticsRenderer` 提供診斷。
- `RendererCapabilities` 新增 `SupportsFormulaDiagnostics`，`ExcelRenderer` 已支援。

### Behavior Changes

3.6 升級至 3.7 時可能觀察到的行為變更，完整說明見 [Migration Notes](docs/articles/migration-notes.md#v36--v37)。

- 開啟 `EvaluateFormulas` 時，含無法解析公式的檔案，其餘公式會寫入先前沒有的計算結果。
- 開啟 `EvaluateFormulas` 時，`N(A2)` 這類公式與引用它的公式不再寫入結果。
- 開啟 `EvaluateFormulas` 時，公式在存檔前逐一檢查能否解析，匯出時間隨公式數量增加。
- template 中無法解析的公式不再使匯出拋出 `ParsingException`。以該例外擋下錯誤公式的程式須改用公式診斷。
- 活頁簿有無法解析或沒有寫入結果的公式時，`Export(Stream)` 可能先於記憶體中建立完整檔案，記憶體用量接近匯出 `byte[]`。

### Bug Fixes

- 修正開啟 `EvaluateFormulas` 時，任一公式無法解析會使整份檔案的公式都沒有計算結果的問題。現在該儲存格與引用它的公式沒有結果，其餘公式照常寫入結果，少數例外見說明文件的「公式診斷」。
- 修正開啟 `EvaluateFormulas` 且活頁簿含循環參照或計算引擎沒有實作的運算時，輸出檔可能缺少結果型別，使 Excel 無法開啟檔案的問題。
- 修正 template 中無法解析的公式因文字含有較新函式的名稱，使匯出拋出 `ParsingException` 的問題，例如 `'[Book.xlsx]Sheet1'!A1`、`CONCATENATE(1，2)`。現在該儲存格保留公式、沒有結果。
- 修正 `ExcelRenderer` 子類別建立的 Excel 表格欄內含無法解析的公式，使匯出拋出 `ParsingException` 的問題。
- 修正開啟 `EvaluateFormulas` 時，`N(A2)` 這類把參照傳給 `N` 的公式寫入錯誤結果的問題。現在這類公式與引用它的公式沒有結果，由 Excel 開啟時計算。
- 修正開啟 `EvaluateFormulas` 時，公式的文字結果含控制字元使匯出拋出 `ArgumentException` 的問題。現在該儲存格與引用它的公式沒有結果。`ExcelRenderer` 子類別改寫陣列公式第一格時的限制見說明文件。

## v3.6.0 (2026-12-26)

### New Features

- 新增單邊框線。`CellStyle` 新增 `TopBorderStyle`、`BottomBorderStyle`、`LeftBorderStyle`、`RightBorderStyle` 與 `BorderColor`。單邊屬性為 `null` 時沿用整體框線設定。
- 新增列分組。`RecordSetTemplate<T>.RecordOutlineLevelSelector` 指定資料列的分組層級（0 至 7），`SheetDefinition.SetOutlineSummaryPosition` 指定摘要列位置。受保護的工作表無法展開或收合分組。
- 新增具名錨點。`Cell.AnchorName` 與 `RecordSetTemplate<T>.RecordAnchorNameSelector` 宣告錨點，`AnchorHyperlink` 連結到錨點。找不到錨點或錨點所在位置無效回報 `SE-LAYOUT-009`，名稱重複回報 `SE-LAYOUT-010`，匯出時一律拋出 `SpreadsheetLayoutException`。點選連結不會展開已收合的列。
- 新增儲存格圖片。`Cell.ImageGenerator` 回傳 `CellImage`，支援 PNG 與 JPEG，其他內容或缺少影像資料的檔案在建立時拋出 `ArgumentException`。大小與位移以像素指定。位移受錨點儲存格第一欄欄寬與第一列列高限制；同一張圖片每放置一次，檔案就多一份圖片內容，重複使用的 Logo 請先壓縮。
- 新增頁首頁尾、頁面邊界與水平置中。`PageSettings.Header`、`Footer`、`TopMargin`、`BottomMargin`、`LeftMargin`、`RightMargin` 與 `IsHorizontallyCentered`。頁首與頁尾各以 255 字為上限，超過時回報 `SE-LAYOUT-011`，匯出時拋出 `SpreadsheetLayoutException`。
- 新增列印範圍。`SheetDefinition.SetPrintArea(CellRange)` 或 `PrintArea` 指定工作表要列印的範圍，未指定時列印整張工作表。指定的範圍無效時回報 `SE-LAYOUT-001`，`ExcelRenderer` 不套用。
- 新增文件屬性。`SpreadsheetDocument.Properties` 與 `ConfigureProperties` 設定標題、作者、公司與主旨。
- JSON 支援單邊框線、`BorderColor`、邊界、水平置中、頁首頁尾與 `PrintArea`。JSON Schema 同步支援。圖片、列分組、錨點與文件屬性不支援 JSON。
- `RendererCapabilities` 新增 `SupportsCellBorderSides`、`SupportsRowOutlines`、`SupportsImages`、`SupportsHeaderFooter`、`SupportsPageMargins`、`SupportsPrintArea` 與 `SupportsDocumentProperties`，`ExcelRenderer` 均已支援。

### Behavior Changes

3.5 升級至 3.6 時可能觀察到的行為變更，完整說明見 [Migration Notes](docs/articles/migration-notes.md#v35--v36)。

- 超連結 generator 在呼叫 renderer 之前呼叫，`GetLayoutDiagnostics()` 對每個儲存格呼叫兩次。
- 工作表只有一個模板時，匯出在呼叫 renderer 之前多列舉一次 `TemplateLayout.Cells`，工作表含超連結時另外列舉一次並先建成清單。延後產生儲存格的自訂模板須能重複列舉且每次內容相同。
- renderer 未宣告 `SupportsCellBorderSides` 時，能力檢查對每個儲存格最多多呼叫一次 `CellStyleGenerator`。
- 自訂 renderer 支援新功能時須宣告新的能力旗標，否則使用該功能的文件會收到 `SE-RENDERER-001`。

### Bug Fixes

- 修正 `FromJson` 讀取的字串值或屬性名稱以跳脫序列寫入不成對的代理字元（例如 `"\ud800"`）時，例外沒有診斷代碼與 JSON 路徑的問題。現在會拋出帶 `SE-JSON-003` 的 `FormatException`，先前為 `InvalidOperationException`。
- 修正 `FromJson` 讀取的 `ColumnWidths`、`Metadata`、`Records`，以及儲存格 `Value` 等可放入物件的值，含有空白的屬性名稱時，例外沒有診斷代碼與 JSON 路徑的問題。現在會拋出帶 `SE-JSON-003` 的 `FormatException`，先前為 `ArgumentException`。

### Performance

- 縮短大量儲存格的匯出時間並降低記憶體用量，匯出內容不變。每格都有框線與格式的 100,000 列實測，由 v3.5.1 的約 27 至 31 秒降至約 3 至 4 秒。

## v3.5.1 (2026-12-23)

### Dependencies

- `CloudyWing.SpreadsheetExporter.Renderer.ClosedXML` 相依的 `DocumentFormat.OpenXml` 由 3.1.1 升級至 3.5.1。

## v3.5.0 (2026-12-17)

### New Features

- 新增 `ExcelRendererOptions` 與 `ExcelRenderer(ExcelRendererOptions)` 建構子。將 `EvaluateFormulas` 設為 `true` 時，輸出前計算公式並寫入結果，讓手機預覽、郵件附件預覽這類只讀取計算結果的檢視器顯示公式數字，Excel 開啟檔案時仍會完整重算。預設為 `false`，輸出與先前版本相同，無參數建構子維持可用。計算引擎不支援的函式（如 `AVERAGEIFS`、`INDIRECT`）寫入 `#NAME?`，只讀取計算結果的檢視器會直接顯示；公式計算需要時間，輸出時間隨公式數量增加。
- 新增列印設定 `PageSettings.FitToPagesWide`，將列印縮放為指定頁寬，高度不限制。值必須大於等於 1，設定小於 1 的值會拋出 `ArgumentOutOfRangeException`，`null` 表示不調整。
- 新增重複標題列。`SheetDefinition.SetRepeatHeaderRowsEnabled()` 以第一個表格 template 的標題列作為每頁重複的範圍，`SetRepeatHeaderRows(RowRange)` 指定範圍。新增 `RowRange` 與 `SheetLayout.RepeatHeaderRows`，指定的範圍無效或超出工作表上限 1,048,576 列時回報 `SE-LAYOUT-001`。
- 新增手動分頁。`SheetDefinition.AddTemplate(template, startsOnNewPage)` 讓 template 從新的一頁開始，分頁位置由 `SheetLayout.PageBreakRows` 提供。每個工作表最多 1024 個手動分頁，超過時回報新增的版面診斷 `SE-LAYOUT-008`，匯出時拋出 `SpreadsheetLayoutException`。
- JSON 支援 `PageSettings.FitToPagesWide`、工作表的 `IsRepeatHeaderRowsEnabled` 與 `RepeatHeaderRows`，以及直接放入工作表的 template 的 `StartsOnNewPage`。`Merged` 的子 template 設定 `StartsOnNewPage` 會回報 `SE-JSON-003`。JSON Schema 同步支援。
- `RendererCapabilities.SupportsPageSettings` 涵蓋上述三項列印設定，`ExcelRenderer` 已支援。

### Behavior Changes

3.4 升級至 3.5 時可能觀察到的行為變更，完整說明見 [Migration Notes](docs/articles/migration-notes.md#v34--v35)，其中預設字型與 `CellRange` 的變更列於 Bug Fixes。

- 匯出時先建立全部工作表的 `SheetLayout` 再交給 renderer，renderer 收到的集合已完成計算，template 的 `GetLayout()` 例外會在呼叫 renderer 前拋出。

### Bug Fixes

- 修正設定 `SpreadsheetDocument.DefaultFont` 後，`ExcelRenderer` 輸出的活頁簿 Normal 樣式仍為 Calibri 11，Excel 換算欄寬時未依預設字型調整的問題。明確指定字型的儲存格不受影響，`DefaultFont` 為 `null` 或等同 Calibri 11 時輸出與先前版本相同。
- 修正 `CellRange.IsValid` 未檢查 Excel 工作表上限的問題。範圍超出 1,048,576 列或 16,384 欄，或起點加大小超過整數上限時，現在視為無效，版面診斷回報 `SE-LAYOUT-001`，`Intersects` 對這類範圍回傳 `false`。`ExcelRenderer` 遇到無效的自動篩選範圍時略過自動篩選，與重複標題列相同。

### Dependencies

- `CloudyWing.SpreadsheetExporter.Renderer.ClosedXML` 直接宣告相依 `DocumentFormat.OpenXml` 3.1.1。原本經由 `ClosedXML` 間接取得，版本不變。

### 文件

- `spreadsheet-document.md` 新增「輸出前計算公式」說明，README、套件說明與 `templates.md` 的公式段落加入對應連結。

## v3.4.0 (2026-12-01)

### Behavior Changes

- `CloudyWing.Enumeration` 升級至 0.3.0，`PaperSize` 繼承的列舉 API 隨之採用 0.3.0 的行為，例如 `GetAll()` 每次回傳同一個唯讀集合，首次讀取時才探索成員。專案若也直接引用 `CloudyWing.Enumeration`，會一併升至 0.3.0，該版的破壞性變更見 [CloudyWing.Enumeration 的 CHANGELOG](https://github.com/CloudyWing/Enumeration/blob/main/CHANGELOG.md)。

### Dependencies

- `CloudyWing.SpreadsheetExporter` 相依的 `CloudyWing.Enumeration` 由 0.2.0 升級至 0.3.0。
- `CloudyWing.SpreadsheetExporter.Renderer.ClosedXML` 相依的 `ClosedXML` 由 0.105.0 升級至 0.105.1。

### Build / CI

- 升級建置與測試使用的套件，包含 MinVer 8、PublicApiAnalyzers 5.6、NUnit 5 與 NSubstitute 6。
- `System.Drawing.Common` 11 不支援 `net8.0`，`net8.0` 測試維持使用 10.0.x，Dependabot 不再自動提出它的主版號更新。

## v3.3.0 (2026-12-01)

### New Features

- 新增儲存格超連結。`ExternalHyperlink` 連到外部網址，只接受 `http`、`https` 與 `mailto`，其他 scheme 在建立時拋出 `ArgumentException`。`WorkbookHyperlink` 連到同一活頁簿內的工作表與儲存格，工作表名稱的引號與單引號跳脫由函式庫處理。兩者皆可設定 Tooltip。
- 新增 `Cell.HyperlinkGenerator`。`GridTemplate` 透過 `CreateCell(Action<Cell>)` 設定，`RecordSetTemplate<T>` 以 `UseHyperlink` 依每筆記錄產生連結，`DataTableTemplate` 以 `DataTableColumn.FieldHyperlinkGenerator` 依整列資料產生連結。超連結可與公式並用，合併儲存格的連結寫在左上角。
- 連結儲存格的外觀依 `CellStyle` 決定，不自動套用藍字與底線。新增 `CellStyleConfiguration.HyperlinkStyle` 預設樣式供自行套用。
- 新增 `RendererCapabilities.SupportsHyperlinks`，`ExcelRenderer` 宣告支援。Renderer 未宣告支援而文件使用超連結時，能力診斷回報 `SE-RENDERER-001`。
- 新增版面診斷 `SE-LAYOUT-007`，活頁簿內連結的目標工作表不存在於同一文件時回報，名稱比對不分大小寫。
- JSON 模板的 Grid 儲存格、RecordSet 與 DataTable 欄位支援 `Hyperlink`，以 `Url` 或 `SheetName` 擇一指定目標，`Cell` 預設為 `A1`。JSON Schema 同步支援，屬性名稱不分大小寫。

### 文件

- 新增 Grid、RecordSet 與 DataTable 的超連結用法、JSON `Hyperlink` 欄位說明與 `SE-LAYOUT-007` 診斷說明，預設樣式說明補上 `HyperlinkStyle`。

## v3.2.0 (2026-11-09)

### Behavior Changes

3.1 升級至 3.2 時可能觀察到下列行為變更，完整說明見 [Migration Notes](docs/articles/migration-notes.md#v31--v32)。

- 工作表有多個 templates 且包含 `RecordSetTemplate<T>` 或 `DataTableTemplate` 時，自動篩選的預設範圍改為第一個 `RecordSetTemplate<T>` 或 `DataTableTemplate` 的範圍，不再使用工作表已使用的範圍。只有單一 template 的工作表維持原行為。
- `CreateSheet` 產生唯一工作表名稱時改為不分大小寫比對，已有 `Sales` 時再建立 `SALES` 會得到 `SALES(1)`。
- `GetLayoutDiagnostics()` 與 `ValidateLayout()` 新增工作表名稱檢查，名稱不符合 Excel 規則時回報 `SE-LAYOUT-005`，名稱重複時回報 `SE-LAYOUT-006`。
- `RecordSetTemplate<T>` 的欄位以巢狀屬性路徑取值時，路徑中途的物件為 `null`，欄位值改為 `null`，先前會拋出 `ArgumentException`。`FromJson(...)` 建立的 RecordSet 不受影響，仍會拋出 `ArgumentException`。
- 清單資料驗證的項目含雙引號時自動跳脫，先前會產生無效的公式。清單來源超過 255 個字元時，ClosedXML renderer 會拋出說明長度與上限的 `ArgumentOutOfRangeException`。

### New Features

- 新增 Stream 與非同步匯出，`SpreadsheetDocument` 提供 `Export(Stream)`、`ExportAsync` 與 `ExportFileAsync`。非同步匯出先在記憶體完成 render 再寫入，失敗時不會寫入部分內容，也不會建立檔案。
- 新增 `ISpreadsheetStreamRenderer`，renderer 可直接將內容寫入 stream，未實作時退回 `byte[]` 輸出。`ExcelRenderer` 已實作此介面。
- 新增 `Export(ExportOptions)`，以 `ValidateLayout` 與 `ValidateCapabilities` 在匯出前驗證版面與 renderer 能力。版面與能力診斷合併為單一 `SpreadsheetLayoutException`，且不會呼叫 renderer。
- 新增 `BorderLineStyle` 與 `CellStyle.BorderStyle`，可指定外框線樣式。JSON style 與 JSON Schema 同步支援 `BorderStyle`。
- 新增 RecordSet 欄寬設定，`RecordSetColumnBase<T>.Width` 與 `RecordSetColumnCollection<T>.Add(..., double width)` 可指定欄寬。工作表以 `SetColumnWidth` 設定的欄寬優先，`MergedTemplate` 內的 RecordSet 不套用。
- 新增 `DataRowContext` 與 `DataTableColumn.FieldStyleContextGenerator`，DataTable 欄位樣式可取得整列資料。同時設定時優先於 `FieldStyleGenerator`。
- 新增 `SheetDefinition.AutoFilterRange`、`SetAutoFilterRange` 與 `SheetLayout.AutoFilterRange`，可明確指定自動篩選範圍。指定的範圍無效時，`GetLayoutDiagnostics()` 回報 `SE-LAYOUT-001`。
- 補上 `TryGetSheet` 的 `[NotNullWhen(true)]` 與 `GridTemplate.CreateCell` 的 `object?` nullable 標註。

### Bug Fixes

- 修正工作表上方有其他 templates 時，自動篩選套用到錯誤列的問題。
- 修正清單資料驗證項目含雙引號時產生無效公式的問題。
- 修正 `DataTableTemplate` 更換為欄位不同的 `DataTable` 後，匯出拋出例外的問題。更換後缺少既有欄位時會重建 `Columns`，資料列引用不存在的欄位時，改拋出列出可用欄位的 `ArgumentException`。
- 修正 `JsonTemplateRegistry` 與 `SpreadsheetManager` 並行存取時的執行緒安全問題。
- 修正 `DictionaryUtils` 遇到 indexer 與以 `new` 隱藏的屬性時拋出例外的問題。

### Performance

- 移除 `FieldColumn` 無限成長的快取，並以快取的成員存取器取值。
- `ExcelRenderer` 對單一儲存格套用樣式與資料驗證時不再建立 `IXLRange`。
- 模板組合表頭與資料儲存格改用 `Concat`，避免 `Union` 的雜湊去重。
- 快取 JSON 解析使用的已知紙張大小對照表。

### 文件

- 新增 NuGet 套件專用 README。
- README 補充 Stream、非同步與 `ExportOptions` 匯出用法。
- 補充目標框架、自動篩選範圍、清單驗證限制、巢狀欄位路徑為 `null`、欄寬限制、JSON 未支援項目與執行緒安全的說明。
- 新增 `SE-RENDERER-001` 診斷代碼說明與 v3.1 升級至 v3.2 的遷移說明。
- 修正文件範例錯誤，包含 `RecordContext.RowIndex` 的說明與公式範例列號、DI 範例缺少的 `using`。

### Build / CI

- 新增 `PublicApiAnalyzers`，並以 v3.1.0 的公開 API 建立 Shipped 基準。套件啟用 PackageValidation（以 3.1.0 為基準）、SourceLink 與 snupkg 符號套件。
- 發佈流程改為推送版本標籤時，驗證 nupkg 版號與標籤一致後建立 GitHub Release，並以 Trusted Publishing 發佈至 NuGet，不再使用 API Key。
- CI 改用 devops-templates 的 reusable workflow，並新增 ubuntu 建置矩陣。
- 文件網站改以 GitHub Pages artifact 部署。
- 新增 Dependabot 設定。

## v3.1.0 (2026-05-24)

### New Features

- 新增版面診斷與 Renderer 能力宣告，匯出前可檢查版面衝突與 renderer 支援狀態。
- 支援 JSON DataValidation 設定，可從 FromJson 流程建立資料驗證規則。
- 支援 JSON DataTable template，可透過 JSON 建立 DataTable 匯出模板。
- 支援 JSON Merged template，可透過 JSON 建立合併儲存格模板。
- 新增 JSON path diagnostics，JSON 解析錯誤可回報對應來源路徑。
- 新增 named style 與 JSON style inheritance，支援共用樣式與樣式繼承。
- 支援 JSON DataTable column value，可在 DataTable 欄位中指定固定值。
- 支援 DataTable 資料驗證，可在 DataTable 模板欄位設定驗證規則。
- 新增 FromJson JSON Schema，提供 JSON 模板格式驗證依據。

### Bug Fixes

- 修正模板欄位集合狀態與 DataTable 公式衝突防護。
- 補齊 FreezePanes JSON 型別診斷。
- 修正模板資料格可同時宣告值與公式的問題。

### 文件

- 補充 JSON 解析產生 Excel 章節。

## v3.0.0 (2026-03-29)

### New Features

- 實作 v3 核心模型與命名：
  - `SpreadsheetDocument` 取代舊版匯出入口。
  - `SheetDefinition` / `SheetLayout` 取代 `Sheeter` / `SheeterContext`。
  - `TemplateLayout` 取代 `TemplateContext`；`GetLayout()` 取代 `GetContext()`。
  - `ISpreadsheetRenderer` 成為新的渲染抽象。
- 新增 `SpreadsheetExporter.Renderer.ClosedXML`（取代舊版 `Excel.EPPlus` / `Excel.NPOI`）：
  - 使用 ClosedXML 輸出 `.xlsx`。
  - 支援樣式、合併儲存格、欄寬/列高、凍結窗格、自動篩選、資料驗證與工作表保護。
  - 進入點：`SpreadsheetManager.SetRenderer(() => new ExcelRenderer())`。
- 更新目標框架：
  - 核心與 ClosedXML renderer 套件改為 `net8.0` 與 `net10.0`。
- 新增 JSON 模板流程：
  - `SpreadsheetDocument.FromJson(...)` 可解析 `GridTemplate` 與 `RecordSetTemplate`。
  - 支援以 JSON 描述欄寬、頁面設定、模板與資料列。
- 改善 `RecordSetColumnCollection<T>` 階層欄位 API：
  - 新增 `GetLastColumn()` 方法，回傳最後一個欄位物件。
  - 新增 `Parent` 屬性，從子集合導覽回上層集合。
  - 新增 `RootColumns` 屬性，取得根集合。
  - 移除舊版 `AddChildToLastColumn(...)` 系列多載。
- 新增 `CellGenerator<out T>` delegate，取代 Cell 屬性上的 `Func<int, int, T>`，語義更明確。
- 更新 sample 與 benchmark 專案：
  - sample 改為展示 v3 + ClosedXML 的 Fluent API 與 JSON 基本用法。
  - benchmarks 改為量測 v3 模板建立與 ClosedXML 匯出流程。

### BREAKING CHANGES

- 移除舊版 `SpreadsheetExporter.Excel.EPPlus` 與 `SpreadsheetExporter.Excel.NPOI` solution 專案。
- `Sheeter`、`SheeterContext`、`ITemplate`、`ISpreadsheetExporter` 等 v2 API 已改為 v3 命名。
- `TemplateContext` 已重新命名為 `TemplateLayout`；所有模板的 `GetContext()` 已改為 `GetLayout()`。
- Renderer 套件改為 `CloudyWing.SpreadsheetExporter.Renderer.ClosedXML`，進入類別改為 `ExcelRenderer`。
- 核心與 renderer 套件不再支援 v2 時期的舊目標框架組合。
- `FreezePanes` 與 `IsAutoFilterEnabled` 相關設定已從 `RecordSetTemplate` 移至 `SheetDefinition` 。
- `RecordSetColumnCollection<T>` 的 `AddChildToLastColumn(...)` 系列多載已移除，請改用 `GetLastColumn().ChildColumns.Add(...)`。
- `Cell` 的四個 generator 屬性型別從 `Func<int, int, T>` 改為 `CellGenerator<T>`；現有 lambda 指派無需修改，但若有明確型別宣告需更新。

## v2.3.0 (2026-02-01)

### New Features

- 升級目標框架至 .NET 10 並重構文檔系統：
  - 將目標框架更新為 `net10.0` 和 `netstandard2.0`。
  - 遷移文檔系統從 DefaultDocumentation 至 DocFX。
  - 重構文檔結構，檔名英文化，內容保持繁體中文。
  - 優化文檔內容品質，套用 DocFX 最佳實踐（alerts、表格、改進章節層級）。
  - 更新導航結構並修正跨文件引用。

### BREAKING CHANGES

- 目標框架從 `net6.0` 升級至 `net10.0`。需要 .NET 10 SDK 才能建置專案。

> 注意：此次更新與之前版本不相容，請在升級前謹慎考慮。

## v2.2.0 (2026-01-21)

### New Features

- 新增 Sample 專案展示所有 SpreadsheetExporter 功能。
- 新增 Data Validation 功能支援。
- 新增 Freeze Panes 和 AutoFilter 功能：
  - TemplateContext 新增 FreezePanes 和 IsEnabledAutoFilter 屬性。
  - RecordSetTemplate 新增 IsFreezeHeader 和 IsEnabledAutoFilter 屬性。
  - SheeterContext 新增對應屬性以傳遞設定。
  - EPPlus 和 NPOI 匯出器實作相關功能。
- 新增 DataTableTemplate 支援 System.Data.DataTable：
  - DataTableTemplate: 主要範本類別。
  - DataTableColumn: 欄位定義類別。
  - DataTableColumnCollection: 欄位集合管理類別。
  - 支援自動從 DataTable schema 產生欄位。
- 新增 BenchmarkDotNet 效能基準測試專案（效能優化）：
  - 建立 benchmarks/SpreadsheetExporter.Benchmarks 專案，用於評估不同元件的效能表現。
  - TemplateBenchmarks: 比較 RecordSetTemplate、DataTableTemplate 和 GridTemplate 的效能。
  - ExporterBenchmarks: 比較 NPOI 和 EPPlus 的匯出效能（基本匯出和包含樣式）。
  - 測試資料量：100、1,000、10,000 列。
  - 記憶體診斷：包含 GC 回收次數和記憶體配置量分析。
- 優化 RecordSetTemplate 效能並改善 SpreadsheetManager 執行緒安全（效能優化）：
  - 修正多次列舉問題和不必要的鎖定，提升效能和執行緒安全性。
- 優化 GridTemplate 儲存格位置查找效能（效能優化）：
  - 在 CellCollection 新增 nextAvailableX 追蹤下一個可用 X 座標。
  - 每次新增儲存格後更新 nextAvailableX 為當前儲存格結束位置。
  - 減少 HashSet 查找次數，預期可減少 20-50% 位置查找時間。

### Bug Fixes

- 改善 NPOI ExcelExporter 資源管理和例外處理。
- 重構 DataColumnCollection 減少程式碼重複：
  - 提取 ApplyDefaultStyles 輔助方法處理共同初始化邏輯。
  - 簡化 13 個公開方法的實作。
  - 改善程式碼可維護性，保持完全向後相容。
- 將測試框架從 FluentAssertions 遷移到 NUnit Assert：
  - 移除 FluentAssertions 套件依賴。
  - 改用 NUnit 內建的 Assert.That() 和 Assert.Throws() 語法。
  - 修正物件比較問題。
- 優化例外處理與型別安全，並統一欄寬設定：
  - 新增 Excel 欄寬單位常數，統一欄寬設定方式。
  - 強化型別轉換、合併格衝突等例外處理與錯誤訊息。
  - 實作 CellStyle 預設字型集中管理，並將 DefaultCellStyles 改為 Lazy 初始化。
  - 修正常數拼字 (AutoFiteRowHeight -> AutoFitRowHeight) 並保留舊屬性以維持相容性。
  - 改善 Null 判斷與多型覆寫機制，並於取值失敗時列出可用屬性以提升除錯效率。
  - 補充與修正多處 XML API 文件註解。
- 新增 SpreadsheetManager 單元測試和 ExcelVerifier 輔助工具。
