# Migration Notes

本文整理 `SpreadsheetExporter` 各版本之間的升級重點。

## v2 → v3

### 核心命名調整

- `Sheeter` 改為 `SheetDefinition`
- `SheeterContext` 改為 `SheetLayout`
- `TemplateContext` 改為 `TemplateLayout`
- `GetContext()` 改為 `GetLayout()`
- `ITemplate` 改為 `ISheetTemplate`
- `ISpreadsheetExporter` / `ExporterBase` 改為 `ISpreadsheetRenderer`

### Renderer 與套件調整

v3 將 renderer 抽離成 `ISpreadsheetRenderer`，並以 `SpreadsheetExporter.Renderer.ClosedXML` 作為目前的 `.xlsx` 輸出實作。

- 舊的 EPPlus / NPOI solution 專案已移除
- 請改用 `CloudyWing.SpreadsheetExporter.Renderer.ClosedXML`
- 使用入口改為 `ExcelRenderer`

若是非 DI 專案，可透過 `SpreadsheetManager.SetRenderer(...)` 完成初始化：

```csharp
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
SpreadsheetDocument document = SpreadsheetManager.CreateDocument();
```

若是 DI 專案，則可直接註冊 `ISpreadsheetRenderer`，並在使用處建立 `SpreadsheetDocument`：

```csharp
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;
using Microsoft.Extensions.DependencyInjection;

ServiceCollection services = new();
services.AddSingleton<ISpreadsheetRenderer>(_ => new ExcelRenderer());

ServiceProvider serviceProvider = services.BuildServiceProvider();
ISpreadsheetRenderer renderer = serviceProvider.GetRequiredService<ISpreadsheetRenderer>();

SpreadsheetDocument document = new(renderer);
```

### 工作表層級設定調整

`FreezePanes` 與 `IsAutoFilterEnabled` 在 v3 屬於 `SheetDefinition` 的設定，不再掛在 `RecordSetTemplate`。

```csharp
SheetDefinition sheet = document.CreateSheet("Orders");
sheet
    .SetFreezePanes(0, 1)
    .SetAutoFilterEnabled();
```

### RecordSet 階層欄位調整

`RecordSetColumnCollection<T>` 移除了 `AddChildToLastColumn(...)` 系列多載，改為先取得最後一個欄位，再對其 `ChildColumns` 操作。

```csharp
template.Columns
    .Add("Order Info")
    .GetLastColumn().ChildColumns
        .Add("Order ID", static x => x.OrderId)
        .Add("Customer", static x => x.Customer);
```

### Cell Generator 型別調整

`Cell` 上的 generator 屬性型別已從 `Func<int, int, T>` 改為 `CellGenerator<T>`。

多數直接寫 lambda 的情境通常不需要改寫，但若有明確宣告舊 delegate 型別，請一併更新。

## v3.1 → v3.2

本節整理既有程式碼升級後可能觀察到的行為變更。新增的 API 請參考各主題文件。

### 自動篩選的預設範圍

工作表有多個 templates，且其中包含 `RecordSetTemplate<T>` 或 `DataTableTemplate` 時，`SetAutoFilterEnabled()` 的篩選範圍為第一個 `RecordSetTemplate<T>` 或 `DataTableTemplate` 的範圍（表頭到最後一筆資料），不再使用工作表已使用的範圍。只有單一 template 的工作表維持原行為。需要指定其他範圍時，使用 `SetAutoFilterRange(...)`，詳見 [SheetDefinition](sheet-definition.md)。

### 工作表名稱

- `CreateSheet` 比對重複名稱時不分大小寫。已有 `Sales` 時再建立 `SALES`，會得到 `SALES(1)`。
- `GetLayoutDiagnostics()` 與 `ValidateLayout()` 新增 `SE-LAYOUT-005`（名稱不符合 Excel 規則）與 `SE-LAYOUT-006`（名稱重複）。呼叫這兩個 API 的既有程式碼，若工作表名稱違反規則，升級後會收到診斷或 `SpreadsheetLayoutException`。

### 巢狀欄位路徑

`RecordSetTemplate<T>` 的欄位以巢狀屬性運算式或字串路徑取值時，路徑中途的物件為 `null`，欄位值為 `null`。先前會拋出 `ArgumentException`。`FromJson(...)` 建立的 `RecordSet` 不在此變更範圍，`FieldKey` 路徑中途為 `null` 時仍會拋出 `ArgumentException`。

### 清單資料驗證

- 清單項目含雙引號時會自動跳脫，先前會產生無效的公式。
- 清單來源（含前後雙引號）超過 255 個字元時，ClosedXML renderer 會拋出 `ArgumentOutOfRangeException`。

## v3.4 → v3.5

本節整理既有程式碼升級後可能觀察到的行為變更。新增的 API 請參考各主題文件。

### 預設字型與欄寬

`SpreadsheetDocument.DefaultFont` 不是 Calibri 11 時，`ExcelRenderer` 會讓活頁簿的 Normal 樣式改用該字型。Excel 以 Normal 字型換算欄寬，同樣的欄寬數值在畫面上的寬度會隨字型改變。`DefaultFont` 為 `null` 或等同 Calibri 11 時，輸出與先前版本相同。

### 匯出時的版面建立順序

匯出時先建立全部工作表的 `SheetLayout`，再交給 renderer。template 的 `GetLayout()` 拋出的例外，會在呼叫 renderer 之前拋出。

### CellRange 的有效範圍

- `CellRange.IsValid` 另要求範圍不超出 Excel 工作表的 16,384 欄與 1,048,576 列，起點加大小超過整數上限時也視為無效。`Intersects` 對這類範圍回傳 `false`。
- `GetLayoutDiagnostics()` 與 `ValidateLayout()` 對超出上限的儲存格範圍與自動篩選範圍回報 `SE-LAYOUT-001`。呼叫這兩個 API，或以 `ExportOptions.ValidateLayout` 啟用驗證匯出的既有程式碼，若範圍超出上限，升級後會收到診斷或 `SpreadsheetLayoutException`。
- 未啟用驗證時，`ExcelRenderer` 遇到無效的自動篩選範圍會略過自動篩選。先前會直接交給 ClosedXML 建立範圍。

## v3.5 → v3.6

本節整理既有程式碼升級後可能觀察到的行為變更。新增的 API 請參考各主題文件。

### 超連結 generator 的呼叫時點

匯出時，函式庫先呼叫每個儲存格的超連結 generator 以解析 `AnchorHyperlink`，再呼叫 renderer。`GetLayoutDiagnostics()` 對每個儲存格呼叫超連結 generator 兩次。generator 須無副作用且每次回傳相同結果。

### 儲存格清單的列舉次數

工作表只有一個模板時，匯出在呼叫 renderer 之前會多列舉一次 `TemplateLayout.Cells`。工作表含超連結時另外列舉一次，並先建成清單再交給 renderer。自訂模板若在列舉時才產生儲存格，清單須能重複列舉，且每次內容相同。

### Renderer 能力檢查

`GetRendererCapabilityDiagnostics()`，以及 `ExportOptions.ValidateCapabilities` 啟用的匯出，需要判斷儲存格是否使用單邊框線或 `BorderColor`。renderer 未宣告 `SupportsCellBorderSides` 時，每個儲存格的 `CellStyleGenerator` 最多多呼叫一次，找到第一個使用這些設定的儲存格後不再呼叫。

自訂 renderer 支援本版新增的功能時，須在 `RendererCapabilities` 宣告對應的旗標，否則使用該功能的文件會收到 `SE-RENDERER-001`。旗標清單見 [Renderer 能力宣告](spreadsheet-document.md#renderer-能力宣告)。

列印範圍使用獨立的 `SupportsPrintArea`，宣告 `SupportsPageSettings` 不代表支援列印範圍。

### 列印範圍與 `ExcelRenderer` 子類別

`ExcelRenderer` 子類別若在 `OnSheetCreated` 自行設定列印範圍，改用 [`SheetDefinition.PrintArea`](sheet-definition.md#列印範圍) 時須移除原本的設定，否則檔案會有兩個列印範圍。未使用 `PrintArea` 時行為不變。

### JSON 字串含不成對的代理字元

`FromJson(...)` 與內建 parser 讀取的字串值或屬性名稱以跳脫序列寫入不成對的代理字元（例如 `"\ud800"`）時，會拋出 `FormatException`，訊息附 `SE-JSON-003` 與 JSON path。先前會拋出沒有診斷代碼的 `InvalidOperationException`，以 `catch (InvalidOperationException)` 處理這類輸入的既有程式碼須改為攔截 `FormatException`。屬性名稱無法解碼時，路徑指向該屬性所在的物件。自訂 JSON parser 自行呼叫 `JsonElement.GetString()` 時不在此變更範圍。

### JSON 物件含空白的屬性名稱

`ColumnWidths`、`Metadata`、`Records`，以及儲存格 `Value` 等可放入物件的值，含有空白的屬性名稱（例如 `{ "": 1 }`）時，會拋出 `FormatException`，訊息附 `SE-JSON-003` 與該物件的 JSON path。先前會拋出沒有診斷代碼的 `ArgumentException`，以 `catch (ArgumentException)` 處理這類輸入的既有程式碼須改為攔截 `FormatException`。

## v3.6 → v3.7

### 公式無法解析時的輸出

開啟 `EvaluateFormulas` 時，先前活頁簿內只要有一個無法解析的公式，整份檔案的公式就都沒有計算結果。現在該儲存格保留原公式、沒有結果，引用它的公式也沒有結果，其餘公式寫入計算結果，少數例外見 [公式診斷](spreadsheet-document.md#公式診斷) 的限制。讀取計算結果的程式或檢視器會看到先前沒有的值。

開啟 `EvaluateFormulas` 時，公式在存檔前逐一檢查能否解析，匯出時間隨公式數量增加。

### 含循環參照的檔案

開啟 `EvaluateFormulas` 且活頁簿含循環參照，或引擎沒有實作的運算時，先前 Excel 可能無法開啟輸出檔。現在文字、布林值與錯誤值的結果都帶有型別，Excel 可以開啟檔案。

### 把參照傳給 `N` 的公式沒有結果

開啟 `EvaluateFormulas` 時，`N(A2)` 這類把參照傳給 `N` 的公式不再寫入結果，引用它的公式也沒有結果。先前計算引擎讀錯儲存格，可能寫入錯誤的數字。Excel 開啟檔案時會自行計算，顯示的數字正確。直接讀取計算結果的程式須改用不含 `N` 的寫法，例如儲存格內容是數字時，以 `A2` 取代 `N(A2)`。

### 文字結果含控制字元的公式

開啟 `EvaluateFormulas` 時，公式的文字結果如果含控制字元等 XML 不允許的字元（例如 `CHAR(7)`），先前匯出會拋出 `ArgumentException`。現在匯出照常完成，該儲存格與引用它的公式沒有結果。`ExcelRenderer` 子類別設定陣列公式後，又把範圍的第一格改成其他內容時，仍可能拋出例外。

### 無法解析的公式不再使匯出拋出 `ParsingException`

template 中無法解析的公式如果文字含有較新函式的名稱，例如 `'[Book.xlsx]Sheet1'!A1` 與 `CONCATENATE(1，2)`（判定方式見 [輸出前計算公式](spreadsheet-document.md#輸出前計算公式)），匯出照常完成，該儲存格保留公式、沒有結果，不論 `EvaluateFormulas` 是否開啟。以 `ParsingException` 擋下錯誤公式的程式，須開啟 `EvaluateFormulas` 並改用 [公式診斷](spreadsheet-document.md#公式診斷)。子類別在 `OnSheetCreated` 自行設定公式時拋出的例外不變。

`ExcelRenderer` 子類別在 `OnSheetCreated` 讀取這類儲存格時，取得的是暫代公式，值為 `#N/A`。檔案寫入原公式，子類別改寫該儲存格時以改寫後的內容為準。以讀到的暫代公式組成的新公式不會還原。

`ExcelRenderer` 子類別建立 Excel 表格，且表格內有無法解析的公式（例如 `SUM(1，2)`）時，匯出同樣照常完成，不論 `EvaluateFormulas` 是否開啟。

### `Export(Stream)` 的記憶體緩衝

活頁簿有無法解析或沒有寫入結果的公式時，`ExcelRenderer` 可能先於記憶體中建立完整檔案再寫入 stream，記憶體用量接近匯出 `byte[]`。會這樣處理的情況見 [匯出至 Stream](spreadsheet-document.md#匯出至-stream)。

### 公式診斷與自訂 renderer

[公式診斷](spreadsheet-document.md#公式診斷) 預設關閉。自訂 renderer 要提供診斷時，實作 `ISpreadsheetFormulaDiagnosticsRenderer`，並在 `RendererCapabilities` 宣告 `SupportsFormulaDiagnostics`。啟用診斷而 renderer 沒有實作介面時，匯出拋出 `NotSupportedException`。實作了介面，也實作了 `ISpreadsheetRendererWithCapabilities`，但沒有宣告該旗標時，一般匯出照常取得診斷，啟用 `ExportOptions.ValidateCapabilities` 的匯出會收到 `SE-RENDERER-001`。

`ExcelRenderer` 子類別若重新實作 `ISpreadsheetRenderer.Render` 處理輸出位元組，啟用診斷的匯出不會經過該實作，須一併重新實作 `RenderWithFormulaDiagnostics`。

## 相關文件

- [入門指南](getting-started.md)
- [SpreadsheetDocument（文件）](spreadsheet-document.md)
- [SheetDefinition（工作表）](sheet-definition.md)
- [Templates（範本）](templates.md)
