# SpreadsheetDocument

`SpreadsheetDocument` 代表一份試算表文件，負責管理工作表定義並協調最終渲染輸出。

## 建立文件

若是非 DI 專案，建議使用 `SpreadsheetManager` 作為啟動入口：

透過 `SpreadsheetManager.CreateDocument()` 建立文件：

```csharp
SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());

SpreadsheetDocument document = SpreadsheetManager.CreateDocument();
```

若你的專案已使用 DI，也可直接傳入 renderer 實例建立：

```csharp
SpreadsheetDocument document = new SpreadsheetDocument(new ExcelRenderer());
```

例如在 DI 組合根解析 renderer 後建立：

```csharp
ISpreadsheetRenderer renderer = serviceProvider.GetRequiredService<ISpreadsheetRenderer>();
SpreadsheetDocument document = new SpreadsheetDocument(renderer);
```

## 文件層級設定

| 屬性 | 說明 |
| --- | --- |
| `Properties` | 文件屬性，包含 `Title`、`Author`、`Company` 與 `Subject` |
| `DefaultFont` | 活頁簿的預設字型，對應 Excel 的 Normal 樣式；未指定字型的儲存格使用此字型，Excel 也依此字型換算欄寬的像素寬度。`null` 代表使用 renderer 預設值 |
| `DefaultSheetName` | 自動產生工作表名稱時使用的前綴（預設值：「工作表」） |
| `Styles` | 文件層級 named styles，供 JSON template 以 style name 引用 |
| `ContentType` | 匯出格式的 MIME 類型，來自 renderer |
| `FileNameExtension` | 匯出格式的副檔名（含前置點），來自 renderer |

```csharp
SpreadsheetDocument document = SpreadsheetManager.CreateDocument();
document.DefaultFont = new CellFont("Calibri", 11);
document.DefaultSheetName = "Sheet";
```

文件屬性可透過 `Properties` 逐一設定，或以 `ConfigureProperties` 一次設定：

```csharp
document.ConfigureProperties(properties => {
    properties.Title = "銷售報表";
    properties.Author = "業務部";
    properties.Company = "CloudyWing";
    properties.Subject = "第一季";
});
```

值為 `null` 或空字串時不寫入檔案。含有 XML 不允許的字元時拋出 `ArgumentException`。

匯出時需要找出沒有結果或結果為錯誤值的公式，可呼叫 `SetFormulaDiagnosticsEnabled()`，見 [公式診斷](#公式診斷)。

文件層級 named styles 可透過 `UseStyles(...)` 設定：

```csharp
SpreadsheetStyleRegistry styles = new();
styles.Set("Header", new CellStyle(
    HasBorder: true,
    Font: new CellFont("Calibri", 12, Style: FontStyles.Bold)
));

document.UseStyles(styles);
```

## 工作表管理

### 建立工作表

```csharp
// 建立指定名稱的工作表
SheetDefinition sheet = document.CreateSheet("銷售報表");

// 建立指定名稱與預設列高的工作表
SheetDefinition sheet = document.CreateSheet("銷售報表", defaultRowHeight: 20);

// 自動命名（依序產生「工作表1」、「工作表2」等）
SheetDefinition sheet = document.CreateSheet();
```

若傳入重複名稱，會自動加上序號後綴（例如 `銷售報表(1)`）。名稱比對不分大小寫，與 Excel 規則一致，因此 `Sales` 與 `SALES` 也視為重複。

### 存取工作表

```csharp
// 取得最後一個工作表（若無則自動建立）
SheetDefinition last = document.LastSheet;

// 依零基索引取得
SheetDefinition first = document.GetSheet(0);

// 安全取得
if (document.TryGetSheet(0, out SheetDefinition? sheet)) {
    // 回傳 true 時 sheet 不為 null
    Console.WriteLine(sheet.SheetName);
}
```

## 版面診斷

`GetLayoutDiagnostics()` 可在匯出前檢查工作表版面。此方法只回傳診斷結果，不會輸出檔案，也不會改變文件內容。

```csharp
IReadOnlyList<LayoutDiagnostic> diagnostics = document.GetLayoutDiagnostics();

foreach (LayoutDiagnostic diagnostic in diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
```

若希望在發現診斷結果時直接中止流程，可使用 `ValidateLayout()`：

```csharp
try {
    document.ValidateLayout();
    document.ExportFile($"output{document.FileNameExtension}");
} catch (SpreadsheetLayoutException ex) {
    foreach (LayoutDiagnostic diagnostic in ex.Diagnostics) {
        Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
    }
}
```

目前診斷範圍包含：

- 儲存格 range 座標或大小是否有效，超出工作表上限 1,048,576 列或 16,384 欄的範圍也視為無效。
- 儲存格 range 是否重疊。
- 同一儲存格是否同時定義 value 與 formula。
- 欄寬與列高是否使用有效值。
- 工作表名稱是否符合 Excel 規則（`SE-LAYOUT-005`）：不可空白、最多 31 個字元、不可包含 `[ ] : * ? / \`，也不可以單引號開頭或結尾。
- 工作表名稱是否重複（`SE-LAYOUT-006`），比對時不分大小寫。
- 活頁簿內超連結的目標工作表是否存在於同一份文件（`SE-LAYOUT-007`），比對時不分大小寫。同一張來源工作表對同一個不存在的目標只回報一次。
- 自動篩選的指定範圍是否有效（`SE-LAYOUT-001`），超出工作表上限 1,048,576 列或 16,384 欄的範圍也視為無效。
- 重複標題列的指定範圍是否有效（`SE-LAYOUT-001`），超出工作表上限 1,048,576 列的範圍也視為無效。
- 列印範圍是否有效（`SE-LAYOUT-001`），超出工作表上限 1,048,576 列或 16,384 欄的範圍也視為無效。
- 手動分頁數量是否超過工作表上限 1024（`SE-LAYOUT-008`）。
- `AnchorHyperlink` 指定的錨點是否存在，且所在位置是否有效（`SE-LAYOUT-009`）。所在工作表名稱空白，或欄、列座標超出工作表範圍時視為位置無效。每個使用該連結的儲存格各回報一筆。
- 錨點名稱是否重複（`SE-LAYOUT-010`），比對時區分大小寫，第一個宣告之後的每個宣告各回報一筆。
- 頁首或頁尾是否超過 255 字（`SE-LAYOUT-011`），見 [頁首與頁尾](sheet-definition.md#頁首與頁尾)。

診斷代碼定義於 `LayoutDiagnosticCodes`：

| 代碼 | 常數 | 說明 |
| --- | --- | --- |
| `SE-LAYOUT-001` | `InvalidCellRange` | 儲存格 range、自動篩選範圍、重複標題列範圍或列印範圍的座標或大小無效 |
| `SE-LAYOUT-002` | `OverlappingCellRange` | 儲存格 range 重疊 |
| `SE-LAYOUT-003` | `ValueAndFormulaConflict` | 同時定義 value 與 formula |
| `SE-LAYOUT-004` | `InvalidDimension` | 欄寬或列高無效 |
| `SE-LAYOUT-005` | `InvalidSheetName` | 工作表名稱不符合 Excel 規則 |
| `SE-LAYOUT-006` | `DuplicateSheetName` | 工作表名稱重複（不分大小寫） |
| `SE-LAYOUT-007` | `HyperlinkTargetSheetNotFound` | 活頁簿內超連結的目標工作表不存在（不分大小寫） |
| `SE-LAYOUT-008` | `TooManyPageBreaks` | 手動分頁數量超過工作表上限 1024，匯出時一律拋出例外 |
| `SE-LAYOUT-009` | `AnchorNotFound` | 錨點連結指定的錨點不存在或所在位置無效，匯出時一律拋出例外 |
| `SE-LAYOUT-010` | `DuplicateAnchor` | 錨點名稱重複（區分大小寫），匯出時一律拋出例外 |
| `SE-LAYOUT-011` | `HeaderFooterTooLong` | 頁首或頁尾超過 255 字，匯出時一律拋出例外 |
| `SE-RENDERER-001` | `UnsupportedRendererCapability` | renderer 不支援文件使用的功能，由 `GetRendererCapabilityDiagnostics()` 回報 |

`CreateSheet` 只會在建立時避開重複名稱；透過 `SheetName` 或 `SetSheetName` 改名時不會檢查，請在匯出前以診斷 API 確認。

檢查超連結目標時會呼叫儲存格的超連結 generator。匯出時每個儲存格呼叫一次，`Export(ExportOptions)` 啟用 `ValidateLayout` 時另加一次，`GetLayoutDiagnostics()` 呼叫兩次。generator 須無副作用且每次回傳相同結果。未呼叫診斷 API 就直接 `Export()` 時，指向不存在工作表的連結仍會寫入檔案。

`Export()` 不會自動呼叫 `ValidateLayout()`，只檢查匯出時一律拋出例外的項目（`SE-LAYOUT-008` 至 `SE-LAYOUT-011`）。需要 render 前驗證時，由呼叫端明確呼叫診斷 API，或改用 `Export(ExportOptions)`：

```csharp
byte[] bytes = document.Export(new ExportOptions {
    ValidateLayout = true,
    ValidateCapabilities = true
});
```

| 選項 | 預設值 | 說明 |
| --- | --- | --- |
| `ValidateLayout` | `false` | render 前檢查 `GetLayoutDiagnostics()` 的診斷 |
| `ValidateCapabilities` | `false` | render 前檢查 `GetRendererCapabilityDiagnostics()` 的診斷 |

發現診斷時拋出 `SpreadsheetLayoutException`，`Diagnostics` 會同時包含版面與 renderer 能力的診斷，且不會呼叫 renderer。啟用驗證時每個 template 的 `GetLayout()` 只計算一次，驗證與 render 共用同一份結果。`ExportOptions.Default` 不做選用的驗證，與 `Export()` 相同，`SE-LAYOUT-008` 至 `SE-LAYOUT-011` 仍會檢查，見下方說明。`Export(Stream)` 與非同步匯出不提供此選項，需要時請先呼叫 `ValidateLayout()`。

手動分頁數量超過工作表上限（`SE-LAYOUT-008`）時，不論是否啟用驗證，所有匯出方法都會在呼叫 renderer 前拋出 `SpreadsheetLayoutException`，不寫入 stream，也不建立檔案。Excel 會把超過上限的檔案判定為損毀，修復後移除全部手動分頁。

錨點不存在或所在位置無效（`SE-LAYOUT-009`）、名稱重複（`SE-LAYOUT-010`）或頁首頁尾超過上限（`SE-LAYOUT-011`）時同樣一律拋出 `SpreadsheetLayoutException`，不呼叫 renderer。

## 匯出

### 匯出至位元組陣列

適用於網頁回應或記憶體內處理：

```csharp
public IActionResult Download() {
    SpreadsheetDocument document = SpreadsheetManager.CreateDocument();
    SheetDefinition sheet = document.CreateSheet("報表");
    sheet.AddTemplate(BuildTemplate());

    return File(
        document.Export(),
        document.ContentType,
        $"report{document.FileNameExtension}"
    );
}
```

### 匯出至檔案

```csharp
// 若檔案存在則覆寫（預設）
document.ExportFile($@"C:\Reports\output{document.FileNameExtension}");

// 若檔案存在則拋出 IOException
document.ExportFile(
    $@"C:\Reports\output{document.FileNameExtension}",
    SpreadsheetFileMode.CreateNew
);
```

**SpreadsheetFileMode 選項：**

- `Create` - 建立新檔案，若存在則覆寫（預設）
- `CreateNew` - 建立新檔案，若存在則拋出例外

### 匯出至 Stream

`Export(Stream)` 將結果寫入呼叫端提供的可寫入 stream，方法不會關閉 stream：

```csharp
using FileStream stream = File.Create($"report{document.FileNameExtension}");
document.Export(stream);
```

Renderer 實作 `ISpreadsheetStreamRenderer` 時（例如 `ExcelRenderer`）會直接寫入 stream，不另外建立 `byte[]`。若 render 中途失敗，stream 可能已寫入部分內容。只實作 `ISpreadsheetRenderer` 的 renderer 會先取得 `byte[]` 再寫入 stream。

但 `ExcelRenderer` 在下列任一情況會先於記憶體中建立完整檔案再寫入 stream，記憶體用量接近匯出 `byte[]`：

- `DefaultFont` 指定的字型名稱或字級與 Calibri 11 不同。
- `EvaluateFormulas` 開啟，且至少一個公式無法解析。
- `EvaluateFormulas` 開啟，且有公式沒有寫入結果，例如循環參照、把參照傳給 `N`，或文字結果含控制字元。
- template 有無法解析、且文字中含有較新函式名稱的公式（見 [輸出前計算公式](#輸出前計算公式)），不論 `EvaluateFormulas` 是否開啟。
- `ExcelRenderer` 子類別建立 Excel 表格，且表格內有無法解析的公式，不論 `EvaluateFormulas` 是否開啟。

啟用 [公式診斷](#公式診斷) 而 renderer 沒有實作 `ISpreadsheetFormulaDiagnosticsRenderer` 時，拋出 `NotSupportedException`，stream 不會寫入任何內容。

`stream` 為 `null` 時拋出 `ArgumentNullException`，stream 不可寫入時拋出 `ArgumentException`，尚未建立任何工作表時拋出 `SheetDefinitionNotFoundException`。非同步匯出的 `ExportAsync` 同樣適用。

### 非同步匯出

`ExportAsync` 與 `ExportFileAsync` 先在呼叫端執行緒於記憶體中完成 render，再以非同步方式寫入目標，因此 render 失敗時不會寫入部分內容，也不會建立或覆寫檔案：

```csharp
public async Task DownloadAsync(HttpResponse response, CancellationToken cancellationToken) {
    SpreadsheetDocument document = BuildDocument();

    response.ContentType = document.ContentType;
    await document.ExportAsync(response.Body, cancellationToken);
}

await document.ExportFileAsync(
    $"report{document.FileNameExtension}",
    SpreadsheetFileMode.CreateNew,
    cancellationToken
);
```

`CancellationToken` 會在開始 render 前與寫入時檢查；render 本身為同步運算，不會中途取消。

### 自訂 stream renderer

自訂 renderer 可額外實作 `ISpreadsheetStreamRenderer`，讓 `Export(Stream)` 與非同步匯出直接寫入 stream：

```csharp
public sealed class CsvRenderer : ISpreadsheetStreamRenderer {
    public string ContentType => "text/csv";

    public string FileNameExtension => ".csv";

    public byte[] Render(IEnumerable<SheetLayout> layouts) {
        using MemoryStream stream = new();
        Render(layouts, stream);
        return stream.ToArray();
    }

    public void Render(IEnumerable<SheetLayout> layouts, Stream stream) {
        using StreamWriter writer = new(stream, leaveOpen: true);
        foreach (Cell cell in layouts.First().Cells) {
            writer.WriteLine(Convert.ToString(cell.GetValue(), CultureInfo.InvariantCulture));
        }
    }
}
```

## 從 JSON 建立文件

`SpreadsheetDocument.FromJson` 可從 JSON 字串直接建立完整文件，適合將報表結構外部化配置：

```csharp
string json = File.ReadAllText("report-template.json");
SpreadsheetDocument document = SpreadsheetDocument.FromJson(json);
document.ExportFile($"output{document.FileNameExtension}");
```

若要讓 JSON template 引用程式碼中建立的文件層級 named styles，可傳入 `SpreadsheetStyleRegistry`：

```csharp
SpreadsheetStyleRegistry styles = new();
styles.Set("Header", new CellStyle(
    HasBorder: true,
    Font: new CellFont("Calibri", 12, Style: FontStyles.Bold)
));

SpreadsheetDocument document = SpreadsheetDocument.FromJson(json, styles);
```

JSON 格式為工作表陣列，目前支援 `Grid`、`RecordSet`、`DataTable` 與 `Merged` 四種 template 類型：

JSON Schema 可參考 [`spreadsheet-exporter.schema.json`](../schemas/spreadsheet-exporter.schema.json)。因為 JSON root 是工作表陣列，不建議把 `$schema` 寫入同一份 template；建議在編輯器設定中將該 schema 綁定到 template 檔案。

```json
[
  {
    "SheetName": "Report",
    "DefaultRowHeight": 20,
    "ColumnWidths": [
      { "Index": 0, "Width": 18 },
      { "Index": 1, "Width": 24 }
    ],
    "Templates": [
      {
        "Type": "Grid",
        "Rows": [
          {
            "Height": 24,
            "Cells": [
              { "Value": "標題", "ColumnSpan": 2, "Style": { "HorizontalAlignment": "Center" } }
            ]
          }
        ]
      }
    ]
  }
]
```

### 工作表層級支援欄位

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `SheetName` | `string` | 工作表名稱；省略時會自動命名 |
| `DefaultRowHeight` | `number` | 工作表預設列高 |
| `Password` | `string` | 工作表保護密碼 |
| `FreezePanes` | `object` | 凍結窗格設定，需同時提供 `Row` 與 `Column` |
| `IsAutoFilterEnabled` | `boolean` | 啟用自動篩選 |
| `ColumnWidths` | `object` / `array` | 欄寬設定，可用索引物件或 `{ Index, Width }` 陣列 |
| `IsRepeatHeaderRowsEnabled` | `boolean` | 啟用重複標題列；未提供 `RepeatHeaderRows` 時，範圍由第一個表格 template 的標題列判定 |
| `RepeatHeaderRows` | `object` | 重複標題列的範圍，需同時提供 `Row` 與 `RowSpan`（零基列索引與列數）；未提供 `IsRepeatHeaderRowsEnabled` 時同時啟用重複標題列，`IsRepeatHeaderRowsEnabled` 為 `false` 時維持停用 |
| `PrintArea` | `object` | 列印範圍，需同時提供 `Row`、`Column`、`RowSpan` 與 `ColumnSpan`（零基索引與列數、欄數） |
| `PageSettings` | `object` | 列印設定，支援 `PageOrientation`、`PaperSize`、`FitToPagesWide`、邊界、水平置中與頁首頁尾 |
| `Metadata` | `object` | 附加自訂資料，供 renderer 或擴充邏輯讀取 |
| `Styles` | `object` | 工作表層級 named styles，供 template 以 style name 引用 |
| `Templates` | `array` | 工作表上的 template 定義，每個 template 可設定 `StartsOnNewPage` |

`PageSettings` 的邊界與頁首頁尾寫法如下。各欄位的語意與限制見 [頁面設定](sheet-definition.md#頁面設定)：

```json
[
  {
    "PageSettings": {
      "TopMargin": 1,
      "BottomMargin": 0.75,
      "LeftMargin": 0.5,
      "RightMargin": 0.5,
      "IsHorizontallyCentered": true,
      "Header": { "Left": "A&B 公司" },
      "Footer": {
        "Center": ["第 ", { "Field": "PageNumber" }, " 頁，共 ", { "Field": "TotalPages" }, " 頁"]
      }
    },
    "Templates": []
  }
]
```

- `TopMargin`、`BottomMargin`、`LeftMargin`、`RightMargin` 為數字或 `null`。
- `Header` 與 `Footer` 為物件或 `null`，區段為 `Left`、`Center`、`Right`。
- 區段值為字串、陣列或 `null`。陣列元素為字串，或 `Field` 為 `PageNumber` 或 `TotalPages` 的物件。

`FreezePanes` 範例：

```json
{
  "FreezePanes": {
    "Row": 1,
    "Column": 0
  }
}
```

`ColumnWidths` 可用兩種格式：

```json
{
  "ColumnWidths": {
    "0": 18,
    "1": 24
  }
}
```

```json
{
  "ColumnWidths": [
    { "Index": 0, "Width": 18 },
    { "Index": 1, "Width": 24 }
  ]
}
```

列印設定範例。`IsRepeatHeaderRowsEnabled` 與 `RepeatHeaderRows` 的語意見 [重複標題列](sheet-definition.md#重複標題列)。`PrintArea` 的語意見 [列印範圍](sheet-definition.md#列印範圍)。`StartsOnNewPage` 讓該 template 從新的一頁開始，語意見 [手動分頁](sheet-definition.md#手動分頁)：

```json
[
  {
    "SheetName": "Orders",
    "PageSettings": {
      "PageOrientation": "Landscape",
      "FitToPagesWide": 1
    },
    "RepeatHeaderRows": { "Row": 1, "RowSpan": 1 },
    "PrintArea": { "Row": 0, "Column": 0, "RowSpan": 3, "ColumnSpan": 1 },
    "Templates": [
      {
        "Type": "Grid",
        "Rows": [
          { "Cells": [ { "Value": "Order Summary" } ] }
        ]
      },
      {
        "Type": "RecordSet",
        "StartsOnNewPage": true,
        "Columns": [
          { "HeaderText": "Id", "FieldKey": "Id" }
        ],
        "Records": [
          { "Id": 1 }
        ]
      }
    ]
  }
]
```

### Grid template 支援欄位

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `Type` | `string` | 固定為 `Grid` |
| `Rows` | `array` | 列定義 |
| `Rows[].Height` | `number` | 該列列高 |
| `Rows[].Cells` | `array` | 儲存格定義 |
| `Rows[].Cells[].Value` | `any` | 固定值 |
| `Rows[].Cells[].Formula` | `string` | 公式字串 |
| `Rows[].Cells[].ColumnSpan` | `number` | 欄合併數，預設 `1` |
| `Rows[].Cells[].RowSpan` | `number` | 列合併數，預設 `1` |
| `Rows[].Cells[].StyleName` | `string` | named style 名稱 |
| `Rows[].Cells[].Style` | `object` | 儲存格樣式 |
| `Rows[].Cells[].DataValidation` | `object` | 儲存格資料驗證 |
| `Rows[].Cells[].Hyperlink` | `object` | 儲存格超連結 |

`Grid` 的 `Value` 與 `Formula` 只能擇一設定。

### RecordSet template 支援欄位

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `Type` | `string` | 固定為 `RecordSet` |
| `HeaderHeight` | `number` | 標題列高度 |
| `RecordHeight` | `number` | 資料列高度 |
| `Columns` | `array` | 欄位定義 |
| `Records` | `array` | 資料列；每筆記錄會轉成 `Dictionary<string, object?>` |

`Columns[]` 支援欄位：

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `HeaderText` | `string` | 欄位標題 |
| `HeaderStyleName` | `string` | 標題 named style 名稱 |
| `HeaderStyle` | `object` | 標題樣式 |
| `FieldStyleName` | `string` | 資料儲存格 named style 名稱 |
| `FieldStyle` | `object` | 資料儲存格樣式 |
| `FieldKey` | `string` | 從 `Records[]` 取值的欄位名稱 |
| `Value` | `any` | 固定值 |
| `Formula` | `string` | 固定公式 |
| `DataValidation` | `object` | 資料儲存格驗證 |
| `Hyperlink` | `object` | 資料儲存格超連結 |
| `Children` | `array` | 子欄位，建立多層標題 |

`RecordSet` 欄位的 `FieldKey`、`Value`、`Formula` 只能擇一設定。

`FieldKey` 支援巢狀物件路徑，例如：

```json
{
  "HeaderText": "City",
  "FieldKey": "Customer.Address.City"
}
```

### DataTable template 支援欄位

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `Type` | `string` | 固定為 `DataTable` |
| `HeaderHeight` | `number` | 標題列高度 |
| `RecordHeight` | `number` | 資料列高度 |
| `Columns` | `array` | 欄位定義；省略時會依 `Records` 的物件鍵值推斷欄位 |
| `Records` | `array` | 資料列；每筆記錄必須是 JSON object |

`Columns[]` 支援欄位：

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `ColumnName` | `string` | 對應 `Records[]` 的欄位名稱 |
| `HeaderText` | `string` / `null` | 欄位標題；省略時使用 `ColumnName` |
| `HeaderStyleName` | `string` | 標題 named style 名稱 |
| `HeaderStyle` | `object` | 標題樣式 |
| `FieldStyleName` | `string` | 資料儲存格 named style 名稱 |
| `FieldStyle` | `object` | 資料儲存格樣式 |
| `Value` | `any` | 固定值 |
| `Formula` | `string` / `null` | 固定公式 |
| `DataValidation` | `object` | 資料儲存格驗證 |
| `Hyperlink` | `object` | 資料儲存格超連結 |

`DataTable` 欄位的 `Value` 與 `Formula` 只能擇一設定。

當 `Columns` 省略時，欄位順序依 `Records` 內第一次出現的鍵值順序決定。記錄缺少欄位時，該儲存格值為 `null`。

### Merged template 支援欄位

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `Type` | `string` | 固定為 `Merged` |
| `Templates` | `array` | 子 template 定義，支援所有已註冊的 JSON template 型別 |

`Merged` 會依子 template 順序垂直堆疊版面，行為與程式碼中的 `MergedTemplate` 一致。`StartsOnNewPage` 只能設定在直接放入工作表 `Templates` 的 template 上，子 template 設定非 `null` 的值時會回報 `SE-JSON-003`。

### DataValidation 支援欄位

`Grid` 的 `Rows[].Cells[].DataValidation`、`RecordSet` 的 `Columns[].DataValidation` 與 `DataTable` 的 `Columns[].DataValidation` 使用相同欄位：

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `ValidationType` | `string` / `number` | 驗證類型，可用 `List`、`Integer`、`Decimal`、`Date`、`Time`、`TextLength`、`Custom` |
| `Operator` | `string` / `number` / `null` | 比較運算子，可用 `Between`、`NotBetween`、`Equal`、`NotEqual`、`GreaterThan`、`LessThan`、`GreaterThanOrEqual`、`LessThanOrEqual` |
| `Value1` | `any` | 第一個比較值 |
| `Value2` | `any` | 第二個比較值 |
| `ListItems` | `array` / `null` | 清單驗證的可選值，項目必須是字串 |
| `Formula` | `string` / `null` | 自訂驗證公式，或數值 / 日期 / 時間驗證的公式來源 |
| `IsDropdownShown` | `boolean` | 清單驗證是否顯示下拉選單 |
| `IsBlankAllowed` | `boolean` | 是否允許空白值 |
| `ErrorTitle` | `string` / `null` | 驗證錯誤標題 |
| `ErrorMessage` | `string` / `null` | 驗證錯誤訊息 |
| `IsErrorAlertShown` | `boolean` | 是否顯示錯誤提示 |
| `PromptTitle` | `string` / `null` | 輸入提示標題 |
| `PromptMessage` | `string` / `null` | 輸入提示訊息 |
| `IsInputPromptShown` | `boolean` | 選取儲存格時是否顯示輸入提示 |

未設定 `ValidationType` 時，使用 `DataValidation` 的預設驗證類型 `List`。

清單驗證的項目會以逗號串接成 Excel 字串常值。項目中的雙引號會自動跳脫；Excel 無法跳脫逗號，含逗號的項目會被拆成多個選項。ClosedXML renderer 的清單來源（含前後雙引號）上限為 255 個字元，超過時拋出 `ArgumentOutOfRangeException`。

### Hyperlink 支援欄位

`Grid` 的 `Rows[].Cells[].Hyperlink`、`RecordSet` 的 `Columns[].Hyperlink` 與 `DataTable` 的 `Columns[].Hyperlink` 使用相同欄位。值為 `null` 或省略時，該儲存格沒有連結。

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `Url` | `string` | 外部網址，只接受 `http`、`https` 與 `mailto` 的絕對網址，scheme 不分大小寫 |
| `SheetName` | `string` | 同一活頁簿內的目標工作表名稱，不需自行加單引號 |
| `Cell` | `string` | 目標儲存格位置，例如 `B2` 或 `A1:C3`，預設為 `A1`，只能與 `SheetName` 搭配 |
| `Tooltip` | `string` / `null` | 滑鼠移到儲存格時顯示的提示文字 |

`Url` 與 `SheetName` 必須擇一設定，兩者同時設定或都未設定時，解析會失敗並回報 `SE-JSON-003`。`RecordSet` 與 `DataTable` 欄位的連結目標固定，同一欄的每筆記錄使用相同連結。需要依每筆記錄決定目標時，請改用程式碼 API。

連結外觀不會自動套用，需要藍字與底線時，請以 `Style` 或 `FieldStyle` 指定，也可用 `StyleName`（Grid 儲存格）或 `FieldStyleName`（RecordSet 與 DataTable 欄位）引用事先宣告的 named style。

```json
[
  {
    "SheetName": "Main",
    "Templates": [
      {
        "Type": "Grid",
        "Rows": [
          {
            "Cells": [
              {
                "Value": "官方網站",
                "Style": { "Font": { "Color": "#0563C1", "Style": "Underline" } },
                "Hyperlink": { "Url": "https://example.com", "Tooltip": "開啟官方網站" }
              },
              {
                "Value": "前往訂單明細",
                "Hyperlink": { "SheetName": "dbo.Orders", "Cell": "B2" }
              }
            ]
          }
        ]
      }
    ]
  },
  { "SheetName": "dbo.Orders", "Templates": [] }
]
```

`Hyperlink` 為 `null` 時視為沒有連結，`Tooltip` 為 `null` 時視為沒有提示文字。`Hyperlink` 不是物件也不是 `null`，或其中的屬性不是字串時，解析會回報 `SE-JSON-001`。連結內容不合法時，解析會回報 `SE-JSON-003` 與出錯位置的 JSON path。屬性值不合法時，path 指到該屬性；`Url` 與 `SheetName` 的設定組合不合法時，path 指到 `Hyperlink`。下例為不允許的 scheme：

```text
SE-JSON-003: $[0].Templates[0].Rows[0].Cells[0].Hyperlink.Url The url scheme 'javascript' is not allowed. Allowed schemes: http, https, mailto.
```

### Style 與 Font 支援欄位

`Styles` 可在文件與工作表層級宣告 named styles。文件層級 styles 透過 `SpreadsheetDocument.FromJson(json, styles)` 或 `document.UseStyles(styles)` 提供；工作表層級 styles 則在 JSON 的 `Styles` 欄位宣告。

template 使用 `StyleName`、`HeaderStyleName` 或 `FieldStyleName` 引用時，會先找工作表層級 style，再找文件層級 style。找到 named style 後，inline style 欄位只覆寫 JSON 中有明確宣告的屬性。例如 inline `Font.Style` 只會覆寫字型樣式，不會清除 named style 中的字型名稱、大小或顏色。

```json
{
  "Styles": {
    "Header": {
      "HasBorder": true,
      "Font": { "Style": "Bold" }
    }
  },
  "Templates": [
    {
      "Type": "Grid",
      "Rows": [
        {
          "Cells": [
            {
              "Value": "Title",
              "StyleName": "Header",
              "Style": {
                "HorizontalAlignment": "Center"
              }
            }
          ]
        }
      ]
    }
  ]
}
```

`Grid` 的 `Style`、`RecordSet` 的 `HeaderStyle` 與 `FieldStyle`，以及 `DataTable` 的 `HeaderStyle` 與 `FieldStyle` 目前支援以下欄位：

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `HorizontalAlignment` | `string` / `number` | 水平對齊 |
| `VerticalAlignment` | `string` / `number` | 垂直對齊 |
| `HasBorder` | `boolean` | 是否套用框線 |
| `BorderStyle` | `string` / `number` | 外框線樣式，對應 `BorderLineStyle`（例如 `"Medium"`、`"Double"`） |
| `TopBorderStyle` | `string` / `number` / `null` | 上框線樣式。`null` 沿用整體框線，`"None"` 不畫線 |
| `BottomBorderStyle` | `string` / `number` / `null` | 下框線樣式，規則同上 |
| `LeftBorderStyle` | `string` / `number` / `null` | 左框線樣式，規則同上 |
| `RightBorderStyle` | `string` / `number` / `null` | 右框線樣式，規則同上 |
| `BorderColor` | `string` / `object` | 框線顏色。字串須為命名色彩，或 `#` 開頭的 3、6、8 位十六進位色碼 |
| `WrapText` | `boolean` | 是否自動換行 |
| `BackgroundColor` | `string` / `object` | 背景色 |
| `DataFormat` | `string` / `null` | Excel 格式字串 |
| `IsLocked` | `boolean` | 是否鎖定儲存格 |
| `Font` | `object` | 字型設定 |

`Font` 支援欄位：

| 欄位 | 型別 | 說明 |
| --- | --- | --- |
| `Name` | `string` / `null` | 字型名稱 |
| `Size` | `number` | 字型大小 |
| `Color` | `string` / `object` | 字型顏色 |
| `Style` | `string` / `number` / `array` | 字型樣式，可用 `Bold`、`Italic`、`Underline`、`Strikeout` 或其數值 |

色彩格式支援：

- 命名色彩，例如 `Red`
- HTML 色碼，例如 `#FFAA00`
- ARGB / RGB 物件，例如 `{ "R": 255, "G": 170, "B": 0 }`

列舉值支援名稱或數值，且字串比對不分大小寫。

### 完整範例

```json
[
  {
    "SheetName": "Orders",
    "DefaultRowHeight": 20,
    "Password": "sheet-pass",
    "FreezePanes": { "Row": 1, "Column": 0 },
    "IsAutoFilterEnabled": true,
    "ColumnWidths": {
      "0": 12,
      "1": 24,
      "2": 18
    },
    "PageSettings": {
      "PageOrientation": "Landscape",
      "PaperSize": "A4"
    },
    "Metadata": {
      "reportType": "monthly",
      "generatedBy": "system"
    },
    "Templates": [
      {
        "Type": "Grid",
        "Rows": [
          {
            "Height": 28,
            "Cells": [
              {
                "Value": "Order Summary",
                "ColumnSpan": 3,
                "Style": {
                  "HorizontalAlignment": "Center",
                  "HasBorder": true,
                  "BackgroundColor": "#1F4E79",
                  "Font": {
                    "Name": "Calibri",
                    "Size": 14,
                    "Color": "White",
                    "Style": ["Bold"]
                  }
                }
              }
            ]
          }
        ]
      },
      {
        "Type": "RecordSet",
        "HeaderHeight": 22,
        "RecordHeight": 20,
        "Columns": [
          { "HeaderText": "Order ID", "FieldKey": "OrderId" },
          {
            "HeaderText": "Customer",
            "FieldKey": "Customer.Name"
          },
          {
            "HeaderText": "Amount",
            "FieldKey": "Amount",
            "FieldStyle": {
              "HorizontalAlignment": "Right",
              "DataFormat": "#,##0.00"
            },
            "DataValidation": {
              "ValidationType": "Decimal",
              "Operator": "GreaterThanOrEqual",
              "Value1": 0,
              "ErrorTitle": "Invalid amount",
              "ErrorMessage": "Amount must be greater than or equal to zero."
            }
          }
        ],
        "Records": [
          {
            "OrderId": 1001,
            "Customer": {
              "Name": "Northwind"
            },
            "Amount": 1250.40
          },
          {
            "OrderId": 1002,
            "Customer": {
              "Name": "Adventure Works"
            },
            "Amount": 980.00
          }
        ]
      }
    ]
  }
]
```

### 目前未支援的 JSON 功能

- 需要以程式碼動態計算的 generator 邏輯。
- 自訂 template 型別，除非先自行註冊對應的 JSON parser。
- 指定自動篩選範圍（`SheetDefinition.AutoFilterRange`）。`IsAutoFilterEnabled` 為 `true` 時，範圍依 [SheetDefinition](sheet-definition.md) 的自動篩選判定順序決定。列印範圍可用 `PrintArea` 指定。
- `RecordSet` 欄位的 `Width`。欄寬請改用工作表層級的 `ColumnWidths`。
- 儲存格圖片（`Cell.ImageGenerator`）。
- 列分組（`RecordOutlineLevelSelector`）與分組摘要列位置。
- 錨點名稱與 `AnchorHyperlink`。
- 文件屬性（`SpreadsheetDocument.Properties`）。

### JSON 錯誤診斷

`SpreadsheetDocument.FromJson(...)` 解析失敗時，內建 parser 會在錯誤訊息中附上診斷代碼與 JSON path。JSON root 是工作表陣列，因此第一張工作表的路徑會從 `$[0]` 開始。

```text
SE-JSON-001: $[0].Templates[0].Rows[0].Cells[0].ColumnSpan must be a 32-bit integer.
SE-JSON-002: $[0].Templates[0].Type is required.
SE-JSON-003: $[0].Templates[0].Rows[0].Cells[0] cannot specify both 'Value' and 'Formula'.
```

### 註冊自訂 JSON parser

`SpreadsheetDocument.FromJson(...)` 會透過 `JsonTemplateRegistry` 依 `Type` 欄位尋找對應的 parser。

內建已註冊的型別有：

- `DataTable`
- `Grid`
- `Merged`
- `RecordSet`

若要支援自訂 template，可實作 `ITemplateJsonParser`，再於呼叫 `FromJson(...)` 前註冊：

```csharp
using System.Text.Json;
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Json;

public class ReportHeaderTemplateJsonParser : ITemplateJsonParser {
    public string TypeName => "ReportHeader";

    public ISheetTemplate Parse(JsonElement element) {
        string title = element.GetProperty("Title").GetString()!;
        int columnSpan = element.GetProperty("ColumnSpan").GetInt32();
        return new ReportHeaderTemplate(title, columnSpan);
    }
}

JsonTemplateRegistry.Register(new ReportHeaderTemplateJsonParser());

SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
SpreadsheetDocument document = SpreadsheetDocument.FromJson(json);
```

對應 JSON：

```json
{
  "Type": "ReportHeader",
  "Title": "Q1 Sales Report",
  "ColumnSpan": 4
}
```

若需要完全重設註冊內容，可先呼叫 `JsonTemplateRegistry.Clear()`，再視需要呼叫 `JsonTemplateRegistry.RegisterBuiltins()` 與自訂 parser 註冊。

`JsonTemplateRegistry` 的成員皆為 thread-safe。與 `Clear()` 並行執行的 `FromJson(...)`，可能看到清除前或清除後的註冊內容。

## 自訂 renderer 行為

`ExcelRenderer` 提供 `OnSheetCreated` 虛擬方法，可在工作表建立後透過 ClosedXML API 進行額外設定：

```csharp
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

public class CustomExcelRenderer : ExcelRenderer {
    protected override void OnSheetCreated(IXLWorksheet worksheet, SheetLayout context) {
        // 透過 ClosedXML API 進行自訂設定
        worksheet.SheetView.ShowGridLines = false;
    }
}

SpreadsheetManager.SetRenderer(static () => new CustomExcelRenderer());
```

### 輸出前計算公式

`ExcelRenderer` 預設只寫入公式本身，輸出檔的公式儲存格沒有計算結果。Excel 開啟檔案時會自行計算，但手機預覽、郵件附件預覽這類不會自行計算公式的檢視器只讀取計算結果，公式儲存格會顯示空白或 0。

透過 `ExcelRendererOptions.EvaluateFormulas` 開啟後，`ExcelRenderer` 會在輸出前計算公式並寫入結果，讓這類檢視器顯示正確的數字。預設值為 `false`，未提供選項時維持只寫入公式本身。

```csharp
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;
using Microsoft.Extensions.DependencyInjection;

// 直接設定 renderer
SpreadsheetManager.SetRenderer(static () => new ExcelRenderer(
    new ExcelRendererOptions { EvaluateFormulas = true }
));

// 以 DI 註冊
ServiceCollection services = new();
services.AddSingleton<ISpreadsheetRenderer>(_ => new ExcelRenderer(
    new ExcelRendererOptions { EvaluateFormulas = true }
));
```

開啟後的行為如下：

- 選項對 `Export()` 與 `Export(Stream)` 都生效，文件設定了 `SpreadsheetDocument.DefaultFont` 時也一樣。
- 檔案同時標示為開啟時完整重算，Excel 開啟後會重新計算所有公式，顯示的數字以 Excel 的計算為準。
- 每個公式都要計算，輸出時間隨公式數量增加。
- 公式由 ClosedXML 的計算引擎計算，支援的函式清單見 [ClosedXML 函式支援清單](https://docs.closedxml.io/en/latest/features/functions.html)。使用引擎不支援的函式（如 `AVERAGEIFS`、`INDIRECT`）時，該儲存格寫入 `#NAME?` 錯誤值，只讀取計算結果的檢視器會直接顯示 `#NAME?`。
- 公式計算結果為錯誤值時，輸出照常完成，儲存格寫入該錯誤值。
- 公式無法解析時（例如使用全形逗號的 `SUM(1，2)`），該儲存格保留公式、沒有結果，引用它的公式也沒有結果，其餘公式照常計算，少數例外見 [公式診斷](#公式診斷) 的限制。
- 屬於循環參照，或使用引擎沒有實作的運算（例如 `@A1`）的儲存格沒有結果，檔案仍可由 Excel 開啟。這類儲存格被其他公式引用時的限制見 [公式診斷](#公式診斷)。
- 把參照傳給 `N` 的公式（例如 `N(A2)`、`N(IF(TRUE,A2))`）沒有結果，引用它的公式也沒有結果，因為計算引擎會讀錯儲存格。`N("備註")`、`N(5)`、`N(A2>1)` 這類傳入值的寫法不受影響。傳入定義名稱時一律視為參照。
- 公式的文字結果含控制字元等 XML 不允許的字元時，該儲存格沒有結果，引用它的公式也沒有結果。例如 `CHAR(7)`，或引用了含控制字元的資料。公式文字本身含這類字元時，匯出拋出 `ArgumentException`。`ExcelRenderer` 子類別設定陣列公式後，又把範圍的第一格改成其他內容時，活頁簿內任何公式的這類結果仍可能使匯出拋出例外。
- template 中無法解析的公式，如果文字含有較新函式的名稱，匯出同樣照常完成，該儲存格保留公式、沒有結果，`EvaluateFormulas` 未開啟時也一樣。名稱只是其他字詞的一部分也算，例如 `'[Book.xlsx]Sheet1'!A1` 的 `Sheet1` 含 `SHEET`，`CONCATENATE(1，2)` 的 `CONCATENATE` 含 `CONCAT`。
- `ExcelRenderer` 子類別建立 Excel 表格，且表格內有無法解析的公式時，匯出同樣照常完成，`EvaluateFormulas` 未開啟時也一樣。
- 需要找出有問題的公式時，啟用 [公式診斷](#公式診斷)。

繼承 `ExcelRenderer` 時，以 `base(options)` 傳入選項：

```csharp
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

public class CustomExcelRenderer : ExcelRenderer {
    public CustomExcelRenderer(ExcelRendererOptions options) : base(options) { }

    protected override void OnSheetCreated(IXLWorksheet worksheet, SheetLayout context) {
        worksheet.SheetView.ShowGridLines = false;
    }
}
```

### 公式診斷

公式診斷列出匯出結果中沒有計算結果或結果為錯誤值的公式儲存格，讓呼叫端在送出檔案前找出有問題的公式。呼叫 `SetFormulaDiagnosticsEnabled()` 啟用後，匯出時會取得診斷，結果從 `SpreadsheetDocument.FormulaDiagnostics` 讀取：

```csharp
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

SpreadsheetDocument document = new(new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = true }));
document.SetFormulaDiagnosticsEnabled();
// 建立工作表與 template
byte[] bytes = document.Export();

foreach (FormulaDiagnostic diagnostic in document.FormulaDiagnostics ?? []) {
    Console.WriteLine($"{diagnostic.SheetName} 第 {diagnostic.Row + 1} 列第 {diagnostic.Column + 1} 欄: {diagnostic.Status} {diagnostic.ErrorValue}");
}
```

`FormulaDiagnostics` 的值代表下列意義：

| 值 | 意義 |
| --- | --- |
| `null` | 尚未匯出、最近一次匯出沒有啟用診斷，或最近一次匯出沒有完成 render |
| 空集合 | 已啟用診斷，沒有需要回報的公式 |
| 有項目 | 每個需要回報的公式儲存格各一筆，依工作表、列、欄排序 |

`ExportFile`、`ExportFileAsync` 與 `ExportAsync` 在 render 完成後才寫入檔案或 stream，寫入失敗時診斷仍然保留。`Export(Stream)` 在 render 過程中寫入 stream，寫入失敗時 `FormulaDiagnostics` 為 `null`。

匯出在開始前就被拒絕時，`FormulaDiagnostics` 維持前一次的值，例如 stream 為 `null` 或不可寫入、`ExportFileAsync` 的路徑為 `null`，以及權杖已取消。`ExportFile` 的路徑，以及 `ExportFileAsync` 的空字串路徑，在 render 完成後才檢查，這類路徑拋出例外時，診斷已是本次匯出的結果。

每筆 `FormulaDiagnostic` 含工作表名稱 `SheetName`、欄索引 `Column`、列索引 `Row`、狀態 `Status` 與錯誤值 `ErrorValue`。欄與列索引從 0 起算。`ErrorValue` 只在 `ErrorResult` 時有值，例如 `#DIV/0!`。診斷不含公式內容與計算值。

| `Status` | 意義 |
| --- | --- |
| `ErrorResult` | 公式已計算，結果是錯誤值 |
| `UnparsableFormula` | 計算引擎無法解析公式，儲存格保留公式，沒有結果 |
| `NotCalculated` | 公式沒有計算結果，例如引用了無法解析的儲存格、屬於循環參照，或把參照傳給 `N` |
| `EvaluationDisabled` | `EvaluateFormulas` 未開啟，所有公式都沒有結果 |

之後的版本可能在 `FormulaDiagnosticStatus` 末端新增值，判斷狀態時須能處理未知的值。

診斷內容以 ClosedXML 的計算結果為準。Excel 開啟檔案時會重新計算，兩者可能不同。

使用時注意兩類限制。第一類影響 Excel 開啟或顯示檔案：

- `SUM(` 這類不完整的公式，或 `ABS(1,2)` 這類引數個數不符的公式，可能使 Excel 無法開啟檔案，`IFS(1` 也相同。開啟 `EvaluateFormulas` 時，這些儲存格列為 `UnparsableFormula`。
- `LET(x，1，x)` 同樣可能使 Excel 無法開啟檔案。開啟 `EvaluateFormulas` 時，該儲存格列為 `ErrorResult`（`#NAME?`）。
- 保留公式的儲存格如果使用 `CONCAT`、`XLOOKUP` 這類較新函式，例如 `CONCAT(1，2)` 與 `XLOOKUP(1，2)`，在 Excel 顯示 `#NAME?`。把公式寫成 `_xlfn.CONCAT(1，2)` 時，Excel 顯示 12。

第二類使其他公式也沒有結果：

- 引用無法解析儲存格的公式一律沒有結果，即使結果不受該儲存格內容影響，例如 `ROW(A1)` 或 `IF(TRUE,1,A1)`。
- 屬於循環參照，或使用引擎沒有實作的運算（例如 `@A1`）的儲存格被其他公式引用時，排在後面的公式也可能沒有結果，診斷列為 `NotCalculated`。
- 活頁簿有無法解析的公式、把參照傳給 `N` 的公式，或文字結果含控制字元的公式，且開啟 `EvaluateFormulas` 時，兩個範圍大小不同的 `SUMIF`（例如 `SUMIF(A1:A3,">0",B1)`）沒有結果，即使與這些儲存格無關，診斷列為 `NotCalculated`。範圍使用定義名稱、條件引數含函式等無法判斷大小的寫法相同。
- `ExcelRenderer` 子類別建立 Excel 表格，且活頁簿有上一項所列的任一種公式並開啟 `EvaluateFormulas` 時，文字含 `[` 的公式（例如結構化參照）都沒有結果，診斷列為 `NotCalculated`。
- 定義名稱的內容屬於上述兩種公式，或把參照傳給 `N` 時，引用該名稱的公式同樣沒有結果，診斷列為 `NotCalculated`。

自訂 renderer 實作 `ISpreadsheetFormulaDiagnosticsRenderer` 後即可提供診斷，並在 `RendererCapabilities.SupportsFormulaDiagnostics` 宣告支援。啟用診斷而 renderer 沒有實作此介面時，匯出拋出 `NotSupportedException`，不寫入 stream，也不建立檔案。實作了 `ISpreadsheetRendererWithCapabilities` 但沒有宣告 `SupportsFormulaDiagnostics` 時，啟用 `ExportOptions.ValidateCapabilities` 的匯出會先拋出 `SpreadsheetLayoutException`。

`ExcelRenderer` 子類別若重新實作 `ISpreadsheetRenderer.Render` 處理輸出位元組，啟用診斷的匯出不會經過該實作，須一併重新實作 `RenderWithFormulaDiagnostics`。

### Renderer 能力宣告

Renderer 可選擇實作 `ISpreadsheetRendererWithCapabilities`，宣告自身支援的功能。既有只實作 `ISpreadsheetRenderer` 的 renderer 仍可正常使用。

```csharp
ISpreadsheetRenderer renderer = new ExcelRenderer();

if (renderer is ISpreadsheetRendererWithCapabilities capableRenderer) {
    RendererCapabilities capabilities = capableRenderer.Capabilities;

    if (capabilities.SupportsMergedCells) {
        // 可使用合併儲存格相關版面。
    }
}
```

`SpreadsheetDocument.GetRendererCapabilityDiagnostics()` 可檢查文件是否使用 renderer 未宣告支援的能力。
此方法只在 renderer 實作 `ISpreadsheetRendererWithCapabilities` 時回傳診斷；既有 renderer 未宣告能力時，診斷結果為空集合。

`SupportsPageSettings` 涵蓋頁面方向、紙張大小、`FitToPagesWide` 縮放為指定頁寬、重複標題列與手動分頁。文件使用其中任一項，而 renderer 未宣告 `SupportsPageSettings` 時，會回報 `SE-RENDERER-001`。

下列功能各有獨立的能力旗標。文件使用該功能而 renderer 未宣告對應旗標時，回報 `SE-RENDERER-001`：

| 能力旗標 | 文件使用的功能 |
| --- | --- |
| `SupportsCellBorderSides` | 任一儲存格設定了單邊框線或 `BorderColor` |
| `SupportsRowOutlines` | 任一列設定了大於 0 的分組層級 |
| `SupportsImages` | 任一儲存格設定了 `ImageGenerator` |
| `SupportsHeaderFooter` | 任一工作表設定了頁首或頁尾 |
| `SupportsPageMargins` | 任一工作表設定了邊界或水平置中 |
| `SupportsDocumentProperties` | 文件屬性有任一非空值 |
| `SupportsPrintArea` | 任一工作表設定了 `PrintArea` |
| `SupportsFormulaDiagnostics` | 文件啟用了公式診斷 |

```csharp
IReadOnlyList<LayoutDiagnostic> diagnostics = document.GetRendererCapabilityDiagnostics();

foreach (LayoutDiagnostic diagnostic in diagnostics) {
    Console.WriteLine($"{diagnostic.Code}: {diagnostic.Message}");
}
```

## 相關主題

- [入門指南](getting-started.md) - 從零開始設定 SpreadsheetExporter
- [SheetDefinition](sheet-definition.md) - 工作表管理與設定
- [Templates](templates.md) - 探索不同的資料結構化方式
- [Migration Notes](migration-notes.md) - 檢視不同版本之間的 JSON 與 API 調整
- [自訂樣式](customization.md) - 透過 SpreadsheetManager 設定全域儲存格樣式
