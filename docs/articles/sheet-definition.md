# SheetDefinition

`SheetDefinition` 代表文件中的單一工作表，包含 templates、欄寬設定、頁面設定與保護密碼。

## 基本設定

### 工作表名稱

`CreateSheet` 傳入的名稱即為工作表顯示名稱，建立後仍可修改：

```csharp
SheetDefinition sheet = document.CreateSheet("銷售報表");
sheet.SheetName = "Q1 銷售報表";
```

改名時不會檢查名稱是否合法或與其他工作表重複。名稱需符合 Excel 規則（最多 31 個字元、不可包含 `[ ] : * ? / \`、不可以單引號開頭或結尾，且不分大小寫不可重複），可透過 `SpreadsheetDocument.GetLayoutDiagnostics()` 的 `InvalidSheetName` 與 `DuplicateSheetName` 診斷檢查。

### 預設列高

```csharp
SheetDefinition sheet = document.CreateSheet("報表", defaultRowHeight: 20);
// 或建立後設定
sheet.DefaultRowHeight = 20;
```

### 工作表保護

為工作表設定密碼保護（保護後使用者無法編輯未解鎖的儲存格）：

```csharp
SheetDefinition sheet = document.CreateSheet("報表");
sheet.Password = "your-password";
```

工作表受保護後，使用者無法展開或收合列分組。

## 欄位設定

使用 `SetColumnWidth` 設定欄寬（索引從 0 開始）。方法支援 Fluent 鏈式呼叫：

```csharp
sheet
    .SetColumnWidth(0, 18d)                            // 設定指定寬度（字元單位）
    .SetColumnWidth(1, Constants.HiddenColumn)         // 隱藏欄位
    .SetColumnWidth(2, Constants.AutoFitColumnWidth);  // 自動調整欄寬
```

## 頁面設定

透過 `PageSettings` 設定列印相關選項：

```csharp
sheet.PageSettings.PageOrientation = PageOrientation.Landscape;
sheet.PageSettings.PaperSize = PaperSize.A4;
sheet.PageSettings.FitToPagesWide = 1;
```

**PageOrientation 選項：**

- `Portrait` - 直向（預設）
- `Landscape` - 橫向

**FitToPagesWide：**

將列印縮放為指定的頁寬，高度不限制，頁數由內容長度決定。設為 `1` 時，所有欄位印在同一頁寬內。值必須大於等於 1，設定小於 1 的值會拋出 `ArgumentOutOfRangeException`。設為 `null`（預設）時不調整列印縮放。

### 邊界與水平置中

```csharp
sheet.PageSettings.TopMargin = 1;
sheet.PageSettings.BottomMargin = 0.75;
sheet.PageSettings.LeftMargin = 0.5;
sheet.PageSettings.RightMargin = 0.5;
sheet.PageSettings.IsHorizontallyCentered = true;
```

`TopMargin`、`BottomMargin`、`LeftMargin` 與 `RightMargin` 的單位為英吋。`null`（預設）時使用 renderer 的預設值，`ExcelRenderer` 的左、右、上邊界為 0.75，下邊界為 0.5。值必須為 0 以上的有限數值，否則拋出 `ArgumentOutOfRangeException`。左右邊界合計須小於紙張寬度，上下邊界合計須小於紙張高度，函式庫不做檢查。

`IsHorizontallyCentered` 讓列印內容在頁面上水平置中。

### 頁首與頁尾

`Header` 與 `Footer` 各分為 `Left`、`Center`、`Right` 三個區段，以 `AddText`、`AddPageNumber` 與 `AddTotalPages` 依序組成內容，`Clear` 清空該區段：

```csharp
sheet.PageSettings.Header.Left.AddText("A&B 公司");
sheet.PageSettings.Footer.Center
    .AddText("第 ").AddPageNumber()
    .AddText(" 頁，共 ").AddTotalPages()
    .AddText(" 頁");
```

- 文字照原樣列印，`&` 不需要跳脫，換行字元另起一行。含有 XML 不允許的字元時拋出 `ArgumentException`。
- 每一頁的頁首與頁尾內容相同。
- 頁首與頁尾各有 255 字的上限。長度以編碼後的 `PageHeaderFooter.FormatCode` 計算，包含區段前綴與控制碼，因此可用的文字少於 255 字。超過時 `GetLayoutDiagnostics()` 回報 `SE-LAYOUT-011`，所有匯出方法拋出 `SpreadsheetLayoutException`。
- 有頁首時，頁首距紙張上緣為 0.3 英吋，上邊界小於 0.3 時改用上邊界；頁尾與下邊界的處理相同。0.3 英吋可容納一行文字，多行的頁首或頁尾需要加大上下邊界，避免蓋住資料。

## 重複標題列

表格跨頁列印時，每一頁的頂端重複顯示標題列。啟用方式有兩種：

```csharp
// 自動判定：以第一個表格 template 的標題列為重複範圍
sheet.SetRepeatHeaderRowsEnabled();

// 指定範圍：Row 為零基列索引，RowSpan 為列數
sheet.SetRepeatHeaderRows(new RowRange(Row: 2, RowSpan: 1));
```

重複範圍依下列順序決定：

1. 以 `SetRepeatHeaderRows(RowRange)` 或 `RepeatHeaderRows` 屬性指定的範圍。直接指派 `RepeatHeaderRows` 屬性時，需另外啟用 `IsRepeatHeaderRowsEnabled`。
2. 啟用 `IsRepeatHeaderRowsEnabled` 而未指定範圍時，使用工作表直接加入的第一個 `RecordSetTemplate<T>` 或 `DataTableTemplate` 的標題列，上方的標題 Grid 不會被包含。`RecordSetTemplate<T>` 有多層欄位標題時，標題列涵蓋全部層級。

找不到表格 template，或表格沒有欄位時，不產生重複標題列。`SetRepeatHeaderRows` 會同時啟用重複標題列。指定的範圍無效時，`GetLayoutDiagnostics()` 會回報 `InvalidCellRange`。

自訂 renderer 透過 `SheetLayout.RepeatHeaderRows` 取得判定結果，值為 `null` 時不需套用重複標題列。指定的範圍無效時會原樣傳入，renderer 套用前應檢查 `RowRange.IsValid`。

限制如下：

- 每個工作表只有一組重複標題列，每一頁都會重複。
- 範圍判定只看工作表直接加入的 templates，`MergedTemplate` 內的表格需以 `SetRepeatHeaderRows` 指定。

## 列印範圍

工作表同時放置主表格與僅供查閱的對照表時，可指定只列印主表格：

```csharp
RecordSetTemplate<Order> orders = new(dataSource);
orders.Columns
    .Add("單號", x => x.Id)
    .Add("客戶", x => x.Customer);

GridTemplate reference = new GridTemplate()
    .CreateRow()
    .CreateRow().CreateCell("代碼對照表")
    .CreateRow().CreateCell("A：一般訂單");

sheet
    .AddTemplate(orders)
    .AddTemplate(reference)
    .SetPrintArea(new CellRange(Column: 0, Row: 0, ColumnSpan: orders.ColumnSpan, RowSpan: orders.RowSpan));
```

`ColumnSpan` 與 `RowSpan` 依資料來源與欄位計算，因此要在資料來源與欄位都設定完成後才呼叫 `SetPrintArea`。

範圍的 `Column` 與 `Row` 為零基索引，由呼叫端計算。主表格上方還有其他 templates 時，`Row` 是這些 templates 的 `RowSpan` 合計。`PrintArea` 未設定或設為 `null` 時列印整張工作表。列印範圍只影響列印，畫面上的工作表內容完整顯示。

列印範圍可與重複標題列、`FitToPagesWide`、手動分頁及自動篩選並用。位於列印範圍上方的重複標題列仍會印在每一頁，位於範圍下方的標題列不會印出。

指定的範圍無效時，`GetLayoutDiagnostics()` 會回報 `InvalidCellRange`，`ExcelRenderer` 不套用該範圍，列印整張工作表。自訂 renderer 透過 `SheetLayout.PrintArea` 取得範圍，套用前應檢查 `CellRange.IsValid`。

限制如下：

- 每個工作表只有一個列印範圍。
- 範圍超出實際內容時，可能會多印出空白頁。

## 手動分頁

`AddTemplate(template, startsOnNewPage: true)` 讓該 template 從新的一頁開始列印：

```csharp
sheet
    .AddTemplate(summaryTemplate)
    .AddTemplate(detailTemplate, startsOnNewPage: true)
    .AddTemplate(appendixTemplate, startsOnNewPage: true);
```

自訂 renderer 透過 `SheetLayout.PageBreakRows` 取得分頁位置，內容為零基列索引，每個值代表從該列開始新的一頁。

限制如下：

- 分頁的單位是工作表直接加入的 template。`MergedTemplate` 內的子 template 無法各自標記分頁，JSON 子 template 設定 `StartsOnNewPage` 會回報 `SE-JSON-003`。
- 第一個 template 本來就在第一頁的頂端，標記不會產生分頁。
- 每個工作表最多 1024 個手動分頁。超過時 `GetLayoutDiagnostics()` 會回報 `SE-LAYOUT-008`，所有匯出方法都會拋出 `SpreadsheetLayoutException`，不產生檔案，因為 Excel 會把超過上限的檔案判定為損毀，修復後移除全部手動分頁。

### 縮放為指定頁寬與手動分頁並用

函式庫允許同時設定 `FitToPagesWide` 與手動分頁。`FitToPagesWide` 只限制頁寬、高度不限，Excel 列印時仍依手動分頁換頁。

## 凍結窗格與自動篩選

`SetFreezePanes(column, row)` 指定第一個不凍結的儲存格（零基索引）；`SetAutoFilterEnabled()` 啟用自動篩選：

```csharp
sheet
    .SetFreezePanes(0, 1)
    .SetAutoFilterEnabled();
```

自動篩選的範圍依下列順序決定：

1. 以 `SetAutoFilterRange(CellRange)` 或 `AutoFilterRange` 屬性指定的範圍，範圍第一列即篩選標題列。
2. 工作表有多個 templates 時，使用第一個 `RecordSetTemplate<T>` 或 `DataTableTemplate` 的完整範圍（表頭到最後一筆資料），上方的標題 Grid 不會被當成篩選標題列。
3. 其他情況使用工作表已使用的範圍，例如只有單一 template 的工作表。

```csharp
// 指定從 B3 開始、2 欄 10 列的篩選範圍（第 3 列為篩選標題列）
sheet.SetAutoFilterRange(new CellRange(Column: 1, Row: 2, ColumnSpan: 2, RowSpan: 10));
```

`SetAutoFilterRange` 會同時啟用自動篩選。指定的範圍無效時，`GetLayoutDiagnostics()` 會回報 `InvalidCellRange`。範圍判定只看工作表直接加入的 templates，`MergedTemplate` 內的表格需以 `SetAutoFilterRange` 指定。

自訂 renderer 透過 `SheetLayout.AutoFilterRange` 取得上述判定結果。值為 `null` 時，表示應使用工作表已使用的範圍。指定的範圍無效，或推算的範圍超出工作表上限 1,048,576 列或 16,384 欄時，會原樣傳入，renderer 套用前應檢查 `CellRange.IsValid`；`ExcelRenderer` 會略過自動篩選，不改用已使用的範圍。`IsAutoFilterEnabled` 為 `false` 時不需套用自動篩選。

## 分組摘要列位置

列分組（見 [列分組](templates.md#列分組)）的摘要列預設位於明細下方。摘要列寫在明細上方時，例如 WBS 的父項目在子項目之前，改設為 `Above`：

```csharp
sheet.SetOutlineSummaryPosition(OutlineSummaryPosition.Above);
```

此設定套用至整張工作表，同一張工作表的多個表格共用同一個位置。

## 使用 Templates

Templates 會依加入順序**垂直堆疊**。若 `template1` 佔用 3 列，`template2` 將從第 4 列開始。

```csharp
// 加入單一 template
sheet.AddTemplate(template1);

// 加入多個 templates（params 語法）
sheet.AddTemplates(template2, template3);

// 加入集合
sheet.AddTemplates(templateList);

// Fluent 鏈式呼叫
sheet
    .AddTemplate(headerTemplate)
    .AddTemplates(dataTemplate, footerTemplate);
```

> [!NOTE]
> 同一份文件可建立多個工作表，每個工作表各自維護獨立的 templates 與設定。

## Metadata

`Metadata` 字典可附加任意資訊，供自訂 renderer 使用（例如在 `OnSheetCreated` 中讀取）：

```csharp
sheet.Metadata["reportType"] = "quarterly";
sheet.Metadata["generatedBy"] = "system";
```

在自訂 renderer 中讀取：

```csharp
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

public class CustomExcelRenderer : ExcelRenderer {
    protected override void OnSheetCreated(IXLWorksheet worksheet, SheetLayout context) {
        if (context.Metadata.TryGetValue("reportType", out object? reportType)) {
            worksheet.Tab.Color = reportType as string == "quarterly"
                ? XLColor.Blue
                : XLColor.Gray;
        }
    }
}
```

## 用擴充方法封裝慣用設定

若某些工作表設定在專案內會重複出現，可以用擴充方法包起來，而不是讓呼叫端直接操作 `Metadata` 鍵名或重複設定流程。

```csharp
public static class SheetDefinitionExtensions {
    public static SheetDefinition SetReportType(this SheetDefinition sheet, string reportType) {
        sheet.Metadata["reportType"] = reportType;
        return sheet;
    }

    public static SheetDefinition ConfigureQuarterlyReport(this SheetDefinition sheet) {
        return sheet
            .SetReportType("quarterly")
            .SetFreezePanes(0, 1)
            .SetAutoFilterEnabled();
    }
}
```

使用時可保持呼叫端簡潔：

```csharp
document
    .CreateSheet("Q1")
    .ConfigureQuarterlyReport()
    .AddTemplate(template);
```

這類擴充方法適合包裝：

- 專案內固定會重複的 `Metadata` 鍵值。
- 常見的工作表初始化流程。
- 特定 renderer 需要的慣例設定。

## 相關主題

- [入門指南](getting-started.md) - 了解 SheetDefinition 在整體匯出流程中的角色
- [SpreadsheetDocument](spreadsheet-document.md) - 學習如何透過文件建立工作表
- [Templates](templates.md) - 探索可加入工作表的各種範本類型
- [自訂樣式](customization.md) - 設定工作表中儲存格的預設樣式
