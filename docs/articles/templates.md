# Templates

Templates 定義工作表儲存格的結構與內容。SpreadsheetExporter 提供四種內建 template 類型，並支援自訂擴充。

## 本文內容

- [GridTemplate](#gridtemplate) - 手動逐格配置，含圖片與超連結
- [DataTableTemplate](#datatabletemplate) - 基於 DataTable 的匯出
- [RecordSetTemplate](#recordsettemplate) - 強型別集合，含多層標題與列分組
- [MergedTemplate](#mergedtemplate) - 合併多個 templates
- [自訂 Templates](#自訂-templates) - 建立可重複使用的自訂 template

若你是透過 `SpreadsheetDocument.FromJson(...)` 建立文件，目前 JSON 支援 `Grid`、`RecordSet`、`DataTable` 與 `Merged` 四種 template 型別。完整 JSON 欄位請參考 [SpreadsheetDocument](spreadsheet-document.md) 的 JSON 章節。

## GridTemplate

`GridTemplate` 提供精細的儲存格配置控制，類似 HTML 的 `<table>`、`<tr>` 與 `<td>`。支援方法鏈（Method Chaining）。

### 建立列

```csharp
GridTemplate template = new GridTemplate();

// 預設列高
template.CreateRow();

// 指定列高
template.CreateRow(20d);

// 隱藏列
template.CreateRow(Constants.HiddenRow);

// 自動調整列高
template.CreateRow(Constants.AutoFitRowHeight);
```

### 建立儲存格

```csharp
GridTemplate template = new GridTemplate();
template.CreateRow();

// 簡單值儲存格
template.CreateCell("Hello");

// 合併儲存格（columnSpan=2, rowSpan=2）
template.CreateCell("Merged", columnSpan: 2, rowSpan: 2);

// 自訂樣式
CellStyle style = new CellStyle(HorizontalAlignment: HorizontalAlignment.Center, HasBorder: true);
template.CreateCell("Styled", cellStyle: style);
```

### 公式儲存格

```csharp
// 傳入 (cellIndex, rowIndex) 的 lambda
template.CreateRow()
    .CreateCell((cellIndex, rowIndex) => $"=SUM(A{rowIndex + 1},1)");
```

公式儲存格可同時設定超連結，寫法見 [超連結](#超連結)。

輸出檔的公式儲存格預設沒有計算結果，不會自行計算公式的檢視器會顯示空白或 0。需要讓這類檢視器顯示公式結果時，可開啟 `ExcelRendererOptions.EvaluateFormulas`，說明見 [輸出前計算公式](spreadsheet-document.md#輸出前計算公式)。

### 完整自訂儲存格

使用 `Action<Cell>` 多載可同時設定值、公式、資料驗證、超連結、圖片與錨點名稱：

```csharp
template.CreateRow();
template.CreateCell(cell => {
    cell.ValueGenerator = (_, _) => "請選擇";
    cell.DataValidationGenerator = (_, _) => new DataValidation {
        ValidationType = DataValidationType.List,
        ListItems = ["選項 A", "選項 B", "選項 C"],
        IsDropdownShown = true
    };
});
```

### 圖片

以 `ImageGenerator` 在儲存格放置 PNG 或 JPEG 圖片，例如公司 Logo：

```csharp
CellImage logo = new CellImage(File.ReadAllBytes("logo.png")) { Width = 120, OffsetX = 4, OffsetY = 2 };

template.CreateRow(48);
template.CreateCell(cell => cell.ImageGenerator = (_, _) => logo, columnSpan: 2);
```

- **大小**：`Width` 與 `Height` 的單位為像素（96 DPI）。兩者都不設定時使用圖片原始大小，只設定一邊時另一邊依原始比例計算。
- **原始大小**：取自圖檔的像素數，一個圖片像素對應一個螢幕像素。圖檔的 DPI 與 JPEG 的 EXIF 方向不套用，需要旋轉時請先處理圖檔。
- **位置**：圖片固定在儲存格左上角，合併儲存格以左上角儲存格為準。`OffsetX` 與 `OffsetY` 不能超過該儲存格第一欄的欄寬與第一列的列高，超過時圖片停在欄的右緣或列的下緣。
- **列高與欄寬**：圖片不會撐大儲存格，請自行設定足夠的列高與欄寬。
- **檔案大小**：`CellImage` 可由多個儲存格與工作表共用，但每放置一次，檔案就多一份圖片內容。重複使用的 Logo 請先壓縮。
- **支援格式**：內容不是 PNG 或 JPEG，或檔案缺少影像資料時，建構子拋出 `ArgumentException`。建構子只檢查檔案結構，不檢查像素資料是否損壞。
- **並用**：圖片可與值、公式、超連結、資料驗證設定在同一個儲存格。
- **Renderer 支援**：Renderer 須宣告 `RendererCapabilities.SupportsImages`。內建的 ClosedXML renderer 支援圖片。

### 超連結

儲存格可設定超連結，目標可以是外部網址、同一活頁簿內的位置，或文件中的具名錨點。透過 `Action<Cell>` 多載設定 `HyperlinkGenerator`，generator 回傳 `null` 時該儲存格沒有連結。

```csharp
template.CreateRow();
template.CreateCell(
    cell => {
        cell.ValueGenerator = (_, _) => "官方網站";
        cell.HyperlinkGenerator = (_, _) => new ExternalHyperlink("https://example.com", "開啟官方網站");
    },
    cellStyle: SpreadsheetManager.DefaultCellStyles.HyperlinkStyle
);
template.CreateCell(cell => {
    cell.ValueGenerator = (_, _) => "前往訂單明細";
    cell.HyperlinkGenerator = (_, _) => new WorkbookHyperlink("dbo.Orders", "B2", "前往明細");
});
```

| 型別 | 目標 | 說明 |
| --- | --- | --- |
| `ExternalHyperlink` | 外部網址 | 只接受 `http`、`https` 與 `mailto` 的絕對網址。其他 scheme、相對網址與含控制字元的值，會在建立物件時拋出 `ArgumentException` |
| `WorkbookHyperlink` | 同一活頁簿內的位置 | 以工作表名稱與儲存格位置指定目標，位置可為單一儲存格（如 `B2`）或範圍（如 `A1:C3`），省略時為 `A1`。工作表名稱直接傳入原名即可，名稱中的空白、句點與單引號由函式庫處理 |
| `AnchorHyperlink` | 宣告了錨點名稱的儲存格 | 只需指定錨點名稱，匯出時換算成目標儲存格的位置。目標之前新增或移除列時，不必修改連結 |

三種型別都可選填 Tooltip，空字串視為不設定。連結物件建立後不可變，可由多個儲存格共用。

錨點以 `Cell.AnchorName` 宣告：

```csharp
template.CreateRow();
template.CreateCell(cell => {
    cell.ValueGenerator = (_, _) => "合計";
    cell.AnchorName = "total";
});
template.CreateCell(cell => {
    cell.ValueGenerator = (_, _) => "前往合計";
    cell.HyperlinkGenerator = (_, _) => new AnchorHyperlink("total");
});
```

- **錨點名稱**：整份文件內唯一，區分大小寫，前後空白視為名稱的一部分。`null`、空字串或只含空白表示沒有宣告錨點。合併儲存格的錨點指向左上角。
- **錨點檢查**：連結的錨點不存在或所在位置無效（`SE-LAYOUT-009`），或名稱重複（`SE-LAYOUT-010`）時，所有匯出方法都會拋出 `SpreadsheetLayoutException`。
- **匯出方式**：錨點連結由 `SpreadsheetDocument` 解析，直接呼叫 renderer 時拋出 `NotSupportedException`。
- **列分組**：連結不會展開已收合的列。
- **外觀**：函式庫不會自動套用藍字與底線，連結外觀完全由儲存格樣式決定。`SpreadsheetManager.DefaultCellStyles.HyperlinkStyle` 提供藍字加底線、無框線的樣式，需要保留框線時以 `with` 組合，例如 `FieldStyle with { Font = HyperlinkStyle.Font }`。
- **與公式並用**：同一個儲存格可同時設定 `FormulaGenerator` 與 `HyperlinkGenerator`。
- **合併儲存格**：設定 `columnSpan` 或 `rowSpan` 時，連結寫在合併範圍的左上角儲存格。
- **目標工作表檢查**：`GetLayoutDiagnostics()` 與 `ValidateLayout()` 會檢查活頁簿內連結的目標工作表是否存在於同一份文件，名稱比對不分大小寫，不存在時回報 `SE-LAYOUT-007`。`Export()` 預設不檢查目標工作表，指向不存在工作表的連結仍會寫入檔案。連結目標須使用工作表的最終名稱，工作表名稱重複時 `CreateSheet` 會改名為 `名稱(1)`，連結不會跟著改寫。
- **generator 的呼叫次數**：匯出時每個儲存格呼叫一次 `HyperlinkGenerator`，`Export(ExportOptions)` 啟用 `ValidateLayout` 時另加一次，`GetLayoutDiagnostics()` 呼叫兩次。generator 須無副作用且每次回傳相同結果。
- **Renderer 支援**：Renderer 須宣告 `RendererCapabilities.SupportsHyperlinks`。內建的 ClosedXML renderer 支援超連結。

## DataTableTemplate

直接將 `System.Data.DataTable` 匯出至試算表，自動對應欄位名稱為標題列。

```csharp
System.Data.DataTable dataTable = new System.Data.DataTable();
dataTable.Columns.Add("Name", typeof(string));
dataTable.Columns.Add("Age", typeof(int));
dataTable.Rows.Add("John", 30);
dataTable.Rows.Add("Mary", 25);

DataTableTemplate template = new DataTableTemplate(dataTable) {
    HeaderHeight = 25,
    RecordHeight = 20
};

/*
輸出：
| ---- | --- |
| Name | Age |
| ---- | --- |
| John | 30  |
| ---- | --- |
| Mary | 25  |
| ---- | --- |
*/
```

### 資料驗證

`DataTableColumn.FieldDataValidationGenerator` 可依資料值回傳驗證規則：

```csharp
DataTableTemplate template = new DataTableTemplate(dataTable);
template.Columns[1].FieldDataValidationGenerator = value => new DataValidation {
    ValidationType = DataValidationType.Integer,
    Operator = DataValidationOperator.Between,
    Value1 = 1,
    Value2 = 120
};
```

### 超連結

`DataTableColumn.FieldHyperlinkGenerator` 接收 `DataRowContext`，可依儲存格值或同一列的其他欄位決定連結目標。回傳 `null` 表示該列沒有連結。

```csharp
System.Data.DataTable linkTable = new System.Data.DataTable();
linkTable.Columns.Add("Name", typeof(string));
linkTable.Columns.Add("Url", typeof(string));
linkTable.Columns.Add("Sheet", typeof(string));
linkTable.Rows.Add("Orders", "https://example.com/orders", "dbo.Orders");
linkTable.Rows.Add("Customers", DBNull.Value, "dbo.Customers");

DataTableTemplate template = new DataTableTemplate(linkTable);

// Name 欄的每個儲存格連到同一列 Sheet 欄指定的工作表
template.Columns[0].FieldHyperlinkGenerator = context =>
    new WorkbookHyperlink((string)context.DataRow["Sheet"]);

// 依儲存格值產生外部連結，值為 DBNull 時 context.Value 為 null，該列不設連結
template.Columns[1].FieldHyperlinkGenerator = context =>
    context.Value is string url ? new ExternalHyperlink(url, "開啟網站") : null;
```

連結型別、外觀、目標工作表檢查與 generator 的注意事項，與 GridTemplate 的 [超連結](#超連結) 相同。

### 依整列資料設定樣式

`FieldStyleGenerator` 只能取得該欄的值。需要依同一列其他欄位決定樣式時，改用 `FieldStyleContextGenerator`，它會收到 `DataRowContext`：

```csharp
CellStyle overdueStyle = SpreadsheetManager.DefaultCellStyles.FieldStyle with {
    BackgroundColor = Color.MistyRose
};

template.Columns[0].FieldStyleContextGenerator = context =>
    context.DataRow["Status"] as string == "Overdue"
        ? overdueStyle
        : SpreadsheetManager.DefaultCellStyles.FieldStyle;
```

| 屬性 | 說明 |
| --- | --- |
| `DataRow` | 該儲存格所在的 `DataRow` |
| `DataRowIndex` | 在 `DataTable.Rows` 中的零基索引 |
| `ColumnName` | 綁定的欄位名稱 |
| `Value` | 儲存格值，`DBNull` 會轉為 `null` |
| `CellIndex`、`RowIndex` | 儲存格的零基欄、列索引（與其他 cell generator 相同） |

同時設定兩者時以 `FieldStyleContextGenerator` 為準。

### 更換 DataTable

設定 `DataTable` 屬性時，若新資料表包含 `Columns` 目前引用的所有欄位，`Columns` 的設定（標題文字、generator 等）會保留；若缺少任一欄位，`Columns` 會依新資料表的欄位重新建立，原本的設定會被清除。

## RecordSetTemplate

適用於強型別資料集合，支援欄位綁定、資料轉換、條件樣式、多層標題與資料驗證。

### 基本用法

```csharp
public class Order {
    public int Id { get; set; }
    public string Customer { get; set; }
    public decimal Amount { get; set; }
}

List<Order> orders = [
    new Order { Id = 1, Customer = "Northwind", Amount = 1250.40m },
    new Order { Id = 2, Customer = "Adventure Works", Amount = 980.00m }
];

RecordSetTemplate<Order> template = new RecordSetTemplate<Order>(orders);
template.Columns.Add<int>("編號", order => order.Id);
template.Columns.Add<string>("客戶", order => order.Customer);
template.Columns.Add<decimal>("金額", order => order.Amount);
```

欄位可以指向巢狀屬性。假設 `Order` 具有 `Shipping` 物件屬性，可使用 `order => order.Shipping.City`，或字串路徑 `"Shipping.City"`。路徑中途的物件為 `null` 時，欄位值為 `null`，不會拋出例外。

### 資料轉換

使用 `configureGenerators` 參數自訂值或公式產生方式：

```csharp
// 轉換值
template.Columns.Add<string>(
    "大寫客戶",
    order => order.Customer,
    configureGenerators: config => config.UseValue(ctx => ctx.Value.ToUpper())
);

// 不綁定欄位，完全自訂值
template.Columns.Add(
    "合併資料",
    configureGenerators: config => config.UseValue(
        ctx => $"{ctx.Record.Id} - {ctx.Record.Customer}"
    )
);
```

### 公式

```csharp
// context.RowIndex 為儲存格在工作表中的零基列索引（包含標題列與上方的 templates），加 1 即為 Excel 列號
template.Columns.Add(
    "含稅金額",
    configureGenerators: config => config.UseFormula(
        context => $"C{context.RowIndex + 1}*1.05"
    )
);
```

需要讓不會自行計算公式的檢視器顯示公式結果時，可開啟 `ExcelRendererOptions.EvaluateFormulas`，說明見 [輸出前計算公式](spreadsheet-document.md#輸出前計算公式)。

### 條件樣式

```csharp
CellStyle currencyStyle = new CellStyle(
    HorizontalAlignment: HorizontalAlignment.Right,
    DataFormat: "#,##0.00"
);

template.Columns.Add<decimal>(
    "金額",
    order => order.Amount,
    fieldStyleGenerator: ctx => ctx.Value >= 1000
        ? currencyStyle with { BackgroundColor = Color.LightGreen }
        : currencyStyle
);
```

### 欄寬

`Add` 提供帶 `width` 參數的多載，可直接指定欄寬（字元單位），也可使用 `Constants.HiddenColumn` 隱藏欄位或 `Constants.AutoFitColumnWidth` 自動調整：

```csharp
template.Columns
    .Add("編號", order => order.Id, 8)
    .Add("客戶", order => order.Customer, 30)
    .Add<decimal>("金額", "Amount", Constants.AutoFitColumnWidth);

// 需要同時指定樣式時，可直接設定欄位的 Width 屬性
template.Columns.GetLastColumn().Width = 16;
```

只有最底層的欄位會套用欄寬。同一欄若也以 `SheetDefinition.SetColumnWidth` 設定，以工作表設定為準；同一工作表有多個 `RecordSetTemplate<T>` 指定同一欄時，以先加入的 template 為準。

欄寬只對直接加入工作表的 `RecordSetTemplate<T>` 生效，放進 `MergedTemplate` 的 `RecordSetTemplate<T>` 不會套用，需改用 `SheetDefinition.SetColumnWidth`。欄寬為負值（`Constants.AutoFitColumnWidth` 除外）時，會拋出 `ArgumentOutOfRangeException`。

### 多層標題

```csharp
template.Columns
    .Add<int>("編號", order => order.Id)
    .Add("客戶資訊")
    .GetLastColumn().ChildColumns
        .Add("客戶", order => order.Customer)
        .Add("地區", order => order.Region);

/*
輸出標題：
| ---- | ------------ |
|      |   客戶資訊   |
| 編號 | 客戶 | 地區 |
*/
```

### 搭配工作表設定凍結窗格與自動篩選

```csharp
RecordSetTemplate<Order> template = new RecordSetTemplate<Order>(orders);

SheetDefinition sheet = document.CreateSheet("Orders");
sheet
    .AddTemplate(template)
    .SetFreezePanes(0, 1)
    .SetAutoFilterEnabled();
```

### 資料驗證

```csharp
template.Columns.Add<string>(
    "地區",
    order => order.Region,
    configureGenerators: config => config.UseDataValidation(_ => new DataValidation {
        ValidationType = DataValidationType.List,
        ListItems = ["North", "South", "East", "West"],
        ErrorTitle = "無效地區",
        ErrorMessage = "請選擇有效的銷售地區。",
        IsErrorAlertShown = true
    })
);
```

清單驗證的 `ListItems` 會以逗號串接成 Excel 字串常值。項目中的雙引號會自動跳脫；Excel 無法跳脫逗號，含逗號的項目會被拆成多個選項。ClosedXML renderer 的清單來源（含前後雙引號）上限為 255 個字元，超過時拋出 `ArgumentOutOfRangeException`。

### 超連結

`UseHyperlink` 可依每筆記錄決定連結目標。它可單獨使用，也可搭配 `UseValue` 或 `UseFormula`，欄位型別的 `Add` 多載則保留欄位值作為儲存格內容。generator 回傳 `null` 的記錄沒有連結，不影響其他記錄。

```csharp
public class TableEntry {
    public string Name { get; set; }
    public string SheetName { get; set; }
}

List<TableEntry> entries = [
    new TableEntry { Name = "訂單", SheetName = "dbo.Orders" },
    new TableEntry { Name = "客戶", SheetName = "dbo.Customers" }
];

// 每筆記錄連到以 SheetName 命名的工作表
RecordSetTemplate<TableEntry> tableList = new RecordSetTemplate<TableEntry>(entries);
tableList.Columns.Add<string>(
    "名稱",
    entry => entry.Name,
    configureGenerators: config => config.UseHyperlink(
        context => new WorkbookHyperlink(context.Record.SheetName, tooltip: "前往明細")
    )
);
```

`RecordAnchorNameSelector` 把每筆記錄的錨點名稱標在該列的第一個儲存格，其他儲存格可用 `AnchorHyperlink` 連到該列：

```csharp
RecordSetTemplate<TableEntry> details = new RecordSetTemplate<TableEntry>(entries) {
    RecordAnchorNameSelector = entry => $"detail:{entry.SheetName}"
};
details.Columns.Add("名稱", entry => entry.Name);

tableList.Columns.Add(
    "明細",
    configureGenerators: config => {
        config.UseValue(_ => "前往");
        config.UseHyperlink(context => new AnchorHyperlink($"detail:{context.Record.SheetName}"));
    }
);
```

連結型別、錨點名稱、外觀、目標檢查與 generator 的注意事項，與 GridTemplate 的 [超連結](#超連結) 相同。繼承 `RecordSetColumnBase<T>` 自訂的欄位類別目前不支援超連結。

### 列分組

`RecordOutlineLevelSelector` 依每筆記錄決定該資料列的分組層級，使用者可在 Excel 中展開與收合，例如 WBS 或小計明細：

```csharp
RecordSetTemplate<WorkItem> template = new RecordSetTemplate<WorkItem>(items) {
    RecordOutlineLevelSelector = item => item.Depth
};
template.Columns.Add("工作項目", item => item.Name);
```

層級為 `0` 至 `7`，`0` 表示不分組，超出範圍時拋出 `ArgumentOutOfRangeException`。標題列不分組。匯出的檔案中，所有分組都是展開狀態。

摘要列在明細上方或下方由工作表決定，見 [分組摘要列位置](sheet-definition.md#分組摘要列位置)。自訂 template 透過 `TemplateLayout.RowOutlineLevels` 指定分組層級。

## MergedTemplate

合併多個 templates，垂直堆疊輸出。適合將標題、資料表與頁尾組合成單一 template 傳入工作表。

```csharp
MergedTemplate merged = new MergedTemplate(headerTemplate, dataTemplate, footerTemplate);
sheet.AddTemplate(merged);
```

`MergedTemplate` 在列印設定上視為單一 template：

- 啟用重複標題列而未指定範圍時，不會從 `MergedTemplate` 內的表格自動判定，需以 `SheetDefinition.SetRepeatHeaderRows` 指定範圍，見 [重複標題列](sheet-definition.md#重複標題列)。
- 子 template 無法各自標記從新頁開始。需要分頁時，對整個 `MergedTemplate` 使用 `AddTemplate(merged, startsOnNewPage: true)`，見 [手動分頁](sheet-definition.md#手動分頁)。

## 自訂 Templates

實作 `ISheetTemplate` 介面可建立可重複使用的自訂 template：

```csharp
public class ReportHeaderTemplate : ISheetTemplate {
    private readonly GridTemplate gridTemplate = new GridTemplate();

    public ReportHeaderTemplate(string title, int columnSpan) {
        CellStyle titleStyle = SpreadsheetManager.DefaultCellStyles.GridCellStyle with {
            HorizontalAlignment = HorizontalAlignment.Center,
            Font = SpreadsheetManager.DefaultCellStyles.GridCellStyle.Font with { Size = 14 }
        };

        gridTemplate.CreateRow(28);
        gridTemplate.CreateCell(title, columnSpan: columnSpan, cellStyle: titleStyle);

        gridTemplate.CreateRow();
        gridTemplate.CreateCell(
            $"產生時間：{DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss zzz}",
            columnSpan: columnSpan
        );
    }

    public int ColumnSpan => gridTemplate.ColumnSpan;

    public int RowSpan => gridTemplate.RowSpan;

    public TemplateLayout GetLayout() => gridTemplate.GetLayout();
}
```

使用方式：

```csharp
sheet.AddTemplate(new ReportHeaderTemplate("Q1 銷售報表", columnSpan: 4));
sheet.AddTemplate(dataTemplate);
```

## 相關主題

- [入門指南](getting-started.md) - 了解如何在專案中開始使用 templates
- [SpreadsheetDocument](spreadsheet-document.md) - 了解 template 與文件的整體協作流程
- [SheetDefinition](sheet-definition.md) - 了解如何將 templates 加入工作表
- [自訂樣式](customization.md) - 為 template 中的儲存格套用自訂樣式
