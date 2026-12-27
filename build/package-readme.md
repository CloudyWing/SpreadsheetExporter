# SpreadsheetExporter

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/LICENSE.md)

## 專案內容

`SpreadsheetExporter` 採用了「**先描述活頁簿，再交給 Renderer 輸出**」的架構。核心專案負責建立 `SpreadsheetDocument`、`SheetDefinition` 與各種模板；實際 `.xlsx` 產出則由 `ClosedXML` Renderer 負責。

## Solution 內容

- **[`src/SpreadsheetExporter`](https://github.com/CloudyWing/SpreadsheetExporter/tree/main/src/SpreadsheetExporter/)**
  核心模型與模板：`SpreadsheetDocument`、`SheetDefinition`、`GridTemplate`、`RecordSetTemplate<T>` 等。
- **[`src/SpreadsheetExporter.Renderer.ClosedXML`](https://github.com/CloudyWing/SpreadsheetExporter/tree/main/src/SpreadsheetExporter.Renderer.ClosedXML/)**
  `ISpreadsheetRenderer` 的 ClosedXML 實作，輸出 `.xlsx` 檔案。
- **[`samples/SpreadsheetExporter.Sample`](https://github.com/CloudyWing/SpreadsheetExporter/tree/main/samples/SpreadsheetExporter.Sample/)**
  展示 v3 Fluent API 與 `FromJson(...)` 的基本使用方式。
- **[`benchmarks/SpreadsheetExporter.Benchmarks`](https://github.com/CloudyWing/SpreadsheetExporter/tree/main/benchmarks/SpreadsheetExporter.Benchmarks/)**
  BenchmarkDotNet 基準，評估模板建立與 ClosedXML 匯出成本。

## Installation

### .NET CLI

```bash
dotnet add package CloudyWing.SpreadsheetExporter
dotnet add package CloudyWing.SpreadsheetExporter.Renderer.ClosedXML
```

核心套件與 ClosedXML Renderer 套件皆支援 `net8.0` 與 `net10.0`。

## Quick Start

若是 Console、腳本或沒有導入 DI 的專案，建議直接用 `SpreadsheetManager.SetRenderer(...)` 作為最短路徑：

```csharp
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());

SpreadsheetDocument document = SpreadsheetManager.CreateDocument();
SheetDefinition sheet = document.CreateSheet("Orders", defaultRowHeight: 20);

RecordSetTemplate<Order> template = new(GetOrders()) {
    HeaderHeight = 22,
    RecordHeight = 20
};

template.Columns
    .Add("Order ID", order => order.OrderId)
    .Add("Customer", order => order.Customer)
    .Add(
        "Amount",
        order => order.Amount,
        fieldStyleGenerator: _ => SpreadsheetManager.DefaultCellStyles.FieldStyle with {
            HorizontalAlignment = HorizontalAlignment.Right,
            DataFormat = "#,##0.00"
        }
    );

sheet.AddTemplate(template);
sheet
    .SetFreezePanes(0, 1)
    .SetAutoFilterEnabled();

document.ExportFile("orders.xlsx");
```

若你偏好以設定檔描述報表，也可以使用：

```csharp
SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
SpreadsheetDocument document = SpreadsheetDocument.FromJson(json);
byte[] bytes = document.Export();
```

除了 `Export()` 與 `ExportFile(...)`，也可以直接寫入 stream、以非同步方式輸出，或在匯出前一併驗證版面：

```csharp
document.Export(stream);
await document.ExportAsync(response.Body, cancellationToken);
await document.ExportFileAsync("orders.xlsx", SpreadsheetFileMode.Create, cancellationToken);

byte[] validated = document.Export(new ExportOptions {
    ValidateLayout = true,
    ValidateCapabilities = true
});
```

若你的專案已經使用 DI，也可以在組合根先完成初始化，再建立文件：

```csharp
using CloudyWing.SpreadsheetExporter;
using CloudyWing.SpreadsheetExporter.Config;
using CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;
using Microsoft.Extensions.DependencyInjection;

ServiceCollection services = new();
services.AddSingleton<ISpreadsheetRenderer>(_ => new ExcelRenderer());
services.AddSingleton(_ => {
    SpreadsheetManager.DefaultCellStyles = new CellStyleConfiguration {
        FieldStyle = SpreadsheetManager.DefaultCellStyles.FieldStyle with {
            DataFormat = "#,##0.00"
        }
    };

    return 0;
});

ServiceProvider serviceProvider = services.BuildServiceProvider();
ISpreadsheetRenderer renderer = serviceProvider.GetRequiredService<ISpreadsheetRenderer>();

SpreadsheetDocument document = new(renderer);
```

手機預覽、郵件附件預覽這類不會自行計算公式的檢視器只讀取計算結果。需要讓它們顯示公式結果時，可開啟 `EvaluateFormulas`：

```csharp
SpreadsheetManager.SetRenderer(static () => new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = true }));
```

此選項預設關閉，限制與細節見 [輸出前計算公式](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/spreadsheet-document.md#輸出前計算公式)。

需要找出沒有結果或結果為錯誤值的公式時，可啟用 [公式診斷](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/spreadsheet-document.md#公式診斷)。

## 列印、圖片與導覽

頁首頁尾與圖片的設定方式如下：

```csharp
CellImage logo = new(File.ReadAllBytes("logo.png")) { Width = 120 };
GridTemplate title = new();
title.CreateRow(48).CreateCell(cell => cell.ImageGenerator = (_, _) => logo);

SheetDefinition sheet = document.CreateSheet("Report");
sheet.AddTemplate(title);
sheet.PageSettings.Header.Left.AddText("A&B 公司");
sheet.PageSettings.Footer.Center
    .AddText("第 ").AddPageNumber()
    .AddText(" 頁，共 ").AddTotalPages()
    .AddText(" 頁");
```

使用前請注意下列限制：

- 受保護的工作表無法展開或收合列分組。
- 點選連結不會展開已收合的列。
- 同一張圖片每放置一次，檔案就多一份圖片內容，重複使用的 Logo 請先壓縮。

詳細說明：

- [圖片](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/templates.md#圖片)、[超連結](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/templates.md#超連結)、[列分組](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/templates.md#列分組)
- [頁面設定](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/sheet-definition.md#頁面設定)、[列印範圍](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/sheet-definition.md#列印範圍)
- [文件層級設定](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/spreadsheet-document.md#文件層級設定)
- [框線樣式](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/customization.md)

## Sample 與 Benchmark

### 執行 Sample

```bash
dotnet run --project .\samples\SpreadsheetExporter.Sample
```

Sample 會在執行輸出目錄下的 `artifacts` 目錄建立：

- `sales-report.xlsx`
- `sales-report-json.xlsx`

### 執行 Benchmarks

```bash
dotnet run -c Release --project .\benchmarks\SpreadsheetExporter.Benchmarks -- --filter *
```

目前 benchmark 聚焦於下列工作負載：

- `TemplateBenchmarks`：量測模板建立與 JSON 解析成本。
- `ExporterBenchmarks`：量測 ClosedXML 匯出基本版與含樣式版活頁簿的成本。
- `LargeDataBenchmarks`：量測大量資料時欄位取值，以及匯出至 `byte[]` 與 `Stream` 的成本。

## Documentation

完整文件請參考：<https://cloudywing.github.io/SpreadsheetExporter/>

主要文件入口：

- [入門指南](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/getting-started.md)
- [Migration Notes](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/migration-notes.md)
- [SpreadsheetDocument](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/spreadsheet-document.md)
- [SheetDefinition](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/sheet-definition.md)
- [Templates](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/templates.md)
- [自訂樣式](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/articles/customization.md)
- [JSON Schema](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/docs/schemas/spreadsheet-exporter.schema.json)

## License

This project is MIT [licensed](https://github.com/CloudyWing/SpreadsheetExporter/blob/main/LICENSE.md).
