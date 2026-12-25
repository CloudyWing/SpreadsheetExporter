# 自訂樣式

`SpreadsheetManager.DefaultCellStyles` 提供全域的預設儲存格樣式，各 template 類型會自動套用對應的預設值。

## 預設樣式

`CellStyleConfiguration` 包含以下五個樣式屬性：

| 屬性 | 用途 |
| --- | --- |
| `CellStyle` | 一般儲存格的基礎樣式 |
| `GridCellStyle` | `GridTemplate` 儲存格使用的預設樣式 |
| `HeaderStyle` | `RecordSetTemplate` 標題列使用的預設樣式 |
| `FieldStyle` | `RecordSetTemplate` 資料列使用的預設樣式 |
| `HyperlinkStyle` | 超連結儲存格可取用的樣式，藍字加底線、無框線。不會自動套用，需由使用者指定 |

## 更改預設樣式

`CellStyleConfiguration` 使用 `init` 屬性，建立時透過物件初始化器覆寫需要變更的樣式，其餘保留建構子預設值：

### 基於現有樣式修改

```csharp
CellStyleConfiguration existing = SpreadsheetManager.DefaultCellStyles;

SpreadsheetManager.DefaultCellStyles = new CellStyleConfiguration {
    CellStyle = existing.CellStyle with {
        Font = existing.CellStyle.Font with { Size = 12 }
    },
    GridCellStyle = existing.GridCellStyle with {
        Font = existing.GridCellStyle.Font with { Size = 12 }
    },
    HeaderStyle = existing.HeaderStyle with {
        Font = existing.HeaderStyle.Font with { Size = 12 }
    },
    FieldStyle = existing.FieldStyle with {
        Font = existing.FieldStyle.Font with { Size = 12 }
    }
};
```

### 完整自訂

```csharp
CellFont customFont = new CellFont(
    Name: "微軟正黑體",
    Size: 12,
    Color: Color.Black,
    Style: FontStyles.None
);

CellStyle baseStyle = new CellStyle(
    HorizontalAlignment: HorizontalAlignment.Left,
    VerticalAlignment: VerticalAlignment.Middle,
    Font: customFont
);

SpreadsheetManager.DefaultCellStyles = new CellStyleConfiguration {
    CellStyle = baseStyle,
    GridCellStyle = baseStyle,
    HeaderStyle = baseStyle with {
        HorizontalAlignment = HorizontalAlignment.Center,
        HasBorder = true,
        Font = customFont with { Style = FontStyles.Bold }
    },
    FieldStyle = baseStyle with {
        HasBorder = true
    }
};
```

## 框線樣式

`HasBorder = true` 會套用細外框線。需要其他線條樣式時，設定 `BorderStyle` 屬性（`BorderLineStyle` 列舉）。設定後不論 `HasBorder` 為何都以該樣式繪製外框線，另外設定了單邊樣式的邊除外（見 [單邊框線與框線顏色](#單邊框線與框線顏色)）：

```csharp
CellStyle totalStyle = SpreadsheetManager.DefaultCellStyles.FieldStyle with {
    BorderStyle = BorderLineStyle.Double
};
```

| 值 | 說明 |
| --- | --- |
| `None` | 預設值，依 `HasBorder` 決定是否繪製細框線 |
| `Thin` | 細實線 |
| `Medium` | 中等實線 |
| `Thick` | 粗實線 |
| `Dashed` | 虛線 |
| `Dotted` | 點線 |
| `Double` | 雙線 |

`BorderStyle` 是 `init` 屬性，不屬於 `CellStyle` 的建構子參數，請以物件初始化器或 `with` 運算式設定。

### 單邊框線與框線顏色

`TopBorderStyle`、`BottomBorderStyle`、`LeftBorderStyle`、`RightBorderStyle` 分別設定各邊的線條樣式，`BorderColor` 設定框線顏色。以下只畫底線，例如簽名欄：

```csharp
CellStyle signature = new() {
    BottomBorderStyle = BorderLineStyle.Thin,
    BorderColor = Color.DimGray
};
```

每一邊的樣式依下列順序決定，取第一個有值者：

1. 該邊的屬性。`null`（預設）表示沿用下一項，`BorderLineStyle.None` 表示該邊不畫線。
2. `BorderStyle`（不是 `None` 時）。
3. `HasBorder` 為 `true` 時的細實線。
4. 不畫線。

因此 `HasBorder = true` 搭配 `TopBorderStyle = BorderLineStyle.None`，只有左、右、下三邊畫細線。合併儲存格的各邊畫在合併範圍的最外側。

`BorderColor` 為 `Color.Empty`（預設）時不指定顏色，設定後套用到所有畫線的邊。只設定顏色而沒有任何一邊畫線時，不會畫線。

## 從設定檔讀取樣式

### 設定檔結構

在專案中建立 `spreadsheet.json`，並設定「複製到輸出目錄」：

```json
{
  "Spreadsheet": {
    "FontName": "新細明體",
    "FontSize": 10,
    "HorizontalAlignment": "Center",
    "VerticalAlignment": "Middle"
  }
}
```

### 載入設定

```csharp
IConfigurationRoot config = new ConfigurationBuilder()
    .SetBasePath(AppDomain.CurrentDomain.BaseDirectory)
    .AddJsonFile("spreadsheet.json", optional: false, reloadOnChange: true)
    .Build();

void ApplyStyles() {
    IConfigurationSection section = config.GetSection("Spreadsheet");

    CellFont font = new CellFont(
        Name: section["FontName"],
        Size: short.Parse(section["FontSize"]!)
    );

    CellStyle baseStyle = new CellStyle(
        HorizontalAlignment: Enum.Parse<HorizontalAlignment>(section["HorizontalAlignment"]!),
        VerticalAlignment: Enum.Parse<VerticalAlignment>(section["VerticalAlignment"]!),
        Font: font
    );

    SpreadsheetManager.DefaultCellStyles = new CellStyleConfiguration {
        CellStyle = baseStyle,
        GridCellStyle = baseStyle,
        HeaderStyle = baseStyle with {
            HasBorder = true,
            Font = font with { Style = FontStyles.Bold }
        },
        FieldStyle = baseStyle with { HasBorder = true }
    };
}

ChangeToken.OnChange(() => config.GetReloadToken(), ApplyStyles);
ApplyStyles();
```

> [!TIP]
> 使用 `ChangeToken.OnChange` 可在設定檔變更時自動重新載入樣式，無需重新啟動應用程式。

## 在 Template 層級覆寫樣式

各 template 也可以在加入欄位時直接傳入樣式，優先於全域預設值：

```csharp
CellStyle customHeader = SpreadsheetManager.DefaultCellStyles.HeaderStyle with {
    BackgroundColor = Color.FromArgb(31, 78, 121),
    Font = SpreadsheetManager.DefaultCellStyles.HeaderStyle.Font with {
        Color = Color.White
    }
};

template.Columns.Add<string>("客戶", order => order.Customer, headerStyle: customHeader);
```

## JSON named styles

若報表結構由 JSON 描述，可用 `SpreadsheetStyleRegistry` 宣告可重複引用的 named styles：

```csharp
SpreadsheetStyleRegistry styles = new();
styles.Set("Header", new CellStyle(
    HasBorder: true,
    Font: new CellFont("Calibri", 12, Style: FontStyles.Bold)
));

SpreadsheetDocument document = SpreadsheetDocument.FromJson(json, styles);
```

JSON template 可用 `StyleName`、`HeaderStyleName` 或 `FieldStyleName` 引用 named style。若同時提供 inline style，inline style 只覆寫有明確宣告的屬性：

```json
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
```

## 相關主題

- [入門指南](getting-started.md) - 了解 SpreadsheetManager 的設定時機
- [SpreadsheetDocument](spreadsheet-document.md) - 學習文件層級的字型設定
- [Templates](templates.md) - 學習在 template 中覆寫或使用自訂樣式
