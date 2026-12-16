---
status: accepted
date: 2026-12-17
---

# ADR-0001：手動分頁標記存放於 SheetDefinition，不擴充 ISheetTemplate

## Context

列印設定需要「某個模板從新的一頁開始」的標記，而 `ISheetTemplate`、`TemplateLayout` 與 `SheetLayout` 都是公開型別，第三方可以自訂模板，套件也以 PackageValidation 檢查公開 API 相容性。當時的來源：列印設定線的設計文件技術選型章節「模板分頁標記的存放位置」與影響範圍盤點報告的相容性分析。

## Decision

分頁標記以 `SheetDefinition.AddTemplate(ISheetTemplate, bool)` 設定並由 `SheetDefinition` 保存，`SheetLayout` 依模板順序推算分頁列號，模板介面與 `TemplateLayout` 的公開面不變。

- 在 `ISheetTemplate` 新增成員（含預設介面成員）：會破壞第三方實作與測試中的模擬物件，且分頁屬於工作表排版而非模板內容。
- 以包裝型模板標記：會讓表格模板與欄寬提供者的型別判定失效，自動篩選與欄寬會無聲失效。
- 透過 `SheetDefinition.Metadata` 傳遞：該字典供 renderer 擴充使用，語意不明且會與 JSON 的 `Metadata` 混用。
- 新增 `TemplateLayout` 建構子多載保存子模板邊界：串接邏輯需全面改寫，第三方模板產生的版面也不會帶入標記。
- 公開分頁索引集合：沒有使用情境，維持 internal 可在日後公開而不破壞相容性。

## Consequences

`MergedTemplate` 的子模板無法標記換頁，JSON 子模板出現該標記時以錯誤回報。維護者不得在 `ISheetTemplate` 加入分頁相關成員，也不得把分頁資訊放進 `TemplateLayout` 的串接邏輯，需要擴充時沿用 `SheetDefinition` 保存標記、`SheetLayout` 推算列號的做法。
