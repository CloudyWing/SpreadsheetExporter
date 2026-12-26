---
status: accepted
date: 2026-12-26
---

# ADR-0003：公式診斷由選用介面回傳並保存於文件，renderer 不保存診斷

## Context

公式診斷由 renderer 在匯出時產生，但以工廠註冊 renderer 時，呼叫端拿不到 renderer 實例。renderer 也可註冊為 `Singleton`，由同一個實例同時匯出多份文件。

## Decision

renderer 以選用介面把診斷當作回傳值交出，由 `SpreadsheetDocument` 保存自己最近一次匯出的診斷。每份文件只會有自己的診斷，所有匯出方式的取得方法也相同。

- 在 renderer 選項提供 callback：同一個 renderer 同時匯出多份文件時，callback 無法得知診斷屬於哪一份文件。
- 在 `ExcelRenderer` 保存最近一次的診斷：同時匯出時會互相覆寫，以工廠註冊時也拿不到實例。
- 為每個匯出方法增加回傳診斷的多載：每個匯出方法都要增加一份，之後新增匯出方法時也要重複。
- 放在 `ExportOptions`：只有一種匯出方法接受它，其他匯出方式無法取得診斷。
- 在既有的 renderer 介面增加成員：會破壞既有的自訂 renderer。
- 在 `SheetLayout` 放收集器：版面資料會混入可變的輸出狀態。

## Consequences

直接呼叫 renderer 而不經過文件時，須改用選用介面才能取得診斷，自訂 renderer 也須實作該介面才支援公式診斷。維護者不得在 renderer 或其選項保存診斷，也不得以 callback 傳出診斷。
